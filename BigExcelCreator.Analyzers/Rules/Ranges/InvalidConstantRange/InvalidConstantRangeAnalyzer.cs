// Copyright (c) 2022-2026, Federico Seckel.
// Licensed under the BSD 3-Clause License. See LICENSE file in the project root for full license information.

using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.Diagnostics;
using Microsoft.CodeAnalysis.Operations;
using System;
using System.Collections.Immutable;
using System.Linq;
using System.Text.RegularExpressions;

namespace BigExcelCreator.Analyzers.Rules.Ranges.InvalidConstantRange
{
    [DiagnosticAnalyzer(LanguageNames.CSharp)]
    public sealed class InvalidConstantRangeAnalyzer : DiagnosticAnalyzer
    {
        private const string RangeName = "range";
        private const string SheetNameKind = "sheet name";
        private const string CreateAndOpenSheetMethodName = "CreateAndOpenSheet";
        private const string CreateSheetFromObjectMethodName = "CreateSheetFromObject";
        private const string SheetNameParameterName = "name";
        private const string SheetNameArgumentParameterName = "sheetName";
        private const string RangeReferenceParameterName = "reference";
        private const string RangeComponentPatternText = @"^\$?(?:[A-Za-z]+(?:\$?\d+)?|\d+)$";
        private const string InvalidSheetNameCharacters = "\\/*[]:?";
        private const string SheetNameEmptyReason = "Excel sheet names cannot be empty";
        private const string SheetNameTooLongReason = "Excel sheet names cannot exceed 31 characters";
        private const string SheetNameInvalidCharactersReason = "Excel sheet names cannot contain control characters or \\ / * [ ] : ?";
        private const string RangeEmptyReason = "cell references cannot be empty";
        private const string MultipleSheetSeparatorsReason = "a range can contain only one sheet separator";
        private const string MissingSheetNameReason = "a sheet-qualified range must specify a sheet name";
        private const string InvalidRangeComponentsReason = "the range must contain valid Excel cell, row, or column references";
        private const string InconsistentRangeComponentsReason = "both ends of a range must use the same cell, whole-row, or whole-column form";
        private const string ColumnLimitReason = "Excel supports columns only through XFD";
        private const string RowLimitReason = "Excel row numbers must be between 1 and 1048576";
        private const string AbsoluteReferenceMarker = "$";
        private const string Digits = "0123456789";

        private static readonly Regex RangeComponentPattern = new(
            RangeComponentPatternText,
            RegexOptions.CultureInvariant,
            TimeSpan.FromSeconds(2));

        public override ImmutableArray<DiagnosticDescriptor> SupportedDiagnostics => [InvalidConstantRangeDiagnostic.Descriptor];

        public override void Initialize(AnalysisContext context)
        {
            context.ConfigureGeneratedCodeAnalysis(GeneratedCodeAnalysisFlags.None);
            context.EnableConcurrentExecution();
            context.RegisterOperationAction(AnalyzeInvocation, OperationKind.Invocation);
            context.RegisterOperationAction(AnalyzeObjectCreation, OperationKind.ObjectCreation);
        }

        private static void AnalyzeInvocation(OperationAnalysisContext context)
        {
            IInvocationOperation invocation = (IInvocationOperation)context.Operation;
            if (AnalyzerUtilities.GetMetadataName(invocation.TargetMethod.ContainingType) != KnownTypeNames.BigExcelWriter)
            {
                return;
            }

            foreach (IArgumentOperation argument in invocation.Arguments)
            {
                AnalyzeInvocationArgument(context, invocation, argument);
            }
        }

        private static void AnalyzeInvocationArgument(
            OperationAnalysisContext context,
            IInvocationOperation invocation,
            IArgumentOperation argument)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            string? kind = GetInvocationArgumentKind(invocation.TargetMethod.Name, argument.Parameter);
            Optional<object?> constantValue = argument.Value.ConstantValue;
            if (kind is null || !constantValue.HasValue || constantValue.Value is not string value)
            {
                return;
            }

            string? reason = kind == SheetNameKind ? GetInvalidSheetNameReason(value) : GetInvalidRangeReason(value);
            if (reason is not null)
            {
                Report(context, argument.Syntax.GetLocation(), kind, value, reason);
            }
        }

        private static string? GetInvocationArgumentKind(string methodName, IParameterSymbol? parameter)
        {
            if (parameter is null)
            {
                return null;
            }

            bool isSheetName = methodName switch
            {
                CreateAndOpenSheetMethodName => parameter.Name == SheetNameParameterName,
                CreateSheetFromObjectMethodName => parameter.Name == SheetNameArgumentParameterName,
                _ => false,
            };
            if (isSheetName)
            {
                return SheetNameKind;
            }

            return parameter.Name is RangeName or RangeReferenceParameterName ? RangeName : null;
        }

        private static void AnalyzeObjectCreation(OperationAnalysisContext context)
        {
            IObjectCreationOperation creation = (IObjectCreationOperation)context.Operation;
            if (creation.Constructor is null ||
                AnalyzerUtilities.GetMetadataName(creation.Constructor.ContainingType) != KnownTypeNames.CellRange)
            {
                return;
            }

            foreach (IArgumentOperation argument in creation.Arguments)
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (argument.Parameter?.Name != RangeName)
                {
                    continue;
                }

                Optional<object?> constantValue = argument.Value.ConstantValue;
                if (constantValue.HasValue && constantValue.Value is string value && GetInvalidRangeReason(value) is string reason)
                {
                    Report(context, argument.Syntax.GetLocation(), RangeName, value, reason);
                }
            }
        }

        private static string? GetInvalidSheetNameReason(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return SheetNameEmptyReason;
            }

            string trimmed = value.Trim();
            if (trimmed.Length > 31)
            {
                return SheetNameTooLongReason;
            }

            if (trimmed.Any(character => character < ' ' || InvalidSheetNameCharacters.IndexOf(character) >= 0))
            {
                return SheetNameInvalidCharactersReason;
            }

            return null;
        }

        private static string? GetInvalidRangeReason(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return RangeEmptyReason;
            }

            string range = value.Trim();
            string? sheetReason = RemoveAndValidateSheetName(ref range);
            return sheetReason ?? GetInvalidRangeComponentsReason(range);
        }

        private static string? RemoveAndValidateSheetName(ref string range)
        {
            int separator = range.IndexOf('!');
            if (separator < 0)
            {
                return null;
            }

            if (separator != range.LastIndexOf('!'))
            {
                return MultipleSheetSeparatorsReason;
            }

            string sheetName = range.Substring(0, separator);
            if (string.IsNullOrWhiteSpace(sheetName))
            {
                return MissingSheetNameReason;
            }

            string? sheetReason = GetInvalidSheetNameReason(sheetName);
            if (sheetReason is not null)
            {
                return sheetReason;
            }

            range = range.Substring(separator + 1);
            return null;
        }

        private static string? GetInvalidRangeComponentsReason(string range)
        {
            string[] components = range.Split(':');
            if (components.Length > 2 || components.Any(component => !RangeComponentPattern.IsMatch(component)))
            {
                return InvalidRangeComponentsReason;
            }

            (string column, string row) first = GetColumnAndRow(components[0]);
            (string column, string row) last = GetColumnAndRow(components[components.Length - 1]);
            if ((first.column.Length == 0) != (last.column.Length == 0) ||
                (first.row.Length == 0) != (last.row.Length == 0))
            {
                return InconsistentRangeComponentsReason;
            }

            if (first.column.Length > 0 &&
                (GetColumnIndex(first.column) > 16384 || GetColumnIndex(last.column) > 16384))
            {
                return ColumnLimitReason;
            }

            if (first.row.Length > 0 &&
                (!IsValidRow(first.row) || !IsValidRow(last.row)))
            {
                return RowLimitReason;
            }

            return null;
        }

        private static (string column, string row) GetColumnAndRow(string component)
        {
            string normalized = component.Replace(AbsoluteReferenceMarker, string.Empty);
            int firstDigit = normalized.IndexOfAny(Digits.ToCharArray());
            return firstDigit < 0
                ? (normalized, string.Empty)
                : (normalized.Substring(0, firstDigit), normalized.Substring(firstDigit));
        }

        private static int GetColumnIndex(string column)
        {
            int index = 0;
            foreach (char character in column)
            {
                index = (index * 26) + (char.ToUpperInvariant(character) - 'A' + 1);
                if (index > 16384)
                {
                    return index;
                }
            }

            return index;
        }

        private static bool IsValidRow(string row)
        {
            return int.TryParse(row, out int rowNumber) && rowNumber is >= 1 and <= 1048576;
        }

        private static void Report(
            OperationAnalysisContext context,
            Location location,
            string kind,
            string value,
            string reason)
        {
            context.ReportDiagnostic(Diagnostic.Create(
                InvalidConstantRangeDiagnostic.Descriptor,
                location,
                kind,
                value,
                reason));
        }
    }
}
