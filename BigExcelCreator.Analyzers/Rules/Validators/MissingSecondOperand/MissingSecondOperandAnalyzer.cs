// Copyright (c) 2022-2026, Federico Seckel.
// Licensed under the BSD 3-Clause License. See LICENSE file in the project root for full license information.

using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp.Syntax;
using Microsoft.CodeAnalysis.Diagnostics;
using System.Collections.Immutable;
using System.Linq;

namespace BigExcelCreator.Analyzers.Rules.Validators.MissingSecondOperand
{
    [DiagnosticAnalyzer(LanguageNames.CSharp)]
    public sealed class MissingSecondOperandAnalyzer : DiagnosticAnalyzer
    {
        private const string BetweenOperatorName = "Between";
        private const string NotBetweenOperatorName = "NotBetween";
        private const string SecondOperandParameterName = "secondOperand";

        public override ImmutableArray<DiagnosticDescriptor> SupportedDiagnostics => [MissingSecondOperandDiagnostic.Descriptor];

        public override void Initialize(AnalysisContext context)
        {
            context.ConfigureGeneratedCodeAnalysis(GeneratedCodeAnalysisFlags.None);
            context.EnableConcurrentExecution();
            context.RegisterSymbolAction(AnalyzeProperty, SymbolKind.Property);
        }

        private static void AnalyzeProperty(SymbolAnalysisContext context)
        {
            if (context.Symbol is not IPropertySymbol property ||
                AnalyzerUtilities.HasAttribute(property, KnownTypeNames.ExcelIgnoreAttribute))
            {
                return;
            }

            foreach (AttributeData attribute in property.GetAttributes())
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (!TryGetRangeOperator(attribute, out IFieldSymbol? operatorField) || operatorField is null)
                {
                    continue;
                }

                AttributeSyntax? syntax = attribute.ApplicationSyntaxReference?.GetSyntax(context.CancellationToken) as AttributeSyntax;
                if (syntax?.ArgumentList is not AttributeArgumentListSyntax argumentList || HasSecondOperand(argumentList))
                {
                    continue;
                }

                Report(context, property, syntax, operatorField);
            }
        }

        private static bool TryGetRangeOperator(AttributeData attribute, out IFieldSymbol? operatorField)
        {
            operatorField = null;
            if (attribute.AttributeClass is not INamedTypeSymbol attributeType)
            {
                return false;
            }

            string metadataName = AnalyzerUtilities.GetMetadataName(attributeType);
            if ((metadataName != KnownTypeNames.ExcelIntegerValidatorAttribute &&
                 metadataName != KnownTypeNames.ExcelDecimalValidatorAttribute) ||
                attribute.ConstructorArguments.Length < 2 ||
                attribute.ConstructorArguments[1].Type is not INamedTypeSymbol operatorType)
            {
                return false;
            }

            operatorField = operatorType.GetMembers().OfType<IFieldSymbol>()
                .FirstOrDefault(field => field.HasConstantValue && Equals(field.ConstantValue, attribute.ConstructorArguments[1].Value));
            return operatorField?.Name is BetweenOperatorName or NotBetweenOperatorName;
        }

        private static bool HasSecondOperand(AttributeArgumentListSyntax argumentList)
        {
            return argumentList.Arguments.Any(argument =>
                argument.NameColon?.Name.Identifier.ValueText == SecondOperandParameterName) ||
                argumentList.Arguments.Count(argument => argument.NameColon is null && argument.NameEquals is null) >= 6;
        }

        private static void Report(
            SymbolAnalysisContext context,
            IPropertySymbol property,
            AttributeSyntax syntax,
            IFieldSymbol operatorField)
        {
            context.ReportDiagnostic(Diagnostic.Create(
                MissingSecondOperandDiagnostic.Descriptor,
                syntax.GetLocation(),
                property.Name,
                operatorField.Name));
        }
    }
}
