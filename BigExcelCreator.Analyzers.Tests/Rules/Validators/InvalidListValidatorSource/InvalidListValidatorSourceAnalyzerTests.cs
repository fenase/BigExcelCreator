// Copyright (c) 2022-2026, Federico Seckel.
// Licensed under the BSD 3-Clause License. See LICENSE file in the project root for full license information.

using NUnit.Framework;
using System.Linq;
using System.Threading.Tasks;

namespace BigExcelCreator.Analyzers.Tests.Rules.Validators.InvalidListValidatorSource
{
    [TestFixture]
    internal sealed class InvalidListValidatorSourceAnalyzerTests
    {
        private const string DiagnosticId = "BIGEXCEL1002";
        private const string NonEnumTypeSource = "using BigExcelCreator.ClassAttributes; public class Model { "
            + "[ExcelListValidator(typeof(string))] public string Value { get; set; } }";
        private const string MissingSourceMemberSource = "using BigExcelCreator.ClassAttributes; public class Source { } public class Model { "
            + "[ExcelListValidator(typeof(Source), \"Missing\")] public string Value { get; set; } }";
        private const string ValidEnumAndStringSource = "using System.Collections.Generic; using BigExcelCreator.ClassAttributes; "
            + "public enum Choice { A } public class Source { public static IEnumerable<string> Values => null; } "
            + "public class Model { [ExcelListValidator(typeof(Choice))] public Choice EnumValue { get; set; } "
            + "[ExcelListValidator(typeof(Source), nameof(Source.Values))] public string TextValue { get; set; } }";
        private const string LiteralValuesSource = "using BigExcelCreator.ClassAttributes; public class Model { "
            + "[ExcelListValidator(\"A\", \"B\")] public string PositionalValues { get; set; } "
            + "[ExcelListValidator(values: [\"C\", \"D\"])] public string NamedValues { get; set; } }";

        [Test]
        public async Task NonEnumTypeForEnumSourceIsAnError()
        {
            var diagnostics = await AnalyzerTestHelper.AnalyzeAsync(NonEnumTypeSource);

            Assert.That(diagnostics.Any(item => item.Id == DiagnosticId), Is.True);
        }

        [Test]
        public async Task MissingStaticSourceMemberIsAnError()
        {
            var diagnostics = await AnalyzerTestHelper.AnalyzeAsync(MissingSourceMemberSource);

            Assert.That(diagnostics.Any(item => item.Id == DiagnosticId), Is.True);
        }

        [Test]
        public async Task ValidEnumAndStringSourceAreAccepted()
        {
            var diagnostics = await AnalyzerTestHelper.AnalyzeAsync(ValidEnumAndStringSource);

            Assert.That(diagnostics.Any(item => item.Id == DiagnosticId), Is.False);
        }

        [Test]
        public async Task LiteralValuesAreNotTreatedAsStaticMemberSources()
        {
            var diagnostics = await AnalyzerTestHelper.AnalyzeAsync(LiteralValuesSource);

            Assert.That(diagnostics.Any(item => item.Id == DiagnosticId), Is.False);
        }
    }
}
