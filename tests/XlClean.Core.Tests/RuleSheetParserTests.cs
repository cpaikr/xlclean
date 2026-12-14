namespace XlClean.Core.Tests;

using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Profiles;
using static XlClean.Core.Tests.RuleSheetTestRows;

[TestClass]
public sealed class RuleSheetParserTests
{
    [TestMethod]
    public void ReadsTheDesignExample()
    {
        IReadOnlyList<CleaningProfile> profiles = RuleSheetParser.Parse(RuleRows(
            "client|extract|sheet|Summary",
            "client|extract|range|Data!A1:F200",
            "client|values",
            "client|styles",
            "internal|values|start-row|2",
            "internal|values|exclude|TF"));

        Assert.HasCount(2, profiles);
        CleaningProfile client = profiles[0];
        Assert.AreEqual("client", client.Name);
        Assert.AreEqual("Summary", client.Extract.Sheets.Single());
        Assert.AreEqual("Data", client.Extract.Ranges.Single().Sheet);
        Assert.AreEqual("A1:F200", client.Extract.Ranges.Single().Range.ToString());
        Assert.IsFalse(client.Extract.KeepVbaProject);
        Assert.AreEqual(1, client.Values!.StartRow);
        Assert.IsEmpty(client.Values.ExcludedSheetNamePatterns);
        Assert.IsTrue(client.CleansStyles);

        CleaningProfile inside = profiles[1];
        Assert.AreEqual("internal", inside.Name);
        Assert.IsEmpty(inside.Extract.Sheets);
        Assert.IsEmpty(inside.Extract.Ranges);
        Assert.AreEqual(2, inside.Values!.StartRow);
        Assert.AreEqual("TF", inside.Values.ExcludedSheetNamePatterns.Single());
        Assert.IsFalse(inside.CleansStyles);
    }

    [TestMethod]
    public void KeywordsIgnoreCaseAndSpacesButValuesStayAsWritten()
    {
        CleaningProfile profile = RuleSheetParser.Parse(Rows(
            " XLCLEAN |1 ",
            "Profile| STEP|Option |VALUE",
            " Client | Extract |SHEET| Summary ",
            "CLIENT|VALUES|Exclude| TF",
            "client|values|exclude|tf",
            "client|Extract|Keep-VBA|yes")).Single();

        Assert.AreEqual("Client", profile.Name);
        Assert.AreEqual(" Summary ", profile.Extract.Sheets.Single());
        Assert.IsTrue(profile.Extract.KeepVbaProject);
        Assert.AreEqual(" TF,tf", string.Join(',', profile.Values!.ExcludedSheetNamePatterns));
    }

    [TestMethod]
    public void BlankRowsAreSkippedAndABlankOptionMayRepeat()
    {
        CleaningProfile profile = RuleSheetParser.Parse(RuleRows("p|extract", string.Empty, "p|extract", "p|extract|keep-vba|yes")).Single();

        Assert.IsTrue(profile.Extract.KeepVbaProject);
        Assert.IsNull(profile.Values);
        Assert.IsFalse(profile.CleansStyles);
    }

    [TestMethod]
    public void ASheetWithoutRulesHasNoProfiles() => Assert.IsEmpty(RuleSheetParser.Parse(RuleRows()));

    [TestMethod]
    [DataRow("client", true)]
    [DataRow("고객-사본_2", true)]
    [DataRow("клиент", true)]
    [DataRow("", false)]
    [DataRow("a b", false)]
    [DataRow("a.b", false)]
    [DataRow(@"..\a", false)]
    [DataRow("a/b", false)]
    [DataRow("a:b", false)]
    public void ProfileNamesHoldLettersDigitsHyphensAndUnderscores(string name, bool valid) =>
        Assert.AreEqual(valid, CleaningProfile.IsValidName(name));

    [TestMethod]
    [DataRow("", Headers, "Cell A1 of the '_xlclean' sheet must hold 'xlclean'.")]
    [DataRow("other|1", Headers, "Cell A1 of the '_xlclean' sheet must hold 'xlclean'.")]
    [DataRow("xlclean", Headers, "Cell B1 of the '_xlclean' sheet must hold the schema version this xlclean reads, 1.")]
    [DataRow("xlclean|2", Headers, "Cell B1 of the '_xlclean' sheet must hold the schema version this xlclean reads, 1.")]
    [DataRow("xlclean|1.5", Headers, "Cell B1 of the '_xlclean' sheet must hold the schema version this xlclean reads, 1.")]
    [DataRow("xlclean|1||note", Headers, "Cell D1 of the '_xlclean' sheet must be blank; write notes from column E on.")]
    [DataRow(Marker, "", "Cell A2 of the '_xlclean' sheet must hold the header 'profile'.")]
    [DataRow(Marker, "profile|step|value|option", "Cell C2 of the '_xlclean' sheet must hold the header 'option'.")]
    [DataRow(Marker, "profile|step|option", "Cell D2 of the '_xlclean' sheet must hold the header 'value'.")]
    public void AWrongMarkerVersionOrHeaderFails(string first, string second, string expected) =>
        AssertFails(expected, Rows(first, second, "client|values"));

    [TestMethod]
    [DataRow("|values", "the profile name is blank.")]
    [DataRow("|||note", "the profile name is blank.")]
    [DataRow("a b|values", "profile name 'a b' may hold only letters, digits, '-', and '_'.")]
    [DataRow("p", "the step is blank; use extract, values, or styles.")]
    [DataRow("p||sheet|Data", "the step is blank; use extract, values, or styles.")]
    [DataRow("p|value", "unknown step 'value'; use extract, values, or styles.")]
    [DataRow("p|extract|sheets|Data", "unknown option 'sheets' for step 'extract'; use sheet, range, or keep-vba.")]
    [DataRow("p|extract|start-row|2", "unknown option 'start-row' for step 'extract'; use sheet, range, or keep-vba.")]
    [DataRow("p|values|sheet|Data", "unknown option 'sheet' for step 'values'; use start-row or exclude.")]
    [DataRow("p|styles|sheet|Data", "step 'styles' takes no option, but has 'sheet'.")]
    [DataRow("p|extract||Data", "value 'Data' has no option beside it.")]
    [DataRow("p|styles||yes", "value 'yes' has no option beside it.")]
    [DataRow("p|extract|sheet", "option 'sheet' needs a value.")]
    [DataRow("p|extract|keep-vba", "option 'keep-vba' needs a value.")]
    [DataRow("p|values|exclude", "option 'exclude' needs a value.")]
    [DataRow("p|extract|keep-vba|no", "option 'keep-vba' takes only the value 'yes', not 'no'.")]
    [DataRow("p|extract|keep-vba|TRUE", "option 'keep-vba' takes only the value 'yes', not 'TRUE'.")]
    [DataRow("p|extract|sheet|_XLCLEAN", "sheet '_XLCLEAN' holds the rules, and every profile removes it.")]
    [DataRow("p|extract|range|_xlclean!A1:B2", "sheet '_xlclean' holds the rules, and every profile removes it.")]
    [DataRow("p|extract|range|A1:B2", "Range 'A1:B2' must be written as <sheet>!<area>, such as Data!A1:F200.")]
    [DataRow("p|extract|range|Data!A0", "Range 'Data!A0' does not end in an area such as A1, A1:F200, A:C, or 1:10.")]
    [DataRow("p|values|start-row|0", "Start row must be an integer from 1 to 1048576.")]
    [DataRow("p|values|start-row|1048577", "Start row must be an integer from 1 to 1048576.")]
    [DataRow("p|values|start-row|1.5", "Start row must be an integer from 1 to 1048576.")]
    public void AnUnrecognizedRowFailsWithItsNumber(string row, string problem) =>
        AssertFails($"Row 4 of the '_xlclean' sheet: {problem}", RuleRows("ok|values", row));

    [TestMethod]
    [DataRow("p|extract|sheet|Data", "P|extract|sheet|DATA", "Sheet 'DATA' was named more than once.")]
    [DataRow("p|extract|sheet|Data", "p|extract|range|data!A1", "Sheet 'data' was named more than once.")]
    [DataRow("p|extract|range|Data!A1", "p|extract|range|Data!B2", "Sheet 'Data' was named more than once.")]
    [DataRow("p|values|start-row|2", "p|values|start-row|2", "profile 'p' gives option 'start-row' more than once.")]
    [DataRow("p|extract|keep-vba|yes", "p|extract|keep-vba|yes", "profile 'p' gives option 'keep-vba' more than once.")]
    public void AnOptionOrSheetGivenTwiceFails(string first, string second, string problem)
    {
        AssertFails($"Row 4 of the '_xlclean' sheet: {problem}", RuleRows(first, second));

        // Another profile may say the same.
        Assert.HasCount(2, RuleSheetParser.Parse(RuleRows(first, $"q{second[1..]}")));
    }

    private static void AssertFails(string expected, IReadOnlyList<RuleRow> rows)
    {
        RuleSheetException exception = Assert.ThrowsExactly<RuleSheetException>(() => RuleSheetParser.Parse(rows));

        Assert.AreEqual(expected, exception.Message);
        Assert.AreEqual(WorkbookFailureKind.InvalidInput, exception.Kind);
    }
}
