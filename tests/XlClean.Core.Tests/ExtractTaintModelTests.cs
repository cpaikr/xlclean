namespace XlClean.Core.Tests;

using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;

[TestClass]
public sealed class ExtractTaintModelTests
{
    private static readonly string[] Sheets = ["Jan", "Feb", "Mar", "Summary"];

    [TestMethod]
    public void TaintSpreadsThroughNamesThatUseTaintedNames()
    {
        ExtractTaintModel model = Model(
            removed: [1],
            Name("Base", "Feb!$A$1"),
            Name("Middle", "Base*2"),
            Name("Top", "Middle+1"),
            Name("Clean", "Jan!$A$1"),
            Name("UsesClean", "Clean+Summary!A1"));

        Assert.IsTrue(model.IsNameTainted(0));
        Assert.IsTrue(model.IsNameTainted(1));
        Assert.IsTrue(model.IsNameTainted(2));
        Assert.IsFalse(model.IsNameTainted(3));
        Assert.IsFalse(model.IsNameTainted(4));
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("Top+1"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("UsesClean+1"), 3).Freezes);
    }

    [TestMethod]
    public void NamesInACycleAreTaintedOnlyWhenTheCycleReadsARemovedSheet()
    {
        ExtractTaintModel clean = Model(removed: [1], Name("A", "B"), Name("B", "A+Jan!A1"));
        ExtractTaintModel tainted = Model(removed: [1], Name("A", "B"), Name("B", "A+Feb!A1"));

        Assert.IsFalse(clean.IsNameTainted(0));
        Assert.IsTrue(tainted.IsNameTainted(0));
        Assert.IsTrue(tainted.IsNameTainted(1));
    }

    [TestMethod]
    public void LocalNamesResolveBeforeGlobalOnes()
    {
        ExtractTaintModel model = Model(
            removed: [1],
            Name("Rate", "Feb!$A$1"),
            Name("Rate", "Summary!$A$1", localSheet: 3),
            Name("Gone", "Jan!$A$1", localSheet: 1));

        Assert.IsTrue(model.IsNameTainted(0));
        Assert.IsFalse(model.IsNameTainted(1));
        Assert.IsTrue(model.IsNameTainted(2), "A name local to a removed sheet goes with it.");
        Assert.AreEqual(1, model.ResolveName(new NameReference(null, "rate"), 3));
        Assert.AreEqual(0, model.ResolveName(new NameReference(null, "Rate"), 0));
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("Rate*2"), 3).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("Rate*2"), 0).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("Feb!Gone"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("Summary!Rate"), 0).Tainted);
    }

    [TestMethod]
    public void ThisWorkbookPrefixMeansTheWorkbookLevelName()
    {
        ExtractTaintModel model = Model(
            removed: [1],
            Name("Rate", "Feb!$A$1"),
            Name("Rate", "Summary!$A$1", localSheet: 3));

        Assert.AreEqual(0, model.ResolveName(new NameReference(null, "Rate", WorkbookLevel: true), 3));
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("[0]!Rate"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("Rate"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("[0]Summary!A1"), 3).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("[0]Feb!A1"), 3).Tainted);
    }

    [TestMethod]
    public void ThreeDimensionalSpanIsTaintedWhenAnySheetBetweenIsRemoved()
    {
        ExtractTaintModel model = Model(removed: [1]);

        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("SUM(Jan:Mar!A1)"), 3).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("SUM(Mar:Jan!A1)"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("SUM(Mar:Summary!A1)"), 3).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("SUM(Jan:Nowhere!A1)"), 3).Tainted);
    }

    [TestMethod]
    public void TablesOnRemovedSheetsTaintTheirReaders()
    {
        ExtractTaintModel model = Model(
            removed: [1],
            [new TableInfo("GoneTable", 1), new TableInfo("KeptTable", 3)],
            Name("FromTable", "SUM(GoneTable[Amount])"));

        Assert.IsTrue(model.IsNameTainted(0));
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("SUM(GoneTable[Amount])"), 3).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("ROWS(GoneTable)"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("SUM(KeptTable[Amount])"), 3).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("SUM(Unknown[Amount])"), 3).Tainted);
    }

    [TestMethod]
    public void UnknownSheetsExternalBooksAndUnreadableFormulasTaint()
    {
        ExtractTaintModel model = Model(removed: [1], Name("Outside", "[1]Other!A1"), Name("Broken", "A1~"));

        Assert.IsTrue(model.IsNameTainted(0));
        Assert.IsTrue(model.IsNameTainted(1));
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("Nowhere!A1"), 3).Tainted);
        Assert.IsTrue(model.Classify(FormulaReferences.Unreadable, 3).Tainted);
        Assert.IsFalse(model.Classify(FormulaReferences.None, 3).Freezes);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("SUM(A1:B2)+NotAName"), 3).Freezes);
    }

    [TestMethod]
    public void IndirectFreezesThroughNamesWithoutTaintingThem()
    {
        ExtractTaintModel model = Model(removed: [1], Name("Dynamic", "INDIRECT(\"Jan!A1\")"), Name("UsesDynamic", "Dynamic+1"));

        Assert.IsFalse(model.IsNameTainted(0));
        Assert.IsFalse(model.IsNameTainted(1));
        FormulaTaint taint = model.Classify(OpenXmlFormulaScanner.Scan("UsesDynamic*2"), 3);
        Assert.IsFalse(taint.Tainted);
        Assert.IsTrue(taint.CallsIndirect);
        Assert.IsTrue(taint.Freezes);
    }

    [TestMethod]
    public void UserFunctionsFreezeThroughNamesOnlyWhenTheProjectIsRemoved()
    {
        DefinedNameInfo[] names = [Name("Udf", "MyFunc(5)"), Name("UsesUdf", "Udf+1"), Name("Plain", "SUM(Jan!A1)")];
        ExtractTaintModel removed = new(Sheets, [], names, [], userFunctionsRemoved: true);
        ExtractTaintModel kept = new(Sheets, [], names, []);

        Assert.IsFalse(removed.IsNameTainted(0));
        Assert.IsFalse(removed.IsNameTainted(1));
        FormulaTaint throughName = removed.Classify(OpenXmlFormulaScanner.Scan("UsesUdf*2"), 3);
        Assert.IsFalse(throughName.Tainted);
        Assert.IsTrue(throughName.CallsUserFunction);
        Assert.IsTrue(throughName.Freezes);
        Assert.IsTrue(removed.Classify(OpenXmlFormulaScanner.Scan("MyFunc(1)"), 3).Freezes);
        Assert.IsFalse(removed.Classify(OpenXmlFormulaScanner.Scan("Plain+SUM(1)"), 3).Freezes);
        Assert.IsFalse(kept.Classify(OpenXmlFormulaScanner.Scan("UsesUdf*2+MyFunc(1)"), 3).Freezes);
    }

    [TestMethod]
    public void SelectionKeepsWorkbookOrderAndIgnoresCase()
    {
        SheetSelection selection = SheetSelection.Choose(Workbook(), ["summary", "JAN"]);

        Assert.AreEqual("0,3", string.Join(',', selection.Kept));
        Assert.AreEqual("1,2,4", string.Join(',', selection.Removed));
    }

    [TestMethod]
    public void SelectionListsEveryMissingSheet()
    {
        WorkbookFailureException exception = Assert.ThrowsExactly<ExtractFailureException>(
            () => SheetSelection.Choose(Workbook(), ["Jan", "Nope", "Gone"]));

        Assert.AreEqual(WorkbookFailureKind.InvalidInput, exception.Kind);
        Assert.AreEqual("The workbook has no sheet named 'Nope', 'Gone'.", exception.Message);
    }

    [TestMethod]
    public void SelectionRejectsChartSheetsAndAllHiddenSelections()
    {
        WorkbookFailureException chart = Assert.ThrowsExactly<ExtractFailureException>(
            () => SheetSelection.Choose(Workbook(), ["Jan", "Graph"]));
        WorkbookFailureException hidden = Assert.ThrowsExactly<ExtractFailureException>(
            () => SheetSelection.Choose(Workbook(), ["Feb"]));

        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, chart.Kind);
        Assert.AreEqual(WorkbookFailureKind.InvalidInput, hidden.Kind);
    }

    private static WorkbookSheet[] Workbook() =>
    [
        new("Jan", WorkbookSheetKind.Worksheet, true),
        new("Feb", WorkbookSheetKind.Worksheet, false),
        new("Mar", WorkbookSheetKind.Worksheet, true),
        new("Summary", WorkbookSheetKind.Worksheet, true),
        new("Graph", WorkbookSheetKind.ChartSheet, true),
    ];

    private static DefinedNameInfo Name(string name, string formula, int? localSheet = null) =>
        new(name, localSheet, OpenXmlFormulaScanner.Scan(formula));

    [TestMethod]
    public void SourceOrderShowsASpanOverASheetTheOutputLacks()
    {
        ExtractTaintModel source = Model(removed: []);
        string[] keptSheets = ["Jan", "Mar", "Summary"];
        ExtractTaintModel output = new(keptSheets, [], [], []);

        // In the output Jan and Mar are neighbours, so its own model sees nothing wrong.
        FormulaReferences span = OpenXmlFormulaScanner.Scan("SUM(Jan:Mar!A1)");
        Assert.IsFalse(output.Classify(span, 2).Tainted);
        Assert.IsTrue(source.SpansSheetMissingFrom(span, output));

        Assert.IsFalse(source.SpansSheetMissingFrom(OpenXmlFormulaScanner.Scan("SUM(Mar:Summary!A1)"), output));
        Assert.IsFalse(source.SpansSheetMissingFrom(OpenXmlFormulaScanner.Scan("Jan!A1+Mar!A1"), output));
        Assert.IsTrue(source.SpansSheetMissingFrom(OpenXmlFormulaScanner.Scan("SUM(Jan:Nowhere!A1)"), output));
    }

    [TestMethod]
    [DataRow("Jan!B2:C3", false, DisplayName = "inside")]
    [DataRow("Jan!$D$9", false, DisplayName = "corner")]
    [DataRow("Jan!A1", true, DisplayName = "outside")]
    [DataRow("SUM(Jan!C3:E9)", true, DisplayName = "crossing")]
    [DataRow("Jan!B:B", true, DisplayName = "whole column")]
    [DataRow("Jan!2:2", true, DisplayName = "whole row")]
    [DataRow("Mar!A1048576", false, DisplayName = "sheet not limited")]
    [DataRow("SUM(Jan:Mar!C3)", false, DisplayName = "3-D span inside")]
    [DataRow("SUM(Jan:Mar!Z1)", true, DisplayName = "3-D span outside on its limited sheet")]
    [DataRow("SUM(Mar:Jan!Z1)", true, DisplayName = "3-D span written backwards")]
    [DataRow("OFFSET(Jan!B2,0,0)", true, DisplayName = "OFFSET")]
    [DataRow("SUM(Jan!B2:INDEX(Jan!B:B,3))", true, DisplayName = "computed range")]
    [DataRow("Mar!A1+OFFSET(Mar!A1,1,1)", true, DisplayName = "OFFSET on any sheet while one is limited")]
    [DataRow("SUMIF(Jan!$B$2:$B$3,\">0\",Jan!$C$2)", true, DisplayName = "SUMIF, whose sum range is resized")]
    [DataRow("CELL(\"row\")", true, DisplayName = "CELL without a reference")]
    [DataRow("SUMIFS(Jan!C2:C3,Jan!B2:B3,\">0\")", false, DisplayName = "SUMIFS, which reads only its arguments")]
    public void ReferencesMustStayInsideALimitedSheetsRange(string formula, bool tainted)
    {
        ExtractTaintModel model = LimitedModel();

        Assert.AreEqual(tainted, model.Classify(OpenXmlFormulaScanner.Scan(formula), 3).Tainted, formula);
    }

    [TestMethod]
    public void UnqualifiedReferencesAreJudgedOnTheirOwnSheet()
    {
        ExtractTaintModel model = LimitedModel();

        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("B2+D9"), 0).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("A1"), 0).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("A1"), 3).Tainted, "Summary is not limited.");
    }

    [TestMethod]
    public void WithoutALimitedSheetNoRangeRuleApplies()
    {
        ExtractTaintModel model = Model(removed: [1]);

        Assert.IsFalse(model.HasLimitedSheets);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("OFFSET(Jan!A1,1,1)+SUM(A1:INDEX(B:B,2))"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("SUMIF(Jan!B2:B3,1,Jan!C2)+CELL(\"row\")+LOOKUP(1,A1:A2,B1)"), 3).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("Jan!A1"), 3, shift: null).Tainted);
        Assert.IsFalse(model.ClassifyDefinedName(OpenXmlFormulaScanner.Scan("!A1", definedName: true), null).Tainted);
    }

    [TestMethod]
    public void ARangeMustBeOnAKeptSheet()
    {
        Assert.ThrowsExactly<ArgumentException>(() => new ExtractTaintModel(Sheets, [1], [], [], keptRanges: new Dictionary<int, CellArea> { [1] = CellArea.Parse("A1") }));
    }

    [TestMethod]
    public void ShiftedRelativeReferencesAreBoundedByTheirHull()
    {
        ExtractTaintModel model = LimitedModel();
        FormulaReferences relative = OpenXmlFormulaScanner.Scan("Jan!B2");
        FormulaReferences mixed = OpenXmlFormulaScanner.Scan("Jan!$B2");

        // A group over C3:C9 whose master is C3 reads B2 down to B8.
        Assert.IsFalse(model.Classify(relative, 3, ReferenceShift.Over(CellArea.Parse("C3:C9"), 3, 3)).Tainted);

        // One more row reads B9 and B10: outside.
        Assert.IsTrue(model.Classify(relative, 3, ReferenceShift.Over(CellArea.Parse("C3:C11"), 3, 3)).Tainted);

        // Spreading right moves only relative columns.
        Assert.IsTrue(model.Classify(relative, 3, ReferenceShift.Over(CellArea.Parse("C3:F3"), 3, 3)).Tainted);
        Assert.IsFalse(model.Classify(mixed, 3, ReferenceShift.Over(CellArea.Parse("C3:F3"), 3, 3)).Tainted);

        // Unknown shift: a relative reference to a limited sheet taints, a fixed one does not.
        Assert.IsTrue(model.Classify(relative, 3, shift: null).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("Jan!$B$2"), 3, shift: null).Tainted);
    }

    [TestMethod]
    public void AShiftPastTheSheetEdgeTaints()
    {
        ExtractTaintModel model = new(
            Sheets,
            [1],
            [],
            [],
            keptRanges: new Dictionary<int, CellArea> { [0] = CellArea.Parse("A1:XFD1048576") });

        // A master in row 2 reading the row above, shared up to row 1, would read row 0, which wraps.
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("Jan!A1"), 3, ReferenceShift.Over(CellArea.Parse("A1:A2"), 2, 1)).Tainted);
        Assert.IsFalse(model.Classify(OpenXmlFormulaScanner.Scan("Jan!A1"), 3, ReferenceShift.Over(CellArea.Parse("A2:A3"), 2, 1)).Tainted);
        Assert.IsTrue(model.Classify(OpenXmlFormulaScanner.Scan("Jan!XFD1"), 3, ReferenceShift.Over(CellArea.Parse("A1:B1"), 1, 1)).Tainted);
    }

    [TestMethod]
    public void AListShiftCoversBothCandidateAnchors()
    {
        // The first area's top-left is C5, the bounding box's B2.
        ReferenceShift shift = ReferenceShift.OverList([CellArea.Parse("C5:C6"), CellArea.Parse("B2")]);

        Assert.AreEqual(new ReferenceShift(-3, 4, -1, 1), shift);
    }

    [TestMethod]
    [DataRow("Jan!$B$2", false, DisplayName = "fixed inside")]
    [DataRow("Jan!$A$1", true, DisplayName = "fixed outside")]
    [DataRow("Jan!B2", true, DisplayName = "relative to a limited sheet")]
    [DataRow("Mar!B2", false, DisplayName = "relative to a sheet not limited")]
    [DataRow("!$B$2", true, DisplayName = "bare sheet mark")]
    public void NamesFollowTheRangeRules(string definition, bool tainted)
    {
        ExtractTaintModel model = LimitedModel(Name("Value", definition));

        Assert.AreEqual(tainted, model.IsNameTainted(0), definition);
        Assert.AreEqual(tainted, model.Classify(OpenXmlFormulaScanner.Scan("Value*2"), 3).Tainted, definition);
        Assert.AreEqual(tainted, model.ClassifyDefinedName(OpenXmlFormulaScanner.Scan(definition, definedName: true), null).Tainted, definition);
    }

    [TestMethod]
    public void TaintFromARangeSpreadsThroughNames()
    {
        ExtractTaintModel model = LimitedModel(Name("Base", "Jan!$A$1"), Name("Top", "Base+1"));

        Assert.IsTrue(model.IsNameTainted(1));
    }

    private static ExtractTaintModel LimitedModel(params DefinedNameInfo[] names) =>
        new(Sheets, [], names, [], keptRanges: new Dictionary<int, CellArea> { [0] = CellArea.Parse("B2:D9") });

    private static ExtractTaintModel Model(int[] removed, params DefinedNameInfo[] names) =>
        new(Sheets, removed, names, []);

    private static ExtractTaintModel Model(int[] removed, TableInfo[] tables, params DefinedNameInfo[] names) =>
        new(Sheets, removed, names, tables);
}
