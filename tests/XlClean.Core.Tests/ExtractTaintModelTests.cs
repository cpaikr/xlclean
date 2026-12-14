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

    private static ExtractTaintModel Model(int[] removed, params DefinedNameInfo[] names) =>
        new(Sheets, removed, names, []);

    private static ExtractTaintModel Model(int[] removed, TableInfo[] tables, params DefinedNameInfo[] names) =>
        new(Sheets, removed, names, tables);
}
