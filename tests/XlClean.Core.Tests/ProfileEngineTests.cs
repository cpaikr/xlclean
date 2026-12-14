namespace XlClean.Core.Tests;

using System.Globalization;
using System.Security.Cryptography;
using System.Xml.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;
using static XlClean.Core.Tests.RuleSheetTestRows;

/// <summary>
/// Running and listing profiles. Profiles.xlsx and Profiles.xlsb hold the same workbook as Excel
/// saved it (see Fixtures/README.md), so most tests run on both formats.
/// </summary>
[TestClass]
public sealed class ProfileEngineTests
{
    private static readonly XNamespace MainNamespace = ExtractTestWorkbook.Main;

    private string testDirectory = null!;
    private string outputDirectory = null!;

    [TestInitialize]
    public void Initialize()
    {
        testDirectory = Path.Combine(
            Path.GetTempPath(),
            "XlClean.Tests",
            Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        outputDirectory = Path.Combine(testDirectory, "out");
        Directory.CreateDirectory(testDirectory);
    }

    [TestCleanup]
    public void Cleanup()
    {
        if (Directory.Exists(testDirectory))
        {
            Directory.Delete(testDirectory, recursive: true);
        }
    }

    [TestMethod]
    [DataRow("Profiles.xlsx")]
    [DataRow("Profiles.xlsb")]
    public async Task RunsEveryStepAndPublishesOneOutput(string fixture)
    {
        string input = XlsbTestFiles.Copy(fixture, testDirectory);
        byte[] hash = Hash(input);

        ProfileFileResult<ProfileRunChanges> result = await RunSingle(input, "CLIENT");

        // Summary!B1 reads Data past the kept A1:B3, and B3 reads _xlclean. Data!A4:C5 and C1:C3 go.
        ProfileRunChanges changes = result.Report!;
        Assert.AreEqual("CLIENT", changes.Profile);
        Assert.AreEqual("Summary,Data", string.Join(',', changes.Extract.KeptSheets));
        Assert.AreEqual("TF Check,_xlclean", string.Join(',', changes.Extract.RemovedSheets));
        Assert.AreEqual(2, changes.Extract.FrozenFormulas);
        Assert.AreEqual(9, changes.Extract.RemovedCells);
        Assert.AreEqual(new ProfileValuesChanges(5, 0, 2, 0), changes.Values);
        Assert.AreEqual(5, changes.Styles!.CellStylesBefore);
        Assert.AreEqual(2, changes.Styles.CellStylesAfter);
        Assert.IsEmpty(result.Warnings);

        // One file, under the name as requested, and the source is as it was.
        Assert.AreEqual($"Profiles_CLIENT{Path.GetExtension(fixture)}", Path.GetFileName(result.OutputPath));
        Assert.AreEqual(result.OutputPath, Directory.GetFileSystemEntries(outputDirectory).Single());
        CollectionAssert.AreEqual(hash, Hash(input));
        Assert.AreEqual("Summary,Data", string.Join(',', SheetNames(result.OutputPath!)));
        Assert.IsEmpty(FormulaCells(result.OutputPath!, "Summary"));
        Assert.IsEmpty(FormulaCells(result.OutputPath!, "Data"));
    }

    [TestMethod]
    [DataRow("Profiles.xlsx")]
    [DataRow("Profiles.xlsb")]
    public async Task ValuesRunsOverTheSheetsExtractionKept(string fixture)
    {
        ProfileFileResult<ProfileRunChanges> result = await RunSingle(XlsbTestFiles.Copy(fixture, testDirectory), "internal");

        // Row 1 and TF Check keep their formulas; only B3 of Summary read _xlclean.
        Assert.AreEqual(1, result.Report!.Extract.FrozenFormulas);
        Assert.AreEqual(new ProfileValuesChanges(6, 0, 2, 1), result.Report.Values);
        Assert.IsNull(result.Report.Styles);
        Assert.AreEqual("Summary,Data,TF Check", string.Join(',', SheetNames(result.OutputPath!)));
        Assert.AreEqual("B1", string.Join(',', FormulaCells(result.OutputPath!, "Summary")));
        Assert.AreEqual("B1", string.Join(',', FormulaCells(result.OutputPath!, "Data")));
        Assert.AreEqual("A1,A2", string.Join(',', FormulaCells(result.OutputPath!, "TF Check")));
    }

    [TestMethod]
    [DataRow("Profiles.xlsx", "plain", false)]
    [DataRow("Profiles.xlsb", "plain", false)]
    [DataRow("Profiles.xlsx", "스타일", true)]
    [DataRow("Profiles.xlsb", "스타일", true)]
    public async Task AProfileWithoutSheetRowsRemovesOnlyTheRuleSheet(string fixture, string profile, bool stylesRun)
    {
        ProfileFileResult<ProfileRunChanges> result = await RunSingle(XlsbTestFiles.Copy(fixture, testDirectory), profile);

        Assert.AreEqual("_xlclean", result.Report!.Extract.RemovedSheets.Single());
        Assert.IsNull(result.Report.Values);
        Assert.AreEqual(stylesRun, result.Report.Styles is not null);
        Assert.AreEqual($"Profiles_{profile}{Path.GetExtension(fixture)}", Path.GetFileName(result.OutputPath));
        Assert.AreEqual("Summary,Data,TF Check", string.Join(',', SheetNames(result.OutputPath!)));
        Assert.AreEqual("B1,B2,B4", string.Join(',', FormulaCells(result.OutputPath!, "Summary")));
        Assert.HasCount(5, FormulaCells(result.OutputPath!, "Data"));
        AssertNothingNames(result.OutputPath!, "_xlclean");
    }

    [TestMethod]
    [DataRow("p|extract", false, false)]
    [DataRow("p|values", true, false)]
    [DataRow("p|styles", false, true)]
    [DataRow("p|values;p|styles", true, true)]
    [DataRow("p|styles;p|values", true, true)]
    [DataRow("p|extract|sheet|Data", false, false)]
    [DataRow("p|extract|sheet|Data;p|values", true, false)]
    [DataRow("p|extract|sheet|Data;p|styles", false, true)]
    [DataRow("p|styles;p|values;p|extract|sheet|Data", true, true)]
    public async Task EachCombinationOfStepsRunsWhateverTheRowOrder(string rules, bool values, bool styles)
    {
        string input = Save("Book.xlsx", rules.Split(';'));
        bool onlyData = rules.Contains("sheet", StringComparison.Ordinal);

        ProfileFileResult<ProfileRunChanges> result = await RunSingle(input, "p");

        // Data!A2 reads Other, so extraction freezes it when Other goes; values removes what is left.
        Assert.AreEqual(onlyData ? 1 : 0, result.Report!.Extract.FrozenFormulas);
        Assert.AreEqual(values ? (onlyData ? 1 : 2) : null, result.Report.Values?.RemovedFormulaCount);
        Assert.AreEqual(styles, result.Report.Styles is not null);
        Assert.AreEqual(onlyData ? "Data" : "Data,Other", string.Join(',', SheetNames(result.OutputPath!)));
        Assert.AreEqual(
            values ? string.Empty : onlyData ? "A1" : "A1,A2",
            string.Join(',', FormulaCells(result.OutputPath!, "Data")));
    }

    [TestMethod]
    [DataRow(".xlsm")]
    [DataRow(".xlsb")]
    public async Task EveryProfileRemovesTheVbaProjectUnlessItKeepsIt(string extension)
    {
        string input = SaveWithProject(extension, "plain|values", "macros|values", "macros|extract|keep-vba|yes");

        ProfileFileResult<ProfileRunChanges> removed = await RunSingle(input, "plain");
        ProfileFileResult<ProfileRunChanges> kept = await RunSingle(input, "macros");

        Assert.IsTrue(removed.Report!.Extract.RemovedVbaProject);
        Assert.Contains(SheetExtractionEngine.VbaProjectRemovedWarning(), removed.Warnings);
        Assert.IsFalse(ExtractTestWorkbook.PartExists(removed.OutputPath!, ExtractTestWorkbook.VbaProjectUri));
        Assert.AreEqual(extension, Path.GetExtension(removed.OutputPath));

        Assert.IsFalse(kept.Report!.Extract.RemovedVbaProject);
        Assert.Contains(SheetExtractionEngine.VbaProjectKeptWarning(), kept.Warnings);
        Assert.AreEqual(
            ExtractTestWorkbook.ReadPart(input, ExtractTestWorkbook.VbaProjectUri),
            ExtractTestWorkbook.ReadPart(kept.OutputPath!, ExtractTestWorkbook.VbaProjectUri));
        Assert.DoesNotContain(RuleSheet.Name, SheetNames(removed.OutputPath!));
        Assert.DoesNotContain(RuleSheet.Name, SheetNames(kept.OutputPath!));
    }

    [TestMethod]
    public async Task AWarningTwoStepsShareIsReportedOnce()
    {
        string input = Save(
            "Book.xlsx",
            workbook => workbook.WorkbookXml(afterNames: """<calcPr calcMode="manual"/>"""),
            "p|values");

        ProfileFileResult<ProfileRunChanges> result = await RunSingle(input, "p");

        StringAssert.Contains(result.Warnings.Single(), "manual calculation");
    }

    [TestMethod]
    public async Task AnExistingOutputIsNumberedAndKept()
    {
        string input = XlsbTestFiles.Copy("Profiles.xlsx", testDirectory);
        Directory.CreateDirectory(outputDirectory);
        string taken = Path.Combine(outputDirectory, "Profiles_plain.xlsx");
        await File.WriteAllTextAsync(taken, "mine");

        ProfileFileResult<ProfileRunChanges> result = await RunSingle(input, "plain");

        Assert.AreEqual("Profiles_plain (2).xlsx", Path.GetFileName(result.OutputPath));
        Assert.AreEqual("mine", await File.ReadAllTextAsync(taken));
        Assert.HasCount(2, Directory.GetFileSystemEntries(outputDirectory));
    }

    [TestMethod]
    public async Task EachFileRunsItsOwnRulesAndAFailedOneDoesNotStopTheBatch()
    {
        string withoutSheet = Path.Combine(testDirectory, "NoRules.xlsx");
        new ExtractTestWorkbook().Sheet("Data", string.Empty).Save(withoutSheet);
        string withoutProfile = Save("Other.xlsx", "client|values", "Internal|values");
        string withoutRules = Save("Empty.xlsx");
        string missingSheet = Save("Renamed.xlsx", "p|extract|sheet|Summary");
        string badRule = Save("Bad.xlsx", "p|values", "other|values|start-row|0");
        string good = Save("Good.xlsx", "P|extract|sheet|Other");

        IReadOnlyList<ProfileFileResult<ProfileRunChanges>> results = await ProfileEngine.RunAsync(
            new ProfileRunRequest([withoutSheet, withoutProfile, withoutRules, missingSheet, badRule, good], outputDirectory, "p"));

        Assert.AreEqual(
            "The workbook has no '_xlclean' sheet, so it has no profiles.\n" +
            "The '_xlclean' sheet has no profile 'p'; it has 'client', 'Internal'.\n" +
            "The '_xlclean' sheet has no profiles.\n" +
            "The workbook has no sheet named 'Summary'.\n" +
            "Row 4 of the '_xlclean' sheet: Start row must be an integer from 1 to 1048576.",
            string.Join('\n', results.Take(5).Select(result => result.ErrorMessage)));
        foreach (ProfileFileResult<ProfileRunChanges> failed in results.Take(5))
        {
            Assert.AreEqual(WorkbookFailureKind.InvalidInput, failed.FailureKind);
            Assert.IsNull(failed.Report);
            Assert.IsNull(failed.OutputPath);
        }

        Assert.AreEqual(WorkbookFailureKind.None, results[5].FailureKind);
        Assert.AreEqual(results[5].OutputPath, Directory.GetFileSystemEntries(outputDirectory).Single());
    }

    [TestMethod]
    [DataRow("p|values", WorkbookFailureKind.MissingCachedValue)]
    [DataRow("p|values;p|styles", WorkbookFailureKind.MissingCachedValue)]
    public async Task AFailedLaterStepPublishesNothing(string rules, WorkbookFailureKind expected)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", """<row r="1"><c r="A1"><f>1+1</f></c></row>""")
            .Sheet("_xlclean", SheetData(rules.Split(';')))
            .Save(input);

        ProfileFileResult<ProfileRunChanges> result =
            (await ProfileEngine.RunAsync(new ProfileRunRequest([input], outputDirectory, "p"))).Single();

        Assert.AreEqual(expected, result.FailureKind);
        Assert.IsNull(result.Report);
        Assert.IsEmpty(Directory.GetFileSystemEntries(outputDirectory));
    }

    [TestMethod]
    public async Task AWorkbookExtractionRefusesFailsEveryProfile()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", string.Empty)
            .ChartSheet("Chart")
            .Sheet("_xlclean", SheetData("all|values", "some|extract|sheet|Data"))
            .Save(input);

        ProfileFileResult<ProfileRunChanges> all =
            (await ProfileEngine.RunAsync(new ProfileRunRequest([input], outputDirectory, "all"))).Single();
        ProfileFileResult<ProfileRunChanges> some = await RunSingle(input, "some");

        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, all.FailureKind);
        Assert.AreEqual("Sheet 'Chart' is a chart sheet; only worksheets can be kept.", all.ErrorMessage);
        Assert.AreEqual("Data", string.Join(',', SheetNames(some.OutputPath!)));
    }

    [TestMethod]
    public async Task AKeptSheetThatReadsTheRuleSheetFreezesOrFails()
    {
        const string readsRules = """<row r="1"><c r="A1" t="str"><f>_xlclean!A1</f><v>xlclean</v></c></row>""";
        const string format = """<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>_xlclean!B1=1</formula></cfRule></conditionalFormatting>""";
        string formula = Path.Combine(testDirectory, "Formula.xlsx");
        string conditional = Path.Combine(testDirectory, "Conditional.xlsx");
        new ExtractTestWorkbook().Sheet("Data", readsRules).Sheet("_xlclean", SheetData("p|extract")).Save(formula);
        new ExtractTestWorkbook().Sheet("Data", readsRules, format).Sheet("_xlclean", SheetData("p|extract")).Save(conditional);

        IReadOnlyList<ProfileFileResult<ProfileRunChanges>> results =
            await ProfileEngine.RunAsync(new ProfileRunRequest([formula, conditional], outputDirectory, "p"));

        Assert.AreEqual(1, results[0].Report!.Extract.FrozenFormulas);
        Assert.IsEmpty(FormulaCells(results[0].OutputPath!, "Data"));
        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, results[1].FailureKind);
        StringAssert.Contains(results[1].ErrorMessage, "conditional format");
        Assert.HasCount(1, Directory.GetFileSystemEntries(outputDirectory));
    }

    [TestMethod]
    public async Task AWorkbookWithOnlyTheRuleSheetFails()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("_xlclean", SheetData("p|values")).Save(input);

        ProfileFileResult<ProfileRunChanges> result =
            (await ProfileEngine.RunAsync(new ProfileRunRequest([input], outputDirectory, "p"))).Single();

        Assert.AreEqual(WorkbookFailureKind.InvalidInput, result.FailureKind);
        Assert.AreEqual("The workbook has no sheet besides '_xlclean', which every profile removes.", result.ErrorMessage);
    }

    [TestMethod]
    public async Task ListingReadsEachWorkbookAndWritesNothing()
    {
        string xlsx = XlsbTestFiles.Copy("Profiles.xlsx", testDirectory);
        string xlsb = XlsbTestFiles.Copy("Profiles.xlsb", testDirectory);
        string missingSheet = Save("Renamed.xlsx", "ok|values", "client|extract|sheet|Summary");
        string badRule = Save("Bad.xlsx", "p|value");
        string[] before = Directory.GetFileSystemEntries(testDirectory);

        IReadOnlyList<ProfileFileResult<IReadOnlyList<CleaningProfile>>> results =
            await ProfileEngine.ListAsync(new ProfileListRequest([xlsx, xlsb, missingSheet, badRule]));

        foreach (ProfileFileResult<IReadOnlyList<CleaningProfile>> listed in results.Take(2))
        {
            Assert.AreEqual(WorkbookFailureKind.None, listed.FailureKind, listed.ErrorMessage);
            Assert.IsNull(listed.OutputPath);
            Assert.IsEmpty(listed.Warnings);
            Assert.AreEqual("Client,internal,plain,macros,스타일", string.Join(',', listed.Report!.Select(profile => profile.Name)));
        }

        Assert.AreEqual(WorkbookFailureKind.InvalidInput, results[2].FailureKind);
        Assert.AreEqual("Profile 'client' cannot run: The workbook has no sheet named 'Summary'.", results[2].ErrorMessage);
        Assert.IsNull(results[2].Report);
        Assert.AreEqual("Row 3 of the '_xlclean' sheet: unknown step 'value'; use extract, values, or styles.", results[3].ErrorMessage);
        CollectionAssert.AreEqual(before, Directory.GetFileSystemEntries(testDirectory));
    }

    [TestMethod]
    public async Task CancellationKeepsTheFilesPublishedBeforeIt()
    {
        string first = XlsbTestFiles.Copy("Profiles.xlsx", testDirectory);
        string second = XlsbTestFiles.Copy("Profiles.xlsb", testDirectory);
        using CancellationTokenSource cancellation = new();
        SynchronousProgress cancelOnSecondFile = new(value =>
        {
            if (value.InputPath == second && value.Stage == WorkbookStage.ProcessingWorksheet)
            {
                cancellation.Cancel();
            }
        });

        ProfileBatchCanceledException<ProfileRunChanges> exception =
            await Assert.ThrowsExactlyAsync<ProfileBatchCanceledException<ProfileRunChanges>>(
                () => ProfileEngine.RunAsync(new ProfileRunRequest([first, second], outputDirectory, "client"), cancelOnSecondFile, cancellation.Token));

        Assert.AreEqual(first, exception.Completed.Single().InputPath);
        Assert.AreEqual(exception.Completed[0].OutputPath, Directory.GetFileSystemEntries(outputDirectory).Single());
    }

    [TestMethod]
    [DataRow("Profiles.xlsx")]
    [DataRow("Profiles.xlsb")]
    public async Task OtherCommandsWarnWhenTheirOutputKeepsTheRuleSheet(string fixture)
    {
        string input = XlsbTestFiles.Copy(fixture, testDirectory);

        FormulaRemovalFileResult values = (await FormulaRemovalEngine.ConvertAsync(new FormulaRemovalRequest([input], outputDirectory))).Files.Single();
        StyleCleanupFileResult styles = (await StyleCleanupEngine.CleanAsync(new StyleCleanupRequest([input], outputDirectory))).Files.Single();
        SheetExtractionFileResult keeping = await Extract("Summary", "_XLCLEAN");
        SheetExtractionFileResult removing = await Extract("Summary");

        foreach ((string? output, IReadOnlyList<string> warnings) in new[]
        {
            (values.OutputPath, values.Warnings),
            (styles.OutputPath, styles.Warnings),
            (keeping.OutputPath, keeping.Warnings),
        })
        {
            Assert.IsNotNull(output);
            Assert.AreEqual("The output still contains the _xlclean rule sheet; 'xlclean run' publishes a workbook without it.", warnings[^1]);
            Assert.HasCount(1, warnings);
        }

        Assert.IsTrue(removing.Succeeded, removing.ErrorMessage);
        Assert.IsEmpty(removing.Warnings);

        async Task<SheetExtractionFileResult> Extract(params string[] sheets) =>
            (await SheetExtractionEngine.ExtractAsync(new SheetExtractionRequest([input], outputDirectory, sheets))).Files.Single();
    }

    [TestMethod]
    public void RequestsRejectWhatCannotRun()
    {
        Assert.ThrowsExactly<ArgumentException>(() => new ProfileRunRequest([], "out", "p"));
        Assert.ThrowsExactly<ArgumentException>(() => new ProfileRunRequest([" "], "out", "p"));
        Assert.ThrowsExactly<ArgumentException>(() => new ProfileRunRequest(["Book.xlsx"], " ", "p"));
        Assert.ThrowsExactly<ArgumentException>(() => new ProfileRunRequest(["Book.xlsx"], "out", @"..\p"));
        Assert.ThrowsExactly<ArgumentException>(() => new ProfileListRequest([]));
    }

    private static byte[] Hash(string path) => SHA256.HashData(File.ReadAllBytes(path));

    private static bool IsBinary(string path) => path.EndsWith(".xlsb", StringComparison.Ordinal);

    private static string[] SheetNames(string path) =>
        IsBinary(path)
            ? XlsbTestFiles.SheetNames(path)
            : [.. Root(path, ExtractTestWorkbook.WorkbookUri).Descendants(MainNamespace + "sheet").Select(sheet => (string)sheet.Attribute("name")!)];

    private static string[] FormulaCells(string path, string sheet)
    {
        if (IsBinary(path))
        {
            return [.. XlsbTestFiles.Cells(path, sheet)
                .Where(cell => XlsbFormulaCells.IsFormula(cell.Value.Type))
                .Select(cell => cell.Key)
                .Order(StringComparer.Ordinal)];
        }

        XNamespace relationships = ExtractTestWorkbook.RelationshipNamespace;
        string id = (string)Root(path, ExtractTestWorkbook.WorkbookUri)
            .Descendants(MainNamespace + "sheet")
            .Single(entry => (string?)entry.Attribute("name") == sheet)
            .Attribute(relationships + "id")!;
        string target = (string)Root(path, "/xl/_rels/workbook.xml.rels")
            .Elements()
            .Single(relationship => (string?)relationship.Attribute("Id") == id)
            .Attribute("Target")!;
        return [.. Root(path, target.StartsWith('/') ? target : $"/xl/{target}")
            .Descendants(MainNamespace + "c")
            .Where(cell => cell.Element(MainNamespace + "f") is not null)
            .Select(cell => (string)cell.Attribute("r")!)
            .Order(StringComparer.Ordinal)];
    }

    private static XElement Root(string path, string uri) => XDocument.Parse(ExtractTestWorkbook.ReadPart(path, uri)).Root!;

    private static void AssertNothingNames(string path, string text)
    {
        string content = ExtractTestWorkbook.AllText(path);
        Assert.DoesNotContain(text, content);

        // .xlsb text is UTF-16; read as UTF-8, each ASCII letter is followed by a NUL.
        Assert.DoesNotContain(string.Concat(text.Select(letter => $"{letter}\0")), content);
    }

    private async Task<ProfileFileResult<ProfileRunChanges>> RunSingle(string input, string profile)
    {
        ProfileFileResult<ProfileRunChanges> result =
            (await ProfileEngine.RunAsync(new ProfileRunRequest([input], outputDirectory, profile))).Single();
        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsNotNull(result.Report);
        return result;
    }

    private string Save(string name, params string[] rules) => Save(name, workbook => workbook, rules);

    // Data!A1 is a formula on its own sheet, and Data!A2 reads Other.
    private string Save(string name, Func<ExtractTestWorkbook, ExtractTestWorkbook> change, params string[] rules)
    {
        string path = Path.Combine(testDirectory, name);
        change(new ExtractTestWorkbook()
            .Sheet("Data", """<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f>Other!A1</f><v>7</v></c></row>""")
            .Sheet("Other", """<row r="1"><c r="A1"><v>7</v></c></row>""")
            .Sheet("_xlclean", SheetData(rules), state: "hidden"))
            .Save(path);
        return path;
    }

    private string SaveWithProject(string extension, params string[] rules)
    {
        if (extension == ".xlsm")
        {
            return Save("Macro.xlsm", workbook => workbook.Macros(), rules);
        }

        // The fixture's own rules already hold a profile for each case.
        string path = XlsbTestFiles.Copy("Profiles.xlsb", testDirectory, "Macro.xlsb");
        XlsbTestFiles.AddPart(
            path,
            ExtractTestWorkbook.VbaProjectUri,
            "application/vnd.ms-office.vbaProject",
            OpenXmlExtractWorkbook.VbaProjectRelationship,
            XlsbTestFiles.WorkbookUri,
            "macro payload"u8.ToArray());
        return path;
    }
}
