namespace XlClean.Cli.Tests;

using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.VisualStudio.TestTools.UnitTesting;

/// <summary>
/// Exercises the command line as an external process, which is the boundary
/// agents and scripts actually use. By default the tests launch the built
/// assembly; <c>XLCLEAN_EXE</c> points them at an installed
/// release executable so the same contract certifies the published artifact.
/// </summary>
[TestClass]
public sealed class ProcessContractTests
{
    private const string ExecutableVariable = "XLCLEAN_EXE";
    private const string ExpectedVersionVariable = "XLCLEAN_EXPECTED_VERSION";

    private string workingDirectory = string.Empty;

    [TestInitialize]
    public void CreateWorkingDirectory()
    {
        workingDirectory = Path.Combine(
            Path.GetTempPath(),
            "xlclean-tests",
            Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(workingDirectory);
    }

    [TestCleanup]
    public void DeleteWorkingDirectory()
    {
        if (Directory.Exists(workingDirectory))
        {
            Directory.Delete(workingDirectory, recursive: true);
        }
    }

    [TestMethod]
    public async Task BareInvocationIsByteIdenticalToHelp()
    {
        ProcessResult help = await Run("--help");
        ProcessResult bare = await Run();

        Assert.AreEqual(0, help.ExitCode);
        Assert.AreEqual(0, bare.ExitCode);
        CollectionAssert.AreEqual(help.StandardOutput, bare.StandardOutput);
        StringAssert.Contains(help.StandardOutputText, "Commands:");
        Assert.EndsWith("\n", help.StandardOutputText);
        Assert.DoesNotContain("\r", help.StandardOutputText);
        Assert.IsEmpty(help.StandardError);
        Assert.IsEmpty(bare.StandardError);
    }

    [TestMethod]
    public async Task VersionReportsTheReleaseIdentity()
    {
        string expectedVersion =
            Environment.GetEnvironmentVariable(ExpectedVersionVariable) is { Length: > 0 } configured
                ? configured
                : CliApplication.Version;

        ProcessResult result = await Run("--version");

        Assert.AreEqual(0, result.ExitCode);
        Assert.AreEqual($"xlclean {expectedVersion}\n", result.StandardOutputText);
        Assert.IsEmpty(result.StandardError);
    }

    [TestMethod]
    public async Task ConvertsWithoutTouchingTheSourceOrEarlierOutputs()
    {
        string input = Path.Combine(workingDirectory, "한글 Book.xlsx");
        string outputDirectory = Path.Combine(workingDirectory, "out");
        CreateWorkbook(input, cachedValue: "42");
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        ProcessResult first = await Run("values", "--output", outputDirectory, input);
        ProcessResult second = await Run("values", "--output", outputDirectory, input);

        Assert.AreEqual(0, first.ExitCode);
        Assert.AreEqual(0, second.ExitCode);
        Assert.IsEmpty(first.StandardError);
        using JsonDocument firstDocument = ParseSingleDocument(first);
        using JsonDocument secondDocument = ParseSingleDocument(second);
        JsonElement root = firstDocument.RootElement;
        Assert.IsTrue(root.GetProperty("ok").GetBoolean());
        Assert.AreEqual(JsonValueKind.Null, root.GetProperty("error").ValueKind);
        Assert.AreEqual(1, root.GetProperty("summary").GetProperty("succeeded").GetInt32());

        JsonElement file = root.GetProperty("files")[0];
        Assert.AreEqual(input, file.GetProperty("input").GetString());
        Assert.AreEqual("converted", file.GetProperty("status").GetString());
        Assert.AreEqual("values", root.GetProperty("command").GetString());
        Assert.AreEqual(1, file.GetProperty("changes").GetProperty("removedFormulas").GetInt32());
        string firstOutput = file.GetProperty("output").GetString()!;
        string secondOutput = secondDocument.RootElement
            .GetProperty("files")[0].GetProperty("output").GetString()!;

        Assert.AreNotEqual(firstOutput, secondOutput);
        Assert.IsTrue(File.Exists(firstOutput));
        Assert.IsTrue(File.Exists(secondOutput));
        Assert.AreEqual(outputDirectory, Path.GetDirectoryName(firstOutput));
        Assert.IsNull(ReadFormula(firstOutput));
        Assert.AreEqual("42", ReadValue(firstOutput));
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));
        Assert.AreEqual("6*7", ReadFormula(input));
    }

    [TestMethod]
    public async Task MissingCachedValueFailsTheFileWithoutPublishingOutput()
    {
        string input = Path.Combine(workingDirectory, "Uncalculated.xlsx");
        string outputDirectory = Path.Combine(workingDirectory, "out");
        CreateWorkbook(input, cachedValue: null);

        ProcessResult result = await Run("values", "--output", outputDirectory, input);

        Assert.AreEqual(1, result.ExitCode);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement root = document.RootElement;
        Assert.IsFalse(root.GetProperty("ok").GetBoolean());
        JsonElement file = root.GetProperty("files")[0];
        Assert.AreEqual("failed", file.GetProperty("status").GetString());
        Assert.AreEqual(JsonValueKind.Null, file.GetProperty("output").ValueKind);
        Assert.AreEqual(
            "missing-cached-value",
            file.GetProperty("failure").GetProperty("kind").GetString());
        Assert.AreEqual(JsonValueKind.Null, file.GetProperty("changes").ValueKind);
        Assert.IsFalse(
            Directory.Exists(outputDirectory) && Directory.EnumerateFileSystemEntries(outputDirectory).Any());
    }

    [TestMethod]
    public async Task StylesRemovesUnusedStylesWithoutTouchingTheSource()
    {
        string input = Path.Combine(workingDirectory, "Styled.xlsx");
        string outputDirectory = Path.Combine(workingDirectory, "out");
        CreateStyledWorkbook(input);
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        ProcessResult result = await Run("styles", "--output", outputDirectory, input);

        Assert.AreEqual(0, result.ExitCode, result.StandardOutputText);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement root = document.RootElement;
        Assert.AreEqual("styles", root.GetProperty("command").GetString());
        JsonElement file = root.GetProperty("files")[0];
        JsonElement changes = file.GetProperty("changes");
        Assert.AreEqual(12, changes.GetProperty("cellStyles").GetProperty("before").GetInt32());
        Assert.AreEqual(1, changes.GetProperty("cellStyles").GetProperty("after").GetInt32());
        Assert.AreEqual(1, changes.GetProperty("mergedCellFormats").GetInt32());
        string output = file.GetProperty("output").GetString()!;
        Assert.AreEqual("Styled_스타일정리.xlsx", Path.GetFileName(output));
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));
        using SpreadsheetDocument cleaned = SpreadsheetDocument.Open(output, isEditable: false);
        Assert.AreEqual(
            1,
            cleaned.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellStyles!.Elements<CellStyle>().Count());
    }

    [TestMethod]
    public async Task ExtractKeepsNamedSheetsAndFreezesWhatTheyReadFromTheRest()
    {
        string input = Path.Combine(workingDirectory, "Book.xlsx");
        string outputDirectory = Path.Combine(workingDirectory, "out");
        CreateTwoSheetWorkbook(input);
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        ProcessResult result = await Run("extract", "--output", outputDirectory, "-s", "data", input);

        Assert.AreEqual(0, result.ExitCode, result.StandardOutputText);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement root = document.RootElement;
        Assert.AreEqual("extract", root.GetProperty("command").GetString());
        JsonElement file = root.GetProperty("files")[0];
        JsonElement changes = file.GetProperty("changes");
        Assert.AreEqual("Data", changes.GetProperty("keptSheets")[0].GetString());
        Assert.AreEqual("Source", changes.GetProperty("removedSheets")[0].GetString());
        Assert.AreEqual(1, changes.GetProperty("frozenFormulas").GetInt32());
        Assert.AreEqual(0, changes.GetProperty("removedDefinedNames").GetInt32());
        Assert.AreEqual(0, changes.GetProperty("removedExternalLinks").GetInt32());
        Assert.IsFalse(changes.GetProperty("removedVbaProject").GetBoolean());
        string output = file.GetProperty("output").GetString()!;
        Assert.AreEqual("Book_시트추출.xlsx", Path.GetFileName(output));
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));
        Assert.IsNull(ReadFormula(output));
        Assert.AreEqual("42", ReadValue(output));
    }

    [TestMethod]
    public async Task ExtractKeepsARangeAndReportsTheCellsItRemoved()
    {
        string input = Path.Combine(workingDirectory, "Book.xlsx");
        string outputDirectory = Path.Combine(workingDirectory, "out");
        CreateTwoSheetWorkbook(input);
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        ProcessResult result = await Run("extract", "--output", outputDirectory, "--range", "source!B1:C9", "-s", "Data", input);

        Assert.AreEqual(0, result.ExitCode, result.StandardOutputText);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement changes = document.RootElement.GetProperty("files")[0].GetProperty("changes");
        Assert.AreEqual(2, changes.GetProperty("keptSheets").GetArrayLength());
        Assert.AreEqual(1, changes.GetProperty("keptRanges").GetArrayLength());
        Assert.AreEqual("Source", changes.GetProperty("keptRanges")[0].GetProperty("sheet").GetString());
        Assert.AreEqual("B1:C9", changes.GetProperty("keptRanges")[0].GetProperty("range").GetString());
        Assert.AreEqual(1, changes.GetProperty("removedCells").GetInt32());

        // Data!A1 read Source!A1, which is outside the kept range.
        Assert.AreEqual(1, changes.GetProperty("frozenFormulas").GetInt32());
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));
    }

    [TestMethod]
    public async Task ExtractLimitsABinaryWorkbookToARange()
    {
        string input = Path.Combine(workingDirectory, "External.xlsb");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExtractExternal.xlsb"), input);

        ProcessResult result = await Run("extract", "--output", Path.Combine(workingDirectory, "out"), "--range", "keep!A1:B2", input);

        Assert.AreEqual(0, result.ExitCode, result.StandardOutputText);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement file = document.RootElement.GetProperty("files")[0];
        JsonElement changes = file.GetProperty("changes");
        Assert.AreEqual("Keep", changes.GetProperty("keptRanges")[0].GetProperty("sheet").GetString());
        Assert.AreEqual("A1:B2", changes.GetProperty("keptRanges")[0].GetProperty("range").GetString());

        // Keep has cells in A1:A4 and B1; rows 3 and 4 go.
        Assert.AreEqual(2, changes.GetProperty("removedCells").GetInt32());
        Assert.AreEqual("External_시트추출.xlsb", Path.GetFileName(file.GetProperty("output").GetString()));
    }

    [TestMethod]
    public async Task ExtractRemovesTheVbaProjectUnlessAskedToKeepIt()
    {
        string input = Path.Combine(workingDirectory, "Macro.xlsm");
        CreateTwoSheetWorkbook(input, macroEnabled: true);

        ProcessResult removed = await Run("extract", "--output", Path.Combine(workingDirectory, "removed"), "-s", "data", input);
        ProcessResult kept = await Run("extract", "--keep-vba", "--output", Path.Combine(workingDirectory, "kept"), "-s", "data", input);

        foreach ((ProcessResult result, bool removesProject) in new[] { (removed, true), (kept, false) })
        {
            Assert.AreEqual(0, result.ExitCode, result.StandardOutputText);
            Assert.IsEmpty(result.StandardError);
            using JsonDocument document = ParseSingleDocument(result);
            JsonElement file = document.RootElement.GetProperty("files")[0];
            Assert.AreEqual(removesProject, file.GetProperty("changes").GetProperty("removedVbaProject").GetBoolean());
            string warning = file.GetProperty("warnings")[0].GetString()!;
            StringAssert.Contains(warning, removesProject ? "VBA project was removed" : "VBA project was kept unchanged");
            string output = file.GetProperty("output").GetString()!;
            Assert.AreEqual("Macro_시트추출.xlsm", Path.GetFileName(output));
            using SpreadsheetDocument document2 = SpreadsheetDocument.Open(output, isEditable: false);
            Assert.AreEqual(SpreadsheetDocumentType.MacroEnabledWorkbook, document2.DocumentType);
            Assert.AreEqual(!removesProject, document2.WorkbookPart!.VbaProjectPart is not null);
        }
    }

    [TestMethod]
    public async Task ExtractKeepsSheetsOfABinaryWorkbook()
    {
        string input = Path.Combine(workingDirectory, "External.xlsb");
        string outputDirectory = Path.Combine(workingDirectory, "out");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExtractExternal.xlsb"), input);
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        ProcessResult result = await Run("extract", "--output", outputDirectory, "-s", "keep", input);

        Assert.AreEqual(0, result.ExitCode, result.StandardOutputText);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement file = document.RootElement.GetProperty("files")[0];
        Assert.AreEqual("converted", file.GetProperty("status").GetString());
        JsonElement changes = file.GetProperty("changes");
        Assert.AreEqual("Keep", changes.GetProperty("keptSheets")[0].GetString());
        Assert.AreEqual("Gone", changes.GetProperty("removedSheets")[0].GetString());
        Assert.AreEqual(2, changes.GetProperty("frozenFormulas").GetInt32());
        Assert.AreEqual(1, changes.GetProperty("removedDefinedNames").GetInt32());
        Assert.AreEqual(1, changes.GetProperty("removedExternalLinks").GetInt32());
        Assert.AreEqual("External_시트추출.xlsb", Path.GetFileName(file.GetProperty("output").GetString()));
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));
    }

    [TestMethod]
    [DataRow("Profiles.xlsx")]
    [DataRow("Profiles.xlsb")]
    public async Task RunCleansEachWorkbookByItsOwnProfile(string fixture)
    {
        string input = Path.Combine(workingDirectory, fixture);
        string withoutRules = Path.Combine(workingDirectory, "NoRules.xlsx");
        string outputDirectory = Path.Combine(workingDirectory, "out");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture), input);
        CreateWorkbook(withoutRules, cachedValue: "42");
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        ProcessResult result = await Run("run", "--profile", "client", "--output", outputDirectory, withoutRules, input);

        Assert.AreEqual(1, result.ExitCode, result.StandardOutputText);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement root = document.RootElement;
        Assert.AreEqual("run", root.GetProperty("command").GetString());
        Assert.AreEqual(
            "invalid-input",
            root.GetProperty("files")[0].GetProperty("failure").GetProperty("kind").GetString());

        JsonElement file = root.GetProperty("files")[1];
        Assert.AreEqual("converted", file.GetProperty("status").GetString());
        Assert.AreEqual(0, file.GetProperty("warnings").GetArrayLength());
        JsonElement changes = file.GetProperty("changes");
        Assert.AreEqual("client", changes.GetProperty("profile").GetString());
        Assert.AreEqual(9, changes.GetProperty("extract").GetProperty("removedCells").GetInt32());
        Assert.AreEqual(5, changes.GetProperty("values").GetProperty("removedFormulas").GetInt32());
        Assert.AreEqual(2, changes.GetProperty("styles").GetProperty("cellStyles").GetProperty("after").GetInt32());

        string output = file.GetProperty("output").GetString()!;
        Assert.AreEqual($"Profiles_client{Path.GetExtension(fixture)}", Path.GetFileName(output));
        Assert.AreEqual(output, Directory.GetFileSystemEntries(outputDirectory).Single());
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));

        // The output no longer holds the rules.
        ProcessResult again = await Run("profiles", output);
        Assert.AreEqual(1, again.ExitCode);
        using JsonDocument listed = ParseSingleDocument(again);
        StringAssert.Contains(
            listed.RootElement.GetProperty("files")[0].GetProperty("failure").GetProperty("message").GetString(),
            "has no '_xlclean' sheet");
    }

    [TestMethod]
    [DataRow("Profiles.xlsx")]
    [DataRow("Profiles.xlsb")]
    public async Task ProfilesListsTheRulesWithoutWriting(string fixture)
    {
        string input = Path.Combine(workingDirectory, fixture);
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture), input);
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        ProcessResult result = await Run("profiles", input);

        Assert.AreEqual(0, result.ExitCode, result.StandardOutputText);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement file = document.RootElement.GetProperty("files")[0];
        Assert.AreEqual("valid", file.GetProperty("status").GetString());
        Assert.AreEqual(
            "Client,internal,plain,macros,스타일",
            string.Join(',', file.GetProperty("profiles").EnumerateArray().Select(profile => profile.GetProperty("name").GetString())));
        Assert.AreEqual(2, file.GetProperty("profiles")[1].GetProperty("values").GetProperty("startRow").GetInt32());
        Assert.AreEqual(input, Directory.GetFileSystemEntries(workingDirectory).Single());
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));
    }

    [TestMethod]
    public async Task UsageErrorsExitTwoWithAStructuredError()
    {
        ProcessResult result = await Run("--no-such-option");

        Assert.AreEqual(2, result.ExitCode);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        Assert.AreEqual(
            "usage",
            document.RootElement.GetProperty("error").GetProperty("kind").GetString());
    }

    [TestMethod]
    public async Task FlatThreeXFormIsAUsageErrorNamingTheCommand()
    {
        ProcessResult result = await Run("--output", "out", "Book.xlsx");

        Assert.AreEqual(2, result.ExitCode);
        Assert.IsEmpty(result.StandardError);
        using JsonDocument document = ParseSingleDocument(result);
        JsonElement root = document.RootElement;
        Assert.AreEqual(JsonValueKind.Null, root.GetProperty("command").ValueKind);
        StringAssert.Contains(
            root.GetProperty("error").GetProperty("message").GetString(),
            "xlclean values");
    }

    private static JsonDocument ParseSingleDocument(ProcessResult result)
    {
        string text = result.StandardOutputText;
        Assert.EndsWith("\n", text);
        string body = text[..^1];
        Assert.DoesNotContain("\n", body);
        Assert.DoesNotContain("\r", body);
        return JsonDocument.Parse(body);
    }

    private static async Task<ProcessResult> Run(params string[] arguments)
    {
        ProcessStartInfo startInfo = new()
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            RedirectStandardInput = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };

        if (Environment.GetEnvironmentVariable(ExecutableVariable) is { Length: > 0 } executable)
        {
            startInfo.FileName = executable;
        }
        else
        {
            startInfo.FileName = "dotnet";
            startInfo.ArgumentList.Add(Path.Combine(AppContext.BaseDirectory, "xlclean.dll"));
        }

        foreach (string argument in arguments)
        {
            startInfo.ArgumentList.Add(argument);
        }

        using Process process = Process.Start(startInfo) ??
            throw new InvalidOperationException($"Could not start '{startInfo.FileName}'.");
        process.StandardInput.Close();

        // Read raw bytes: the contract fixes the encoding and line endings, so
        // the test must not let a decoder or the console normalize them.
        using MemoryStream standardOutput = new();
        using MemoryStream standardError = new();
        using CancellationTokenSource timeout = new(TimeSpan.FromMinutes(2));
        try
        {
            await Task.WhenAll(
                process.StandardOutput.BaseStream.CopyToAsync(standardOutput, timeout.Token),
                process.StandardError.BaseStream.CopyToAsync(standardError, timeout.Token));
            await process.WaitForExitAsync(timeout.Token);
        }
        catch (OperationCanceledException)
        {
            // A hung child would otherwise keep the working directory locked
            // and hide the timeout behind a cleanup failure.
            process.Kill(entireProcessTree: true);
            throw;
        }

        return new ProcessResult(process.ExitCode, standardOutput.ToArray(), standardError.ToArray());
    }

    private static void CreateWorkbook(string path, string? cachedValue)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Create(
            path,
            SpreadsheetDocumentType.Workbook);
        WorkbookPart workbookPart = document.AddWorkbookPart();
        workbookPart.Workbook = new Workbook();
        WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();

        Cell cell = new()
        {
            CellReference = "A1",
            CellFormula = new CellFormula("6*7"),
        };
        if (cachedValue is not null)
        {
            cell.CellValue = new CellValue(cachedValue);
        }

        Row row = new() { RowIndex = 1 };
        row.Append(cell);
        worksheetPart.Worksheet = new Worksheet(new SheetData(row));
        workbookPart.Workbook.AppendChild(new Sheets(new Sheet
        {
            Id = workbookPart.GetIdOfPart(worksheetPart),
            SheetId = 1,
            Name = "Data",
        }));
    }

    // Normal plus 11 unused custom styles; two used cell formats that look the same.
    private static void CreateStyledWorkbook(string path)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        WorkbookPart workbookPart = document.AddWorkbookPart();
        WorkbookStylesPart stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
        CellStyleFormats styleFormats = new(new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U });
        CellStyles cellStyles = new(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U });
        for (uint index = 1; index <= 11; index++)
        {
            styleFormats.Append(new CellFormat { NumberFormatId = 0U, FontId = 1U, FillId = 0U, BorderId = 0U });
            cellStyles.Append(new CellStyle { Name = $"Copied {index}", FormatId = index });
        }

        stylesPart.Stylesheet = new Stylesheet(
            new Fonts(new Font(new FontSize { Val = 11D }), new Font(new Bold(), new FontSize { Val = 11D })),
            new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }), new Fill(new PatternFill { PatternType = PatternValues.Gray125 })),
            new Borders(new Border(new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder(), new DiagonalBorder())),
            styleFormats,
            new CellFormats(
                new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U, FormatId = 0U },
                new CellFormat { NumberFormatId = 0U, FontId = 1U, FillId = 0U, BorderId = 0U, FormatId = 0U, ApplyFont = true },
                new CellFormat { NumberFormatId = 0U, FontId = 1U, FillId = 0U, BorderId = 0U, FormatId = 0U, ApplyFont = true }),
            cellStyles);

        WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new Worksheet(new SheetData(new Row(
            new Cell { CellReference = "A1", StyleIndex = 1U, CellValue = new CellValue(1) },
            new Cell { CellReference = "B1", StyleIndex = 2U, CellValue = new CellValue(2) })
        { RowIndex = 1U }));
        workbookPart.Workbook = new Workbook(new Sheets(new Sheet
        {
            Id = workbookPart.GetIdOfPart(worksheetPart),
            SheetId = 1U,
            Name = "Data",
        }));
    }

    // Source holds 42; Data's only cell reads it with a formula, so extracting Data freezes it.
    private static void CreateTwoSheetWorkbook(string path, bool macroEnabled = false)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Create(
            path,
            macroEnabled ? SpreadsheetDocumentType.MacroEnabledWorkbook : SpreadsheetDocumentType.Workbook);
        WorkbookPart workbookPart = document.AddWorkbookPart();
        if (macroEnabled)
        {
            using MemoryStream project = new([0xD0, 0xCF, 0x11, 0xE0], writable: false);
            workbookPart.AddNewPart<VbaProjectPart>().FeedData(project);
        }

        Sheets sheets = new();
        workbookPart.Workbook = new Workbook(sheets);
        foreach ((string name, Cell cell) in new[]
        {
            ("Source", new Cell { CellReference = "A1", CellValue = new CellValue("42") }),
            ("Data", new Cell { CellReference = "A1", CellFormula = new CellFormula("Source!A1"), CellValue = new CellValue("42") }),
        })
        {
            WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new Worksheet(new SheetData(new Row(cell) { RowIndex = 1U }));
            sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = (uint)sheets.ChildElements.Count + 1,
                Name = name,
            });
        }
    }

    private static string? ReadFormula(string path) => ReadFirstCell(path).CellFormula?.Text;

    private static string? ReadValue(string path) => ReadFirstCell(path).CellValue?.Text;

    private static Cell ReadFirstCell(string path)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(path, isEditable: false);
        Cell cell = document.WorkbookPart!.WorksheetParts.Single().Worksheet!
            .Descendants<Cell>().Single();
        return (Cell)cell.CloneNode(deep: true);
    }

    private sealed record ProcessResult(int ExitCode, byte[] StandardOutput, byte[] StandardError)
    {
        public string StandardOutputText { get; } =
            new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true)
                .GetString(StandardOutput);
    }
}
