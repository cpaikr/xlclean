namespace XlClean.App;

using XlClean.Core.Extract;
using XlClean.Core.Profiles;

internal sealed partial class MainForm
{
    private readonly RadioButton extractButton = new();
    private readonly RadioButton profileButton = new();
    private readonly TableLayoutPanel extractSettings = new();
    private readonly TableLayoutPanel profileSettings = new();
    private readonly TextBox wholeSheets = new();
    private readonly TextBox ranges = new();
    private readonly CheckBox keepVba = new() { AutoSize = true, Text = "VBA 프로젝트 유지(&K)" };
    private readonly ComboBox profileName = new();
    private readonly Button listProfiles = new();
    private readonly TextBox profileDetails = new();
    private readonly CheckBox keepMetadata = new() { AutoSize = true, Text = "문서 메타데이터 유지(&M)" };

    private void AddOperationSettings(TableLayoutPanel layout)
    {
        layout.RowCount = 6;
        foreach (TableLayoutPanel panel in new[] { extractSettings, profileSettings })
        {
            panel.AutoSize = true;
            panel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            panel.Dock = DockStyle.Fill;
            panel.ColumnCount = 2;
            panel.TabIndex = 9;
            layout.SetColumnSpan(panel, 3);
            layout.Controls.Add(panel, 0, panel == extractSettings ? 4 : 5);
        }

        extractSettings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        extractSettings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        AddSheetField(wholeSheets, 0, "전체 시트(&W) - 한 줄에 이름 하나씩 (예: 요약)", "예: 요약");
        AddSheetField(ranges, 1, "셀 범위(&G) - 한 줄에 하나씩 (예: 데이터!A1:F200)", "예: 데이터!A1:F200");
        extractSettings.Controls.Add(keepVba, 0, 2);
        extractSettings.SetColumnSpan(keepVba, 2);

        profileSettings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        profileSettings.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        profileName.Dock = DockStyle.Fill;
        profileName.AccessibleName = "프로필 이름";
        profileName.TextChanged += (_, _) => UpdateActionState();
        ConfigureButton(listProfiles, "목록 읽기(&I)", "원본 파일을 변경하지 않고 프로필과 규칙을 확인합니다.");
        listProfiles.Click += ListProfiles_Click;
        profileDetails.AccessibleName = "파일별 프로필과 규칙";
        profileDetails.Multiline = true;
        profileDetails.ReadOnly = true;
        profileDetails.ScrollBars = ScrollBars.Vertical;
        profileDetails.Height = 60;
        profileDetails.Dock = DockStyle.Fill;
        profileSettings.Controls.Add(CreateFieldLabel("프로필 이름(&N) - 직접 입력하거나 목록에서 선택하세요."), 0, 0);
        profileSettings.Controls.Add(profileName, 0, 1);
        profileSettings.Controls.Add(listProfiles, 1, 1);
        profileSettings.Controls.Add(profileDetails, 0, 2);
        profileSettings.SetColumnSpan(profileDetails, 2);
        profileSettings.Controls.Add(keepMetadata, 1, 0);
    }

    private void AddSheetField(TextBox field, int column, string label, string example)
    {
        field.AccessibleName = label;
        field.Multiline = true;
        field.AcceptsReturn = true;
        field.WordWrap = false;
        field.ScrollBars = ScrollBars.Vertical;
        field.Height = 60;
        field.Dock = DockStyle.Fill;
        field.PlaceholderText = example;
        field.TextChanged += (_, _) => UpdateActionState();
        extractSettings.Controls.Add(CreateFieldLabel(label), column, 0);
        extractSettings.Controls.Add(field, column, 1);
    }

    internal static SheetExtractionRequest CreateExtraction(
        IEnumerable<string> inputs, string output, IEnumerable<string> sheets, IEnumerable<string> areas, bool retainVba)
    {
        List<string> names = sheets.Where(line => !string.IsNullOrWhiteSpace(line)).ToList();
        Dictionary<string, CellArea> limits = new(StringComparer.OrdinalIgnoreCase);
        foreach (string line in areas.Where(line => !string.IsNullOrWhiteSpace(line)))
        {
            if (!SheetRange.TryParse(line, out SheetRange? range, out _))
            {
                throw new ArgumentException($"'{line}' 범위를 데이터!A1:F200, 데이터!A:C 또는 데이터!1:10 형식으로 입력하세요.", nameof(areas));
            }

            names.Add(range.Sheet);
            limits[range.Sheet] = range.Range;
        }

        return new SheetExtractionRequest(inputs, output, names)
        {
            KeptRanges = limits,
            KeepVbaProject = retainVba,
        };
    }

    private async void ListProfiles_Click(object? sender, EventArgs e)
    {
        ProfileListRequest request = new(inputWorkbooks.Items);
        IReadOnlyList<ProfileFileResult<IReadOnlyList<CleaningProfile>>> files = [];
        profileName.Items.Clear();
        profileName.Text = string.Empty;
        profileDetails.Clear();
        DesktopConversionOutcome? outcome = await ProcessAsync(async (progress, token) =>
        {
            try
            {
                files = await ProfileEngine.ListAsync(request, progress, token);
            }
            catch (ProfileBatchCanceledException<IReadOnlyList<CleaningProfile>> exception)
            {
                files = exception.Completed;
                throw;
            }

            return DesktopBatchResult.Empty;
        }, request.InputPaths.Count, CurrentText with { Verb = "프로필 확인", VerbObject = "프로필 확인을" });

        if (outcome is null)
        {
            return;
        }

        ShowProfiles(files);
        if (outcome.WasCanceled)
        {
            SetStatus($"프로필 확인 취소 · {files.Count:N0}/{request.InputPaths.Count:N0}개 파일만 확인했습니다.");
        }
    }

    internal void ShowProfiles(IReadOnlyList<ProfileFileResult<IReadOnlyList<CleaningProfile>>> files)
    {
        HashSet<string> names = new(StringComparer.OrdinalIgnoreCase);
        List<string> lines = [];
        foreach (var file in files)
        {
            lines.Add(file.InputPath);
            if (file.Report is not { Count: > 0 } profiles)
            {
                lines.Add(file.ErrorMessage ?? "프로필이 없습니다.");
                continue;
            }

            foreach (CleaningProfile profile in profiles)
            {
                names.Add(profile.Name);
                lines.Add(DescribeProfile(profile));
            }
        }

        profileDetails.Lines = lines.ToArray();
        profileName.Items.AddRange(names.Order(StringComparer.OrdinalIgnoreCase).ToArray());
        SetStatus($"프로필 {names.Count:N0}개 · 실행 전에 파일별 규칙을 확인하세요.");
    }

    private static string DescribeProfile(CleaningProfile profile)
    {
        ProfileExtractRules rules = profile.Extract;
        List<string> parts = [.. rules.Sheets.Select(sheet => $"시트 [{sheet}]"),
            .. rules.Ranges.Select(range => $"범위 [{range.Sheet}]!{range.Range}")];
        if (parts.Count == 0)
        {
            parts.Add("_xlclean 외 모든 시트");
        }

        parts.Add(rules.KeepVbaProject ? "VBA 유지" : "VBA 제거");
        if (profile.Values is { } values)
        {
            parts.Add($"{values.StartRow}행부터 값으로 변환");
            parts.AddRange(values.ExcludedSheetNamePatterns.Select(pattern => $"제외 [{pattern}]"));
        }

        if (profile.CleansStyles)
        {
            parts.Add("스타일 정리");
        }

        return $"  {profile.Name} - {string.Join(" · ", parts)}";
    }
}
