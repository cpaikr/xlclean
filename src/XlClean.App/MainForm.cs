namespace XlClean.App;

using System.Security;
using XlClean.Core;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;

internal sealed partial class MainForm : Form
{
    private const int WindowWidth = 860;
    private const int WindowHeight = 700;
    private const int MaximumSummaryDetails = 6;

    private readonly InputWorkbookSet inputWorkbooks = new();
    private readonly DesktopConversionController conversionController = new();
    private readonly Font titleFont;
    private readonly ToolTip toolTip = new();
    private readonly Label titleLabel = new();
    private readonly Label explanationLabel = new();
    private readonly RadioButton valuesOperationButton = new();
    private readonly RadioButton stylesOperationButton = new();
    private readonly GroupBox settingsGroup = new();
    private readonly List<Control> scopeControls = [];
    private readonly ListView fileListView = new();
    private readonly Label fileCountLabel = new();
    private readonly Button addFilesButton = new();
    private readonly Button removeFilesButton = new();
    private readonly Button clearFilesButton = new();
    private readonly TextBox outputDirectoryTextBox = new();
    private readonly Button browseOutputButton = new();
    private readonly NumericUpDown startRowInput = new();
    private readonly TextBox excludedSheetsTextBox = new();
    private readonly ProgressBar progressBar = new();
    private readonly Label statusLabel = new();
    private readonly Button convertButton = new();
    private readonly Button cancelButton = new();

    private bool isProcessing;
    private bool closeAfterCancellation;
    private bool allowClose;

    public MainForm()
    {
        Font systemFont = SystemFonts.MessageBoxFont ?? Control.DefaultFont;
        titleFont = new Font(
            systemFont.FontFamily,
            systemFont.SizeInPoints + 8,
            FontStyle.Bold,
            GraphicsUnit.Point);

        InitializeWindow();
        InitializeLayout();
        WireEvents();
        ApplyOperation();
        UpdateFileList();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            conversionController.Dispose();
            updateCheckCancellation.Cancel();
            updateCheckCancellation.Dispose();
            toolTip.Dispose();
            titleFont.Dispose();
        }

        base.Dispose(disposing);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        addFilesButton.Select();
        _ = CheckForUpdateAsync();
    }

    private void InitializeWindow()
    {
        Text = "xlclean - Excel 정리 도구";
        AccessibleName = "xlclean Excel 정리 도구";
        AccessibleDescription = "수식 변환, 스타일 정리, 시트 추출 또는 프로필 실행으로 새 Excel 파일을 만듭니다.";
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(WindowWidth, WindowHeight);
        MinimumSize = new Size(740, 600);
        StartPosition = FormStartPosition.CenterScreen;
        Font = SystemFonts.MessageBoxFont;
        KeyPreview = true;
        AcceptButton = convertButton;
        CancelButton = cancelButton;
    }

    private void InitializeLayout()
    {
        SuspendLayout();

        AutoScroll = true;
        TableLayoutPanel root = new()
        {
            ColumnCount = 1,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom,
            Size = ClientSize,
            MinimumSize = new Size(0, 690),
            Padding = new Padding(16),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        titleLabel.AutoSize = true;
        titleLabel.Font = titleFont;
        titleLabel.Margin = new Padding(0, 0, 0, 6);
        titleLabel.UseMnemonic = false;

        explanationLabel.AutoSize = true;
        explanationLabel.Dock = DockStyle.Fill;
        explanationLabel.Margin = new Padding(0, 0, 0, 10);
        explanationLabel.MaximumSize = new Size(680, 0);
        explanationLabel.UseMnemonic = false;

        root.Controls.Add(titleLabel, 0, 0);
        root.Controls.Add(explanationLabel, 0, 1);
        root.Controls.Add(CreateOperationSection(), 0, 2);
        root.Controls.Add(CreateFilesSection(), 0, 3);
        root.Controls.Add(CreateSettingsSection(), 0, 4);
        root.Controls.Add(CreateProgressSection(), 0, 5);
        root.Controls.Add(CreateActionSection(), 0, 6);

        Controls.Add(root);
        ResumeLayout(performLayout: true);
    }

    private GroupBox CreateOperationSection()
    {
        GroupBox group = new()
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 0, 8),
            Padding = new Padding(10),
            TabIndex = 0,
            Text = "1. 작업",
        };

        FlowLayoutPanel choices = new()
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
            WrapContents = true,
        };

        ConfigureOperationButton(
            valuesOperationButton,
            "수식을 값으로 바꾸기(&V)",
            "수식을 Excel이 마지막으로 저장한 계산값으로 바꿉니다.");
        valuesOperationButton.Checked = true;
        valuesOperationButton.TabIndex = 0;
        ConfigureOperationButton(
            stylesOperationButton,
            "스타일 정리(&T)",
            "사용하지 않는 사용자 지정 셀 스타일과 셀 서식을 제거하고 같은 셀 서식을 합칩니다.");
        stylesOperationButton.TabIndex = 1;

        ConfigureOperationButton(extractButton, "시트 추출(&H)", "시트 전체 또는 지정한 셀 범위를 남깁니다.");
        ConfigureOperationButton(profileButton, "프로필 실행(&P)", "파일마다 _xlclean 시트에 적힌 규칙을 적용합니다.");
        extractButton.TabIndex = 2;
        profileButton.TabIndex = 3;
        choices.Controls.AddRange([valuesOperationButton, stylesOperationButton, extractButton, profileButton]);
        group.Controls.Add(choices);
        return group;
    }

    private void ConfigureOperationButton(RadioButton button, string text, string description)
    {
        button.AutoSize = true;
        button.Margin = new Padding(0, 0, 24, 0);
        button.Text = text;
        button.AccessibleName = text.Replace("&", string.Empty, StringComparison.Ordinal);
        button.AccessibleDescription = description;
        button.UseMnemonic = true;
        toolTip.SetToolTip(button, description);
    }

    private GroupBox CreateFilesSection()
    {
        GroupBox group = new()
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 0, 8),
            Padding = new Padding(10),
            TabIndex = 1,
            Text = "2. 원본 파일",
        };

        TableLayoutPanel layout = new()
        {
            ColumnCount = 1,
            Dock = DockStyle.Fill,
            RowCount = 3,
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        FlowLayoutPanel actions = new()
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 0, 6),
            TabIndex = 0,
            WrapContents = true,
        };

        ConfigureButton(addFilesButton, "파일 추가(&A)...", "처리할 Excel 파일을 선택합니다.");
        ConfigureButton(removeFilesButton, "선택 제거(&R)", "목록에서 선택한 파일을 제거합니다.");
        ConfigureButton(clearFilesButton, "모두 지우기(&L)", "목록의 모든 파일을 제거합니다.");
        addFilesButton.TabIndex = 0;
        removeFilesButton.TabIndex = 1;
        clearFilesButton.TabIndex = 2;
        actions.Controls.AddRange([addFilesButton, removeFilesButton, clearFilesButton]);

        Label hintLabel = new()
        {
            AutoSize = true,
            Dock = DockStyle.Fill,
            Margin = new Padding(3, 0, 0, 8),
            Text = ".xlsx, .xlsm 또는 .xlsb 파일을 선택하거나 아래 목록으로 끌어 놓으세요.",
            UseMnemonic = false,
        };

        fileListView.AccessibleName = "처리할 원본 파일";
        fileListView.AccessibleDescription = "추가한 Excel 파일의 이름과 폴더를 보여 줍니다.";
        fileListView.AllowDrop = true;
        fileListView.Dock = DockStyle.Fill;
        fileListView.FullRowSelect = true;
        fileListView.HeaderStyle = ColumnHeaderStyle.Nonclickable;
        fileListView.HideSelection = false;
        fileListView.Margin = new Padding(0);
        fileListView.MultiSelect = true;
        fileListView.ShowItemToolTips = true;
        fileListView.TabIndex = 1;
        fileListView.TabStop = true;
        fileListView.View = View.Details;
        fileListView.Columns.Add("파일 이름");
        fileListView.Columns.Add("폴더");

        fileCountLabel.AutoSize = true;
        fileCountLabel.Dock = DockStyle.Fill;
        fileCountLabel.Margin = new Padding(3, 7, 0, 0);
        fileCountLabel.TextAlign = ContentAlignment.MiddleRight;
        fileCountLabel.UseMnemonic = false;

        layout.Controls.Add(actions, 0, 0);
        layout.Controls.Add(hintLabel, 0, 1);
        layout.Controls.Add(fileListView, 0, 2);
        actions.Controls.Add(fileCountLabel);
        group.Controls.Add(layout);
        return group;
    }

    private GroupBox CreateSettingsSection()
    {
        GroupBox group = settingsGroup;
        group.AutoSize = true;
        group.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        group.Dock = DockStyle.Fill;
        group.Margin = new Padding(0, 0, 0, 8);
        group.Padding = new Padding(12);
        group.TabIndex = 2;

        TableLayoutPanel layout = new()
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            Dock = DockStyle.Fill,
            RowCount = 4,
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        Label outputLabel = CreateFieldLabel("출력 폴더(&O)");
        outputLabel.TabIndex = 0;
        outputDirectoryTextBox.AccessibleName = "출력 폴더";
        outputDirectoryTextBox.AccessibleDescription = "처리한 새 파일을 저장할 폴더입니다.";
        outputDirectoryTextBox.Dock = DockStyle.Fill;
        outputDirectoryTextBox.Margin = new Padding(8, 3, 8, 3);
        outputDirectoryTextBox.TabIndex = 1;
        toolTip.SetToolTip(outputDirectoryTextBox, "기존 파일은 덮어쓰지 않고 번호를 붙인 새 이름을 사용합니다.");

        ConfigureButton(browseOutputButton, "찾아보기(&B)...", "출력 폴더를 선택합니다.");
        browseOutputButton.Margin = new Padding(0, 0, 0, 4);
        browseOutputButton.TabIndex = 2;

        Label startRowLabel = CreateFieldLabel("시작 행(&S)");
        startRowLabel.TabIndex = 3;
        startRowInput.AccessibleName = "수식 변환 시작 행";
        startRowInput.AccessibleDescription = "이 행부터 마지막 행까지 수식을 값으로 바꿉니다.";
        startRowInput.Minimum = 1;
        startRowInput.Maximum = FormulaRemovalRequest.MaximumRowNumber;
        startRowInput.Value = 1;
        startRowInput.ThousandsSeparator = true;
        startRowInput.Width = 140;
        startRowInput.Margin = new Padding(8, 3, 8, 3);
        startRowInput.TabIndex = 4;

        Label startRowHint = new()
        {
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            TabIndex = 5,
            Text = "이 행부터 변환",
            UseMnemonic = false,
        };

        Label excludedSheetsLabel = CreateFieldLabel("제외할 시트(&E)");
        excludedSheetsLabel.TabIndex = 6;
        excludedSheetsTextBox.AccessibleName = "제외할 시트 이름 패턴";
        excludedSheetsTextBox.AccessibleDescription = "수식을 유지할 시트 이름의 일부를 쉼표나 세미콜론으로 구분해 입력합니다.";
        excludedSheetsTextBox.Dock = DockStyle.Fill;
        excludedSheetsTextBox.Margin = new Padding(8, 3, 0, 3);
        excludedSheetsTextBox.PlaceholderText = "예: TF, 변동성";
        excludedSheetsTextBox.TabIndex = 7;
        layout.SetColumnSpan(excludedSheetsTextBox, 2);

        Label excludedSheetsHint = new()
        {
            AutoSize = true,
            Dock = DockStyle.Fill,
            Margin = new Padding(8, 2, 0, 0),
            TabIndex = 8,
            Text = "선택 사항 · 쉼표(,) 또는 세미콜론(;)으로 구분하면, 이름에 해당 문구가 들어간 시트의 수식을 유지합니다.",
            UseMnemonic = false,
        };
        layout.SetColumnSpan(excludedSheetsHint, 2);
        scopeControls.AddRange(
        [
            startRowLabel,
            startRowInput,
            startRowHint,
            excludedSheetsLabel,
            excludedSheetsTextBox,
            excludedSheetsHint,
        ]);

        layout.Controls.Add(outputLabel, 0, 0);
        layout.Controls.Add(outputDirectoryTextBox, 1, 0);
        layout.Controls.Add(browseOutputButton, 2, 0);
        layout.Controls.Add(startRowLabel, 0, 1);
        layout.Controls.Add(startRowInput, 1, 1);
        layout.Controls.Add(startRowHint, 2, 1);
        layout.Controls.Add(excludedSheetsLabel, 0, 2);
        layout.Controls.Add(excludedSheetsTextBox, 1, 2);
        layout.Controls.Add(excludedSheetsHint, 1, 3);
        AddOperationSettings(layout);
        group.Controls.Add(layout);
        return group;
    }

    private TableLayoutPanel CreateProgressSection()
    {
        TableLayoutPanel layout = new()
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 0, 12),
            RowCount = 2,
            TabIndex = 3,
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        statusLabel.AccessibleName = "처리 상태";
        statusLabel.AccessibleRole = AccessibleRole.StatusBar;
        statusLabel.AutoEllipsis = true;
        statusLabel.Dock = DockStyle.Fill;
        statusLabel.Margin = new Padding(0, 0, 0, 6);
        statusLabel.Text = "파일을 추가하면 시작할 수 있습니다.";
        statusLabel.UseMnemonic = false;

        progressBar.AccessibleName = "파일 처리 진행률";
        progressBar.Dock = DockStyle.Fill;
        progressBar.Maximum = 1;
        progressBar.Minimum = 0;
        progressBar.Value = 0;

        layout.Controls.Add(statusLabel, 0, 0);
        layout.Controls.Add(progressBar, 0, 1);
        return layout;
    }

    private FlowLayoutPanel CreateActionSection()
    {
        FlowLayoutPanel actions = new()
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            Margin = new Padding(0),
            TabIndex = 4,
            WrapContents = false,
        };

        ConfigureButton(convertButton, "값으로 변환(&C)", "선택한 파일의 수식을 마지막 저장 값으로 바꿉니다.");
        convertButton.AutoSize = false;
        convertButton.Size = new Size(130, 36);
        convertButton.TabIndex = 0;

        ConfigureButton(cancelButton, "취소(&X)", "진행 중인 작업을 안전하게 취소합니다.");
        cancelButton.AutoSize = false;
        cancelButton.Size = new Size(90, 36);
        cancelButton.Enabled = false;
        cancelButton.TabIndex = 1;

        ConfigureUpdateLink();

        actions.Controls.Add(convertButton);
        actions.Controls.Add(cancelButton);
        actions.Controls.Add(updateLink);
        return actions;
    }

    private void WireEvents()
    {
        addFilesButton.Click += AddFilesButton_Click;
        removeFilesButton.Click += RemoveFilesButton_Click;
        clearFilesButton.Click += ClearFilesButton_Click;
        browseOutputButton.Click += BrowseOutputButton_Click;
        convertButton.Click += ConvertButton_Click;
        cancelButton.Click += CancelButton_Click;
        valuesOperationButton.CheckedChanged += (_, _) => ApplyOperation();
        stylesOperationButton.CheckedChanged += (_, _) => ApplyOperation();
        extractButton.CheckedChanged += (_, _) => ApplyOperation();
        profileButton.CheckedChanged += (_, _) => ApplyOperation();
        outputDirectoryTextBox.TextChanged += (_, _) => UpdateActionState();
        fileListView.SelectedIndexChanged += (_, _) => UpdateActionState();
        fileListView.DragEnter += FileListView_DragEnter;
        fileListView.DragDrop += FileListView_DragDrop;
        fileListView.KeyDown += FileListView_KeyDown;
        fileListView.Resize += (_, _) => ResizeFileColumns();
        FormClosing += MainForm_FormClosing;
    }

    private static Label CreateFieldLabel(string text)
    {
        return new Label
        {
            Anchor = AnchorStyles.Left,
            AutoSize = true,
            AccessibleDescription = $"{text.Replace("&", string.Empty, StringComparison.Ordinal)} 입력란의 레이블",
            Margin = new Padding(0, 6, 0, 6),
            Text = text,
            TextAlign = ContentAlignment.MiddleLeft,
            UseMnemonic = true,
        };
    }

    private static void ConfigureButton(Button button, string text, string accessibleDescription)
    {
        button.AutoSize = true;
        button.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        button.Margin = new Padding(0, 0, 8, 0);
        button.Padding = new Padding(8, 3, 8, 3);
        button.Text = text;
        button.AccessibleName = text.Replace("&", string.Empty, StringComparison.Ordinal);
        button.AccessibleDescription = accessibleDescription;
        button.UseVisualStyleBackColor = true;
    }

    private void AddFilesButton_Click(object? sender, EventArgs e)
    {
        using OpenFileDialog dialog = new()
        {
            CheckFileExists = true,
            Filter = "Excel 통합 문서 (*.xlsx;*.xlsm;*.xlsb)|*.xlsx;*.xlsm;*.xlsb",
            Multiselect = true,
            RestoreDirectory = true,
            Title = "처리할 Excel 파일 선택",
        };

        string? initialDirectory = GetInitialDirectory();
        if (initialDirectory is not null)
        {
            dialog.InitialDirectory = initialDirectory;
        }

        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            AddWorkbooks(dialog.FileNames);
        }
    }

    private void RemoveFilesButton_Click(object? sender, EventArgs e)
    {
        string[] selectedPaths = fileListView.SelectedItems
            .Cast<ListViewItem>()
            .Select(item => (string)item.Tag!)
            .ToArray();

        if (selectedPaths.Length == 0)
        {
            return;
        }

        inputWorkbooks.Remove(selectedPaths);
        UpdateFileList();
        SetStatus($"{selectedPaths.Length:N0}개 파일을 목록에서 제거했습니다.");
    }

    private void ClearFilesButton_Click(object? sender, EventArgs e)
    {
        int removedCount = inputWorkbooks.Items.Count;
        if (removedCount == 0)
        {
            return;
        }

        inputWorkbooks.Clear();
        UpdateFileList();
        SetStatus("파일 목록을 비웠습니다.");
    }

    private void BrowseOutputButton_Click(object? sender, EventArgs e)
    {
        using FolderBrowserDialog dialog = new()
        {
            Description = "처리한 새 파일을 저장할 폴더를 선택하세요.",
            ShowNewFolderButton = true,
            UseDescriptionForTitle = true,
        };

        string? initialDirectory = GetInitialDirectory();
        if (initialDirectory is not null)
        {
            dialog.InitialDirectory = initialDirectory;
        }

        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            outputDirectoryTextBox.Text = dialog.SelectedPath;
        }
    }

    private async void ConvertButton_Click(object? sender, EventArgs e)
    {
        OperationText text = CurrentText;
        DesktopBatchRunner runner;
        string outputDirectory;
        int fileCount;
        try
        {
            (runner, outputDirectory, fileCount) = CreateRunner();
        }
        catch (Exception exception) when (
            exception is ArgumentException or NotSupportedException or PathTooLongException or
                SecurityException)
        {
            ShowRequestError(exception.Message);
            return;
        }

        DesktopConversionOutcome? outcome = await ProcessAsync(runner, fileCount, text);
        if (outcome is not null)
        {
            ShowBatchResult(outcome.Result, outcome.WasCanceled, outputDirectory, text);
        }
    }

    private async Task<DesktopConversionOutcome?> ProcessAsync(DesktopBatchRunner runner, int fileCount, OperationText text)
    {
        isProcessing = true;
        progressBar.Maximum = Math.Max(1, fileCount);
        progressBar.Value = 0;
        SetProcessingState(processing: true);
        SetStatus($"{text.Verb} 준비 중 · {fileCount:N0}개 파일");

        DesktopConversionOutcome outcome;
        try
        {
            Progress<WorkbookProgress> progress = new(value => UpdateProgress(value, text));
            outcome = await conversionController.RunAsync(runner, progress);
        }
        finally
        {
            isProcessing = false;
            SetProcessingState(processing: false);
        }

        if (closeAfterCancellation)
        {
            allowClose = true;
            BeginInvoke(new Action(Close));
            return null;
        }

        if (outcome.Failure is not null)
        {
            SetStatus($"{text.VerbObject} 시작하지 못했습니다. 출력 폴더와 파일 접근 권한을 확인하세요.");
            MessageBox.Show(
                this,
                $"{text.VerbObject} 시작하지 못했습니다.\n\n출력 폴더 경로와 파일 접근 권한을 확인한 뒤 다시 시도하세요.\n\n" +
                    LimitText(outcome.Failure.Message, 500),
                $"{text.Verb} 시작 실패",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return null;
        }

        return outcome;
    }

    private void CancelButton_Click(object? sender, EventArgs e)
    {
        RequestCancellation();
    }

    private void FileListView_DragEnter(object? sender, DragEventArgs e)
    {
        if (!isProcessing && TryGetDroppedFiles(e, out string[] files) &&
            files.Any(IsSupportedWorkbookPath))
        {
            e.Effect = DragDropEffects.Copy;
        }
        else
        {
            e.Effect = DragDropEffects.None;
        }
    }

    private void FileListView_DragDrop(object? sender, DragEventArgs e)
    {
        if (!isProcessing && TryGetDroppedFiles(e, out string[] files))
        {
            AddWorkbooks(files);
        }
    }

    private void FileListView_KeyDown(object? sender, KeyEventArgs e)
    {
        if (!isProcessing && e.KeyCode == Keys.Delete)
        {
            RemoveFilesButton_Click(sender, EventArgs.Empty);
            e.Handled = true;
            e.SuppressKeyPress = true;
        }
    }

    private void MainForm_FormClosing(object? sender, FormClosingEventArgs e)
    {
        if (allowClose || !isProcessing)
        {
            return;
        }

        // An update stops quickly when canceled, but exiting while it swaps
        // files could leave no executable, so the window closes once it ends.
        if (IsNonInteractiveCloseReason(e.CloseReason) && !IsUpdating)
        {
            allowClose = true;
            RequestCancellation();
            return;
        }

        if (IsUpdating && IsNonInteractiveCloseReason(e.CloseReason))
        {
            e.Cancel = true;
            closeAfterCancellation = true;
            RequestCancellation();
            return;
        }

        e.Cancel = true;
        if (closeAfterCancellation)
        {
            return;
        }

        DialogResult choice = MessageBox.Show(
            this,
            IsUpdating
                ? "업데이트를 취소한 뒤 창을 닫을까요?\n\n설치를 이미 시작했다면 마친 뒤 닫습니다. 그 전이면 현재 버전이 그대로 유지됩니다."
                : $"{CurrentText.VerbObject} 안전하게 취소한 뒤 창을 닫을까요?\n\n이미 완료된 파일은 그대로 유지되고, 처리 중인 임시 파일은 정리됩니다.",
            IsUpdating ? "업데이트 중" : $"{CurrentText.Verb} 중",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question,
            MessageBoxDefaultButton.Button2);

        if (choice == DialogResult.Yes)
        {
            closeAfterCancellation = true;
            RequestCancellation();
        }
    }

    internal static bool IsNonInteractiveCloseReason(CloseReason closeReason) =>
        closeReason is CloseReason.WindowsShutDown or CloseReason.TaskManagerClosing;

    private DesktopOperation SelectedOperation =>
        stylesOperationButton.Checked ? DesktopOperation.Styles :
        extractButton.Checked ? DesktopOperation.Extract :
        profileButton.Checked ? DesktopOperation.Profile : DesktopOperation.Values;

    private OperationText CurrentText => OperationText.For(SelectedOperation);

    private (DesktopBatchRunner Runner, string OutputDirectory, int FileCount) CreateRunner()
    {
        string outputDirectory = outputDirectoryTextBox.Text.Trim();
        if (SelectedOperation == DesktopOperation.Styles)
        {
            StyleCleanupRequest styles = new(inputWorkbooks.Items, outputDirectory);
            return (
                DesktopBatchJobs.CleanStyles(styles, StyleCleanupEngine.CleanAsync),
                styles.OutputDirectory,
                styles.InputPaths.Count);
        }

        if (SelectedOperation == DesktopOperation.Extract)
        {
            SheetExtractionRequest request = CreateExtraction(inputWorkbooks.Items, outputDirectory,
                wholeSheets.Lines, ranges.Lines, keepVba.Checked);
            return (DesktopBatchJobs.Extract(request), request.OutputDirectory, request.InputPaths.Count);
        }

        if (SelectedOperation == DesktopOperation.Profile)
        {
            ProfileRunRequest request = new(inputWorkbooks.Items, outputDirectory, profileName.Text.Trim())
            {
                KeepMetadata = keepMetadata.Checked,
            };
            return (DesktopBatchJobs.RunProfile(request), request.OutputDirectory, request.InputPaths.Count);
        }

        string[] patterns = excludedSheetsTextBox.Text.Split(
            [',', ';'],
            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        FormulaRemovalRequest values = new(
            inputWorkbooks.Items,
            outputDirectory,
            decimal.ToInt32(startRowInput.Value),
            patterns);
        return (
            DesktopBatchJobs.RemoveFormulas(values, FormulaRemovalEngine.ConvertAsync),
            values.OutputDirectory,
            values.InputPaths.Count);
    }

    // The scope settings (start row, excluded sheets) belong to formula removal only, so style
    // mode hides them rather than leaving inputs that would be silently ignored.
    private void ApplyOperation()
    {
        OperationText text = CurrentText;
        bool showScope = SelectedOperation == DesktopOperation.Values;
        titleLabel.Text = text.Title;
        explanationLabel.Text = text.Explanation;
        convertButton.Text = text.StartButton;
        convertButton.AccessibleName = text.StartButton.Replace("&", string.Empty, StringComparison.Ordinal);
        convertButton.AccessibleDescription = text.StartDescription;
        toolTip.SetToolTip(convertButton, text.StartDescription);
        settingsGroup.Text = SelectedOperation switch
        {
            DesktopOperation.Styles => "3. 저장 위치",
            DesktopOperation.Profile => "3. 저장 위치와 프로필",
            _ => "3. 저장 위치와 범위",
        };
        extractSettings.Visible = SelectedOperation == DesktopOperation.Extract;
        profileSettings.Visible = SelectedOperation == DesktopOperation.Profile;
        UpdateActionState();
        foreach (Control control in scopeControls)
        {
            control.Visible = showScope;
        }
    }

    internal void AddWorkbooks(IEnumerable<string> paths)
    {
        InputAdditionResult addition = inputWorkbooks.Add(paths);
        if (addition.AddedCount > 0 && string.IsNullOrWhiteSpace(outputDirectoryTextBox.Text))
        {
            outputDirectoryTextBox.Text = Path.GetDirectoryName(inputWorkbooks.Items[0]) ?? string.Empty;
        }

        if (addition.AddedCount > 0)
        {
            UpdateFileList();
        }

        List<string> statusParts = [$"{addition.AddedCount:N0}개 추가"];
        if (addition.DuplicateCount > 0)
        {
            statusParts.Add($"중복 {addition.DuplicateCount:N0}개 제외");
        }

        if (addition.RejectedCount > 0)
        {
            statusParts.Add($"지원하지 않거나 찾을 수 없는 파일 {addition.RejectedCount:N0}개 제외");
        }

        SetStatus(string.Join(" · ", statusParts));
    }

    private void UpdateFileList()
    {
        profileName.Items.Clear();
        profileName.Text = string.Empty;
        profileDetails.Clear();
        fileListView.BeginUpdate();
        try
        {
            fileListView.Items.Clear();
            foreach (string path in inputWorkbooks.Items)
            {
                ListViewItem item = new(Path.GetFileName(path))
                {
                    Tag = path,
                    ToolTipText = path,
                };
                item.SubItems.Add(Path.GetDirectoryName(path) ?? string.Empty);
                fileListView.Items.Add(item);
            }
        }
        finally
        {
            fileListView.EndUpdate();
        }

        fileCountLabel.Text = $"{inputWorkbooks.Items.Count:N0}개 파일";
        ResizeFileColumns();
        UpdateActionState();
    }

    private void ResizeFileColumns()
    {
        if (fileListView.Columns.Count != 2 || fileListView.ClientSize.Width <= 0)
        {
            return;
        }

        int availableWidth = Math.Max(
            320,
            fileListView.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 24);
        int nameWidth = Math.Clamp((int)(availableWidth * 0.38), 180, 320);
        fileListView.Columns[0].Width = nameWidth;
        fileListView.Columns[1].Width = Math.Max(140, availableWidth - nameWidth);
    }

    private void SetProcessingState(bool processing)
    {
        valuesOperationButton.Enabled = !processing;
        stylesOperationButton.Enabled = !processing;
        extractButton.Enabled = !processing;
        profileButton.Enabled = !processing;
        settingsGroup.Enabled = !processing;
        addFilesButton.Enabled = !processing;
        fileListView.Enabled = !processing;
        outputDirectoryTextBox.Enabled = !processing;
        browseOutputButton.Enabled = !processing;
        startRowInput.Enabled = !processing;
        excludedSheetsTextBox.Enabled = !processing;
        cancelButton.Enabled = processing;
        updateLink.Enabled = !processing;
        UpdateActionState();
    }

    private void UpdateActionState()
    {
        bool canMutateFiles = !isProcessing;
        removeFilesButton.Enabled = canMutateFiles && fileListView.SelectedItems.Count > 0;
        clearFilesButton.Enabled = canMutateFiles && inputWorkbooks.Items.Count > 0;
        listProfiles.Enabled = canMutateFiles && inputWorkbooks.Items.Count > 0;
        convertButton.Enabled = canMutateFiles && inputWorkbooks.Items.Count > 0 &&
            !string.IsNullOrWhiteSpace(outputDirectoryTextBox.Text) &&
            (SelectedOperation != DesktopOperation.Profile || !string.IsNullOrWhiteSpace(profileName.Text)) &&
            (SelectedOperation != DesktopOperation.Extract ||
                !string.IsNullOrWhiteSpace(wholeSheets.Text) || !string.IsNullOrWhiteSpace(ranges.Text));
    }

    private void UpdateProgress(WorkbookProgress progress, OperationText text)
    {
        progressBar.Maximum = Math.Max(1, progress.TotalFiles);
        progressBar.Value = Math.Clamp(progress.CompletedFiles, 0, progressBar.Maximum);

        string fileName = Path.GetFileName(progress.InputPath);
        switch (progress.Stage)
        {
            case WorkbookStage.StartingFile:
                SetStatus($"{text.Verb} 중 · {progress.CompletedFiles + 1:N0}/{progress.TotalFiles:N0} · {fileName}");
                break;
            case WorkbookStage.ProcessingWorksheet:
                SetStatus($"{text.Verb} 중 · {progress.CompletedFiles + 1:N0}/{progress.TotalFiles:N0} · {fileName} · {progress.WorksheetName}");
                break;
            case WorkbookStage.CompletedFile:
                SetStatus($"{progress.CompletedFiles:N0}/{progress.TotalFiles:N0}개 파일 처리 완료");
                break;
        }
    }

    private void ShowBatchResult(
        DesktopBatchResult result,
        bool canceled,
        string outputDirectory,
        OperationText text)
    {
        progressBar.Value = Math.Clamp(result.Files.Count, 0, progressBar.Maximum);

        bool hasWarnings = result.Files.Any(file => file.Warnings.Count > 0);
        string caption;
        MessageBoxIcon icon;
        if (canceled)
        {
            caption = $"{text.Verb} 취소됨";
            icon = MessageBoxIcon.Information;
            SetStatus($"취소됨 · 완료된 출력 {result.SucceededCount:N0}개");
        }
        else if (result.FailedCount > 0 || hasWarnings)
        {
            caption = $"{text.Verb} 결과 확인";
            icon = MessageBoxIcon.Warning;
            SetStatus($"완료 · 성공 {result.SucceededCount:N0}개 · 실패 {result.FailedCount:N0}개");
        }
        else
        {
            caption = $"{text.Verb} 완료";
            icon = MessageBoxIcon.Information;
            SetStatus($"완료 · {result.SucceededCount:N0}개 새 파일 저장");
        }

        MessageBox.Show(
            this,
            BatchSummaryFormatter.Format(
                result,
                canceled,
                outputDirectory,
                MaximumSummaryDetails),
            caption,
            MessageBoxButtons.OK,
            icon);
    }

    private void RequestCancellation()
    {
        if (RequestUpdateCancellation() || !isProcessing || !conversionController.RequestCancellation())
        {
            return;
        }

        cancelButton.Enabled = false;
        SetStatus("취소 요청됨 · 처리 중인 임시 파일을 안전하게 정리하고 있습니다...");
    }

    private void ShowRequestError(string technicalMessage)
    {
        SetStatus("작업 설정과 출력 폴더를 확인하세요.");
        MessageBox.Show(
            this,
            "작업 설정과 출력 폴더를 확인하세요.\n\n" +
                LimitText(technicalMessage, 500),
            "설정 확인",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning);
    }

    private void SetStatus(string text)
    {
        statusLabel.Text = text;
        statusLabel.AccessibleDescription = text;
    }

    private string? GetInitialDirectory()
    {
        string outputDirectory = outputDirectoryTextBox.Text.Trim();
        if (Directory.Exists(outputDirectory))
        {
            return outputDirectory;
        }

        if (inputWorkbooks.Items.Count > 0)
        {
            string? inputDirectory = Path.GetDirectoryName(inputWorkbooks.Items[0]);
            if (Directory.Exists(inputDirectory))
            {
                return inputDirectory;
            }
        }

        return null;
    }

    private static bool TryGetDroppedFiles(DragEventArgs e, out string[] files)
    {
        files = [];
        if (e.Data?.GetDataPresent(DataFormats.FileDrop) != true ||
            e.Data.GetData(DataFormats.FileDrop) is not string[] droppedFiles)
        {
            return false;
        }

        files = droppedFiles;
        return true;
    }

    private static bool IsSupportedWorkbookPath(string path)
    {
        string extension = Path.GetExtension(path);
        return File.Exists(path) &&
            (extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ||
                extension.Equals(".xlsm", StringComparison.OrdinalIgnoreCase) ||
                extension.Equals(".xlsb", StringComparison.OrdinalIgnoreCase));
    }

    private static string LimitText(string text, int maximumLength)
    {
        return text.Length <= maximumLength ? text : text[..maximumLength] + "…";
    }
}

/// <summary>Wording that depends on the selected operation.</summary>
internal sealed record OperationText(
    string Verb,
    string VerbObject,
    string Title,
    string Explanation,
    string StartButton,
    string StartDescription)
{
    private static readonly OperationText Values = new(
        "변환",
        "변환을",
        "수식을 마지막 저장 값으로 바꾸기",
        "원본 파일은 변경하지 않습니다. Excel이 마지막으로 저장한 계산값만 사용하며, 이 앱에서 수식을 다시 계산하지 않습니다.",
        "값으로 변환(&C)",
        "선택한 파일의 수식을 마지막 저장 값으로 바꿉니다.");

    private static readonly OperationText Styles = new(
        "정리",
        "정리를",
        "사용하지 않는 스타일 정리",
        "원본 파일은 변경하지 않습니다. 쓰지 않는 셀 스타일과 셀 서식을 지우고 같은 서식을 합치며, 셀 모양은 그대로입니다.",
        "정리 시작(&C)",
        "선택한 파일에서 사용하지 않는 스타일과 셀 서식을 정리합니다.");

    public static OperationText For(DesktopOperation operation) =>
        operation switch
        {
            DesktopOperation.Values => Values,
            DesktopOperation.Styles => Styles,
            DesktopOperation.Extract => new("추출", "추출을", "필요한 시트와 셀 범위만 남기기",
                "남기지 않은 셀을 참조하는 수식은 저장된 값으로 바뀝니다. 기본적으로 VBA 프로젝트를 제거합니다.",
                "추출 시작(&C)", "선택한 시트와 범위를 새 파일에 저장합니다."),
            DesktopOperation.Profile => new("실행", "실행을", "통합 문서의 프로필 실행",
                "각 파일의 _xlclean 시트에서 같은 이름의 규칙을 찾아 적용합니다. 기본적으로 문서 메타데이터를 제거합니다.",
                "프로필 실행(&C)", "각 파일에 지정한 프로필을 적용합니다."),
            _ => throw new ArgumentOutOfRangeException(nameof(operation)),
        };
}
