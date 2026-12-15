namespace XlClean.App.Tests;

using System.Windows.Forms;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.App;
using XlClean.Core;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;

[TestClass]
public sealed class MainFormContractTests
{
    [TestMethod]
    [DataRow(CloseReason.WindowsShutDown, true)]
    [DataRow(CloseReason.ApplicationExitCall, false)]
    public void CloseReasonControlsWhetherPromptingIsAllowed(
        CloseReason closeReason,
        bool expected)
    {
        Assert.AreEqual(expected, MainForm.IsNonInteractiveCloseReason(closeReason));
    }

    [STATestMethod]
    public void FormDefinesDefaultAndCancellationActions()
    {
        using MainForm form = new();

        Assert.IsNotNull(form.AcceptButton);
        Assert.IsNotNull(form.CancelButton);
    }

    [STATestMethod]
    public void OperationSelectorSwitchesTheStartAction()
    {
        using MainForm form = new();
        Button start = (Button)form.AcceptButton!;
        RadioButton values = Find<RadioButton>(form, "수식을 값으로 바꾸기(&V)");
        RadioButton styles = Find<RadioButton>(form, "스타일 정리(&T)");

        Assert.IsTrue(values.Checked);
        Assert.AreEqual("값으로 변환(&C)", start.Text);
        Assert.AreEqual("3. 저장 위치와 범위", Find<GroupBox>(form, "3. 저장 위치와 범위").Text);

        styles.Checked = true;

        Assert.IsFalse(values.Checked);
        Assert.AreEqual("정리 시작(&C)", start.Text);
        Find<GroupBox>(form, "3. 저장 위치");
    }

    [STATestMethod]
    public void UpdateOfferIsEmptyUntilACheckFindsANewerRelease()
    {
        using MainForm form = new();

        LinkLabel updateLink = Descendants(form).OfType<LinkLabel>().Single();

        // Visible reads false for any control of a form not yet shown, so the
        // empty text is what proves no offer was made.
        Assert.AreEqual(string.Empty, updateLink.Text);
    }

    [STATestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void AccessKeysAreUniqueInEitherOperation(bool styles)
    {
        using MainForm form = new();
        Find<RadioButton>(form, styles ? "스타일 정리(&T)" : "수식을 값으로 바꾸기(&V)").Checked = true;

        char[] keys = Descendants(form)
            .Select(control => control.Text)
            .Select(text => text.IndexOf('&', StringComparison.Ordinal) is int index and >= 0 &&
                index + 1 < text.Length
                ? char.ToUpperInvariant(text[index + 1])
                : '\0')
            .Where(key => key != '\0')
            .ToArray();

        Assert.HasCount(keys.Distinct().Count(), keys);
    }

    [TestMethod]
    public void ExtractionKeepsLiteralNamesAndValidatesRanges()
    {
        SheetExtractionRequest request = MainForm.CreateExtraction(["book.xlsx"], ".",
            ["A, B", "", "Data!A1"], ["Sales!Q1!A:C", " "], true);

        Assert.IsTrue(request.SheetNames.SequenceEqual(["A, B", "Data!A1", "Sales!Q1"]));
        Assert.AreEqual(CellArea.Parse("A:C"), request.KeptRanges["Sales!Q1"]);
        Assert.IsTrue(request.KeepVbaProject);
        Assert.ThrowsExactly<ArgumentException>(() => MainForm.CreateExtraction(["a"], ".", ["X"], ["x!A1"], false));
        Assert.ThrowsExactly<ArgumentException>(() => MainForm.CreateExtraction(["a"], ".", [], ["x!A0"], false));
    }

    [STATestMethod]
    public void ProfilePickerShowsEachFilesRulesAndPreservesSelectionOnRejectedInput()
    {
        using MainForm form = new();
        Button start = (Button)form.AcceptButton!;
        Find<RadioButton>(form, "시트 추출(&H)").Checked = true;
        Assert.AreEqual("추출 시작(&C)", start.Text);
        Find<RadioButton>(form, "프로필 실행(&P)").Checked = true;
        Assert.AreEqual("프로필 실행(&C)", start.Text);
        Assert.IsTrue(Descendants(form).OfType<CheckBox>().All(box => !box.Checked));

        CleaningProfile first = new("client", new(["Sales"], [], false), null, false);
        CleaningProfile second = new("CLIENT", new([], [new("Data", CellArea.Parse("A1"))], true), null, true);
        form.ShowProfiles([
            new("a.xlsx", null, WorkbookFailureKind.None, null, [first], []),
            new("b.xlsx", null, WorkbookFailureKind.None, null, [second], []),
            new("c.xlsx", null, WorkbookFailureKind.InvalidWorkbook, "invalid rules", null, []),
        ]);
        ComboBox picker = Descendants(form).OfType<ComboBox>().Single();
        Assert.AreEqual(1, picker.Items.Count);
        picker.SelectedIndex = 0;
        form.AddWorkbooks(["rejected.txt"]);
        Assert.AreEqual("client", picker.Text);
        string preview = Descendants(form).OfType<TextBox>().Single(box => box.ReadOnly).Text;
        StringAssert.Contains(preview, "Sales");
        StringAssert.Contains(preview, "[Data]!A1");
        StringAssert.Contains(preview, "invalid rules");
    }

    private static T Find<T>(Control root, string text)
        where T : Control =>
        Descendants(root).OfType<T>().SingleOrDefault(control => control.Text == text) ??
            throw new AssertFailedException($"No {typeof(T).Name} with text '{text}'.");

    private static IEnumerable<Control> Descendants(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (Control descendant in Descendants(child))
            {
                yield return descendant;
            }
        }
    }
}
