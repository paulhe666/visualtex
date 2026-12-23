using VisualTeX.WindowsOffice.VstoShared;
using Task = System.Threading.Tasks.Task;

namespace VisualTeX.WordVsto;

public sealed partial class ThisAddIn
{
    public void OnResetFormulaScaleSelection(object control) =>
        _ = ResetFormulaScaleAsync(wholeDocument: false);

    public void OnResetFormulaScaleDocument(object control) =>
        _ = ResetFormulaScaleAsync(wholeDocument: true);

    private async Task ResetFormulaScaleAsync(bool wholeDocument)
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var lifetime = _lifetime;
        if (dispatcher is null
            || service is null
            || lifetime is null
            || lifetime.IsCancellationRequested)
            return;

        if (!await _operationGate.WaitAsync(
                TimeSpan.FromSeconds(2),
                lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T(
                "VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Please try again shortly."));
            return;
        }

        WordOperationProgress? progress = null;
        var title = T("VisualTeX 恢复公式原始比例", "VisualTeX Reset Equation Proportions");
        try
        {
            SetStatus(wholeDocument
                ? T("正在检查全文公式比例…", "Scanning document equation proportions…")
                : T("正在检查所选公式比例…", "Checking selected equation proportions…"));
            progress = await dispatcher.InvokeAsync(() => BeginOperationProgress(
                    title,
                    service,
                    wholeDocument
                        ? T("正在扫描全文公式…", "Scanning equations in document…")
                        : T("正在读取所选公式…", "Reading selected equations…")))
                .ConfigureAwait(false);

            var report = await dispatcher.InvokeAsync(() => service.ScanFormulaScaleResets(wholeDocument))
                .ConfigureAwait(false);

            progress.Dispose();
            progress = null;

            var skipped = report.UnreadableCount + report.UnrenderableCount;
            var skippedNote = skipped == 0
                ? string.Empty
                : T(
                    $"\r\n\r\n另有 {skipped} 个公式无法读取或无法排版，保持不变。",
                    $"\r\n\r\n{skipped} equation(s) could not be read or rendered and will stay unchanged.");

            if (report.TotalChecked == 0)
            {
                var empty = wholeDocument
                    ? T("当前文档中没有找到可检查的 MathType 或 VisualTeX OLE 公式。",
                        "No MathType or VisualTeX OLE equations were found in the current document.")
                    : report.HasScopeRange
                        ? T("所选范围中没有找到可还原比例的 MathType 或 VisualTeX OLE 公式。",
                            "No MathType or VisualTeX OLE equations were found in the selected range.")
                        : T("请先选中要还原原始比例的公式，或把光标置于公式旁。",
                            "Select the equation(s) to reset, or place the cursor beside an equation.");
                SetStatus(empty);
                if (wholeDocument)
                {
                    await dispatcher.InvokeAsync(() =>
                    {
                        _ = AutomationMessageBox.Show(
                            empty,
                            title,
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Information);
                        return 0;
                    }).ConfigureAwait(false);
                }
                return;
            }

            if (report.StretchedCount == 0)
            {
                var allGood = wholeDocument
                    ? T($"扫描完成。已检查 {report.TotalChecked} 个公式，均已是 100% 原始比例，无需还原。",
                        $"Scan complete. Checked {report.TotalChecked} equation(s); all are already at 100% native proportions.")
                    : T($"已检查所选 {report.TotalChecked} 个公式，均已是 100% 原始比例，无需还原。",
                        $"Checked {report.TotalChecked} selected equation(s); all are already at 100% native proportions.");
                SetStatus(allGood);
                if (wholeDocument)
                {
                    await dispatcher.InvokeAsync(() =>
                    {
                        _ = AutomationMessageBox.Show(
                            allGood + skippedNote,
                            title,
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Information);
                        return 0;
                    }).ConfigureAwait(false);
                }
                return;
            }

            if (wholeDocument)
            {
                var confirmed = await dispatcher.InvokeAsync(() =>
                    AutomationMessageBox.Show(
                        T(
                            $"扫描完成（共检查 {report.TotalChecked} 个公式），发现 {report.StretchedCount} 个被手动拉伸或缩放变形的公式。\r\n\r\n"
                            + "将把这些公式还原为 100% 原始排版比例并重新对齐基线，公式内容、字号、编号和交叉引用保持不变；可撤销。"
                            + skippedNote + "\r\n\r\n是否继续？",
                            $"Scan complete ({report.TotalChecked} equation(s) checked): {report.StretchedCount} equation(s) have stretched or non-native proportions.\r\n\r\n"
                            + "These equations will be restored to 100% native proportions with realigned baselines. Equation content, font size, numbering and cross-references stay unchanged, and changes can be undone."
                            + skippedNote + "\r\n\r\nContinue?"),
                        title,
                        System.Windows.Forms.MessageBoxButtons.YesNo,
                        System.Windows.Forms.MessageBoxIcon.Question,
                        System.Windows.Forms.MessageBoxDefaultButton.Button2)
                    == System.Windows.Forms.DialogResult.Yes).ConfigureAwait(false);
                if (!confirmed)
                {
                    SetStatus(T("已取消恢复原始比例，Word 文档未修改。",
                        "Proportion reset cancelled; the Word document was not changed."));
                    return;
                }
            }

            SetStatus(T("正在还原公式原始比例…", "Restoring equation proportions…"));
            progress = await dispatcher.InvokeAsync(() => BeginOperationProgress(
                    title,
                    service,
                    T("正在还原为原始比例…", "Restoring original proportions…")))
                .ConfigureAwait(false);

            BeginFormulaFormatMutation();
            WordFormulaScaleResetResult result;
            try
            {
                result = await dispatcher.InvokeAsync(() => service.ApplyFormulaScaleResets(report))
                    .ConfigureAwait(false);
            }
            finally { EndFormulaFormatMutation(); }

            progress.Dispose();
            progress = null;

            var status = result.Failures.Count == 0
                ? T(
                    $"已将 {result.Restored} 个公式还原为 100% 原始比例（共检查 {report.TotalChecked} 个），公式内容、字号与编号未修改。",
                    $"Restored {result.Restored} equation(s) to 100% native proportions ({report.TotalChecked} checked); content, font size and numbering were unchanged.")
                : T(
                    $"已将 {result.Restored} 个公式还原为原始比例，{result.Failures.Count} 个失败：{result.Failures[0]}",
                    $"Restored {result.Restored} equation(s); {result.Failures.Count} failed: {result.Failures[0]}");
            SetStatus(status);

            if (result.Failures.Count > 0)
            {
                await dispatcher.InvokeAsync(() =>
                {
                    _ = AutomationMessageBox.Show(
                        status,
                        title,
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return 0;
                }).ConfigureAwait(false);
            }
        }
        catch (OperationCanceledException)
        {
            SetStatus(T("恢复公式原始比例已取消。", "Equation proportion reset was cancelled."));
        }
        catch (Exception error)
        {
            progress?.Dispose();
            progress = null;
            SetStatus(OfficePluginLanguage.FormatOperationError(
                error,
                "恢复公式原始比例失败",
                "Failed to reset equation proportions"));
            await ShowWordOperationErrorAsync(dispatcher, title, error).ConfigureAwait(false);
        }
        finally
        {
            progress?.Dispose();
            _operationGate.Release();
            InvalidateFormulaFontControls();
            InvalidateFormulaKindFontSizeControls();
        }
    }
}
