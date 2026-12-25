using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using VisualTeX.WindowsOffice.Contracts;
using VisualTeX.WindowsOffice.VstoShared;
using Range = Microsoft.Office.Interop.Word.Range;
using static VisualTeX.WordVsto.WordFormulaOle;
using static VisualTeX.WordVsto.WordInlineOlePosition;
using static VisualTeX.WordVsto.WordMathTypeDisplayLayout;
using static VisualTeX.WordVsto.WordMathTypePresentation;

namespace VisualTeX.WordVsto;

internal sealed class VisualTeXScaleResetTarget
{
    internal WordFormulaHostDescriptor Host { get; set; } = null!;
    internal float SemanticFontSizePt { get; set; }
}

internal sealed class MathTypeScaleResetTarget
{
    internal int Start { get; set; }
    internal int End { get; set; }
    internal string SourceCompoundHash { get; set; } = string.Empty;
    internal byte[] PreviewWmf { get; set; } = Array.Empty<byte>();
    internal float NativeWidthPt { get; set; }
    internal float NativeHeightPt { get; set; }
    internal int? NativeWordPosition { get; set; }
}

internal sealed class WordFormulaScaleResetReport
{
    internal string DocumentId { get; set; } = string.Empty;
    internal bool HasScopeRange { get; set; }
    internal int TotalChecked { get; set; }
    internal int UnreadableCount { get; set; }
    internal int UnrenderableCount { get; set; }
    internal List<VisualTeXScaleResetTarget> VisualTeXTargets { get; } = new();
    internal List<MathTypeScaleResetTarget> MathTypeTargets { get; } = new();
    internal int StretchedCount => VisualTeXTargets.Count + MathTypeTargets.Count;
}

internal sealed class WordFormulaScaleResetResult
{
    internal int Restored { get; set; }
    internal List<string> Failures { get; } = new();
}

// Detects and restores manually stretched or scaled MathType and VisualTeX OLE equations back to
// 100% native proportions with realigned baselines, without modifying formula content, font size,
// numbering or cross-references.
internal sealed partial class WordFormulaService
{
    internal WordFormulaScaleResetReport ScanFormulaScaleResets(bool wholeDocument)
    {
        var report = new WordFormulaScaleResetReport();
        Document? document = null;
        Selection? selection = null;
        Range? selectionRange = null;
        Range? scopeRange = null;

        try
        {
            document = _application.ActiveDocument
                ?? throw new InvalidOperationException(OfficePluginLanguage.Text(
                    "没有打开的 Word 文档。", "No Word document is open."));
            EnsureWritable(document);
            report.DocumentId = DocumentIdentity(document);

            if (!wholeDocument)
            {
                selection = _application.Selection;
                selectionRange = selection.Range;
                scopeRange = ResolveSelectionOrCaretFormulaRange(selectionRange);
                if (scopeRange is null) return report;
            }
            report.HasScopeRange = true;

            ReportOperationProgress(
                OfficePluginLanguage.Text("正在扫描公式…", "Scanning equations…"),
                0, 0);

            var index = wholeDocument
                ? WordFormulaHostResolver.CaptureDocumentIndex(document)
                : WordFormulaHostResolver.CaptureScopeIndex(document, scopeRange!);

            var visualTeXHosts = index.VisualTeX
                .OrderByDescending(host => host.Range.Start)
                .ToList();

            var mathTypeHosts = wholeDocument
                ? (index.HasForeignOle
                    ? WordMathTypeHostAdapter.CaptureLayoutIndex(document)
                        .OrderByDescending(host => host.Range.Start)
                        .ToList()
                    : new List<WordFormulaHostDescriptor>())
                : WordMathTypeHostAdapter.CaptureLayoutIndex(scopeRange!)
                    .OrderByDescending(host => host.Range.Start)
                    .ToList();

            report.TotalChecked = visualTeXHosts.Count + mathTypeHosts.Count;
            if (report.TotalChecked == 0) return report;

            // 1. Scan VisualTeX OLE objects for stretching against their authoritative rendered size.
            foreach (var host in visualTeXHosts)
            {
                InspectVisualTeXScaleTarget(document, host, report);
            }

            // 2. Scan MathType OLE objects against their true 100% native rendered dimensions.
            if (mathTypeHosts.Count > 0)
            {
                ScanMathTypeScaleTargets(document, mathTypeHosts, report);
            }

            return report;
        }
        finally
        {
            Release(scopeRange);
            Release(selectionRange);
            Release(selection);
            Release(document);
        }
    }

    internal WordFormulaScaleResetResult ApplyFormulaScaleResets(WordFormulaScaleResetReport report)
    {
        if (report is null) throw new ArgumentNullException(nameof(report));
        var result = new WordFormulaScaleResetResult();
        if (report.StretchedCount == 0) return result;

        Document? document = null;
        Selection? selection = null;
        var savedSelectionStart = -1;
        var savedSelectionEnd = -1;
        try
        {
            document = _application.ActiveDocument
                ?? throw new InvalidOperationException(OfficePluginLanguage.Text(
                    "没有打开的 Word 文档。", "No Word document is open."));
            EnsureWritable(document);
            EnsureSourceDocument(document, report.DocumentId);

            selection = _application.Selection;
            try
            {
                savedSelectionStart = selection.Start;
                savedSelectionEnd = selection.End;
            }
            catch (COMException ignored) { IgnoredErrors.Ignore(ignored); }

            // 1. Restore stretched VisualTeX OLE objects in one Undo transaction (descending order).
            if (report.VisualTeXTargets.Count > 0)
            {
                ReportOperationProgress(
                    OfficePluginLanguage.Text("正在还原 VisualTeX 公式比例…", "Restoring VisualTeX equation proportions…"),
                    0, report.VisualTeXTargets.Count);
                WordFormulaMutationTransaction.Execute(
                    _application,
                    document,
                    "VisualTeX Reset Formula Proportions",
                    () =>
                    {
                        var processed = 0;
                        foreach (var target in report.VisualTeXTargets.OrderByDescending(item => item.Host.Range.Start))
                        {
                            try
                            {
                                _ = WordVisualTeXHostWriter.UpdateFontSize(
                                    document,
                                    target.Host,
                                    target.SemanticFontSizePt);
                                result.Restored++;
                            }
                            catch (Exception error)
                            {
                                result.Failures.Add(error.Message);
                            }
                            processed++;
                            if (processed % 10 == 0)
                                ReportOperationProgress(
                                    OfficePluginLanguage.Text("正在还原 VisualTeX 公式比例…", "Restoring VisualTeX equation proportions…"),
                                    processed, report.VisualTeXTargets.Count);
                        }
                        return result.Restored;
                    });
            }

            // 2. Restore stretched MathType OLE objects in descending document order.
            var mathTypeTargets = report.MathTypeTargets
                .OrderByDescending(item => item.Start)
                .ToList();
            for (var index = 0; index < mathTypeTargets.Count; index++)
            {
                ReportOperationProgress(
                    OfficePluginLanguage.Text("正在还原 MathType 公式比例…", "Restoring MathType equation proportions…"),
                    index, mathTypeTargets.Count);
                try
                {
                    ApplyMathTypeScaleReset(document, report.DocumentId, mathTypeTargets[index]);
                    result.Restored++;
                }
                catch (Exception error)
                {
                    result.Failures.Add(error.Message);
                }
            }

            if (savedSelectionStart >= 0 && savedSelectionEnd >= savedSelectionStart)
            {
                Range? content = null;
                try
                {
                    content = document.Content;
                    var docEnd = content.End;
                    var start = Math.Min(savedSelectionStart, Math.Max(0, docEnd - 1));
                    var end = Math.Min(savedSelectionEnd, Math.Max(0, docEnd - 1));
                    selection.SetRange(start, end);
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                finally { Release(content); }
            }

            return result;
        }
        finally
        {
            Release(selection);
            Release(document);
        }
    }

    private static Range? ResolveSelectionOrCaretFormulaRange(Range selectionRange)
    {
        if (selectionRange.Start < selectionRange.End)
            return selectionRange.Duplicate;

        // Collapsed caret: probe the immediately adjacent character range for a single OLE formula.
        Range? probe = null;
        InlineShapes? shapes = null;
        try
        {
            probe = selectionRange.Duplicate;
            try { probe.MoveStart(WdUnits.wdCharacter, -2); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { probe.MoveEnd(WdUnits.wdCharacter, 2); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            shapes = probe.InlineShapes;
            for (var index = 1; index <= shapes.Count; index++)
            {
                InlineShape? candidate = null;
                Range? candidateRange = null;
                try
                {
                    candidate = shapes[index];
                    if (!WordFormulaMetadataReader.IsNativeOle(candidate)
                        && !MathTypeOleInterop.IsMathTypeOle(candidate))
                        continue;
                    candidateRange = candidate.Range.Duplicate;
                    if (candidateRange.Start <= selectionRange.Start
                        && selectionRange.Start <= candidateRange.End)
                    {
                        var found = candidateRange;
                        candidateRange = null;
                        return found;
                    }
                }
                finally
                {
                    Release(candidateRange);
                    Release(candidate);
                }
            }
            return null;
        }
        catch (COMException)
        {
            return null;
        }
        finally
        {
            Release(shapes);
            Release(probe);
        }
    }

    private static void InspectVisualTeXScaleTarget(
        Document document,
        WordFormulaHostDescriptor host,
        WordFormulaScaleResetReport report)
    {
        Range? range = null;
        InlineShapes? shapes = null;
        InlineShape? shape = null;
        try
        {
            range = WordFormulaHostSemanticReader.CreateRange(document, host.Range);
            shapes = range.InlineShapes;
            for (var index = 1; index <= shapes.Count; index++)
            {
                var candidate = shapes[index];
                if (WordFormulaMetadataReader.IsNativeOle(candidate))
                {
                    shape = candidate;
                    break;
                }
                Release(candidate);
            }
            if (shape is null)
            {
                report.UnreadableCount++;
                return;
            }

            var embedded = WordFormulaMetadataReader.TryReadEmbeddedNativeOle(shape);
            var cached = WordFormulaMetadataReader.TryReadCachedPreview(shape);
            var effectiveMeta = embedded is not null
                ? FormulaFontSize.WithDeferredFontSize(embedded, cached)
                : cached;
            if (effectiveMeta is null)
            {
                report.UnreadableCount++;
                return;
            }

            var semanticSize = FormulaFontSize.ResolveSemanticFontSize(effectiveMeta);
            var expected = FormulaFontSize.OleSizeAt(effectiveMeta, semanticSize);
            if (Math.Abs(shape.Width - expected.Width) > DisplayedVsOriginalScaleTolerancePt
                || Math.Abs(shape.Height - expected.Height) > DisplayedVsOriginalScaleTolerancePt)
            {
                report.VisualTeXTargets.Add(new VisualTeXScaleResetTarget
                {
                    Host = host,
                    SemanticFontSizePt = semanticSize,
                });
            }
        }
        catch (Exception error) when (error is InvalidDataException or OverflowException or COMException)
        {
            report.UnreadableCount++;
        }
        finally
        {
            Release(shape);
            Release(shapes);
            Release(range);
        }
    }

    private sealed class MathTypeScaleScanCandidate
    {
        internal int Start { get; set; }
        internal int End { get; set; }
        internal string CompoundHash { get; set; } = string.Empty;
        internal byte[] Mtef { get; set; } = Array.Empty<byte>();
        internal byte[] SourcePreviewWmf { get; set; } = Array.Empty<byte>();
        internal float WidthPt { get; set; }
        internal float HeightPt { get; set; }
        internal float OriginalWidthPt { get; set; }
        internal float OriginalHeightPt { get; set; }
    }

    private void ScanMathTypeScaleTargets(
        Document document,
        IReadOnlyList<WordFormulaHostDescriptor> mathTypeHosts,
        WordFormulaScaleResetReport report)
    {
        var candidates = new List<MathTypeScaleScanCandidate>();
        for (var index = 0; index < mathTypeHosts.Count; index++)
        {
            if (index % 10 == 0)
                ReportOperationProgress(
                    OfficePluginLanguage.Text("正在读取 MathType 公式…", "Reading MathType equations…"),
                    index, mathTypeHosts.Count);

            var host = mathTypeHosts[index];
            InlineShape? shape = null;
            try
            {
                shape = ResolveMathTypeShapeAtRange(document, host.Range.Start, host.Range.End);
                if (shape is null)
                {
                    report.UnreadableCount++;
                    continue;
                }

                var fragment = MathTypeWordOpenXml.Read(shape);
                var native = MathTypeOleStorage.ReadEquationNative(fragment.CompoundFile);
                var mtef = MathTypeMtefCodec.ExtractNativeMtef(native);

                candidates.Add(new MathTypeScaleScanCandidate
                {
                    Start = host.Range.Start,
                    End = host.Range.End,
                    CompoundHash = Sha256(fragment.CompoundFile),
                    Mtef = mtef,
                    SourcePreviewWmf = fragment.PreviewWmf,
                    WidthPt = fragment.WidthPt,
                    HeightPt = fragment.HeightPt,
                    OriginalWidthPt = fragment.OriginalWidthPt,
                    OriginalHeightPt = fragment.OriginalHeightPt,
                });
            }
            catch (Exception error) when (MathTypeOleInterop.IsBlankEquationError(error))
            {
                report.UnreadableCount++;
            }
            catch (Exception error) when (error is InvalidDataException or OverflowException or COMException)
            {
                report.UnreadableCount++;
            }
            finally { Release(shape); }
        }

        if (candidates.Count == 0) return;

        // Offline fallback when NativeRender is unavailable: compare displayed VML size against dxaOrig/dyaOrig.
        if (!MathTypeNativePreviewRenderer.IsAvailable)
        {
            foreach (var candidate in candidates)
            {
                if (candidate.OriginalWidthPt > 0
                    && candidate.OriginalHeightPt > 0
                    && IsEquationGeometryStretched(
                        candidate.WidthPt,
                        candidate.HeightPt,
                        candidate.OriginalWidthPt,
                        candidate.OriginalHeightPt,
                        candidate.OriginalWidthPt,
                        candidate.OriginalHeightPt))
                {
                    report.MathTypeTargets.Add(new MathTypeScaleResetTarget
                    {
                        Start = candidate.Start,
                        End = candidate.End,
                        SourceCompoundHash = candidate.CompoundHash,
                        PreviewWmf = candidate.SourcePreviewWmf,
                        NativeWidthPt = candidate.OriginalWidthPt,
                        NativeHeightPt = candidate.OriginalHeightPt,
                        NativeWordPosition = null,
                    });
                }
            }
            return;
        }

        ReportOperationProgress(
            OfficePluginLanguage.Text("正在核对公式原始比例…", "Checking native equation proportions…"),
            0, 0);

        var rendered = new Dictionary<string, MathTypeNativePreviewRenderer.Result>(StringComparer.Ordinal);
        try
        {
            RenderMathTypeDisplayPreviews(
                candidates.Select((item, idx) => new KeyValuePair<string, byte[]>(
                    idx.ToString(CultureInfo.InvariantCulture), item.Mtef)).ToList(),
                rendered);
            if (rendered.Count == 0)
                throw new InvalidOperationException(MathTypeNativePreviewRenderer.FailureMessage);

            for (var index = 0; index < candidates.Count; index++)
            {
                var candidate = candidates[index];
                if (!rendered.TryGetValue(index.ToString(CultureInfo.InvariantCulture), out var preview))
                {
                    report.UnrenderableCount++;
                    continue;
                }

                var nativeWidthPt = Math.Max(1f, preview.WidthPt);
                var nativeHeightPt = Math.Max(1f, preview.HeightPt);
                var stretched = IsEquationGeometryStretched(
                    candidate.WidthPt,
                    candidate.HeightPt,
                    candidate.OriginalWidthPt,
                    candidate.OriginalHeightPt,
                    nativeWidthPt,
                    nativeHeightPt);

                if (!stretched)
                    continue;

                report.MathTypeTargets.Add(new MathTypeScaleResetTarget
                {
                    Start = candidate.Start,
                    End = candidate.End,
                    SourceCompoundHash = candidate.CompoundHash,
                    PreviewWmf = File.ReadAllBytes(preview.WmfPath),
                    NativeWidthPt = nativeWidthPt,
                    NativeHeightPt = nativeHeightPt,
                    NativeWordPosition = preview.WordPosition,
                });
            }
        }
        finally
        {
            foreach (var preview in rendered.Values) preview.Dispose();
        }
    }

    private void ApplyMathTypeScaleReset(
        Document document,
        string documentId,
        MathTypeScaleResetTarget target)
    {
        InlineShape? oldShape = null;
        InlineShape? replacement = null;
        Range? oldRange = null;
        Range? insertion = null;
        UndoRecord? undoRecord = null;
        WordViewState? viewState = null;
        MathTypeLocalEditScope? localEdit = null;
        WordUndoHistorySnapshot? undoHistory = null;
        Options? editOptions = null;
        var mutationStarted = false;
        var previousTrackRevisions = false;
        var trackingSuspended = false;
        var previousSmartCutPaste = false;
        var smartCutPasteSuspended = false;
        var previousScreenUpdating = true;
        var screenUpdatingSuspended = false;
        var undoEnded = false;
        var viewRestored = false;

        try
        {
            EnsureWritable(document);
            EnsureSourceDocument(document, documentId);

            oldShape = ResolveMathTypeShapeAtRange(document, target.Start, target.End)
                ?? throw new InvalidOperationException("The MathType equation moved before proportion reset.");
            oldRange = oldShape.Range.Duplicate;
            var inline = MathTypeOleInterop.IsInlineEquation(oldShape);
            var characterAxis = inline && IsCharacterAxisAligned(oldRange);
            var originalWordPosition = ReadInlineOleWordPosition(oldShape);
            var fragment = MathTypeWordOpenXml.Read(oldShape);
            if (!string.Equals(Sha256(fragment.CompoundFile), target.SourceCompoundHash, StringComparison.Ordinal))
                throw new InvalidOperationException("The MathType equation changed before proportion reset.");

            var outputCompound = fragment.CompoundFile;
            var targetWordPosition = characterAxis
                ? 0
                : target.NativeWordPosition ?? originalWordPosition;

            viewState = CaptureViewState();
            try
            {
                previousScreenUpdating = _application.ScreenUpdating;
                _application.ScreenUpdating = false;
                screenUpdatingSuspended = true;
            }
            catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }

            var paragraphLayout = CaptureMathTypeDisplayParagraphLayout(oldShape);
            localEdit = MathTypeLocalEditScope.Capture(document, oldRange);
            var replacementXml = MathTypeWordOpenXml.RewriteWithPlaceableWmf(
                fragment.WordOpenXml,
                outputCompound,
                target.PreviewWmf,
                target.NativeWidthPt,
                target.NativeHeightPt,
                target.NativeWidthPt,
                target.NativeHeightPt);
            replacementXml = MathTypeLocalFragment.Prepare(
                replacementXml,
                localEdit.ParagraphXml,
                localEdit.LocatorName,
                localEdit.SourceOleOrdinal,
                localEdit.SourceOleCount);
            undoHistory = new WordUndoHistorySnapshot(document);

            undoRecord = BeginUndoRecord("VisualTeX Reset Formula Proportions")
                ?? throw new InvalidOperationException("Word could not establish a formula proportion reset transaction.");
            previousTrackRevisions = document.TrackRevisions;
            if (previousTrackRevisions)
            {
                document.TrackRevisions = false;
                trackingSuspended = true;
            }
            editOptions = _application.Options;
            previousSmartCutPaste = editOptions.SmartCutPaste;
            if (previousSmartCutPaste)
            {
                editOptions.SmartCutPaste = false;
                smartCutPasteSuspended = true;
            }

            mutationStarted = true;
            WpsXmlInsertion.Replace(oldRange, replacementXml);

            insertion = localEdit.ResolveInsertedRange();
            localEdit.RepairAndVerifyParagraph(insertion);
            Release(insertion);
            insertion = localEdit.ResolveInsertedRange();
            InlineShapes? localShapes = null;
            try
            {
                localShapes = insertion.InlineShapes;
                replacement = localShapes[1];
            }
            finally { Release(localShapes); }
            if (!MathTypeOleInterop.IsMathTypeOle(replacement))
                throw new InvalidOperationException("Word did not materialize the restored MathType OLE.");

            if (paragraphLayout is not null)
                RestoreMathTypeDisplayParagraphLayout(replacement, paragraphLayout);
            SetInlineOleWordPosition(replacement, targetWordPosition);
            if (inline) RestoreTypingBaselineAfter(replacement);

            Range? replacementRange = null;
            try
            {
                replacementRange = replacement.Range;
                localEdit.RestoreContainedBookmarks(replacementRange);
            }
            finally { Release(replacementRange); }
            localEdit.RemoveLocator();
            if (trackingSuspended)
            {
                document.TrackRevisions = previousTrackRevisions;
                trackingSuspended = false;
            }
            RestoreViewState(document, viewState, null);
            viewRestored = true;
            if (screenUpdatingSuspended)
            {
                _application.ScreenUpdating = previousScreenUpdating;
                screenUpdatingSuspended = false;
            }
            EndUndoRecord(undoRecord);
            undoEnded = true;

            var verified = MathTypeWordOpenXml.Read(replacement);
            if (!verified.CompoundFile.SequenceEqual(outputCompound))
                throw new InvalidOperationException("Word changed the MathType equation data during proportion reset.");
        }
        catch (Exception primary)
        {
            viewRestored = false;
            try
            {
                if (!undoEnded && undoRecord is not null)
                {
                    EndUndoRecord(undoRecord);
                    undoEnded = true;
                }
                if (mutationStarted && undoHistory is not null)
                {
                    undoHistory.UndoChanges(document);
                    localEdit!.VerifyRollback();
                }
            }
            catch (Exception recovery)
            {
                throw new AggregateException(
                    "The MathType proportion reset failed and its local Word undo recovery could not be verified.",
                    primary, recovery);
            }
            throw;
        }
        finally
        {
            if (trackingSuspended)
                document.TrackRevisions = previousTrackRevisions;
            localEdit?.Dispose();
            if (smartCutPasteSuspended && editOptions is not null)
            {
                try { editOptions.SmartCutPaste = previousSmartCutPaste; }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            Release(editOptions);
            if (screenUpdatingSuspended)
            {
                try { _application.ScreenUpdating = previousScreenUpdating; }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            if (!viewRestored && viewState is not null) RestoreViewState(document, viewState, null);
            if (!undoEnded && undoRecord is not null) EndUndoRecord(undoRecord);
            Release(undoRecord);
            Release(insertion);
            Release(oldRange);
            Release(replacement);
            Release(oldShape);
        }
    }

    private static InlineShape? ResolveMathTypeShapeAtRange(Document document, int start, int end)
    {
        Range? content = null;
        Range? window = null;
        InlineShapes? shapes = null;
        try
        {
            content = document.Content;
            var docEnd = content.End;
            var windowStart = Math.Max(0, Math.Min(start - 1, docEnd));
            var windowEnd = Math.Max(windowStart, Math.Min(end + 1, docEnd));
            window = document.Range(windowStart, windowEnd);
            shapes = window.InlineShapes;
            for (var index = 1; index <= shapes.Count; index++)
            {
                var shape = shapes[index];
                Range? range = null;
                var keep = false;
                try
                {
                    range = shape.Range;
                    if (range.Start != start || range.End != end) continue;
                    if (!MathTypeOleInterop.IsMathTypeOle(shape)) continue;
                    keep = true;
                    return shape;
                }
                finally { Release(range); if (!keep) Release(shape); }
            }
            return null;
        }
        catch (COMException) { return null; }
        finally { Release(shapes); Release(window); Release(content); }
    }
}
