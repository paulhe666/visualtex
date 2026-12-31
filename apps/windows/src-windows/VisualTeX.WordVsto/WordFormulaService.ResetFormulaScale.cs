using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using VisualTeX.WindowsOffice.Contracts;
using VisualTeX.WindowsOffice.VstoShared;
using Range = Microsoft.Office.Interop.Word.Range;
using static VisualTeX.WordVsto.WordFormulaOle;
using static VisualTeX.WordVsto.WordInlineOlePosition;
using static VisualTeX.WordVsto.WordMathTypePresentation;

namespace VisualTeX.WordVsto;

internal sealed class WordFormulaScaleResetTarget
{
    internal WordFormulaHostDescriptor Host { get; set; } = null!;
    // The size shown when the document was read; another size means the formula changed since.
    internal float WidthPt { get; set; }
    internal float HeightPt { get; set; }
    // VisualTeX: the formula's own font size, which its size follows from.
    internal float FontSizePt { get; set; }
    // MathType: the size its picture was drawn at, and the baseline offset at that size when MathType's renderer
    // gives it (an edit of a stretched formula stretches the offset too).
    internal float OriginalWidthPt { get; set; }
    internal float OriginalHeightPt { get; set; }
    internal int? OriginalWordPosition { get; set; }
}

internal sealed class WordFormulaScaleResetReport
{
    internal string DocumentId { get; set; } = string.Empty;
    internal bool HasScopeRange { get; set; }
    internal int TotalChecked { get; set; }
    internal int UnreadableCount { get; set; }
    internal List<WordFormulaScaleResetTarget> Targets { get; } = new();
}

// Gives MathType and VisualTeX objects that were stretched in Word their own size again. Only the size Word shows
// them at (and the baseline offset that goes with it) changes: the objects stay, so numbering, references and
// bookmarks are not touched, and all formulas come back with one Undo.
internal sealed partial class WordFormulaService
{
    internal WordFormulaScaleResetReport ScanFormulaScaleResets(bool wholeDocument)
    {
        var report = new WordFormulaScaleResetReport();
        Document? document = null;
        Selection? selection = null;
        Range? selectionRange = null;
        Range? scope = null;
        try
        {
            document = _application.ActiveDocument
                ?? throw new InvalidOperationException(OfficePluginLanguage.Text(
                    "没有打开的 Word 文档。", "No Word document is open."));
            EnsureWritable(document);
            report.DocumentId = DocumentIdentity(document);
            if (wholeDocument)
                scope = document.Content;
            else
            {
                selection = _application.Selection;
                selectionRange = selection.Range;
                scope = ResolveSelectionOrCaretFormulaRange(selectionRange);
                if (scope is null) return report;
            }
            report.HasScopeRange = true;

            var visualTeX = (wholeDocument
                ? WordFormulaHostResolver.CaptureDocumentIndex(document)
                : WordFormulaHostResolver.CaptureScopeIndex(document, scope)).VisualTeX;
            var mathType = WordMathTypeHostAdapter.CaptureLayoutIndex(scope);
            report.TotalChecked = visualTeX.Count + mathType.Count;

            foreach (var host in visualTeX)
                ReadScaleResetTarget(document, host, report, ReadVisualTeXScale);

            var mtef = new Dictionary<WordFormulaScaleResetTarget, byte[]>();
            for (var index = 0; index < mathType.Count; index++)
            {
                if (index % 10 == 0)
                    ReportOperationProgress(
                        OfficePluginLanguage.Text("正在读取 MathType 公式…", "Reading MathType equations…"),
                        index, mathType.Count);
                ReadScaleResetTarget(document, mathType[index], report, (shape, target) =>
                {
                    var fragment = MathTypeWordOpenXml.Read(shape);
                    if (fragment.OriginalWidthPt <= 0 || fragment.OriginalHeightPt <= 0)
                        throw new InvalidDataException("The MathType object does not record its original size.");
                    target.OriginalWidthPt = fragment.OriginalWidthPt;
                    target.OriginalHeightPt = fragment.OriginalHeightPt;
                    if (!IsFormulaStretched(
                            target.WidthPt, target.HeightPt, target.OriginalWidthPt, target.OriginalHeightPt))
                        return false;
                    mtef[target] = ReadMathTypeMtefFromCompoundFile(fragment.CompoundFile);
                    return true;
                });
            }
            ReadOriginalWordPositions(document, mtef);
            return report;
        }
        finally
        {
            Release(scope);
            Release(selectionRange);
            Release(selection);
            Release(document);
        }
    }

    internal int ApplyFormulaScaleResets(WordFormulaScaleResetReport report)
    {
        if (report is null) throw new ArgumentNullException(nameof(report));
        if (report.Targets.Count == 0) return 0;
        Document? document = null;
        try
        {
            document = _application.ActiveDocument
                ?? throw new InvalidOperationException(OfficePluginLanguage.Text(
                    "没有打开的 Word 文档。", "No Word document is open."));
            EnsureWritable(document);
            EnsureSourceDocument(document, report.DocumentId);
            var target = document;
            // The whole check before the first change.
            foreach (var item in report.Targets) EnsureScaleResetTargetUnchanged(document, item);
            var trackRevisions = document.TrackRevisions;
            if (trackRevisions) document.TrackRevisions = false;
            try
            {
                return WordFormulaMutationTransaction.Execute(
                    _application,
                    document,
                    OfficePluginLanguage.Text("VisualTeX 恢复公式原始比例", "VisualTeX Reset Formula Proportions"),
                    () =>
                    {
                        // Last to first, so that no change moves a formula still to come.
                        foreach (var item in report.Targets.OrderByDescending(item => item.Host.Range.Start))
                            ResetFormulaScale(target, item);
                        return report.Targets.Count;
                    });
            }
            finally { if (trackRevisions) document.TrackRevisions = true; }
        }
        finally { Release(document); }
    }

    private static void EnsureScaleResetTargetUnchanged(Document document, WordFormulaScaleResetTarget target)
    {
        InlineShape? shape = null;
        try
        {
            shape = ResolveFormulaObjectAt(document, target.Host);
            if (shape is null
                || Math.Abs(shape.Width - target.WidthPt) > 0.25f
                || Math.Abs(shape.Height - target.HeightPt) > 0.25f)
                throw new InvalidOperationException(OfficePluginLanguage.Text(
                    "检查之后公式发生了变化，请重试。", "A formula changed after the check. Please try again."));
        }
        finally { Release(shape); }
    }

    private static void ResetFormulaScale(Document document, WordFormulaScaleResetTarget target)
    {
        InlineShape? shape = null;
        try
        {
            shape = ResolveFormulaObjectAt(document, target.Host)
                ?? throw new InvalidOperationException("The formula is no longer at its place.");
            // The offset before the size: after a size change Word gets slower with every offset (see FontSizeBatch).
            if (target.OriginalWordPosition is { } position && ReadInlineOleWordPosition(shape) != position)
                SetInlineOleWordPosition(shape, position);
            var lockAspectRatio = shape.LockAspectRatio;
            shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoFalse;
            // Not Width and Height first: Word can leave those of an OLE object out of the undo record.
            shape.ScaleWidth = 100f;
            shape.ScaleHeight = 100f;
            if (target.Host.Kind == WordFormulaHostKind.VisualTeX)
            {
                // its size, baseline and stored data at its own font size
                shape.LockAspectRatio = lockAspectRatio;
                _ = WordVisualTeXHostWriter.UpdateFontSize(document, target.Host, target.FontSizePt);
                return;
            }
            if (IsFormulaStretched(shape.Width, shape.Height, target.OriginalWidthPt, target.OriginalHeightPt))
            {
                // a host that does not know the object's scale
                shape.Width = target.OriginalWidthPt;
                shape.Height = target.OriginalHeightPt;
            }
            shape.LockAspectRatio = lockAspectRatio;
            if (IsFormulaStretched(shape.Width, shape.Height, target.OriginalWidthPt, target.OriginalHeightPt))
                throw new InvalidOperationException("Word did not give the MathType equation its original size.");
        }
        finally { Release(shape); }
    }

    private static void ReadScaleResetTarget(
        Document document,
        WordFormulaHostDescriptor host,
        WordFormulaScaleResetReport report,
        Func<InlineShape, WordFormulaScaleResetTarget, bool> readStretched)
    {
        InlineShape? shape = null;
        try
        {
            shape = ResolveFormulaObjectAt(document, host)
                ?? throw new InvalidDataException("The formula has no object.");
            var target = new WordFormulaScaleResetTarget
            {
                Host = host,
                WidthPt = shape.Width,
                HeightPt = shape.Height,
            };
            if (readStretched(shape, target)) report.Targets.Add(target);
        }
        catch (Exception error) when (error is InvalidDataException or OverflowException or COMException
            || MathTypeOleInterop.IsBlankEquationError(error))
        {
            report.UnreadableCount++;
        }
        finally { Release(shape); }
    }

    private static bool ReadVisualTeXScale(InlineShape shape, WordFormulaScaleResetTarget target)
    {
        var cached = WordFormulaMetadataReader.TryReadCachedPreview(shape);
        // The cache describes the object as it stands: nothing is stretched, and the payload need not be read.
        if (cached is not null && FormulaFontSize.CacheMatchesOleSize(cached, target.WidthPt, target.HeightPt))
            return false;
        var embedded = WordFormulaMetadataReader.TryReadEmbeddedNativeOle(shape);
        var metadata = (embedded is null ? cached : FormulaFontSize.WithDeferredFontSize(embedded, cached))
            ?? throw new InvalidDataException("The VisualTeX object has no formula data.");
        target.FontSizePt = FormulaFontSize.ResolveSemanticFontSize(metadata);
        var size = FormulaFontSize.OleSizeAt(metadata, target.FontSizePt);
        return IsFormulaStretched(target.WidthPt, target.HeightPt, size.Width, size.Height);
    }

    // Where MathType puts the baseline of each stretched formula at its own size. Without MathType's renderer the
    // offsets stay as they are, which is right for a formula that was only dragged.
    private static void ReadOriginalWordPositions(
        Document document, Dictionary<WordFormulaScaleResetTarget, byte[]> mtef)
    {
        if (mtef.Count == 0 || !MathTypeNativePreviewRenderer.IsAvailable) return;
        var targets = mtef.Keys.ToList();
        // One attempt: the offsets are not worth the minutes a renderer that fails is otherwise given.
        _ = MathTypeNativePreviewRenderer.TryRenderBatch(
            Enumerable.Range(0, targets.Count).ToDictionary(
                index => index.ToString(CultureInfo.InvariantCulture), index => mtef[targets[index]]),
            Path.GetTempPath(),
            out var rendered);
        try
        {
            for (var index = 0; index < targets.Count; index++)
            {
                if (!rendered.TryGetValue(index.ToString(CultureInfo.InvariantCulture), out var preview)) continue;
                Range? range = null;
                try
                {
                    range = WordFormulaHostSemanticReader.CreateRange(document, targets[index].Host.Range);
                    // A paragraph aligned by character centre, top or Far East 50% places an inline object itself.
                    targets[index].OriginalWordPosition =
                        !targets[index].Host.Display && IsCharacterAxisAligned(range) ? 0 : preview.WordPosition;
                }
                finally { Release(range); }
            }
        }
        finally
        {
            foreach (var preview in rendered.Values) preview.Dispose();
        }
    }

    // The selection, or with only a caret the formula it stands beside.
    private static Range? ResolveSelectionOrCaretFormulaRange(Range selection)
    {
        if (selection.Start < selection.End) return selection.Duplicate;
        Range? probe = null;
        InlineShapes? shapes = null;
        try
        {
            probe = selection.Duplicate;
            probe.MoveStart(WdUnits.wdCharacter, -1);
            probe.MoveEnd(WdUnits.wdCharacter, 1);
            shapes = probe.InlineShapes;
            for (var index = 1; index <= shapes.Count; index++)
            {
                InlineShape? shape = null;
                Range? range = null;
                try
                {
                    shape = shapes[index];
                    if (!WordFormulaMetadataReader.IsNativeOle(shape) && !MathTypeOleInterop.IsMathTypeOle(shape))
                        continue;
                    range = shape.Range;
                    if (range.Start <= selection.Start && selection.Start <= range.End) return range.Duplicate;
                }
                finally { Release(range); Release(shape); }
            }
            return null;
        }
        finally { Release(shapes); Release(probe); }
    }

    private static InlineShape? ResolveFormulaObjectAt(Document document, WordFormulaHostDescriptor host)
    {
        Range? range = null;
        InlineShapes? shapes = null;
        try
        {
            range = WordFormulaHostSemanticReader.CreateRange(document, host.Range);
            shapes = range.InlineShapes;
            for (var index = 1; index <= shapes.Count; index++)
            {
                var shape = shapes[index];
                if (host.Kind == WordFormulaHostKind.VisualTeX
                        ? WordFormulaMetadataReader.IsNativeOle(shape)
                        : MathTypeOleInterop.IsMathTypeOle(shape))
                    return shape;
                Release(shape);
            }
            return null;
        }
        finally { Release(shapes); Release(range); }
    }
}
