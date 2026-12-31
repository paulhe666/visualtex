using Microsoft.Office.Interop.Word;
using VisualTeX.WindowsOffice.Contracts;
using Range = Microsoft.Office.Interop.Word.Range;
using static VisualTeX.WordVsto.WordEquationNumbering;
using static VisualTeX.WordVsto.WordEquationHeadings;
using static VisualTeX.WordVsto.WordEquationNumberFormat;
using static VisualTeX.WordVsto.WordEquationNumberReferences;
using static VisualTeX.WordVsto.WordEquationSequenceFields;
using static VisualTeX.WordVsto.WordNumberedDisplayLayout;
using static VisualTeX.WordVsto.WordNumberedTrueDisplay;
using static VisualTeX.WordVsto.WordNumberedTypingParagraphs;
using static VisualTeX.WordVsto.WordNumberingFields;
using static VisualTeX.WordVsto.WordNumberingReconcile;
using static VisualTeX.WordVsto.WordNumberingState;
using static VisualTeX.WordVsto.WordVisibleEquationNumbers;

namespace VisualTeX.WordVsto;

/// <summary>
/// Numbered native OMML display formulas laid out in a borderless table: the table host, its cells and separators.
/// </summary>
internal static class WordNumberedTableDisplay
{
    private const float NativeOmmlTableSideWidthPoints = 60f;
    private const float NativeOmmlTableHeightSafetyPoints = 0.9f;

    internal static bool TryCaptureDeletedNumberedOmmlResidue(
        Document document,
        string formulaId,
        out int ownerStart,
        out int ownerEnd)
    {
        ownerStart = 0;
        ownerEnd = 0;
        Bookmark? formulaBookmark = null;
        Bookmark? numberBookmark = null;
        Range? formulaAnchor = null;
        Range? numberRange = null;
        Range? verifiedEquation = null;
        Tables? tables = null;
        Table? table = null;
        Columns? columns = null;
        Rows? rows = null;
        Row? row = null;
        Range? rowRange = null;
        Cell? leftCell = null;
        Cell? centerCell = null;
        Cell? numberCell = null;
        Range? leftRange = null;
        Range? centerRange = null;
        Range? numberCellRange = null;
        OMaths? rowMaths = null;
        InlineShapes? rowShapes = null;
        Frames? rowFrames = null;
        Fields? leftFields = null;
        Fields? centerFields = null;
        Fields? numberFields = null;
        Bookmarks? rowBookmarks = null;
        try
        {
            var metadata = WordOmmlFormulaStore.TryRead(document, formulaId);
            if (metadata is null
                || !metadata.Numbered
                || !string.Equals(metadata.DisplayMode, "block", StringComparison.OrdinalIgnoreCase))
                return false;

            formulaBookmark = WordOmmlFormulaStore.FindByFormulaId(document, formulaId);
            if (formulaBookmark is null) return false;
            try
            {
                verifiedEquation = WordOmmlFormulaStore.GetEquationRangeForCurrentRead(
                    document,
                    formulaBookmark,
                    metadata);
                return false;
            }
            catch (InvalidDataException ignored)
            {
                // Only an identity that no longer resolves to a unique physical
                // OMath can be considered deletion residue. Other failures remain
                // strict and are not converted into cleanup permission.
                IgnoredErrors.Ignore(ignored);
            }
            finally
            {
                Release(verifiedEquation);
                verifiedEquation = null;
            }

            Bookmarks? documentBookmarks = null;
            try
            {
                documentBookmarks = document.Bookmarks;
                var numberName = EquationBookmarkName(formulaId);
                if (!documentBookmarks.Exists(numberName)) return false;
                numberBookmark = documentBookmarks[numberName];
            }
            finally { Release(documentBookmarks); }

            numberRange = numberBookmark.Range;
            tables = numberRange.Tables;
            if (tables.Count != 1) return false;
            table = tables[1];
            columns = table.Columns;
            rows = table.Rows;
            if (columns.Count != 3
                || !TryGetManagedNumberTableRowIndex(
                    table,
                    numberRange,
                    expectedColumnIndex: 3,
                    out var rowIndex))
                return false;

            row = rows[rowIndex];
            rowRange = row.Range.Duplicate;
            leftCell = table.Cell(rowIndex, 1);
            centerCell = table.Cell(rowIndex, 2);
            numberCell = table.Cell(rowIndex, 3);
            leftRange = leftCell.Range;
            centerRange = centerCell.Range;
            numberCellRange = numberCell.Range;
            formulaAnchor = formulaBookmark.Range;
            if (formulaAnchor.Start != formulaAnchor.End
                || formulaAnchor.Start < centerRange.Start
                || formulaAnchor.Start >= centerRange.End)
                return false;

            rowMaths = rowRange.OMaths;
            rowShapes = rowRange.InlineShapes;
            rowFrames = rowRange.Frames;
            if (rowMaths.Count != 0 || rowShapes.Count != 0 || rowFrames.Count != 0)
                return false;

            leftFields = leftRange.Fields;
            centerFields = centerRange.Fields;
            numberFields = numberCellRange.Fields;
            if (leftFields.Count != 0
                || centerFields.Count != 0
                || numberFields.Count != 1
                || !RangeHasVisualTeXSequenceField(numberCellRange))
                return false;
            if (!IsDeletedOmmlResidueEmptyCell(leftRange)
                || !IsDeletedOmmlResidueEmptyCell(centerRange))
                return false;

            rowBookmarks = rowRange.Bookmarks;
            var allowedBookmarkNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                WordOmmlFormulaStore.BookmarkName(formulaId),
                EquationBookmarkName(formulaId),
                NativeCaptionBookmarkName(formulaId),
                NativeNumberBookmarkName(formulaId),
                NativeCaptionFlowTailBookmarkName(formulaId),
            };
            for (var index = 1; index <= rowBookmarks.Count; index++)
            {
                Bookmark? candidate = null;
                try
                {
                    candidate = rowBookmarks[index];
                    if (!allowedBookmarkNames.Contains(candidate.Name)) return false;
                }
                finally { Release(candidate); }
            }

            ownerStart = rowRange.Start;
            ownerEnd = rowRange.End;
            return ownerEnd > ownerStart;
        }
        catch
        {
            ownerStart = 0;
            ownerEnd = 0;
            return false;
        }
        finally
        {
            Release(rowBookmarks);
            Release(numberFields);
            Release(centerFields);
            Release(leftFields);
            Release(rowFrames);
            Release(rowShapes);
            Release(rowMaths);
            Release(numberCellRange);
            Release(centerRange);
            Release(leftRange);
            Release(numberCell);
            Release(centerCell);
            Release(leftCell);
            Release(rowRange);
            Release(row);
            Release(rows);
            Release(columns);
            Release(table);
            Release(tables);
            Release(verifiedEquation);
            Release(numberRange);
            Release(formulaAnchor);
            Release(numberBookmark);
            Release(formulaBookmark);
        }
    }

    internal static bool RemoveDeletedNumberedOmmlResidue(
        Document document,
        string formulaId)
    {
        if (!TryCaptureDeletedNumberedOmmlResidue(
                document,
                formulaId,
                out _,
                out _))
            return false;

        Bookmark? numberBookmark = null;
        Range? numberRange = null;
        Tables? tables = null;
        Table? table = null;
        Rows? rows = null;
        Row? row = null;
        try
        {
            Bookmarks? bookmarks = null;
            try
            {
                bookmarks = document.Bookmarks;
                numberBookmark = bookmarks[EquationBookmarkName(formulaId)];
            }
            finally { Release(bookmarks); }
            numberRange = numberBookmark.Range;
            tables = numberRange.Tables;
            if (tables.Count != 1) return false;
            table = tables[1];
            if (!TryGetManagedNumberTableRowIndex(
                    table,
                    numberRange,
                    expectedColumnIndex: 3,
                    out var rowIndex))
                return false;

            DeleteBookmarkOnly(document, WordOmmlFormulaStore.BookmarkName(formulaId));
            DeleteBookmarkOnly(document, EquationBookmarkName(formulaId));
            DeleteBookmarkOnly(document, NativeCaptionBookmarkName(formulaId));
            DeleteBookmarkOnly(document, NativeNumberBookmarkName(formulaId));
            DeleteBookmarkOnly(document, NativeCaptionFlowTailBookmarkName(formulaId));

            rows = table.Rows;
            if (rows.Count == 1)
                table.Delete();
            else
            {
                row = rows[rowIndex];
                row.Delete();
            }
            WordOmmlFormulaStore.Delete(document, formulaId);
            Bookmark? remainingFormulaBookmark = null;
            try
            {
                remainingFormulaBookmark =
                    WordOmmlFormulaStore.FindByFormulaId(document, formulaId);
                return remainingFormulaBookmark is null
                    && WordOmmlFormulaStore.TryRead(document, formulaId) is null;
            }
            finally { Release(remainingFormulaBookmark); }
        }
        finally
        {
            Release(row);
            Release(rows);
            Release(table);
            Release(tables);
            Release(numberRange);
            Release(numberBookmark);
        }
    }

    private static bool IsDeletedOmmlResidueEmptyCell(Range range)
    {
        foreach (var character in range.Text ?? string.Empty)
        {
            if (character is '\r' or '\a' or '\n' or '\v'
                or '\u200b' or '\u200c' or '\u200d' or '\ufeff'
                || char.IsWhiteSpace(character))
                continue;
            return false;
        }
        return true;
    }

    private static bool RangeHasVisualTeXSequenceField(Range range)
    {
        Fields? fields = null;
        Field? field = null;
        Range? code = null;
        try
        {
            fields = range.Fields;
            if (fields.Count != 1) return false;
            field = fields[1];
            code = field.Code;
            return IsVisualTeXSequenceFieldCode(code.Text);
        }
        finally
        {
            Release(code);
            Release(field);
            Release(fields);
        }
    }

    internal static bool ConfigureNumberedNativeOmmlDisplay(
        Document document,
        Range formulaRange,
        float formulaHeightPoints,
        float formulaFontSizePoints,
        string formulaId,
        bool reuseExistingScaffold,
        FormulaMetadata? metadata,
        Action<string> traceStage,
        int? plannedOrdinal = null,
        string? plannedPrefix = null,
        bool deferFieldUpdate = false,
        bool deferExternalShapeCreation = false,
        bool deferMetadataPersistence = false,
        Range? cleanTableTemplateRange = null,
        bool replaceSourceParagraphFromTemplate = false,
        bool verifiedFreshBareOmml = false,
        string? preparedFreshBareOmml = null)
    {
        _ = deferFieldUpdate;
        _ = deferExternalShapeCreation;

        Range? activeRange = null;
        Range? replacementRange = null;
        Range? followingBodyParagraphMark = null;
        Table? table = null;
        Bookmark? repairedBookmark = null;
        Microsoft.Office.Interop.Word.Application? application = null;
        try
        {
            metadata ??= WordOmmlFormulaStore.TryRead(document, formulaId);
            activeRange = ResolveSingleNativeOmmlRange(formulaRange);
            EnsureNumberedOmmlIsDisplay(activeRange);
            traceStage("native-resolve-display");

            // A user's Word table is already the layout container. Never create a
            // VisualTeX 1x3 numbering table inside it (or reinterpret the outer table
            // as our own host). Inside a genuine user cell, use Word's native
            // #(SEQ VisualTeXEquation) display wrapper instead. Body formulas keep
            // the current 1x3 contract, while table geometry remains untouched.
            if (RangeIsWhollyWithinTable(activeRange)
                && !IsManagedNumberedEquationTable(
                    document,
                    activeRange,
                    formulaId))
            {
                var result = ConfigureNumberedNativeOmmlDisplayHashRetired(
                    document,
                    activeRange,
                    formulaHeightPoints,
                    formulaFontSizePoints,
                    formulaId,
                    reuseExistingScaffold,
                    metadata,
                    traceStage,
                    plannedOrdinal,
                    plannedPrefix,
                    deferFieldUpdate,
                    deferExternalShapeCreation,
                    deferMetadataPersistence,
                    verifiedFreshBareOmml
                        && !string.IsNullOrWhiteSpace(preparedFreshBareOmml),
                    preparedFreshBareOmml);
                formulaRange.SetRange(activeRange.Start, activeRange.End);
                traceStage("native-table-cell-hash-seq");
                return result;
            }

            if (reuseExistingScaffold
                && HasReusableNumberedNativeOmmlDirectTableHost(document, activeRange, formulaId))
            {
                // The row and its identity are already complete. Content/size edits
                // must retain the actual SEQ and reference bookmarks, including
                // user references nested inside the number label.
                Tables? tables = null;
                Bookmarks? bookmarks = null;
                Bookmark? labelBookmark = null;
                Range? labelRange = null;
                try
                {
                    tables = activeRange.Tables;
                    table = tables[1];
                    ConfigureNativeOmmlNumberTableGeometry(document, table, activeRange,
                        TryMeasureNativeDisplayHeightPoints(document, activeRange));
                    bookmarks = document.Bookmarks;
                    labelBookmark = bookmarks[EquationBookmarkName(formulaId)];
                    labelRange = labelBookmark.Range;
                    ApplyParagraphEquationNumberFont(labelRange, formulaFontSizePoints, position: 0);
                    if (metadata is not null)
                    {
                        repairedBookmark = WrapNativeOmmlTableFormulaIdentity(
                            document, table, activeRange, metadata);
                        if (!deferMetadataPersistence)
                        {
                            WordOmmlNativeSource.StampFingerprintFromResolvedRange(metadata, activeRange);
                            WordOmmlFormulaStore.Save(document, metadata);
                        }
                    }
                    formulaRange.SetRange(activeRange.Start, activeRange.End);
                    traceStage("native-reuse-row");
                    return false;
                }
                finally
                {
                    Release(labelRange);
                    Release(labelBookmark);
                    Release(bookmarks);
                    Release(tables);
                }
            }

            if (!verifiedFreshBareOmml)
            {
                // A document created by the retired #(SEQ) route is valid migration
                // input, but its mathematical number must be stripped before the OMath
                // is placed in the center cell. The center cell owns formula semantics
                // only; every number field remains ordinary Word content in cell (1,3).
                var activeXml = WordOmmlConverter.ReadLocalEquationXml(activeRange);
                if (WordOmmlEquationNumbers.HasVisualTeXNativeEquationNumber(activeXml))
                {
                    var semanticOmml = metadata is not null
                        ? WordOmmlEquationNumbers.StripVisualTeXNativeEquationNumberForManagedRepair(activeXml)
                        : WordOmmlEquationNumbers.StripVisualTeXNativeEquationNumber(activeXml);
                    RemoveVisibleEquationNumber(document, formulaId);
                    RemoveNativeCaption(document, formulaId);
                    application = document.Application;
                    replacementRange = WordOmmlInsertion.ReplaceWithPreparedOmml(
                        application,
                        document,
                        activeRange,
                        semanticOmml,
                        display: true,
                        mathFontName: document.OMathFontName);
                    Release(activeRange);
                    activeRange = replacementRange;
                    replacementRange = null;
                    EnsureNumberedOmmlIsDisplay(activeRange);
                    traceStage("strip-retired-native-hash");
                }
                else
                {
                    // Remove only generated numbering artifacts. For an existing 1x3
                    // host this clears an older hidden-caption + visible-REF scaffold;
                    // the formula itself remains untouched in the center cell.
                    RemoveVisibleEquationNumber(document, formulaId);
                    RemoveNativeCaption(document, formulaId);
                }

                DeleteBookmarkOnly(document, EquationBookmarkName(formulaId));
                DeleteBookmarkOnly(document, NativeCaptionBookmarkName(formulaId));
                DeleteBookmarkOnly(document, NativeNumberBookmarkName(formulaId));
                traceStage("native-clear-artifacts");
            }
            else
            {
                // Format conversion has just materialized a new FormulaId as a bare
                // display OMath and globally verified its physical owner against the
                // prepared OMML. A fresh UUID cannot own legacy caption/REF artifacts,
                // so repeating the document-wide cleanup probes here only rescans Word
                // state once per row. The final strict document validation still runs
                // after every numbered table has been committed.
                traceStage("native-clear-artifacts-skipped");
            }

            float? nativeDisplayHeightPoints = null;
            var activeRangeAlreadyInTable = false;
            Tables? activeTables = null;
            try
            {
                activeTables = activeRange.Tables;
                activeRangeAlreadyInTable = activeTables.Count > 0;
            }
            finally { Release(activeTables); }
            if (!activeRangeAlreadyInTable)
                nativeDisplayHeightPoints = TryMeasureNativeDisplayHeightPoints(
                    document,
                    activeRange);
            traceStage("native-measure-display");

            string? followingBodyParagraphText;
            bool usedPreformattedTemplate;
            if (cleanTableTemplateRange is not null
                && replaceSourceParagraphFromTemplate
                && !activeRangeAlreadyInTable)
            {
                table = ReplaceNativeOmmlSourceParagraphWithPreformattedTable(
                    document,
                    activeRange,
                    formulaId,
                    cleanTableTemplateRange);
                usedPreformattedTemplate = true;
                followingBodyParagraphText = null;
            }
            else
            {
                table = EnsureNativeOmmlNumberTableHost(
                    document,
                    activeRange,
                    formulaId,
                    cleanTableTemplateRange,
                    out usedPreformattedTemplate,
                    out followingBodyParagraphMark,
                    out followingBodyParagraphText);
            }
            traceStage("native-ensure-table");
            var refreshedTableFormula = ResolveSingleNativeOmmlRange(activeRange);
            Release(activeRange);
            activeRange = refreshedTableFormula;
            EnsureNumberedOmmlIsDisplay(activeRange);
            traceStage("native-resolve-table-formula");
            var needsHeightRepair = activeRangeAlreadyInTable
                && NeedsNativeOmmlTableHeightRepair(table, activeRange);
            if (!nativeDisplayHeightPoints.HasValue
                && needsHeightRepair)
            {
                // Measure only the existing equation. A measurement must never
                // add scratch content to the user's story or change its undo stack.
                // Off-screen formulas use the semantic height estimate below;
                // AtLeast rows still grow with Word's actual native math layout.
                nativeDisplayHeightPoints = TryMeasureNativeDisplayHeightPoints(
                    document, activeRange);
            }
            traceStage("native-height-repair");
            var minimumDisplayHeightPoints = nativeDisplayHeightPoints
                ?? (!activeRangeAlreadyInTable || needsHeightRepair
                    ? formulaHeightPoints
                    : (float?)null);
            if (minimumDisplayHeightPoints.HasValue)
            {
                var heightSourceOmml = verifiedFreshBareOmml
                    ? preparedFreshBareOmml
                    : null;
                if (string.IsNullOrWhiteSpace(heightSourceOmml) && needsHeightRepair)
                {
                    // Document-open repair is outside a user's edit transaction,
                    // so it is safe to inspect the existing native tree. Healthy
                    // edit paths never serialize the live range merely for layout.
                    try { heightSourceOmml = activeRange.WordOpenXML; }
                    catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                }
                if (!string.IsNullOrWhiteSpace(heightSourceOmml))
                    minimumDisplayHeightPoints = EstimateNativeOmmlDisplayLineHeightPoints(
                        activeRange,
                        minimumDisplayHeightPoints.Value,
                        heightSourceOmml);
            }
            if (usedPreformattedTemplate)
                ConfigurePreformattedNativeOmmlNumberTableHeightAndInk(
                    table,
                    activeRange,
                    minimumDisplayHeightPoints,
                    verifiedFreshBareOmml ? preparedFreshBareOmml : null);
            else
                ConfigureNativeOmmlNumberTableGeometry(
                    document,
                    table,
                    activeRange,
                    minimumDisplayHeightPoints,
                    verifiedFreshBareOmml ? preparedFreshBareOmml : null);
            traceStage("native-geometry");
            traceStage("native-1x3-table");

            var numberPlan = ResolveDirectTableNumberPlan(
                document,
                activeRange,
                formulaId,
                plannedOrdinal,
                plannedPrefix);
            traceStage("direct-number-plan");
            EnsureDirectTableSequenceNumber(
                document,
                table,
                activeRange,
                formulaId,
                formulaFontSizePoints,
                numberPlan.Ordinal,
                numberPlan.Prefix);
            traceStage("direct-visible-seq");

            if (followingBodyParagraphMark is not null)
            {
                RemoveGeneratedPostTableParagraphBeforeKnownContent(
                    document,
                    table,
                    followingBodyParagraphMark,
                    followingBodyParagraphText!);
                traceStage("native-post-table-spacing");
            }

            if (metadata is not null)
            {
                repairedBookmark = WrapNativeOmmlTableFormulaIdentity(
                    document,
                    table,
                    activeRange,
                    metadata);
                if (!deferMetadataPersistence)
                {
                    WordOmmlNativeSource.StampFingerprintFromResolvedRange(
                        metadata,
                        activeRange);
                    WordOmmlFormulaStore.Save(document, metadata);
                }
            }
            traceStage("native-wrap-identity");

            formulaRange.SetRange(activeRange.Start, activeRange.End);
            return true;
        }
        finally
        {
            Release(followingBodyParagraphMark);
            Release(application);
            Release(repairedBookmark);
            Release(table);
            Release(replacementRange);
            Release(activeRange);
        }
    }

    private static Bookmark WrapNativeOmmlTableFormulaIdentity(
        Document document,
        Table table,
        Range formulaRange,
        FormulaMetadata metadata)
    {
        Cell? centerCell = null;
        Range? centerRange = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Range? anchor = null;
        Bookmarks? bookmarks = null;
        Bookmark? bookmark = null;
        try
        {
            centerCell = table.Cell(
                GetManagedNumberTableRowIndex(table, formulaRange, 2), 2);
            centerRange = centerCell.Range;
            paragraphs = centerRange.Paragraphs;
            if (paragraphs.Count != 1)
                throw new InvalidOperationException(
                    "The numbered OMML center cell must contain exactly one paragraph.");
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            if (formulaRange.Start < paragraphRange.Start
                || formulaRange.End > paragraphRange.End)
                throw new InvalidOperationException(
                    "The numbered OMML formula escaped its center-cell paragraph.");

            // A collapsed range rebuilt from absolute story coordinates can be
            // serialized by Word between two <w:tc> elements when its position is
            // exactly the center-cell boundary. Collapse the *paragraph object's*
            // own Range instead; this carries an unambiguous w:p container affinity
            // and serializes VTOMML_* immediately before m:oMathPara inside cell 2.
            anchor = paragraphRange.Duplicate;
            anchor.Collapse(WdCollapseDirection.wdCollapseStart);
            bookmarks = document.Bookmarks;
            var name = WordOmmlFormulaStore.BookmarkName(metadata.FormulaId);
            if (bookmarks.Exists(name))
                bookmarks[name].Delete();
            bookmark = bookmarks.Add(name, anchor);
            var result = bookmark;
            bookmark = null;
            return result;
        }
        finally
        {
            Release(bookmark);
            Release(bookmarks);
            Release(anchor);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(centerRange);
            Release(centerCell);
        }
    }

    internal static bool TryReadManagedDirectTableNumberPlan(
        Document document,
        string formulaId,
        out int ordinal,
        out string prefix)
    {
        ordinal = 0;
        prefix = string.Empty;
        Bookmarks? bookmarks = null;
        Bookmark? numberBookmark = null;
        Range? numberRange = null;
        Fields? fields = null;
        Field? field = null;
        Range? code = null;
        Range? result = null;
        try
        {
            bookmarks = document.Bookmarks;
            var name = NativeNumberBookmarkName(formulaId);
            if (!bookmarks.Exists(name)) return false;
            numberBookmark = bookmarks[name];
            numberRange = numberBookmark.Range.Duplicate;
            fields = numberRange.Fields;
            for (var index = 1; index <= fields.Count; index++)
            {
                Release(result); result = null;
                Release(code); code = null;
                Release(field); field = fields[index];
                if (field.Type != WdFieldType.wdFieldSequence) continue;
                code = field.Code;
                if ((code.Text ?? string.Empty).IndexOf(
                        LegacyEquationSequenceName,
                        StringComparison.OrdinalIgnoreCase) < 0)
                    continue;
                result = field.Result;
                var ordinalText = (result.Text ?? string.Empty).Trim();
                if (!int.TryParse(
                        ordinalText,
                        System.Globalization.NumberStyles.None,
                        System.Globalization.CultureInfo.InvariantCulture,
                        out ordinal)
                    || ordinal <= 0)
                    return false;
                var visible = (numberRange.Text ?? string.Empty)
                    .Trim('\t', '\r', '\n', '\a', ' ');
                if (!visible.EndsWith(ordinalText, StringComparison.Ordinal))
                    return false;
                prefix = visible.Substring(0, visible.Length - ordinalText.Length);
                return true;
            }
            return false;
        }
        catch
        {
            ordinal = 0;
            prefix = string.Empty;
            return false;
        }
        finally
        {
            Release(result);
            Release(code);
            Release(field);
            Release(fields);
            Release(numberRange);
            Release(numberBookmark);
            Release(bookmarks);
        }
    }

    internal static (int Ordinal, string Prefix) PlanFreshNativeOmmlNumber(
        Document document,
        Range insertionRange,
        string formulaId)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (insertionRange is null) throw new ArgumentNullException(nameof(insertionRange));
        if (string.IsNullOrWhiteSpace(formulaId))
            throw new ArgumentException("FormulaId is required.", nameof(formulaId));
        return ResolveDirectTableNumberPlan(
            document,
            insertionRange,
            formulaId,
            plannedOrdinal: null,
            plannedPrefix: null);
    }

    internal static (int Ordinal, string Prefix) ResolveDirectTableNumberPlan(
        Document document,
        Range formulaRange,
        string formulaId,
        int? plannedOrdinal,
        string? plannedPrefix)
    {
        if (plannedOrdinal.HasValue && plannedPrefix is not null)
            return (Math.Max(1, plannedOrdinal.Value), plannedPrefix);

        var format = ReadEquationNumberFormat(document);
        if (!format.UsesHeading
            && TryResolveContinuousDirectTableNumberPlan(
                document,
                formulaRange,
                out var continuousPlan))
            return continuousPlan;
        if (format.UsesHeading
            && TryResolveHeadingDirectTableNumberPlan(
                document,
                formulaRange,
                format,
                out var headingPlan))
            return headingPlan;

        var sequenceName = GetNativeEquationSequenceName(document);
        var existing = GetNativeEquationCaptionEntries(document, sequenceName)
            .Where(item => !string.Equals(
                item.FormulaId,
                formulaId,
                StringComparison.OrdinalIgnoreCase))
            .ToList();
        existing.Add(new NativeEquationCaptionEntry(
            formulaId,
            formulaRange.Start,
            string.Empty));
        var ordered = existing.OrderBy(item => item.Position).ToArray();
        var anchors = format.UsesHeading
            ? GetHeadingNumberAnchorsForFormatBatch(
                document,
                format.HeadingLevel,
                ordered)
            : Array.Empty<HeadingNumberAnchor>();
        var ordinalByScope = new Dictionary<int, int>();
        foreach (var item in ordered)
        {
            var scope = ResolveEquationNumberScope(item.Position, format, anchors);
            ordinalByScope.TryGetValue(scope.ScopePosition, out var ordinal);
            ordinal++;
            ordinalByScope[scope.ScopePosition] = ordinal;
            if (!string.Equals(
                    item.FormulaId,
                    formulaId,
                    StringComparison.OrdinalIgnoreCase))
                continue;
            return (
                plannedOrdinal ?? ordinal,
                plannedPrefix ?? scope.Prefix);
        }
        return (plannedOrdinal ?? 1, plannedPrefix ?? string.Empty);
    }

    private static bool TryResolveHeadingDirectTableNumberPlan(
        Document document,
        Range formulaRange,
        EquationNumberFormat format,
        out (int Ordinal, string Prefix) plan)
    {
        plan = (1, string.Empty);
        if (!format.UsesHeading) return false;

        Range? content = null;
        Range? headingSearch = null;
        Find? find = null;
        ParagraphFormat? findFormat = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        ListFormat? listFormat = null;
        Frames? frames = null;
        Range? scopeRange = null;
        Bookmarks? scopeBookmarks = null;
        try
        {
            content = document.Content;
            var formulaStart = Math.Max(content.Start, formulaRange.Start);
            var bestHeadingPosition = int.MinValue;
            string? bestHeadingNumber = null;

            for (var outlineLevel = 1; outlineLevel <= format.HeadingLevel; outlineLevel++)
            {
                var searchEnd = formulaStart;
                while (searchEnd > content.Start)
                {
                    Release(frames); frames = null;
                    Release(listFormat); listFormat = null;
                    Release(paragraphRange); paragraphRange = null;
                    Release(paragraph); paragraph = null;
                    Release(paragraphs); paragraphs = null;
                    Release(findFormat); findFormat = null;
                    Release(find); find = null;
                    Release(headingSearch); headingSearch = null;

                    headingSearch = document.Range(content.Start, searchEnd);
                    find = headingSearch.Find;
                    find.ClearFormatting();
                    find.Text = "^p";
                    find.Forward = false;
                    find.Wrap = WdFindWrap.wdFindStop;
                    find.Format = true;
                    findFormat = find.ParagraphFormat;
                    findFormat.OutlineLevel = (WdOutlineLevel)outlineLevel;
                    if (!find.Execute()) break;

                    paragraphs = headingSearch.Paragraphs;
                    if (paragraphs.Count == 0)
                    {
                        searchEnd = Math.Max(content.Start, headingSearch.Start - 1);
                        continue;
                    }
                    paragraph = paragraphs[1];
                    paragraphRange = paragraph.Range;
                    searchEnd = Math.Max(content.Start, paragraphRange.Start);
                    if ((bool)paragraphRange.get_Information(WdInformation.wdWithInTable))
                        continue;
                    try
                    {
                        frames = paragraphRange.Frames;
                        if (frames.Count > 0) continue;
                    }
                    catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }

                    var listNumber = string.Empty;
                    try
                    {
                        listFormat = paragraphRange.ListFormat;
                        listNumber = NormalizeHeadingNumberText(
                            listFormat.ListString,
                            outlineLevel);
                    }
                    catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                    var explicitNumber = !string.IsNullOrWhiteSpace(listNumber)
                        ? listNumber
                        : ParseHeadingNumberFromText(paragraphRange.Text, outlineLevel);
                    if (string.IsNullOrWhiteSpace(explicitNumber))
                    {
                        // An unnumbered heading is ambiguous: it can be a synthesized
                        // chapter in an otherwise unnumbered document or a title that
                        // the explicit-numbering scheme intentionally skips. Preserve
                        // the mature full-document resolver for that uncommon case.
                        return false;
                    }
                    if (paragraphRange.Start <= bestHeadingPosition) break;
                    if (outlineLevel < format.HeadingLevel)
                        explicitNumber += string.Concat(
                            Enumerable.Repeat(".0", format.HeadingLevel - outlineLevel));
                    bestHeadingPosition = paragraphRange.Start;
                    bestHeadingNumber = explicitNumber;
                    break;
                }
            }

            var prefix = bestHeadingNumber is null
                ? string.Join(".", Enumerable.Repeat("0", format.HeadingLevel))
                    + format.Separator
                : bestHeadingNumber + format.Separator;
            var scopeStart = bestHeadingPosition == int.MinValue
                ? content.Start
                : bestHeadingPosition;
            if (formulaStart <= scopeStart)
            {
                plan = (1, prefix);
                return true;
            }

            scopeRange = document.Range(scopeStart, formulaStart);
            scopeBookmarks = scopeRange.Bookmarks;
            var priorNumberCount = 0;
            for (var index = 1; index <= scopeBookmarks.Count; index++)
            {
                Bookmark? bookmark = null;
                try
                {
                    bookmark = scopeBookmarks[index];
                    if (TryFormulaIdFromBookmark(
                            bookmark.Name,
                            NativeNumberBookmarkPrefix,
                            out _))
                        priorNumberCount++;
                }
                finally { Release(bookmark); }
            }
            plan = (priorNumberCount + 1, prefix);
            return true;
        }
        catch
        {
            plan = (1, string.Empty);
            return false;
        }
        finally
        {
            Release(scopeBookmarks);
            Release(scopeRange);
            Release(frames);
            Release(listFormat);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(findFormat);
            Release(find);
            Release(headingSearch);
            Release(content);
        }
    }

    private static bool TryResolveContinuousDirectTableNumberPlan(
        Document document,
        Range formulaRange,
        out (int Ordinal, string Prefix) plan)
    {
        plan = (1, string.Empty);
        Bookmarks? tailBookmarks = null;
        Bookmark? tailNumberBookmark = null;
        Range? tailNumberRange = null;
        Range? content = null;
        Range? prefix = null;
        Fields? fields = null;
        Field? field = null;
        Range? code = null;
        try
        {
            // The normal interactive case appends after the last numbered formula.
            // Reuse the durable tail identity instead of enumerating every field in
            // the growing document just to count earlier VisualTeX SEQ fields.
            if (TryReadNativeEquationTailFormulaId(document, out var tailFormulaId))
            {
                tailBookmarks = document.Bookmarks;
                var tailNumberName = NativeNumberBookmarkName(tailFormulaId);
                if (tailBookmarks.Exists(tailNumberName))
                {
                    tailNumberBookmark = tailBookmarks[tailNumberName];
                    tailNumberRange = tailNumberBookmark.Range;
                    var tailText = NormalizeNativeEquationNumberText(
                        tailNumberRange.Text);
                    if (formulaRange.Start >= tailNumberRange.End
                        && int.TryParse(
                            tailText,
                            System.Globalization.NumberStyles.None,
                            System.Globalization.CultureInfo.InvariantCulture,
                            out var tailOrdinal)
                        && tailOrdinal > 0)
                    {
                        plan = (tailOrdinal + 1, string.Empty);
                        return true;
                    }
                }
            }

            content = document.Content;
            if (formulaRange.Start <= content.Start)
                return true;
            prefix = document.Range(content.Start, formulaRange.Start);
            fields = prefix.Fields;
            var priorSequenceCount = 0;
            for (var index = 1; index <= fields.Count; index++)
            {
                Release(code); code = null;
                Release(field); field = null;
                field = fields[index];
                // OLE objects themselves are EMBED fields; their equation number is
                // a separate SEQ. Reject EMBED before touching Field.Code because
                // reading embedded-object field code is disproportionately costly.
                if (field.Type == WdFieldType.wdFieldEmbed) continue;
                code = field.Code;
                if (IsVisualTeXSequenceFieldCode(code.Text))
                    priorSequenceCount++;
            }
            plan = (priorSequenceCount + 1, string.Empty);
            return true;
        }
        catch
        {
            plan = (1, string.Empty);
            return false;
        }
        finally
        {
            Release(code);
            Release(field);
            Release(fields);
            Release(prefix);
            Release(content);
            Release(tailNumberRange);
            Release(tailNumberBookmark);
            Release(tailBookmarks);
        }
    }

    private static Table EnsureNativeOmmlNumberTableHost(
        Document document,
        Range formulaRange,
        string formulaId,
        Range? cleanTableTemplateRange,
        out bool usedPreformattedTemplate,
        out Range? followingBodyParagraphMark,
        out string? followingBodyParagraphText)
    {
        usedPreformattedTemplate = false;
        followingBodyParagraphMark = null;
        followingBodyParagraphText = null;
        if (IsNumberedEquationTable(formulaRange))
        {
            TrimBenignEmptyRowsFromNumberedTable(document, formulaRange, formulaId);
            Tables? existingTables = null;
            Table? existing = null;
            Rows? existingRows = null;
            Columns? existingColumns = null;
            try
            {
                existingTables = formulaRange.Tables;
                if (existingTables.Count == 0)
                    throw new InvalidOperationException(
                        "The numbered OMML range reports table ownership without a table.");
                existing = existingTables[1];
                existingRows = existing.Rows;
                existingColumns = existing.Columns;
                if (existingColumns.Count == 3 && existingRows.Count > 1)
                {
                    // The oldest VisualTeX OMML hosts can be 2x3 (or carry more
                    // benign empty trailing rows) before any VTEq_* numbering alias
                    // exists. Trim only rows independently proven empty from this
                    // exact table; do not depend on FindNumberedEquationTable(),
                    // which intentionally resolves through the later visible-number
                    // bookmark and therefore cannot see this pre-scaffold fixture.
                    RemoveEmptyTrailingNumberedTableRows(existing);
                    Release(existingRows);
                    existingRows = existing.Rows;
                }
                if (existingRows.Count < 1 || existingColumns.Count != 3
                    || !TryGetManagedNumberTableRowIndex(existing, formulaRange, 2, out _))
                    throw new InvalidOperationException(
                        "The managed numbered OMML table no longer owns the formula's row.");
                NormalizeNativeOmmlCenterCellParagraphs(
                    document,
                    existing,
                    formulaRange,
                    formulaId);
                var result = existing;
                existing = null;
                return result;
            }
            finally
            {
                Release(existingColumns);
                Release(existingRows);
                Release(existing);
                Release(existingTables);
            }
        }

        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Range? prefixRange = null;
        Range? suffixRange = null;
        Range? sourceContent = null;
        Range? formattedContent = null;
        Range? tableAnchor = null;
        Range? documentContent = null;
        Range? followingContentProbe = null;
        Paragraphs? followingParagraphs = null;
        Paragraph? followingParagraph = null;
        Range? followingParagraphRange = null;
        Range? boundaryParagraphSeed = null;
        Paragraphs? anchorParagraphs = null;
        Paragraph? anchorParagraph = null;
        Range? anchorParagraphRange = null;
        ParagraphFormat? anchorFormat = null;
        TabStops? anchorTabs = null;
        Microsoft.Office.Interop.Word.Font? anchorFont = null;
        Frames? anchorFrames = null;
        Frame? anchorFrame = null;
        Cell? centerCell = null;
        Range? centerCellRange = null;
        Range? centerInsertion = null;
        Table? table = null;
        Tables? templateTables = null;
        Range? templateTableProbe = null;
        Rows? rows = null;
        Columns? columns = null;
        Range? copiedFormulaRange = null;
        var sourceDeleted = false;
        try
        {
            paragraphs = formulaRange.Paragraphs;
            if (paragraphs.Count != 1)
                throw new InvalidOperationException(
                    "VisualTeX cannot number native OMML spanning multiple paragraphs.");
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            if (RangeIsWhollyWithinTable(paragraphRange))
                throw new InvalidOperationException(
                    "VisualTeX refused to nest a numbered OMML table inside another table.");

            prefixRange = document.Range(paragraphRange.Start, formulaRange.Start);
            var editableEnd = Math.Max(paragraphRange.Start, paragraphRange.End - 1);
            suffixRange = document.Range(formulaRange.End, editableEnd);
            if (!IsNumberingParagraphAdornment(prefixRange.Text)
                || !IsNumberingParagraphAdornment(suffixRange.Text))
                throw new InvalidOperationException(
                    "A numbered display OMML formula must occupy its own paragraph.");

            WordCharacterFormatting bodyFormatting;
            Range? sourceParagraphMark = null;
            try
            {
                sourceParagraphMark = document.Range(paragraphRange.End - 1, paragraphRange.End);
                bodyFormatting = WordCharacterFormatting.Capture(sourceParagraphMark);
            }
            finally { Release(sourceParagraphMark); }

            // Copy only the resolved professional OMath, never the surrounding
            // source paragraph adornments. OLE→OMML staging can legally contain
            // TAB/line-break/TAB around the temporary formula; copying the whole
            // paragraph would persist those runs inside center cell (1,2), where
            // they shift the table to page X=0 after save/reopen and violate the
            // invariant that the center cell owns mathematical content only.
            sourceContent = formulaRange.Duplicate;
            formattedContent = sourceContent.FormattedText;

            // Create the table after the source paragraph first. This keeps the
            // original professional OMath intact until the center-cell copy has
            // been verified, so a COM failure cannot destroy the user's formula.
            var sourceParagraphStart = paragraphRange.Start;
            var tablePosition = paragraphRange.End;
            documentContent = document.Content;
            var sourceFollowedByTable = false;
            if (tablePosition < documentContent.End)
            {
                followingContentProbe = document.Range(
                    tablePosition,
                    Math.Min(documentContent.End, tablePosition + 1));
                sourceFollowedByTable = RangeIsWhollyWithinTable(followingContentProbe);
                if (!sourceFollowedByTable)
                {
                    followingParagraphs = followingContentProbe.Paragraphs;
                    if (followingParagraphs.Count == 1)
                    {
                        followingParagraph = followingParagraphs[1];
                        followingParagraphRange = followingParagraph.Range.Duplicate;
                        if (followingParagraphRange.Start == tablePosition)
                        {
                            // Track the existing paragraph's end through the local
                            // insertion. Its start can expand over Tables.Add at an
                            // adjacent boundary, while the surviving end mark still
                            // identifies the original paragraph, including a blank.
                            followingBodyParagraphText = followingParagraphRange.Text ?? string.Empty;
                            followingBodyParagraphMark = document.Range(
                                followingParagraphRange.End - 1,
                                followingParagraphRange.End);
                        }
                    }
                }
            }
            Release(followingParagraphRange);
            followingParagraphRange = null;
            Release(followingParagraph);
            followingParagraph = null;
            Release(followingParagraphs);
            followingParagraphs = null;
            Release(followingContentProbe);
            followingContentProbe = null;
            Release(documentContent);
            documentContent = null;

            if (sourceFollowedByTable)
            {
                // Word 2021 gives InsertParagraphAfter at a body->table boundary
                // affinity to the following table's first cell. A second
                // InsertParagraphBefore then stays in that same cell, so Tables.Add
                // silently creates a nested 1x3 inside the user's table. Create both
                // structural paragraphs while we are still unambiguously inside the
                // source body paragraph instead: the first inserted CR terminates the
                // source, the second becomes the table anchor, and the original CR is
                // retained after the new table as the mandatory separator.
                boundaryParagraphSeed = document.Range(editableEnd, editableEnd);
                boundaryParagraphSeed.InsertBefore("\r\r");
            }
            else
            {
                paragraphRange.InsertParagraphAfter();
            }

            documentContent = document.Content;
            tablePosition = Math.Max(
                documentContent.Start,
                Math.Min(tablePosition, documentContent.End - 1));
            tableAnchor = document.Range(
                tablePosition,
                Math.Min(documentContent.End, tablePosition + 1));
            anchorParagraphs = tableAnchor.Paragraphs;
            if (anchorParagraphs.Count != 1
                || (sourceFollowedByTable && RangeIsWhollyWithinTable(tableAnchor)))
                throw new InvalidOperationException(
                    "Word did not create an independent body paragraph for the OMML number table.");
            anchorParagraph = anchorParagraphs[1];
            anchorParagraphRange = anchorParagraph.Range.Duplicate;

            // InsertParagraphAfter inherits more than serialized pPr from the
            // source paragraph. In particular, a paragraph that just hosted an
            // MTDisplayEquation OLE can pass a stale live layout origin to the new
            // paragraph, making an otherwise normal inline table start at page X=0.
            // This paragraph was created by VisualTeX and is still empty, so detach
            // every paragraph-level layout characteristic before Tables.Add.
            try
            {
                anchorFrames = anchorParagraphRange.Frames;
                while (anchorFrames.Count > 0)
                {
                    Release(anchorFrame);
                    anchorFrame = anchorFrames[1];
                    anchorFrame.Delete();
                    Release(anchorFrame);
                    anchorFrame = null;
                    Release(anchorFrames);
                    anchorFrames = anchorParagraphRange.Frames;
                }
            }
            catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            object normalStyle = WdBuiltinStyle.wdStyleNormal;
            anchorParagraphRange.set_Style(ref normalStyle);
            anchorFormat = anchorParagraphRange.ParagraphFormat;
            try { anchorFormat.Reset(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            anchorFormat.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
            WordEquationParagraphLayout.ZeroIndents(anchorFormat);
            anchorFormat.SpaceBefore = 0f;
            anchorFormat.SpaceAfter = 0f;
            anchorFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
            anchorTabs = anchorFormat.TabStops;
            anchorTabs.ClearAll();
            anchorFont = anchorParagraphRange.Font;
            try { anchorFont.Reset(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            anchorFont.Hidden = 0;
            anchorFont.Position = 0;
            // Consume the dedicated empty body paragraph at a table boundary.
            // A collapsed Tables.Add leaves that paragraph behind as a second
            // separator; the original source paragraph mark is already retained.
            if (sourceFollowedByTable
                && !string.Equals(anchorParagraphRange.Text, "\r", StringComparison.Ordinal))
                throw new InvalidDataException("The dedicated OMML table anchor is not empty.");
            tableAnchor.SetRange(
                anchorParagraphRange.Start,
                sourceFollowedByTable ? anchorParagraphRange.End : anchorParagraphRange.Start);
            if (cleanTableTemplateRange is not null)
            {
                tableAnchor.FormattedText = cleanTableTemplateRange.FormattedText;
                Release(documentContent);
                documentContent = document.Content;
                templateTableProbe = document.Range(
                    tablePosition,
                    Math.Min(documentContent.End, tablePosition + 1));
                templateTables = templateTableProbe.Tables;
                if (templateTables.Count != 1)
                    throw new InvalidOperationException(
                        "Word did not materialize exactly one preformatted OMML numbering table.");
                table = templateTables[1];
                usedPreformattedTemplate = true;
            }
            else
            {
                table = document.Tables.Add(tableAnchor, 1, 3);
            }
            rows = table.Rows;
            columns = table.Columns;
            if (rows.Count != 1 || columns.Count != 3)
                throw new InvalidOperationException(
                    "Word did not create the required 1x3 OMML numbering table.");
            if (sourceFollowedByTable)
            {
                EnsureIndependentSeparatorBeforeFollowingTable(document, table);
                MarkOwnedNativeOmmlTableSeparator(document, table, formulaId);
            }

            // Geometry is reset on our empty anchor, while the number and cell
            // marks retain the source paragraph's body character appearance.
            Range? newTableRange = null;
            try { newTableRange = table.Range; bodyFormatting.Apply(newTableRange); }
            finally { Release(newTableRange); }

            centerCell = table.Cell(1, 2);
            centerCellRange = centerCell.Range;
            centerInsertion = centerCellRange.Duplicate;
            centerInsertion.End = Math.Max(
                centerInsertion.Start,
                centerInsertion.End - 1);
            centerInsertion.Collapse(WdCollapseDirection.wdCollapseStart);
            centerInsertion.FormattedText = formattedContent;

            OMaths? centerMaths = null;
            OMath? centerMath = null;
            try
            {
                Release(centerCellRange);
                centerCellRange = centerCell.Range;
                centerMaths = centerCellRange.OMaths;
                if (centerMaths.Count != 1)
                    throw new InvalidOperationException(
                        "Word did not preserve exactly one OMath in the center numbering cell.");
                centerMath = centerMaths[1];
                if (centerMath.Type != WdOMathType.wdOMathDisplay)
                    centerMath.Type = WdOMathType.wdOMathDisplay;
                copiedFormulaRange = centerMath.Range.Duplicate;
            }
            finally
            {
                Release(centerMath);
                Release(centerMaths);
            }

            // Only after the copied OMath is proven healthy do we remove the old
            // source content. Keep the now-empty source paragraph until the entire
            // 1x3 host, direct SEQ and FormulaId identity have been committed. Word
            // merges adjacent tables when this separator paragraph is deleted too
            // early; the post-commit spacing cleanup handles it safely.
            var oldEditable = document.Range(
                sourceParagraphStart,
                Math.Max(sourceParagraphStart, table.Range.Start - 1));
            try
            {
                oldEditable.Delete();
                sourceDeleted = true;
            }
            finally { Release(oldEditable); }

            // Deleting source content shifts the table. Re-resolve the live center
            // OMath from its cell before returning, matching the proven 1x3 path.
            Release(copiedFormulaRange);
            copiedFormulaRange = null;
            Release(centerCellRange);
            centerCellRange = centerCell.Range.Duplicate;
            OMaths? refreshedMaths = null;
            OMath? refreshedMath = null;
            try
            {
                refreshedMaths = centerCellRange.OMaths;
                if (refreshedMaths.Count != 1)
                    throw new InvalidOperationException(
                        "Word lost the center OMath after removing the source content.");
                refreshedMath = refreshedMaths[1];
                if (refreshedMath.Type != WdOMathType.wdOMathDisplay)
                    refreshedMath.Type = WdOMathType.wdOMathDisplay;
                copiedFormulaRange = refreshedMath.Range.Duplicate;
            }
            finally
            {
                Release(refreshedMath);
                Release(refreshedMaths);
            }

            formulaRange.SetRange(
                copiedFormulaRange.Start,
                copiedFormulaRange.End);
            var result = table;
            table = null;
            return result;
        }
        catch
        {
            if (!sourceDeleted && table is not null)
            {
                Range? rollback = null;
                try
                {
                    rollback = table.Range;
                    rollback.Delete();
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                finally { Release(rollback); }
            }
            throw;
        }
        finally
        {
            Release(copiedFormulaRange);
            Release(columns);
            Release(templateTables);
            Release(templateTableProbe);
            Release(rows);
            Release(table);
            Release(centerInsertion);
            Release(centerCellRange);
            Release(centerCell);
            Release(anchorFrame);
            Release(anchorFrames);
            Release(anchorFont);
            Release(anchorTabs);
            Release(anchorFormat);
            Release(anchorParagraphRange);
            Release(anchorParagraph);
            Release(anchorParagraphs);
            Release(boundaryParagraphSeed);
            Release(followingParagraphRange);
            Release(followingParagraph);
            Release(followingParagraphs);
            Release(followingContentProbe);
            Release(documentContent);
            Release(tableAnchor);
            Release(formattedContent);
            Release(sourceContent);
            Release(suffixRange);
            Release(prefixRange);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
        }
    }

    internal static string NativeOmmlOwnedSeparatorBookmarkName(string formulaId)
        => "VTEqSep_" + Guid.Parse(formulaId).ToString("N");

    internal static bool IsExactOwnedNativeOmmlSeparator(
        int tableEnd, int start, int end, string? text, bool withinTable)
        => start == tableEnd && end > start && end - start == 1
            && string.Equals(text, "\r", StringComparison.Ordinal) && !withinTable;

    private static void MarkOwnedNativeOmmlTableSeparator(
        Document document, Table table, string formulaId)
    {
        Range? tableRange = null;
        Range? separator = null;
        Bookmarks? bookmarks = null;
        Bookmark? marker = null;
        Range? marked = null;
        try
        {
            tableRange = table.Range;
            separator = document.Range(tableRange.End, tableRange.End + 1);
            if (!IsExactOwnedNativeOmmlSeparator(tableRange.End,
                    separator.Start, separator.End, separator.Text,
                    RangeIsWhollyWithinTable(separator)))
                throw new InvalidDataException("The generated OMML table separator is not a body paragraph.");
            bookmarks = document.Bookmarks;
            var name = NativeOmmlOwnedSeparatorBookmarkName(formulaId);
            if (bookmarks.Exists(name))
                throw new InvalidDataException("An OMML table separator identity already exists before creation.");
            marker = bookmarks.Add(name, separator);
            marked = marker.Range;
            if (marked.Start != separator.Start || marked.End != separator.End)
                throw new InvalidDataException("Word did not retain the owned OMML separator identity.");
        }
        finally { Release(marked); Release(marker); Release(bookmarks); Release(separator); Release(tableRange); }
    }

    internal static bool HasExactOwnedNativeOmmlTableSeparator(
        Document document, Table table, string formulaId)
    {
        Bookmarks? bookmarks = null;
        Bookmark? marker = null;
        Range? range = null;
        Range? tableRange = null;
        try
        {
            bookmarks = document.Bookmarks;
            var name = NativeOmmlOwnedSeparatorBookmarkName(formulaId);
            if (!bookmarks.Exists(name)) return false;
            marker = bookmarks[name];
            range = marker.Range;
            tableRange = table.Range;
            return range.StoryType == tableRange.StoryType
                && IsExactOwnedNativeOmmlSeparator(tableRange.End,
                    range.Start, range.End, range.Text, RangeIsWhollyWithinTable(range));
        }
        finally { Release(tableRange); Release(range); Release(marker); Release(bookmarks); }
    }

    private static void EnsureIndependentSeparatorBeforeFollowingTable(
        Document document,
        Table table)
    {
        Range? tableRange = null;
        Range? content = null;
        Range? separator = null;
        Range? following = null;
        Tables? followingTables = null;
        Table? followingTable = null;
        Range? followingRange = null;
        try
        {
            tableRange = table.Range;
            content = document.Content;
            // The new body host must be a top-level table. A nested 1x3 can
            // satisfy its own Rows/Columns checks while corrupting a user's cell.
            if (table.NestingLevel != 1 || tableRange.End + 1 >= content.End)
                throw new InvalidDataException(
                    "The new OMML number table is not independent of the following user table.");
            separator = document.Range(tableRange.End, tableRange.End + 1);
            if (!string.Equals(separator.Text, "\r", StringComparison.Ordinal)
                || RangeIsWhollyWithinTable(separator))
                throw new InvalidDataException(
                    "Word did not retain the body separator between the OMML number table and the following table.");

            // Resolve only the next character, without scanning the document or
            // trusting a Cell/Table RCW retained across Tables.Add.
            following = document.Range(separator.End, separator.End + 1);
            followingTables = following.Tables;
            var independent = false;
            for (var index = 1; index <= followingTables.Count; index++)
            {
                Release(followingRange); followingRange = null;
                Release(followingTable); followingTable = followingTables[index];
                followingRange = followingTable.Range;
                if (followingRange.StoryType == tableRange.StoryType
                    && followingRange.Start == separator.End
                    && followingRange.End > followingRange.Start
                    && followingTable.NestingLevel == 1)
                {
                    independent = true;
                    break;
                }
            }
            if (!independent)
                throw new InvalidDataException(
                    "The original following table is no longer a separate top-level table.");
        }
        finally
        {
            Release(followingRange);
            Release(followingTable);
            Release(followingTables);
            Release(following);
            Release(separator);
            Release(content);
            Release(tableRange);
        }
    }

    private static void NormalizeNativeOmmlCenterCellParagraphs(
        Document document,
        Table table,
        Range formulaRange,
        string formulaId)
    {
        Cell? centerCell = null;
        Range? centerCellRange = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        OMaths? maths = null;
        InlineShapes? shapes = null;
        Fields? fields = null;
        Bookmarks? bookmarks = null;
        Frames? frames = null;
        Range? deleteRange = null;
        OMaths? refreshedMaths = null;
        OMath? refreshedMath = null;
        Range? refreshedRange = null;
        try
        {
            centerCell = table.Cell(
                GetManagedNumberTableRowIndex(table, formulaRange, 2), 2);
            centerCellRange = centerCell.Range;
            paragraphs = centerCellRange.Paragraphs;
            if (paragraphs.Count <= 1) return;

            var formulaParagraphIndex = 0;
            for (var index = 1; index <= paragraphs.Count; index++)
            {
                Release(paragraphRange); paragraphRange = null;
                Release(paragraph); paragraph = null;
                Release(maths); maths = null;
                paragraph = paragraphs[index];
                paragraphRange = paragraph.Range.Duplicate;
                maths = paragraphRange.OMaths;
                var ownsFormula = formulaRange.Start >= paragraphRange.Start
                    && formulaRange.End <= paragraphRange.End;
                if (maths.Count > 0 || ownsFormula)
                {
                    if (maths.Count != 1 || formulaParagraphIndex != 0)
                        throw new InvalidOperationException(
                            "The legacy numbered OMML center cell contains more than one mathematical paragraph.");
                    formulaParagraphIndex = index;
                }
            }
            if (formulaParagraphIndex == 0)
                throw new InvalidOperationException(
                    "The legacy numbered OMML center cell has no paragraph owning the formula.");

            // Validate every extra paragraph before mutating anything. The final
            // paragraph of a Word table cell is mandatory and cannot itself be
            // deleted; once all extras are proven empty, normalization is performed
            // by deleting only the paragraph separators so the mathematical
            // paragraph merges into the cell's mandatory final paragraph.
            var expectedFormulaBookmark = WordOmmlFormulaStore.BookmarkName(formulaId);
            var detachFormulaIdentity = false;
            for (var index = paragraphs.Count; index >= 1; index--)
            {
                if (index == formulaParagraphIndex) continue;
                Release(frames); frames = null;
                Release(bookmarks); bookmarks = null;
                Release(fields); fields = null;
                Release(shapes); shapes = null;
                Release(maths); maths = null;
                Release(paragraphRange); paragraphRange = null;
                Release(paragraph); paragraph = null;
                paragraph = paragraphs[index];
                paragraphRange = paragraph.Range.Duplicate;
                maths = paragraphRange.OMaths;
                shapes = paragraphRange.InlineShapes;
                fields = paragraphRange.Fields;
                bookmarks = paragraphRange.Bookmarks;
                frames = paragraphRange.Frames;
                var carriesOnlyFormulaIdentity = true;
                for (var bookmarkIndex = 1; bookmarkIndex <= bookmarks.Count; bookmarkIndex++)
                {
                    Bookmark? candidateBookmark = null;
                    try
                    {
                        candidateBookmark = bookmarks[bookmarkIndex];
                        if (!string.Equals(
                                candidateBookmark.Name,
                                expectedFormulaBookmark,
                                StringComparison.OrdinalIgnoreCase))
                        {
                            carriesOnlyFormulaIdentity = false;
                            break;
                        }
                    }
                    finally { Release(candidateBookmark); }
                }
                if (maths.Count != 0
                    || shapes.Count != 0
                    || fields.Count != 0
                    || !carriesOnlyFormulaIdentity
                    || frames.Count != 0
                    || !ContainsOnlyStructuralWordText(paragraphRange.Text))
                    throw new InvalidOperationException(
                        "VisualTeX refused to remove a non-empty legacy paragraph from the OMML number table center cell.");
                detachFormulaIdentity |= bookmarks.Count > 0;
            }
            if (detachFormulaIdentity)
                DeleteBookmarkOnly(document, expectedFormulaBookmark);

            while (true)
            {
                Release(paragraphs); paragraphs = null;
                Release(centerCellRange); centerCellRange = null;
                centerCellRange = centerCell.Range;
                paragraphs = centerCellRange.Paragraphs;
                if (paragraphs.Count <= 1) break;

                formulaParagraphIndex = 0;
                for (var index = 1; index <= paragraphs.Count; index++)
                {
                    Release(maths); maths = null;
                    Release(paragraphRange); paragraphRange = null;
                    Release(paragraph); paragraph = null;
                    paragraph = paragraphs[index];
                    paragraphRange = paragraph.Range.Duplicate;
                    maths = paragraphRange.OMaths;
                    if (maths.Count == 0) continue;
                    if (maths.Count != 1 || formulaParagraphIndex != 0)
                        throw new InvalidOperationException(
                            "The legacy numbered OMML center cell changed to multiple mathematical paragraphs while merging separators.");
                    formulaParagraphIndex = index;
                }
                if (formulaParagraphIndex == 0)
                    throw new InvalidOperationException(
                        "The legacy numbered OMML center formula disappeared while merging empty paragraphs.");

                // If an empty paragraph follows the formula, remove the formula
                // paragraph's final ¶ so it merges forward. If all empty paragraphs
                // precede the formula, remove the immediately preceding ¶ instead.
                var separatorOwnerIndex = formulaParagraphIndex < paragraphs.Count
                    ? formulaParagraphIndex
                    : formulaParagraphIndex - 1;
                if (separatorOwnerIndex < 1)
                    throw new InvalidOperationException(
                        "Word exposed multiple center-cell paragraphs without a removable paragraph separator.");
                Release(paragraphRange); paragraphRange = null;
                Release(paragraph); paragraph = null;
                paragraph = paragraphs[separatorOwnerIndex];
                paragraphRange = paragraph.Range.Duplicate;
                var separatorStart = Math.Max(
                    paragraphRange.Start,
                    paragraphRange.End - 1);
                deleteRange = document.Range(separatorStart, paragraphRange.End);
                if (!string.Equals(deleteRange.Text, "\r", StringComparison.Ordinal))
                    throw new InvalidOperationException(
                        "The legacy OMML center-cell separator was not an ordinary paragraph mark.");
                deleteRange.Delete();
                Release(deleteRange); deleteRange = null;
            }

            Release(centerCellRange); centerCellRange = null;
            centerCellRange = centerCell.Range;
            refreshedMaths = centerCellRange.OMaths;
            if (refreshedMaths.Count != 1)
                throw new InvalidOperationException(
                    "Word did not retain exactly one center OMath after legacy paragraph cleanup.");
            refreshedMath = refreshedMaths[1];
            refreshedRange = refreshedMath.Range.Duplicate;
            formulaRange.SetRange(refreshedRange.Start, refreshedRange.End);

            Release(paragraphs); paragraphs = null;
            paragraphs = centerCellRange.Paragraphs;
            if (paragraphs.Count != 1)
                throw new InvalidOperationException(
                    $"The legacy OMML center cell did not converge to one paragraph; remaining={paragraphs.Count}.");
        }
        finally
        {
            Release(refreshedRange);
            Release(refreshedMath);
            Release(refreshedMaths);
            Release(deleteRange);
            Release(frames);
            Release(bookmarks);
            Release(fields);
            Release(shapes);
            Release(maths);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(centerCellRange);
            Release(centerCell);
        }
    }

    internal static bool CleanupNativeOmmlTablePrecedingParagraph(
        Document document,
        string formulaId)
    {
        Table? table = null;
        Rows? rows = null;
        Columns? columns = null;
        try
        {
            table = FindNumberedEquationTable(document, formulaId);
            if (table is null) return false;
            rows = table.Rows;
            columns = table.Columns;
            if (rows.Count != 1 || columns.Count != 3)
                return false;
            RemoveEmptyBodyParagraphImmediatelyBeforeTable(
                document,
                table,
                formulaId);
            return true;
        }
        catch
        {
            // The direct-table host is already durable. A spacing cleanup failure
            // must never route that formula into retired caption/Shape cleanup or
            // turn successful insertion into a destructive failure.
            return true;
        }
        finally
        {
            Release(columns);
            Release(rows);
            Release(table);
        }
    }

    internal static bool IsEmptyGeneratedNativeMathShell(
        int contentStart, int contentEnd, int mathStart, int mathEnd, string? text)
        => contentStart == contentEnd && mathStart == contentStart
            && mathEnd == contentStart && string.IsNullOrEmpty(text);

    internal static void RemoveEmptyBodyParagraphImmediatelyBeforeTable(
        Document document,
        Table table,
        string formulaId,
        bool cleanupFreshOmmlSource = false)
    {
        Range? tableRange = null;
        Range? probe = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Range? paragraphContent = null;
        InlineShapes? shapes = null;
        OMaths? maths = null;
        Fields? fields = null;
        Bookmarks? bookmarks = null;
        Frames? frames = null;
        Range? documentContent = null;
        Range? previousTableProbe = null;
        try
        {
            var traceSpacing = string.Equals(
                Environment.GetEnvironmentVariable("VISUALTEX_NUMBERED_PERF_TRACE"),
                "1",
                StringComparison.Ordinal);
            tableRange = table.Range;
            if (traceSpacing)
                TraceNumberingPerformance(
                    $"[perf] cleanup-before-table enter formulaId={formulaId} table={tableRange.Start}:{tableRange.End}");
            if (tableRange.Start <= document.Content.Start)
            {
                if (traceSpacing) TraceNumberingPerformance("[perf] cleanup-before-table return-at-document-start");
                return;
            }
            probe = document.Range(tableRange.Start - 1, tableRange.Start);
            if ((bool)probe.get_Information(WdInformation.wdWithInTable))
            {
                if (traceSpacing) TraceNumberingPerformance("[perf] cleanup-before-table return-probe-in-table");
                return;
            }
            paragraphs = probe.Paragraphs;
            if (paragraphs.Count != 1)
            {
                if (traceSpacing) TraceNumberingPerformance($"[perf] cleanup-before-table return-paragraph-count={paragraphs.Count}");
                return;
            }
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            if (paragraphRange.End != tableRange.Start
                || !IsNumberingParagraphAdornment(paragraphRange.Text))
            {
                if (traceSpacing)
                    TraceNumberingPerformance(
                        $"[perf] cleanup-before-table return-paragraph-shape paragraph={paragraphRange.Start}:{paragraphRange.End} text='{(paragraphRange.Text ?? string.Empty).Replace("\r", "<CR>").Replace("\a", "<CELL>")}'");
                return;
            }
            // Word treats Paragraph.Range.End at a table boundary as having affinity
            // with the following table. Querying OMaths/Fields/InlineShapes on the
            // full one-character "\r" paragraph can therefore report objects that
            // actually live in the next table and falsely protect this generated
            // blank source paragraph. Inspect only the paragraph content before its
            // final paragraph mark; for a truly empty paragraph this is a collapsed
            // range at paragraphRange.Start with no affinity to the following table.
            paragraphContent = document.Range(
                paragraphRange.Start,
                Math.Max(paragraphRange.Start, paragraphRange.End - 1));
            shapes = paragraphContent.InlineShapes;
            maths = paragraphContent.OMaths;
            fields = paragraphContent.Fields;
            bookmarks = paragraphContent.Bookmarks;
            frames = paragraphContent.Frames;
            if (traceSpacing)
                TraceNumberingPerformance(
                    $"[perf] cleanup-before-table formulaId={formulaId} paragraph={paragraphRange.Start}:{paragraphRange.End} content={paragraphContent.Start}:{paragraphContent.End} shapes={shapes.Count} maths={maths.Count} fields={fields.Count} bookmarks={bookmarks.Count} frames={frames.Count}");
            var hasMathContent = maths.Count != 0;
            if (hasMathContent && cleanupFreshOmmlSource)
            {
                // Deleting the original OMath text can leave an empty math shell
                // on its generated source paragraph in Word 2021. It serializes
                // no formula but remains in OMaths until this paragraph is removed.
                // Only this freshly created, otherwise empty source may be cleaned;
                // nonempty neighbours and pre-existing user placeholders stay safe.
                hasMathContent = false;
                for (var index = 1; index <= maths.Count; index++)
                {
                    OMath? math = null;
                    Range? mathRange = null;
                    try
                    {
                        math = maths[index];
                        mathRange = math.Range;
                        if (!IsEmptyGeneratedNativeMathShell(
                                paragraphContent.Start, paragraphContent.End,
                                mathRange.Start, mathRange.End, mathRange.Text))
                        {
                            hasMathContent = true;
                            break;
                        }
                    }
                    finally { Release(mathRange); Release(math); }
                }
            }
            if (shapes.Count != 0
                || hasMathContent
                || fields.Count != 0
                || frames.Count != 0)
            {
                if (traceSpacing) TraceNumberingPerformance("[perf] cleanup-before-table protected-by-content");
                return;
            }

            var expectedIdentity = WordOmmlFormulaStore.BookmarkName(formulaId);
            var carriesExpectedIdentity = false;
            for (var index = 1; index <= bookmarks.Count; index++)
            {
                Bookmark? candidate = null;
                try
                {
                    candidate = bookmarks[index];
                    if (!string.Equals(
                            candidate.Name,
                            expectedIdentity,
                            StringComparison.OrdinalIgnoreCase))
                        return;
                    carriesExpectedIdentity = true;
                }
                finally { Release(candidate); }
            }
            if (carriesExpectedIdentity)
                DeleteBookmarkOnly(document, expectedIdentity);

            // A paragraph between two Word tables is structural: deleting it makes
            // Word merge the two independent 1x3 hosts into one 2x3 table. This case
            // occurs when the user inserts the next numbered equation at the typing
            // paragraph immediately after an earlier numbered equation. Keep that
            // separator, but collapse it to a visually negligible 1pt zero-width
            // line. Ordinary empty body paragraphs (including the user's reported
            // blank line between text paragraphs) are still removed completely.
            documentContent = document.Content;
            if (paragraphRange.Start > documentContent.Start)
            {
                previousTableProbe = document.Range(
                    paragraphRange.Start - 1,
                    paragraphRange.Start);
                if ((bool)previousTableProbe.get_Information(
                        WdInformation.wdWithInTable))
                {
                    CompactNativeOmmlTableSeparatorParagraph(paragraphRange);
                    return;
                }
            }
            if (traceSpacing) TraceNumberingPerformance("[perf] cleanup-before-table delete-empty-source-paragraph");
            paragraphRange.Delete();
        }
        finally
        {
            Release(previousTableProbe);
            Release(documentContent);
            Release(frames);
            Release(bookmarks);
            Release(fields);
            Release(maths);
            Release(shapes);
            Release(paragraphContent);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(probe);
            Release(tableRange);
        }
    }

    internal static bool CompactManagedNativeOmmlTableSeparatorBefore(
        Document document,
        string formulaId)
    {
        Table? table = null;
        Range? tableRange = null;
        Range? separatorProbe = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Tables? paragraphTables = null;
        InlineShapes? shapes = null;
        OMaths? maths = null;
        Fields? fields = null;
        Bookmarks? bookmarks = null;
        Frames? frames = null;
        Range? previousTableProbe = null;
        Tables? previousTables = null;
        Table? previousTable = null;
        try
        {
            table = FindNumberedEquationTable(document, formulaId);
            if (table is null || table.Rows.Count != 1 || table.Columns.Count != 3)
                return false;
            tableRange = table.Range;
            if (tableRange.Start <= document.Content.Start) return false;

            separatorProbe = document.Range(tableRange.Start - 1, tableRange.Start);
            if (RangeIsWhollyWithinTable(separatorProbe))
                return false;
            paragraphs = separatorProbe.Paragraphs;
            if (paragraphs.Count != 1) return false;
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            if (paragraphRange.End != tableRange.Start
                || !IsNumberingParagraphAdornment(paragraphRange.Text))
                return false;

            paragraphTables = paragraphRange.Tables;
            shapes = paragraphRange.InlineShapes;
            maths = paragraphRange.OMaths;
            fields = paragraphRange.Fields;
            bookmarks = paragraphRange.Bookmarks;
            frames = paragraphRange.Frames;
            if (paragraphTables.Count != 0
                || shapes.Count != 0
                || maths.Count != 0
                || fields.Count != 0
                || bookmarks.Count != 0
                || frames.Count != 0
                || paragraphRange.Start <= document.Content.Start)
                return false;

            previousTableProbe = document.Range(
                paragraphRange.Start - 1,
                paragraphRange.Start);
            if (!RangeIsWhollyWithinTable(previousTableProbe))
                return false;
            previousTables = previousTableProbe.Tables;
            if (previousTables.Count != 1) return false;
            previousTable = previousTables[1];
            if (!IsManagedNativeOmmlDirectTable(previousTable)) return false;

            CompactNativeOmmlTableSeparatorParagraph(paragraphRange);
            return true;
        }
        catch
        {
            return false;
        }
        finally
        {
            Release(previousTable);
            Release(previousTables);
            Release(previousTableProbe);
            Release(frames);
            Release(bookmarks);
            Release(fields);
            Release(maths);
            Release(shapes);
            Release(paragraphTables);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(separatorProbe);
            Release(tableRange);
            Release(table);
        }
    }

    private static void RemoveGeneratedPostTableParagraphBeforeKnownContent(
        Document document,
        Table table,
        Range originalFollowingMark,
        string originalFollowingText)
    {
        Range? tableRange = null;
        Range? emptyProbe = null;
        Paragraphs? emptyParagraphs = null;
        Paragraph? emptyParagraph = null;
        Range? emptyRange = null;
        Range? nextProbe = null;
        Paragraphs? nextParagraphs = null;
        Paragraph? nextParagraph = null;
        Range? nextRange = null;
        Range? paragraphMergeGuardRange = null;
        try
        {
            tableRange = table.Range;
            var contentEnd = document.Content.End;
            if (originalFollowingMark.StoryType != tableRange.StoryType
                || originalFollowingMark.End <= tableRange.End
                || originalFollowingMark.End > contentEnd)
                throw new InvalidDataException("The original paragraph following the OMML table lost its boundary.");

            // Re-resolve from the surviving end, not the captured range's start:
            // inserting exactly at that start can expand Word's live range. This
            // also distinguishes the user's original blank line from our anchor.
            nextProbe = document.Range(originalFollowingMark.End - 1, originalFollowingMark.End);
            nextParagraphs = nextProbe.Paragraphs;
            if (nextParagraphs.Count != 1
                || RangeIsWhollyWithinTable(nextProbe))
                throw new InvalidDataException("The original paragraph following the OMML table is no longer ordinary body content.");
            nextParagraph = nextParagraphs[1];
            nextRange = nextParagraph.Range.Duplicate;
            if (nextRange.End != originalFollowingMark.End
                || !string.Equals(nextRange.Text ?? string.Empty, originalFollowingText, StringComparison.Ordinal))
                throw new InvalidDataException("The original paragraph following the OMML table changed during insertion.");
            if (nextRange.Start == tableRange.End) return;

            // Deleting the paragraph mark before a paragraph whose text begins
            // with ordinary whitespace makes Word 2021 silently trim that user
            // whitespace. A short-lived non-whitespace guard prevents that merge
            // normalization. It is removed immediately after the structural mark,
            // and the original paragraph is then re-resolved and compared exactly.
            const string paragraphMergeGuard = "\uE000";
            var guardsLeadingWhitespace = originalFollowingText.Length > 0
                && (originalFollowingText[0] == ' '
                    || originalFollowingText[0] == '\t');
            if (guardsLeadingWhitespace)
            {
                paragraphMergeGuardRange = document.Range(
                    nextRange.Start,
                    nextRange.Start + 1);
                if (!string.Equals(
                        paragraphMergeGuardRange.Text,
                        originalFollowingText.Substring(0, 1),
                        StringComparison.Ordinal))
                    throw new InvalidDataException(
                        "The original paragraph leading whitespace lost its exact owner.");
                paragraphMergeGuardRange.Text = paragraphMergeGuard;
                if (!string.Equals(
                        nextRange.Text ?? string.Empty,
                        paragraphMergeGuard + originalFollowingText.Substring(1),
                        StringComparison.Ordinal))
                    throw new InvalidDataException(
                        "The original paragraph could not be protected before removing the generated OMML table anchor.");
                Release(paragraphMergeGuardRange);
                paragraphMergeGuardRange = null;
            }

            emptyProbe = document.Range(
                tableRange.End,
                Math.Min(contentEnd, tableRange.End + 1));
            if (RangeIsWhollyWithinTable(emptyProbe))
                throw new InvalidDataException("The generated OMML table anchor is no longer a body paragraph.");
            emptyParagraphs = emptyProbe.Paragraphs;
            if (emptyParagraphs.Count != 1)
                throw new InvalidDataException("The generated OMML table anchor has an ambiguous paragraph owner.");
            emptyParagraph = emptyParagraphs[1];
            emptyRange = emptyParagraph.Range.Duplicate;
            if (emptyRange.Start != tableRange.End
                || emptyRange.End != nextRange.Start
                || !string.Equals(emptyRange.Text, "\r", StringComparison.Ordinal)
                || !IsPlainNativeOmmlBodyParagraph(
                    document,
                    emptyRange,
                    allowCompactTailBookmark: false))
                throw new InvalidDataException("The generated OMML table anchor contains protected content or lost its original following paragraph.");

            // Only this newly inserted, content-free anchor is removed. The live
            // original paragraph and all its formatting/bookmarks remain intact,
            // even when it is empty or is the terminal body paragraph.
            TraceNumberingPerformance($"[perf] remove-owned-post-table-anchor generated={emptyRange.Start}:{emptyRange.End} original={nextRange.Start}:{nextRange.End}");
            emptyRange.Delete();

            if (guardsLeadingWhitespace)
            {
                var contentEndAfterAnchorRemoval = document.Content.End;
                paragraphMergeGuardRange = document.Range(
                    tableRange.End,
                    Math.Min(contentEndAfterAnchorRemoval, tableRange.End + 1));
                if (!string.Equals(
                        paragraphMergeGuardRange.Text,
                        paragraphMergeGuard,
                        StringComparison.Ordinal))
                    throw new InvalidDataException(
                        "The OMML table anchor merge guard lost its exact owner.");
                paragraphMergeGuardRange.Text = originalFollowingText.Substring(0, 1);
            }

            Release(nextRange); nextRange = null;
            Release(nextParagraph); nextParagraph = null;
            Release(nextParagraphs); nextParagraphs = null;
            Release(nextProbe); nextProbe = null;
            contentEnd = document.Content.End;
            if (originalFollowingMark.End <= tableRange.End
                || originalFollowingMark.End > contentEnd)
                throw new InvalidDataException(
                    "The original paragraph following the OMML table lost its boundary after anchor removal.");
            nextProbe = document.Range(
                originalFollowingMark.End - 1,
                originalFollowingMark.End);
            nextParagraphs = nextProbe.Paragraphs;
            if (nextParagraphs.Count != 1
                || RangeIsWhollyWithinTable(nextProbe))
                throw new InvalidDataException(
                    "The original paragraph following the OMML table lost its body owner after anchor removal.");
            nextParagraph = nextParagraphs[1];
            nextRange = nextParagraph.Range.Duplicate;
            if (nextRange.Start != tableRange.End
                || nextRange.End != originalFollowingMark.End
                || !string.Equals(nextRange.Text ?? string.Empty, originalFollowingText, StringComparison.Ordinal))
                throw new InvalidDataException("The original paragraph was not preserved after removing the generated OMML table anchor.");
        }
        finally
        {
            Release(paragraphMergeGuardRange);
            Release(nextRange);
            Release(nextParagraph);
            Release(nextParagraphs);
            Release(nextProbe);
            Release(emptyRange);
            Release(emptyParagraph);
            Release(emptyParagraphs);
            Release(emptyProbe);
            Release(tableRange);
        }
    }

    internal static void CleanupGeneratedNativeOmmlTypingTailBeforeFollowingTable(
        Document document,
        string formulaId,
        Table? knownDirectTable = null)
    {
        var releaseTable = knownDirectTable is null;
        Table? table = knownDirectTable;
        Range? tableRange = null;
        Range? typingProbe = null;
        Paragraphs? typingParagraphs = null;
        Paragraph? typingParagraph = null;
        Range? typingRange = null;
        Range? separatorProbe = null;
        Paragraphs? separatorParagraphs = null;
        Paragraph? separatorParagraph = null;
        Range? separatorRange = null;
        Range? nextTableProbe = null;
        Tables? nextTables = null;
        Table? nextTable = null;
        try
        {
            if (table is null)
                table = FindNumberedEquationTable(document, formulaId);
            if (table is null || !IsManagedNativeOmmlDirectTable(table)) return;
            tableRange = table.Range;
            var contentEnd = document.Content.End;
            if (tableRange.End >= contentEnd) return;

            typingProbe = document.Range(
                tableRange.End,
                Math.Min(contentEnd, tableRange.End + 1));
            if ((bool)typingProbe.get_Information(WdInformation.wdWithInTable))
                return;
            typingParagraphs = typingProbe.Paragraphs;
            if (typingParagraphs.Count != 1) return;
            typingParagraph = typingParagraphs[1];
            typingRange = typingParagraph.Range.Duplicate;
            if (typingRange.Start != tableRange.End
                || !IsPlainNativeOmmlBodyParagraph(
                    document,
                    typingRange,
                    allowCompactTailBookmark: true))
                return;

            // A single paragraph after the last table is the user's ordinary typing
            // line and must remain. Remove it only when a second, already compacted
            // structural paragraph follows and that paragraph is immediately before
            // another managed direct-SEQ 1x3 table.
            if (typingRange.End >= contentEnd) return;
            separatorProbe = document.Range(
                typingRange.End,
                Math.Min(contentEnd, typingRange.End + 1));
            if ((bool)separatorProbe.get_Information(WdInformation.wdWithInTable))
                return;
            separatorParagraphs = separatorProbe.Paragraphs;
            if (separatorParagraphs.Count != 1) return;
            separatorParagraph = separatorParagraphs[1];
            separatorRange = separatorParagraph.Range.Duplicate;
            if (separatorRange.Start != typingRange.End
                || !IsPlainNativeOmmlBodyParagraph(
                    document,
                    separatorRange,
                    allowCompactTailBookmark: true)
                || !IsCompactNativeOmmlBodyParagraph(separatorRange)
                || separatorRange.End >= contentEnd)
                return;

            nextTableProbe = document.Range(
                separatorRange.End,
                Math.Min(contentEnd, separatorRange.End + 1));
            if (!(bool)nextTableProbe.get_Information(WdInformation.wdWithInTable))
                return;
            nextTables = nextTableProbe.Tables;
            if (nextTables.Count != 1) return;
            nextTable = nextTables[1];
            if (!IsManagedNativeOmmlDirectTable(nextTable)) return;

            typingRange.Delete();
        }
        catch (Exception ignored)
        {
            // The numbered tables and their mandatory compact separator are already
            // durable. Failure to remove one generated empty tail must not damage
            // either formula or route into a legacy numbering path.
            IgnoredErrors.Ignore(ignored);
        }
        finally
        {
            Release(nextTable);
            Release(nextTables);
            Release(nextTableProbe);
            Release(separatorRange);
            Release(separatorParagraph);
            Release(separatorParagraphs);
            Release(separatorProbe);
            Release(typingRange);
            Release(typingParagraph);
            Release(typingParagraphs);
            Release(typingProbe);
            Release(tableRange);
            if (releaseTable) Release(table);
        }
    }

    internal static int MergeAdjacentManagedNativeOmmlNumberTableRows(
        Document document,
        IReadOnlyList<string> formulaIds)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (formulaIds is null) throw new ArgumentNullException(nameof(formulaIds));

        var orderedIds = formulaIds
            .Where(formulaId => !string.IsNullOrWhiteSpace(formulaId))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        var mergedBoundaries = 0;
        for (var index = 1; index < orderedIds.Length; index++)
        {
            Table? previousTable = null;
            Table? nextTable = null;
            Range? previousTableRange = null;
            Range? nextTableRange = null;
            Range? separator = null;
            Tables? separatorTables = null;
            InlineShapes? separatorShapes = null;
            OMaths? separatorMaths = null;
            Fields? separatorFields = null;
            Bookmarks? separatorBookmarks = null;
            Frames? separatorFrames = null;
            Paragraphs? separatorParagraphs = null;
            Table? mergedPreviousTable = null;
            Table? mergedNextTable = null;
            Range? mergedPreviousRange = null;
            Range? mergedNextRange = null;
            try
            {
                previousTable = FindNumberedEquationTable(
                    document,
                    orderedIds[index - 1]);
                nextTable = FindNumberedEquationTable(
                    document,
                    orderedIds[index]);
                if (previousTable is null || nextTable is null)
                    throw new InvalidOperationException(
                        "A numbered OMML table disappeared before row grouping.");

                previousTableRange = previousTable.Range;
                nextTableRange = nextTable.Range;
                if (previousTableRange.Start == nextTableRange.Start
                    && previousTableRange.End == nextTableRange.End)
                    continue;
                if (previousTableRange.End > nextTableRange.Start)
                    throw new InvalidOperationException(
                        "Adjacent numbered OMML table ranges overlap before grouping.");
                if (!IsManagedNativeOmmlDirectTable(previousTable)
                    || !IsManagedNativeOmmlDirectTable(nextTable))
                    throw new InvalidOperationException(
                        "VisualTeX refused to group an unverified numbered OMML table.");

                separator = document.Range(
                    previousTableRange.End,
                    nextTableRange.Start);
                separatorTables = separator.Tables;
                separatorShapes = separator.InlineShapes;
                separatorMaths = separator.OMaths;
                separatorFields = separator.Fields;
                separatorBookmarks = separator.Bookmarks;
                separatorFrames = separator.Frames;
                separatorParagraphs = separator.Paragraphs;
                if (separatorParagraphs.Count == 0
                    || !ContainsOnlyStructuralWordText(separator.Text))
                    continue;
                if (separatorTables.Count != 0
                    || separatorShapes.Count != 0
                    || separatorMaths.Count != 0
                    || separatorFields.Count != 0
                    || separatorBookmarks.Count != 0
                    || separatorFrames.Count != 0)
                    throw new InvalidOperationException(
                        "VisualTeX refused to remove a non-empty boundary between numbered OMML tables.");

                var expectedRows =
                    previousTable.Rows.Count + nextTable.Rows.Count;
                separator.Delete();

                mergedPreviousTable = FindNumberedEquationTable(
                    document,
                    orderedIds[index - 1]);
                mergedNextTable = FindNumberedEquationTable(
                    document,
                    orderedIds[index]);
                if (mergedPreviousTable is null || mergedNextTable is null)
                    throw new InvalidOperationException(
                        "A numbered OMML identity disappeared while grouping table rows.");
                mergedPreviousRange = mergedPreviousTable.Range;
                mergedNextRange = mergedNextTable.Range;
                if (mergedPreviousRange.Start != mergedNextRange.Start
                    || mergedPreviousRange.End != mergedNextRange.End
                    || mergedPreviousTable.Columns.Count != 3
                    || mergedPreviousTable.Rows.Count != expectedRows
                    || !IsManagedNativeOmmlDirectTable(mergedPreviousTable))
                    throw new InvalidOperationException(
                        "Word did not merge adjacent numbered OMML tables into one healthy row group.");
                mergedBoundaries++;
            }
            finally
            {
                Release(mergedNextRange);
                Release(mergedPreviousRange);
                Release(mergedNextTable);
                Release(mergedPreviousTable);
                Release(separatorParagraphs);
                Release(separatorFrames);
                Release(separatorBookmarks);
                Release(separatorFields);
                Release(separatorMaths);
                Release(separatorShapes);
                Release(separatorTables);
                Release(separator);
                Release(nextTableRange);
                Release(previousTableRange);
                Release(nextTable);
                Release(previousTable);
            }
        }
        return mergedBoundaries;
    }

    internal static bool IsManagedNativeOmmlDirectTable(Table table)
    {
        Cell? leftCell = null;
        Cell? centerCell = null;
        Cell? numberCell = null;
        Range? leftRange = null;
        Range? centerRange = null;
        Range? numberRange = null;
        Fields? centerFields = null;
        OMaths? centerMaths = null;
        OMath? centerMath = null;
        OMaths? numberMaths = null;
        Fields? numberFields = null;
        Field? numberField = null;
        Range? numberCode = null;
        try
        {
            if (table.Rows.Count < 1 || table.Columns.Count != 3) return false;
            var rowCount = table.Rows.Count;
            for (var rowIndex = 1; rowIndex <= rowCount; rowIndex++)
            {
                Release(numberCode); numberCode = null;
                Release(numberField); numberField = null;
                Release(numberFields); numberFields = null;
                Release(numberMaths); numberMaths = null;
                Release(centerMath); centerMath = null;
                Release(centerMaths); centerMaths = null;
                Release(centerFields); centerFields = null;
                Release(numberRange); numberRange = null;
                Release(centerRange); centerRange = null;
                Release(leftRange); leftRange = null;
                Release(numberCell); numberCell = null;
                Release(centerCell); centerCell = null;
                Release(leftCell); leftCell = null;

                leftCell = table.Cell(rowIndex, 1);
                centerCell = table.Cell(rowIndex, 2);
                numberCell = table.Cell(rowIndex, 3);
                leftRange = leftCell.Range;
                centerRange = centerCell.Range;
                numberRange = numberCell.Range;
                if (!ContainsOnlyStructuralWordText(leftRange.Text))
                    return false;
                centerMaths = centerRange.OMaths;
                centerFields = centerRange.Fields;
                if (centerMaths.Count != 1 || centerFields.Count != 0)
                    return false;
                centerMath = centerMaths[1];
                if (centerMath.Type != WdOMathType.wdOMathDisplay)
                    return false;
                numberMaths = numberRange.OMaths;
                if (numberMaths.Count != 0) return false;
                numberFields = numberRange.Fields;
                if (numberFields.Count != 1) return false;
                numberField = numberFields[1];
                numberCode = numberField.Code;
                if (!IsVisualTeXSequenceFieldCode(numberCode.Text))
                    return false;
            }
            return true;
        }
        catch
        {
            return false;
        }
        finally
        {
            Release(numberCode);
            Release(numberField);
            Release(numberFields);
            Release(numberMaths);
            Release(centerMath);
            Release(centerMaths);
            Release(centerFields);
            Release(numberRange);
            Release(centerRange);
            Release(leftRange);
            Release(numberCell);
            Release(centerCell);
            Release(leftCell);
        }
    }

    private static void CompactNativeOmmlTableSeparatorParagraph(
        Range paragraphRange)
    {
        Microsoft.Office.Interop.Word.Font? font = null;
        ParagraphFormat? format = null;
        try
        {
            try
            {
                object normalStyle = WdBuiltinStyle.wdStyleNormal;
                paragraphRange.set_Style(ref normalStyle);
            }
            catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            font = paragraphRange.Font;
            try { font.Reset(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            font.Size = CompactTypingTailFontSizePoints;
            font.Hidden = 0;
            font.Position = 0;
            font.Color = WdColor.wdColorAutomatic;
            format = paragraphRange.ParagraphFormat;
            try { format.Reset(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            format.LineSpacingRule = WdLineSpacing.wdLineSpaceExactly;
            format.LineSpacing = CompactTypingTailLineSpacingPoints;
            format.SpaceBefore = 0f;
            format.SpaceAfter = 0f;
            WordEquationParagraphLayout.ZeroIndents(format);
            format.KeepTogether = 0;
            format.KeepWithNext = 0;
        }
        finally
        {
            Release(format);
            Release(font);
        }
    }

    internal static float? TryMeasureNativeDisplayHeightPoints(
        Document document,
        Range formulaRange)
    {
        Window? window = null;
        Microsoft.Office.Interop.Word.View? view = null;
        Zoom? zoom = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        try
        {
            window = document.ActiveWindow;
            var measurementRange = formulaRange;
            // A fresh display OMath is measured before it is moved into the
            // managed 1x3 host. Measuring only the OMath ink underestimates the
            // ordinary Word display line box (notably for fractions/radicals),
            // so the resulting AtLeast row can clip the exact same expression.
            // Preserve the formula-only measurement for an existing table: on
            // edit it must observe newly taller math instead of the old row box.
            if (!(bool)formulaRange.get_Information(WdInformation.wdWithInTable))
            {
                paragraphs = formulaRange.Paragraphs;
                if (paragraphs.Count == 1)
                {
                    paragraph = paragraphs[1];
                    paragraphRange = paragraph.Range.Duplicate;
                    measurementRange = paragraphRange;
                }
            }
            // GetPoint succeeds for the formula currently being edited without
            // moving Word's viewport. The old path called ScrollIntoView followed
            // by Repaginate, which visibly jumped a long document to another page
            // (often through page 1) and dominated an otherwise local add-number
            // operation. Off-screen/compatibility-mode ranges simply fall back to
            // the semantic height estimate supplied by the caller.
            window.GetPoint(
                out _,
                out _,
                out _,
                out var heightPixels,
                measurementRange);
            view = window.View;
            zoom = view.Zoom;
            var zoomPercentage = zoom.Percentage;
            var dpi = 96u;
            try
            {
                var detected = GetDpiForWindow(new IntPtr(window.Hwnd));
                if (detected > 0) dpi = detected;
            }
            catch (EntryPointNotFoundException ignored) { IgnoredErrors.Ignore(ignored); }
            if (heightPixels <= 0 || zoomPercentage <= 0 || dpi == 0)
                return null;
            var heightPoints = heightPixels
                * 72f
                * 100f
                / dpi
                / zoomPercentage;
            return heightPoints > 0f
                && !float.IsNaN(heightPoints)
                && !float.IsInfinity(heightPoints)
                    ? heightPoints
                    : null;
        }
        catch
        {
            return null;
        }
        finally
        {
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(zoom);
            Release(view);
            Release(window);
        }
    }

    private static bool NeedsNativeOmmlTableHeightRepair(Table table, Range formulaRange)
    {
        Rows? rows = null;
        Row? row = null;
        try
        {
            rows = table.Rows;
            row = rows[GetManagedNumberTableRowIndex(table, formulaRange, 2)];
            return row.HeightRule == WdRowHeightRule.wdRowHeightAuto
                || row.Height <= 0f
                || row.Height >= 1000000f;
        }
        catch
        {
            return false;
        }
        finally
        {
            Release(row);
            Release(rows);
        }
    }

    internal static void ApplyNativeOmmlTableMinimumDisplayHeight(
        Table table,
        float minimumDisplayHeightPoints,
        Range formulaRange)
    {
        Rows? rows = null;
        try
        {
            rows = table.Rows;
            ApplyNativeOmmlTableMinimumDisplayHeight(
                rows,
                minimumDisplayHeightPoints,
                GetManagedNumberTableRowIndex(table, formulaRange, 2));
            ApplyNativeOmmlDisplayInkClearance(formulaRange, minimumDisplayHeightPoints);
        }
        finally { Release(rows); }
    }

    private static void ApplyNativeOmmlTableMinimumDisplayHeight(
        Rows rows,
        float? minimumDisplayHeightPoints,
        int? targetRowIndex = null)
    {
        if (!minimumDisplayHeightPoints.HasValue
            || float.IsNaN(minimumDisplayHeightPoints.Value)
            || float.IsInfinity(minimumDisplayHeightPoints.Value)
            || minimumDisplayHeightPoints.Value <= 0f)
            return;
        Row? row = null;
        try
        {
            var rowIndex = targetRowIndex ?? (rows.Count == 1 ? 1 : 0);
            if (rowIndex < 1 || rowIndex > rows.Count) return;
            row = rows[rowIndex];
            var requiredHeight = Math.Max(
                1f,
                minimumDisplayHeightPoints.Value
                + NativeOmmlTableHeightSafetyPoints);
            if (row.HeightRule == WdRowHeightRule.wdRowHeightAtLeast
                && row.Height > 0f
                && row.Height < 1000000f)
                requiredHeight = Math.Max(requiredHeight, row.Height);
            row.HeightRule = WdRowHeightRule.wdRowHeightAtLeast;
            row.Height = requiredHeight;
        }
        finally { Release(row); }
    }

    internal static float EstimateNativeOmmlDisplayLineHeightPoints(
        Range formulaRange,
        float fallbackHeightPoints,
        string? preparedOmml)
    {
        if (string.IsNullOrWhiteSpace(preparedOmml)) return fallbackHeightPoints;
        Microsoft.Office.Interop.Word.Font? font = null;
        try
        {
            font = formulaRange.Font;
            var fontSize = font.Size;
            if (fontSize <= 0f
                || fontSize >= 1000f
                || float.IsNaN(fontSize)
                || float.IsInfinity(fontSize))
                fontSize = FormulaFontSize.DefaultPt;

            var xml = System.Xml.Linq.XDocument.Parse(preparedOmml!);
            System.Xml.Linq.XNamespace math =
                "http://schemas.openxmlformats.org/officeDocument/2006/math";
            var emHeight = 1.55f;
            var fractions = xml.Descendants(math + "f").ToArray();
            if (fractions.Length > 0)
            {
                var maximumDepth = fractions.Max(fraction =>
                    1 + fraction.Ancestors(math + "f").Count());
                // A Word display fraction needs its numerator/denominator line
                // boxes, rule gap and ordinary paragraph leading. Nested levels
                // are script-sized, hence the sub-linear per-level increment.
                emHeight = Math.Max(emHeight, 3.4f + 0.55f * (maximumDepth - 1));
            }
            if (xml.Descendants(math + "rad").Any())
                emHeight = Math.Max(emHeight, 2.35f);
            if (xml.Descendants(math + "nary").Any())
                emHeight = Math.Max(emHeight, 3.5f);

            var maximumMatrixRows = xml.Descendants(math + "m")
                .Select(matrix => matrix.Elements(math + "mr").Count())
                .DefaultIfEmpty(0)
                .Max();
            if (maximumMatrixRows > 0)
                emHeight = Math.Max(
                    emHeight,
                    0.75f + 1.25f * maximumMatrixRows);

            var maximumEquationRows = xml.Descendants(math + "eqArr")
                .Select(array => array.Elements(math + "e").Count())
                .DefaultIfEmpty(0)
                .Max();
            if (maximumEquationRows > 0)
                emHeight = Math.Max(
                    emHeight,
                    0.6f + 1.25f * maximumEquationRows);

            return Math.Max(fallbackHeightPoints, fontSize * emHeight);
        }
        catch
        {
            return fallbackHeightPoints;
        }
        finally { Release(font); }
    }

    // A Word native matrix can lose its bottom ink even with a 60 pt AtLeast
    // table row: the clipping surface is the center paragraph, not the row.
    // Reserve a small, size-relative descent inside tall formula paragraphs.
    // Never touch surrounding prose, the number cell, widths or OMath contents.
    private static float NativeOmmlDisplayInkClearance(
        Range formulaRange,
        float? displayHeight,
        string? preparedOmml = null)
    {
        Microsoft.Office.Interop.Word.Font? font = null;
        try
        {
            font = formulaRange.Font;
            var size = font.Size;
            if (size <= 0f || size >= 1000f || float.IsNaN(size) || float.IsInfinity(size))
                size = FormulaFontSize.DefaultPt;
            var tall = displayHeight.HasValue && displayHeight.Value >= size * 1.7f;
            if (!tall)
            {
                // Fresh insertion already owns Word-normalized prepared OMML from
                // the read-only BatchSource. Reuse it here instead of exporting the
                // live target Range: Word 2021 can terminate a Custom UndoRecord as
                // a side effect of Range.WordOpenXML. Existing/edit paths without a
                // prepared source retain the established local structural probe.
                if (!string.IsNullOrWhiteSpace(preparedOmml))
                {
                    try { tall = HasTallNativeOmmlStructure(preparedOmml!); }
                    catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                }
                else
                {
                    try { tall = HasTallNativeOmmlStructure(formulaRange.WordOpenXML); }
                    catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                }
            }
            return tall ? Math.Max(1f, size * 0.2f) : 0f;
        }
        finally { Release(font); }
    }

    internal static bool HasTallNativeOmmlStructure(string wordOpenXml)
    {
        var xml = System.Xml.Linq.XDocument.Parse(wordOpenXml);
        System.Xml.Linq.XNamespace math = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        return xml.Descendants(math + "m").Any(matrix => matrix.Elements(math + "mr").Skip(1).Any())
            || xml.Descendants(math + "eqArr").Any(array => array.Elements(math + "e").Skip(1).Any())
            || xml.Descendants(math + "f").Any()
            || xml.Descendants(math + "nary").Any();
    }

    private static void ApplyNativeOmmlDisplayInkClearance(Range formulaRange, float? displayHeight)
    {
        ParagraphFormat? format = null;
        try
        {
            var clearance = NativeOmmlDisplayInkClearance(formulaRange, displayHeight);
            format = formulaRange.ParagraphFormat;
            if (Math.Abs(format.SpaceAfter - clearance) > 0.05f)
                format.SpaceAfter = clearance;
        }
        finally { Release(format); }
    }

    private static void ConfigurePreformattedNativeOmmlNumberTableHeightAndInk(
        Table table,
        Range formulaRange,
        float? minimumDisplayHeightPoints,
        string? preparedOmml = null)
    {
        Rows? rows = null;
        Columns? columns = null;
        Cell? centerCell = null;
        Range? centerRange = null;
        ParagraphFormat? centerFormat = null;
        try
        {
            rows = table.Rows;
            columns = table.Columns;
            if (columns.Count != 3
                || rows.Count < 1
                || !TryGetManagedNumberTableRowIndex(
                    table,
                    formulaRange,
                    expectedColumnIndex: 2,
                    out var rowIndex))
                throw new InvalidOperationException(
                    "The preformatted OMML number host no longer owns one row in a 3-column managed table.");
            ApplyNativeOmmlTableMinimumDisplayHeight(
                rows,
                minimumDisplayHeightPoints,
                rowIndex);
            centerCell = table.Cell(rowIndex, 2);
            centerCell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
            centerRange = centerCell.Range;
            centerFormat = centerRange.ParagraphFormat;
            centerFormat.SpaceBefore = 0f;
            centerFormat.SpaceAfter = NativeOmmlDisplayInkClearance(
                formulaRange,
                minimumDisplayHeightPoints,
                preparedOmml);
            centerFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
            try { centerFormat.DisableLineHeightGrid = -1; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        }
        finally
        {
            Release(centerFormat);
            Release(centerRange);
            Release(centerCell);
            Release(columns);
            Release(rows);
        }
    }

    internal static bool CanReplaceNativeOmmlSourceParagraphFromTemplate(
        Document document,
        Range formulaRange)
    {
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Range? prefix = null;
        Range? suffix = null;
        Range? content = null;
        Range? neighbor = null;
        OMaths? maths = null;
        InlineShapes? shapes = null;
        Fields? fields = null;
        try
        {
            if (RangeIsWhollyWithinTable(formulaRange)) return false;
            paragraphs = formulaRange.Paragraphs;
            if (paragraphs.Count != 1) return false;
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            if (RangeIsWhollyWithinTable(paragraphRange)) return false;
            var editableEnd = Math.Max(paragraphRange.Start, paragraphRange.End - 1);
            prefix = document.Range(paragraphRange.Start, formulaRange.Start);
            suffix = document.Range(formulaRange.End, editableEnd);
            if (!IsNumberingParagraphAdornment(prefix.Text)
                || !IsNumberingParagraphAdornment(suffix.Text))
                return false;
            maths = paragraphRange.OMaths;
            shapes = paragraphRange.InlineShapes;
            fields = paragraphRange.Fields;
            if (maths.Count != 1 || shapes.Count != 0 || fields.Count != 0)
                return false;

            content = document.Content;
            if (paragraphRange.Start > content.Start)
            {
                neighbor = document.Range(paragraphRange.Start - 1, paragraphRange.Start);
                if (RangeIsWhollyWithinTable(neighbor)) return false;
                Release(neighbor); neighbor = null;
            }
            if (paragraphRange.End < content.End)
            {
                neighbor = document.Range(
                    paragraphRange.End,
                    Math.Min(content.End, paragraphRange.End + 1));
                if (RangeIsWhollyWithinTable(neighbor)) return false;
            }
            return true;
        }
        catch
        {
            return false;
        }
        finally
        {
            Release(fields);
            Release(shapes);
            Release(maths);
            Release(neighbor);
            Release(content);
            Release(suffix);
            Release(prefix);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
        }
    }

    private static Table ReplaceNativeOmmlSourceParagraphWithPreformattedTable(
        Document document,
        Range formulaRange,
        string formulaId,
        Range cleanTableTemplateRange)
    {
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Range? sourceParagraphMark = null;
        Range? sourceContent = null;
        Range? sourceFormatted = null;
        Document? templateDocument = null;
        Tables? templateTables = null;
        Table? templateTable = null;
        Cell? templateCenterCell = null;
        Range? templateCenterRange = null;
        Range? templateEditable = null;
        OMaths? templateMaths = null;
        Bookmarks? templateBookmarks = null;
        Bookmark? templateBookmark = null;
        Range? templateTableRange = null;
        Range? templateFormatted = null;
        Range? target = null;
        Range? probe = null;
        Tables? insertedTables = null;
        Table? insertedTable = null;
        Range? insertedTableRange = null;
        Cell? centerCell = null;
        Range? centerRange = null;
        OMaths? centerMaths = null;
        OMath? centerMath = null;
        Range? centerMathRange = null;
        var templateFormulaInserted = false;
        try
        {
            if (!CanReplaceNativeOmmlSourceParagraphFromTemplate(document, formulaRange))
                throw new InvalidOperationException(
                    "The OMML source paragraph is not isolated enough for atomic table replacement.");

            paragraphs = formulaRange.Paragraphs;
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            var sourceStart = paragraphRange.Start;
            sourceParagraphMark = document.Range(paragraphRange.End - 1, paragraphRange.End);
            var bodyFormatting = WordCharacterFormatting.Capture(sourceParagraphMark);
            sourceContent = formulaRange.Duplicate;
            sourceFormatted = sourceContent.FormattedText;

            templateDocument = cleanTableTemplateRange.Document;
            templateTables = cleanTableTemplateRange.Tables;
            if (templateTables.Count != 1)
                throw new InvalidDataException("The clean OMML numbering template lost its single table.");
            templateTable = templateTables[1];
            templateTableRange = templateTable.Range.Duplicate;
            bodyFormatting.Apply(templateTableRange);
            Release(templateTableRange); templateTableRange = null;
            templateCenterCell = templateTable.Cell(1, 2);
            templateCenterRange = templateCenterCell.Range.Duplicate;
            templateEditable = templateCenterRange.Duplicate;
            templateEditable.End = Math.Max(templateEditable.Start, templateEditable.End - 1);
            if (!string.IsNullOrEmpty(templateEditable.Text))
                throw new InvalidDataException("The OMML numbering template center cell is not empty.");
            templateEditable.Collapse(WdCollapseDirection.wdCollapseStart);
            templateEditable.FormattedText = sourceFormatted;
            templateFormulaInserted = true;

            Release(templateCenterRange); templateCenterRange = templateCenterCell.Range.Duplicate;
            templateMaths = templateCenterRange.OMaths;
            if (templateMaths.Count != 1 || templateDocument.Fields.Count != 0)
                throw new InvalidDataException("The OMML numbering template did not retain exactly one field-free OMath.");
            templateBookmarks = templateDocument.Bookmarks;
            while (templateBookmarks.Count > 0)
            {
                Release(templateBookmark); templateBookmark = templateBookmarks[1];
                templateBookmark.Delete();
            }
            Release(templateBookmark); templateBookmark = null;

            templateTableRange = templateTable.Range.Duplicate;
            templateFormatted = templateTableRange.FormattedText;
            target = paragraphRange.Duplicate;
            target.FormattedText = templateFormatted;

            var contentEnd = document.Content.End;
            probe = document.Range(sourceStart, Math.Min(contentEnd, sourceStart + 1));
            insertedTables = probe.Tables;
            if (insertedTables.Count != 1)
                throw new InvalidOperationException(
                    "Word did not atomically replace the OMML source paragraph with one numbering table.");
            insertedTable = insertedTables[1];
            insertedTableRange = insertedTable.Range;
            if (insertedTableRange.Start != sourceStart
                || insertedTable.Rows.Count != 1
                || insertedTable.Columns.Count != 3)
                throw new InvalidDataException("The atomically replaced OMML numbering table has invalid geometry.");
            centerCell = insertedTable.Cell(1, 2);
            centerRange = centerCell.Range;
            centerMaths = centerRange.OMaths;
            if (centerMaths.Count != 1)
                throw new InvalidDataException("The atomically replaced OMML table has no unique center equation.");
            centerMath = centerMaths[1];
            if (centerMath.Type != WdOMathType.wdOMathDisplay)
                centerMath.Type = WdOMathType.wdOMathDisplay;
            centerMathRange = centerMath.Range.Duplicate;
            formulaRange.SetRange(centerMathRange.Start, centerMathRange.End);

            var result = insertedTable;
            insertedTable = null;
            return result;
        }
        finally
        {
            if (templateFormulaInserted && templateTable is not null)
            {
                try
                {
                    Release(templateEditable); templateEditable = null;
                    Release(templateCenterRange); templateCenterRange = null;
                    Release(templateMaths); templateMaths = null;
                    templateCenterCell ??= templateTable.Cell(1, 2);
                    templateCenterRange = templateCenterCell.Range.Duplicate;
                    templateEditable = templateCenterRange.Duplicate;
                    templateEditable.End = Math.Max(templateEditable.Start, templateEditable.End - 1);
                    templateEditable.Text = string.Empty;
                    Release(templateBookmarks); templateBookmarks = templateDocument?.Bookmarks;
                    if (templateBookmarks is not null)
                    {
                        while (templateBookmarks.Count > 0)
                        {
                            Release(templateBookmark); templateBookmark = templateBookmarks[1];
                            templateBookmark.Delete();
                        }
                    }
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            try { document.Activate(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            Release(centerMathRange);
            Release(centerMath);
            Release(centerMaths);
            Release(centerRange);
            Release(centerCell);
            Release(insertedTableRange);
            Release(insertedTable);
            Release(insertedTables);
            Release(probe);
            Release(target);
            Release(templateFormatted);
            Release(templateTableRange);
            Release(templateBookmark);
            Release(templateBookmarks);
            Release(templateMaths);
            Release(templateEditable);
            Release(templateCenterRange);
            Release(templateCenterCell);
            Release(templateTable);
            Release(templateTables);
            Release(templateDocument);
            Release(sourceFormatted);
            Release(sourceContent);
            Release(sourceParagraphMark);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
        }
    }

    internal static Range CreateCleanNativeOmmlNumberTableTemplate(
        Document targetDocument,
        Table sourceTable,
        out Document templateDocument)
    {
        templateDocument = null!;
        Microsoft.Office.Interop.Word.Application? application = null;
        Range? sourceRange = null;
        Range? insertion = null;
        Table? templateTable = null;
        Rows? templateRows = null;
        Row? templateRow = null;
        Cell? cell = null;
        Range? editable = null;
        Cell? centerCell = null;
        Range? centerRange = null;
        ParagraphFormat? centerFormat = null;
        Bookmarks? bookmarks = null;
        Bookmark? bookmark = null;
        Range? result = null;
        try
        {
            application = targetDocument.Application;
            sourceRange = sourceTable.Range.Duplicate;
            templateDocument = application.Documents.Add(Visible: false);
            insertion = templateDocument.Range(0, 0);
            insertion.FormattedText = sourceRange.FormattedText;
            if (templateDocument.Tables.Count != 1)
                throw new InvalidOperationException(
                    "Word did not create one OMML numbering template table.");

            bookmarks = templateDocument.Bookmarks;
            while (bookmarks.Count > 0)
            {
                Release(bookmark);
                bookmark = bookmarks[1];
                bookmark.Delete();
            }
            Release(bookmark);
            bookmark = null;

            templateTable = templateDocument.Tables[1];
            for (var columnIndex = 1; columnIndex <= 3; columnIndex++)
            {
                Release(editable);
                editable = null;
                Release(cell);
                cell = templateTable.Cell(1, columnIndex);
                editable = cell.Range.Duplicate;
                editable.End = Math.Max(editable.Start, editable.End - 1);
                editable.Text = string.Empty;
            }
            Release(editable);
            editable = null;
            Release(cell);
            cell = null;

            templateRows = templateTable.Rows;
            templateRow = templateRows[1];
            try { templateRow.HeightRule = WdRowHeightRule.wdRowHeightAuto; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            centerCell = templateTable.Cell(1, 2);
            centerRange = centerCell.Range;
            centerFormat = centerRange.ParagraphFormat;
            centerFormat.SpaceBefore = 0f;
            centerFormat.SpaceAfter = 0f;

            if (templateDocument.Fields.Count != 0
                || templateDocument.Bookmarks.Count != 0
                || templateDocument.OMaths.Count != 0
                || templateDocument.InlineShapes.Count != 0)
                throw new InvalidDataException(
                    "The OMML numbering table template still carries formula identity or content.");

            result = templateTable.Range.Duplicate;
            try { targetDocument.Activate(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            var returned = result;
            result = null;
            return returned;
        }
        catch
        {
            if (templateDocument is not null)
            {
                try { templateDocument.Close(WdSaveOptions.wdDoNotSaveChanges); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                Release(templateDocument);
                templateDocument = null!;
            }
            throw;
        }
        finally
        {
            Release(result);
            Release(bookmark);
            Release(bookmarks);
            Release(centerFormat);
            Release(centerRange);
            Release(centerCell);
            Release(editable);
            Release(cell);
            Release(templateRow);
            Release(templateRows);
            Release(templateTable);
            Release(insertion);
            Release(sourceRange);
            Release(application);
        }
    }

    private static void ConfigureNativeOmmlNumberTableGeometry(
        Document document,
        Table table,
        Range formulaRange,
        float? minimumDisplayHeightPoints = null,
        string? preparedOmml = null)
    {
        Rows? rows = null;
        Columns? columns = null;
        Column? leftColumn = null;
        Column? centerColumn = null;
        Column? rightColumn = null;
        Cell? leftCell = null;
        Cell? centerCell = null;
        Cell? rightCell = null;
        Range? centerRange = null;
        Range? rightRange = null;
        ParagraphFormat? centerFormat = null;
        ParagraphFormat? rightFormat = null;
        TabStops? rightTabs = null;
        TabStop? rightTab = null;
        Borders? borders = null;
        try
        {
            // The table sits in the column the formula is in: its width, not the
            // page's (a page-wide table runs into the next column; WordDisplayColumns).
            var writableWidth = Math.Max(
                120f,
                WordDisplayColumns.ColumnWidth(document, formulaRange, ownCell: false));
            var sideWidth = Math.Min(
                NativeOmmlTableSideWidthPoints,
                Math.Max(24f, (writableWidth - 96f) / 2f));
            var centerWidth = Math.Max(96f, writableWidth - 2f * sideWidth);

            table.AllowAutoFit = false;
            table.LeftPadding = 0f;
            table.RightPadding = 0f;
            table.TopPadding = 0f;
            table.BottomPadding = 0f;
            try { table.Spacing = 0f; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { table.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitFixed); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            borders = table.Borders;
            borders.Enable = 0;

            rows = table.Rows;
            // The fixed-width host starts at the section's writable text boundary.
            // Keep the row explicitly left-aligned; Word 2021 can keep a newly
            // converted table at page X=0 for the current live layout when center
            // alignment is applied before the former MathType paragraph has fully
            // settled, even though the saved tblW is correct.
            try { rows.Alignment = WdRowAlignment.wdAlignRowLeft; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { rows.SetLeftIndent(0f, WdRulerStyle.wdAdjustNone); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { rows.AllowBreakAcrossPages = 0; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }

            columns = table.Columns;
            if (columns.Count != 3
                || rows.Count < 1
                || !TryGetManagedNumberTableRowIndex(
                    table,
                    formulaRange,
                    expectedColumnIndex: 2,
                    out var rowIndex))
                throw new InvalidOperationException(
                    "The native OMML number host no longer owns one row in a 3-column managed table.");
            ApplyNativeOmmlTableMinimumDisplayHeight(
                rows,
                minimumDisplayHeightPoints,
                rowIndex);
            leftColumn = columns[1];
            centerColumn = columns[2];
            rightColumn = columns[3];
            leftColumn.SetWidth(sideWidth, WdRulerStyle.wdAdjustNone);
            centerColumn.SetWidth(centerWidth, WdRulerStyle.wdAdjustNone);
            rightColumn.SetWidth(sideWidth, WdRulerStyle.wdAdjustNone);

            leftCell = table.Cell(rowIndex, 1);
            centerCell = table.Cell(rowIndex, 2);
            rightCell = table.Cell(rowIndex, 3);
            leftCell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
            centerCell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
            rightCell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;

            centerRange = centerCell.Range;
            rightRange = rightCell.Range;
            centerFormat = centerRange.ParagraphFormat;
            rightFormat = rightRange.ParagraphFormat;
            centerFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
            rightFormat.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
            WordEquationParagraphLayout.ZeroIndents(centerFormat);
            WordEquationParagraphLayout.ZeroIndents(rightFormat);
            centerFormat.SpaceBefore = 0f;
            centerFormat.SpaceAfter = NativeOmmlDisplayInkClearance(
                formulaRange,
                minimumDisplayHeightPoints,
                preparedOmml);
            rightFormat.SpaceBefore = rightFormat.SpaceAfter = 0f;
            centerFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
            rightFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
            try { centerFormat.DisableLineHeightGrid = -1; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { rightFormat.DisableLineHeightGrid = -1; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }

            // The number cell deliberately uses a *real* right TabStop. Because the
            // three-column host is symmetric and has zero padding, this tab lands at
            // the same body-right coordinate as a MathType/VisualTeX OLE right tab,
            // while the center cell midpoint remains exactly at bodyWidth / 2.
            rightTabs = rightFormat.TabStops;
            rightTabs.ClearAll();
            rightTab = rightTabs.Add(
                rightColumn.Width,
                WdTabAlignment.wdAlignTabRight,
                WdTabLeader.wdTabLeaderSpaces);

            // Word can carry a stale MTDisplayEquation layout origin through the
            // source paragraph while MathType→OMML is still inside its conversion
            // transaction. Recommit the completed table's inline-row positioning
            // after widths, cells and tab stops are final. This writes no floating
            // table properties; it only forces the live row back to the body text
            // boundary with zero direct indent.
            try { rows.WrapAroundText = 0; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { rows.LeftIndent = 0f; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { rows.SetLeftIndent(0f, WdRulerStyle.wdAdjustNone); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { rows.Alignment = WdRowAlignment.wdAlignRowLeft; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }

            // AutoFitBehavior, SetWidth, and late row normalization can reset the
            // aggregate table width to w:type="auto" on a paragraph that used to
            // host MathType. Persist tblW only after every grid/layout mutation so
            // the final DOCX stores the exact body width (for the acceptance page,
            // 8306 twips / 415.3pt) instead of an auto-width table at page X=0.
            table.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPoints;
            table.PreferredWidth = writableWidth;
        }
        finally
        {
            Release(borders);
            Release(rightTab);
            Release(rightTabs);
            Release(rightFormat);
            Release(centerFormat);
            Release(rightRange);
            Release(centerRange);
            Release(rightCell);
            Release(centerCell);
            Release(leftCell);
            Release(rightColumn);
            Release(centerColumn);
            Release(leftColumn);
            Release(columns);
            Release(rows);
        }
    }

    private static void EnsureDirectTableSequenceNumber(
        Document document,
        Table table,
        Range formulaRange,
        string formulaId,
        float formulaFontSizePoints,
        int ordinal,
        string prefix)
    {
        Cell? numberCell = null;
        Range? cellRange = null;
        Range? editableRange = null;
        Range? scaffoldRange = null;
        Range? fieldRange = null;
        Fields? fields = null;
        Field? field = null;
        Range? fieldCode = null;
        Range? fieldResult = null;
        Range? captionRange = null;
        Range? numberRange = null;
        Range? labelRange = null;
        Range? closingRange = null;
        Bookmarks? bookmarks = null;
        Bookmark? bookmark = null;
        try
        {
            var rowIndex = GetManagedNumberTableRowIndex(table, formulaRange, 2);
            numberCell = table.Cell(rowIndex, 3);
            cellRange = numberCell.Range.Duplicate;
            editableRange = cellRange.Duplicate;
            editableRange.End = Math.Max(editableRange.Start, editableRange.End - 1);
            // Seed the entire ordinary label first, including a one-character
            // field placeholder and closing parenthesis. Inserting a field at
            // the cell's collapsed end can lose its cell affinity after a batch
            // table conversion. A nonempty range inside this cell is unambiguous.
            var numberStart = editableRange.Start;
            editableRange.Text = "\t(" + prefix + "0)";
            var labelStart = numberStart + 1;
            var prefixStart = labelStart + 1;
            var fieldStart = prefixStart + prefix.Length;
            fieldRange = numberCell.Range.Duplicate;
            fieldRange.SetRange(fieldStart, fieldStart + 1);
            if (fieldRange.Text != "0")
                throw new InvalidDataException("The number field placeholder escaped its cell.");
            fields = fieldRange.Fields;
            object fieldType = WdFieldType.wdFieldEmpty;
            object fieldText = $"SEQ {LegacyEquationSequenceName} \\r {Math.Max(1, ordinal)} \\* ARABIC";
            object preserveFormatting = true;
            field = fields.Add(
                fieldRange,
                ref fieldType,
                ref fieldText,
                ref preserveFormatting);
            field.Update();
            fieldCode = field.Code;
            fieldResult = field.Result;
            Release(cellRange);
            cellRange = numberCell.Range.Duplicate;
            var cellEditableEnd = Math.Max(cellRange.Start, cellRange.End - 1);
            var fieldBegin = fieldCode.Start - 1;
            var fieldEnd = fieldResult.End + 1;
            var labelEnd = fieldEnd + 1;
            if (fieldBegin != fieldStart || fieldEnd < fieldStart
                || labelEnd != cellEditableEnd
                || fieldResult.Text.Trim() != Math.Max(1, ordinal).ToString(System.Globalization.CultureInfo.InvariantCulture))
                throw new InvalidDataException("Word did not retain the exact field/result in its number cell.");
            captionRange = cellRange.Duplicate;
            captionRange.SetRange(prefixStart, fieldEnd);
            numberRange = cellRange.Duplicate;
            numberRange.SetRange(prefixStart, fieldResult.End);
            labelRange = cellRange.Duplicate;
            labelRange.SetRange(labelStart, labelEnd);
            if (!(labelRange.Text ?? string.Empty).StartsWith("(", StringComparison.Ordinal)
                || !(labelRange.Text ?? string.Empty).EndsWith(")", StringComparison.Ordinal))
                throw new InvalidOperationException(
                    "Word did not preserve the complete direct table equation number label.");

            bookmarks = document.Bookmarks;
            foreach (var name in new[]
                     {
                         EquationBookmarkName(formulaId),
                         NativeCaptionBookmarkName(formulaId),
                         NativeNumberBookmarkName(formulaId),
                     })
            {
                if (!bookmarks.Exists(name)) continue;
                Release(bookmark);
                bookmark = bookmarks[name];
                bookmark.Delete();
            }
            Release(bookmark);
            bookmark = null;
            bookmark = bookmarks.Add(NativeCaptionBookmarkName(formulaId), captionRange);
            Release(bookmark); bookmark = null;
            bookmark = bookmarks.Add(NativeNumberBookmarkName(formulaId), numberRange);
            Release(bookmark); bookmark = null;
            bookmark = bookmarks.Add(EquationBookmarkName(formulaId), labelRange);
            Release(bookmark); bookmark = null;

            ApplyParagraphEquationNumberFont(
                labelRange,
                formulaFontSizePoints,
                position: 0);

            // Keep the right cell structurally sterile: exactly one real TAB,
            // one visible SEQ label and the cell's own final paragraph/cell marks.
            OMaths? numberMaths = null;
            InlineShapes? numberShapes = null;
            try
            {
                numberMaths = cellRange.OMaths;
                numberShapes = cellRange.InlineShapes;
                if (numberMaths.Count != 0 || numberShapes.Count != 0)
                    throw new InvalidOperationException(
                        "The direct OMML number cell contains a mathematical or embedded object.");
            }
            finally
            {
                Release(numberShapes);
                Release(numberMaths);
            }
        }
        finally
        {
            Release(bookmark);
            Release(bookmarks);
            Release(closingRange);
            Release(labelRange);
            Release(numberRange);
            Release(captionRange);
            Release(fieldResult);
            Release(fieldCode);
            Release(field);
            Release(fields);
            Release(fieldRange);
            Release(scaffoldRange);
            Release(editableRange);
            Release(cellRange);
            Release(numberCell);
        }
    }

    internal static bool TryUpdateDirectTableSequenceNumber(
        Document document,
        string formulaId,
        string nativeSequenceName,
        int ordinal,
        string prefix,
        bool formatOnly,
        Bookmarks? knownBookmarks = null,
        bool trustedHealthyDirectTable = false)
    {
        _ = formatOnly;
        var releaseBookmarks = knownBookmarks is null;
        Table? table = null;
        Cell? numberCell = null;
        Range? cellRange = null;
        Bookmarks? bookmarks = null;
        Bookmark? captionBookmark = null;
        Bookmark? numberBookmark = null;
        Bookmark? visibleBookmark = null;
        Range? captionRange = null;
        Range? visibleRange = null;
        Field? field = null;
        Range? code = null;
        Range? result = null;
        Range? prefixRange = null;
        Range? closing = null;
        try
        {
            bookmarks = knownBookmarks ?? document.Bookmarks;
            var captionName = NativeCaptionBookmarkName(formulaId);
            var numberName = NativeNumberBookmarkName(formulaId);
            var visibleName = EquationBookmarkName(formulaId);
            if (!bookmarks.Exists(captionName)
                || !bookmarks.Exists(numberName)
                || !bookmarks.Exists(visibleName))
                return false;
            visibleBookmark = bookmarks[visibleName];
            captionBookmark = bookmarks[captionName];
            numberBookmark = bookmarks[numberName];
            visibleRange = visibleBookmark.Range;
            captionRange = captionBookmark.Range;
            var numberIdentityRange = numberBookmark.Range;
            var bookmarkTopologyProvesDirectNumber = false;
            try
            {
                var visibleText = visibleRange.Text ?? string.Empty;
                bookmarkTopologyProvesDirectNumber =
                    visibleRange.StoryType == WdStoryType.wdMainTextStory
                    && captionRange.StoryType == WdStoryType.wdMainTextStory
                    && numberIdentityRange.StoryType == WdStoryType.wdMainTextStory
                    && visibleRange.Start <= captionRange.Start
                    && visibleRange.End >= captionRange.End
                    && captionRange.Start == numberIdentityRange.Start
                    && captionRange.End >= numberIdentityRange.End
                    && visibleText.StartsWith("(", StringComparison.Ordinal)
                    && visibleText.EndsWith(")", StringComparison.Ordinal);
            }
            finally { Release(numberIdentityRange); }

            // `trustedHealthyDirectTable` is a batch-level optimization hint, not
            // per-formula proof that every healthy caption belongs to a native OMML
            // 1x3 direct-SEQ host. A mixed document can contain a healthy VisualTeX
            // OLE hidden caption in the same OpenXML inventory. Only the nested
            // VTEq/VTEqCap/VTEqNum bookmark topology proves that this particular
            // formula may use the table-specific range rewrite without COM table
            // discovery. Otherwise return false so the caller uses the ordinary OLE
            // hidden-caption updater.
            if (trustedHealthyDirectTable && !bookmarkTopologyProvesDirectNumber)
                return false;
            var useDirectBookmarkTopology = bookmarkTopologyProvesDirectNumber;
            if (!useDirectBookmarkTopology)
            {
                if (!(bool)visibleRange.get_Information(WdInformation.wdWithInTable)
                    || visibleRange.Tables.Count == 0)
                    return false;
                table = visibleRange.Tables[1];
                if (!TryGetManagedNumberTableRowIndex(table, visibleRange, 3, out var rowIndex))
                    return false;
                numberCell = table.Cell(rowIndex, 3);
                cellRange = numberCell.Range.Duplicate;
                if (visibleRange.Start < cellRange.Start || visibleRange.End > cellRange.End)
                    return false;
            }
            else if (visibleRange.StoryType != WdStoryType.wdMainTextStory)
            {
                return false;
            }
            field = FindNativeEquationFieldInRange(captionRange, nativeSequenceName);
            if (field is null) return false;
            code = field.Code;
            result = field.Result;
            var expectedOrdinal = Math.Max(1, ordinal).ToString(
                System.Globalization.CultureInfo.InvariantCulture);
            var codeText = code.Text ?? string.Empty;
            var restartMatches = System.Text.RegularExpressions.Regex.IsMatch(
                codeText,
                $@"\\r\s+{System.Text.RegularExpressions.Regex.Escape(expectedOrdinal)}\b",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase
                | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
            var resultMatches = string.Equals(
                NormalizeNativeEquationNumberText(result.Text),
                expectedOrdinal,
                StringComparison.Ordinal);
            var fieldInstructionChanged = false;
            var fieldResultMayHaveChanged = false;
            if (!IsNativeEquationSequenceFieldCode(codeText, nativeSequenceName)
                || !restartMatches)
            {
                EnsureSequenceFieldCodeCanBeRewritten(field);
                code.Text = $" SEQ {LegacyEquationSequenceName} \\r {expectedOrdinal} \\* ARABIC ";
                field.Update();
                fieldInstructionChanged = true;
                fieldResultMayHaveChanged = true;
            }
            else if (!resultMatches)
            {
                // A format-only switch normally changes the literal heading
                // prefix, not the SEQ ordinal. Avoiding an unnecessary Field.Update
                // is important in large Word documents, but still refresh a stale
                // result when Word has not evaluated the existing instruction.
                field.Update();
                fieldResultMayHaveChanged = true;
            }

            // Preserve the cell's leading TAB and opening parenthesis. Only the
            // literal heading prefix between '(' and the field-begin control is
            // replaced when the numbering format changes.
            Release(code);
            code = field.Code;
            var labelStart = useDirectBookmarkTopology
                ? visibleRange.Start
                : cellRange!.Start + 1;
            var prefixStart = labelStart + 1;
            var fieldBegin = Math.Max(prefixStart, code.Start - 1);
            prefixRange = document.Range(prefixStart, fieldBegin);
            var previousPrefix = prefixRange.Text ?? string.Empty;
            var prefixLengthChanged = previousPrefix.Length != prefix.Length;
            if (!string.Equals(previousPrefix, prefix, StringComparison.Ordinal))
                prefixRange.Text = prefix;

            Release(result);
            result = field.Result;
            var editableEnd = int.MaxValue;
            if (!useDirectBookmarkTopology)
            {
                Release(cellRange);
                cellRange = numberCell!.Range.Duplicate;
                editableEnd = Math.Max(cellRange.Start, cellRange.End - 1);
            }
            var closePosition = useDirectBookmarkTopology
                ? result.End + 1
                : Math.Min(editableEnd, result.End + 1);
            closing = useDirectBookmarkTopology
                ? document.Range(closePosition, closePosition + 1)
                : document.Range(closePosition, Math.Min(editableEnd, closePosition + 1));
            var closingChanged = false;
            if (!string.Equals(closing.Text, ")", StringComparison.Ordinal))
            {
                closing.SetRange(closePosition, closePosition);
                closing.Text = ")";
                closingChanged = true;
            }

            // The common format switch changes only one same-width separator in
            // the literal prefix (for example 2.1. -> 2.1-). The three existing
            // bookmarks already surround the same character positions and Word
            // preserves them across an equal-length text replacement. Rebuilding
            // all three aliases per formula was the dominant cost of changing a
            // five-formula document's number format.
            if (!fieldInstructionChanged
                && !fieldResultMayHaveChanged
                && !prefixLengthChanged
                && !closingChanged)
                return true;

            DeleteBookmarkOnly(document, captionName);
            DeleteBookmarkOnly(document, numberName);
            DeleteBookmarkOnly(document, visibleName);
            Release(code);
            code = field.Code;
            Release(result);
            result = field.Result;
            if (!useDirectBookmarkTopology)
            {
                Release(cellRange);
                cellRange = numberCell!.Range.Duplicate;
                editableEnd = Math.Max(cellRange.Start, cellRange.End - 1);
            }
            var fieldEnd = useDirectBookmarkTopology
                ? result.End + 1
                : Math.Min(editableEnd, result.End + 1);
            var labelEnd = useDirectBookmarkTopology
                ? fieldEnd + 1
                : Math.Min(editableEnd, fieldEnd + 1);
            var newCaption = document.Range(prefixStart, fieldEnd);
            var newNumber = document.Range(prefixStart, result.End);
            var newVisible = document.Range(labelStart, labelEnd);
            try
            {
                bookmarks.Add(captionName, newCaption);
                bookmarks.Add(numberName, newNumber);
                bookmarks.Add(visibleName, newVisible);
                ApplyParagraphEquationNumberFont(newVisible, fallbackSize: 11f, position: 0);
            }
            finally
            {
                Release(newVisible);
                Release(newNumber);
                Release(newCaption);
            }
            return true;
        }
        catch
        {
            return false;
        }
        finally
        {
            Release(closing);
            Release(prefixRange);
            Release(result);
            Release(code);
            Release(field);
            Release(visibleRange);
            Release(captionRange);
            Release(visibleBookmark);
            Release(numberBookmark);
            Release(captionBookmark);
            if (releaseBookmarks) Release(bookmarks);
            Release(cellRange);
            Release(numberCell);
            Release(table);
        }
    }

    internal static bool HasReusableNumberedNativeOmmlDirectTableHost(
        Document document,
        Range formulaRange,
        string formulaId) =>
        IsHealthyNativeOmmlDirectTableHost(
            document,
            formulaRange,
            formulaId,
            updateField: false);

    internal static bool HasReusableNumberedNativeOmmlDirectTableCenterHost(
        Table knownTable,
        Range formulaRange)
    {
        Rows? rows = null;
        Columns? columns = null;
        Cell? centerCell = null;
        Range? centerRange = null;
        Fields? centerFields = null;
        OMaths? centerMaths = null;
        OMath? centerMath = null;
        Range? centerMathRange = null;
        try
        {
            bool Fail(string reason)
            {
                if (string.Equals(
                        Environment.GetEnvironmentVariable("VISUALTEX_NUMBERED_PERF_TRACE"),
                        "1",
                        StringComparison.Ordinal))
                    TraceNumberingPerformance($"[perf] direct-center-health-fail {reason}");
                return false;
            }

            // A same-numbering content edit mutates only the managed row that
            // owns formulaRange. Bulk OMML insertion may compact adjacent numbered
            // equations into one N x 3 table, so validate that exact row rather than
            // rejecting healthy sibling equations.
            rows = knownTable.Rows;
            columns = knownTable.Columns;
            if (rows.Count < 1 || columns.Count != 3)
                return Fail($"shape={rows.Count}x{columns.Count}");
            if (!TryGetManagedNumberTableRowIndex(
                    knownTable,
                    formulaRange,
                    expectedColumnIndex: 2,
                    out var rowIndex))
                return Fail("formula-row-not-resolved");

            centerCell = knownTable.Cell(rowIndex, 2);
            centerRange = centerCell.Range;
            // Word exposes the textual cell terminator as "\r\a", but those two
            // control glyphs occupy one story position. A formula that exactly
            // fills the center cell therefore ends at centerRange.End - 1.
            if (centerRange.End - centerRange.Start < 1
                || formulaRange.Start != centerRange.Start
                || formulaRange.End != centerRange.End - 1)
                return Fail(
                    $"bounds formula={formulaRange.Start}:{formulaRange.End} center={centerRange.Start}:{centerRange.End}");

            centerFields = centerRange.Fields;
            if (centerFields.Count != 0) return Fail($"fields={centerFields.Count}");
            centerMaths = centerRange.OMaths;
            if (centerMaths.Count != 1) return Fail($"maths={centerMaths.Count}");
            centerMath = centerMaths[1];
            if (centerMath.Type != WdOMathType.wdOMathDisplay)
                return Fail($"type={centerMath.Type}");
            centerMathRange = centerMath.Range;
            if (centerMathRange.Start != formulaRange.Start
                || centerMathRange.End != formulaRange.End)
                return Fail(
                    $"math-bounds formula={formulaRange.Start}:{formulaRange.End} math={centerMathRange.Start}:{centerMathRange.End}");
            return true;
        }
        catch
        {
            return false;
        }
        finally
        {
            Release(centerMathRange);
            Release(centerMath);
            Release(centerMaths);
            Release(centerFields);
            Release(centerRange);
            Release(centerCell);
            Release(columns);
            Release(rows);
        }
    }

    internal static bool IsHealthyNativeOmmlDirectTableHost(
        Document document,
        Range formulaRange,
        string formulaId,
        bool updateField)
    {
        Tables? tables = null;
        Table? table = null;
        Cell? centerCell = null;
        Cell? numberCell = null;
        Range? centerRange = null;
        Range? numberRange = null;
        OMaths? centerMaths = null;
        OMath? centerMath = null;
        Range? centerMathRange = null;
        Range? centerPrefix = null;
        Range? centerSuffix = null;
        Fields? numberFields = null;
        Field? sequenceField = null;
        Range? sequenceCode = null;
        Bookmarks? bookmarks = null;
        Bookmark? visibleBookmark = null;
        Bookmark? numberBookmark = null;
        Bookmark? captionBookmark = null;
        Range? visibleRange = null;
        Range? identityRange = null;
        Range? captionRange = null;
        var check = "table-membership";
        try
        {
            bool Fail(string reason)
            {
                TraceNumberingPerformance($"[perf] direct-row-health-fail formulaId={formulaId} check={check} reason={reason}");
                return false;
            }
            // Exact row/cell containment below is the membership proof. Avoid
            // the layout query here; it scales with unrelated document pages.
            tables = formulaRange.Tables;
            if (tables.Count != 1) return Fail($"tables={tables.Count}");
            table = tables[1];
            if (table.Rows.Count < 1 || table.Columns.Count != 3) return Fail($"shape={table.Rows.Count}x{table.Columns.Count}");
            if (!TryGetManagedNumberTableRowIndex(
                    table,
                    formulaRange,
                    expectedColumnIndex: 2,
                    out var rowIndex))
                return Fail($"formula-row-not-resolved range={formulaRange.Start}:{formulaRange.End}");
            check = "center-cell";
            centerCell = table.Cell(rowIndex, 2);
            numberCell = table.Cell(rowIndex, 3);
            centerRange = centerCell.Range;
            numberRange = numberCell.Range;
            centerMaths = centerRange.OMaths;
            if (centerMaths.Count != 1 || centerRange.Fields.Count != 0) return Fail($"maths={centerMaths.Count} fields={centerRange.Fields.Count}");
            centerMath = centerMaths[1];
            if (centerMath.Type != WdOMathType.wdOMathDisplay) return Fail($"type={centerMath.Type}");
            centerMathRange = centerMath.Range.Duplicate;
            if (formulaRange.Start != centerMathRange.Start
                || formulaRange.End != centerMathRange.End)
                return Fail($"formula={formulaRange.Start}:{formulaRange.End} math={centerMathRange.Start}:{centerMathRange.End}");
            centerPrefix = document.Range(centerRange.Start, centerMathRange.Start);
            centerSuffix = document.Range(centerMathRange.End, centerRange.End);
            if (!string.IsNullOrEmpty(centerPrefix.Text)
                || !string.Equals(
                    centerSuffix.Text,
                    "\r\a",
                    StringComparison.Ordinal))
                return Fail($"center-adornment prefixLength={centerPrefix.Text?.Length} suffix={string.Join(",", (centerSuffix.Text ?? string.Empty).Select(character => (int)character))}");
            check = "number-cell";
            if (numberRange.OMaths.Count != 0) return Fail($"maths={numberRange.OMaths.Count}");
            numberFields = numberRange.Fields;
            if (numberFields.Count != 1) return Fail($"fields={numberFields.Count}");
            sequenceField = numberFields[1];
            sequenceCode = sequenceField.Code;
            if (!IsVisualTeXSequenceFieldCode(sequenceCode.Text)) return Fail($"field-code={sequenceCode.Text}");

            check = "number-bookmarks";
            bookmarks = document.Bookmarks;
            var visibleName = EquationBookmarkName(formulaId);
            var numberName = NativeNumberBookmarkName(formulaId);
            var captionName = NativeCaptionBookmarkName(formulaId);
            if (!bookmarks.Exists(visibleName)
                || !bookmarks.Exists(numberName)
                || !bookmarks.Exists(captionName))
                return Fail($"visible={bookmarks.Exists(visibleName)} number={bookmarks.Exists(numberName)} caption={bookmarks.Exists(captionName)}");
            visibleBookmark = bookmarks[visibleName];
            numberBookmark = bookmarks[numberName];
            captionBookmark = bookmarks[captionName];
            visibleRange = visibleBookmark.Range;
            identityRange = numberBookmark.Range;
            captionRange = captionBookmark.Range;
            foreach (var owned in new[] { visibleRange, identityRange, captionRange })
            {
                // Information(wdWithInTable) is a layout answer and can briefly
                // be false after a preceding conversion even for a range that is
                // structurally inside this exact number cell. The same-story
                // containment in the already-proven row is the stronger proof.
                if (owned.StoryType != numberRange.StoryType
                    || owned.Start < numberRange.Start || owned.End > numberRange.End)
                    return Fail($"bookmark={owned.StoryType}/{owned.Start}:{owned.End} cell={numberRange.StoryType}/{numberRange.Start}:{numberRange.End}");
            }
            var visibleText = visibleRange.Text ?? string.Empty;
            if (!visibleText.StartsWith("(", StringComparison.Ordinal)
                || !visibleText.EndsWith(")", StringComparison.Ordinal))
                return Fail($"visible-text={visibleText}");
            var cellText = numberRange.Text ?? string.Empty;
            if (!cellText.StartsWith("\t", StringComparison.Ordinal)
                || !cellText.EndsWith("\r\a", StringComparison.Ordinal))
                return Fail($"cell-text-length={cellText.Length}");
            if (updateField)
            {
                // MathType→OMML can retain the source paragraph's live layout
                // origin until the enclosing custom Undo transaction is committed.
                // Reapply the already-proven 1x3 geometry here, after that commit,
                // so the table is anchored to the real body text boundary rather
                // than page X=0. Ordinary insertion/edit takes the same idempotent
                // targeted path and does not enumerate any sibling formulas.
                float? repairedMinimumHeight = null;
                string? repairedHeightOmml = null;
                if (NeedsNativeOmmlTableHeightRepair(table, centerMathRange))
                {
                    repairedMinimumHeight =
                        TryMeasureNativeDisplayHeightPoints(document, centerMathRange)
                        ?? WordOmmlFormulaStore.EstimateHeightPoints(centerMathRange);
                    // This is a document-open/explicit refresh path, outside the
                    // target content edit's Undo transaction. Inspect the one
                    // already-proven equation so legacy Auto rows get the same
                    // structure-aware minimum as newly inserted formulas.
                    try { repairedHeightOmml = centerMathRange.WordOpenXML; }
                    catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                    repairedMinimumHeight = EstimateNativeOmmlDisplayLineHeightPoints(
                        centerMathRange,
                        repairedMinimumHeight.Value,
                        repairedHeightOmml);
                }
                ConfigureNativeOmmlNumberTableGeometry(
                    document,
                    table,
                    centerMathRange,
                    repairedMinimumHeight,
                    repairedHeightOmml);
                sequenceField.Update();
            }
            return true;
        }
        catch (Exception exception)
        {
            TraceNumberingPerformance($"[perf] direct-row-health-error formulaId={formulaId} check={check} error={exception}");
            return false;
        }
        finally
        {
            Release(captionRange);
            Release(identityRange);
            Release(visibleRange);
            Release(captionBookmark);
            Release(numberBookmark);
            Release(visibleBookmark);
            Release(bookmarks);
            Release(sequenceCode);
            Release(sequenceField);
            Release(numberFields);
            Release(centerSuffix);
            Release(centerPrefix);
            Release(centerMathRange);
            Release(centerMath);
            Release(centerMaths);
            Release(numberRange);
            Release(centerRange);
            Release(numberCell);
            Release(centerCell);
            Release(table);
            Release(tables);
        }
    }

    internal static bool TryRedirectManagedNativeOmmlNumberEndEnter(
        Selection selection)
    {
        if (selection is null || selection.Start != selection.End) return false;

        Document? document = null;
        Range? selectionRange = null;
        Tables? selectionTables = null;
        Table? table = null;
        Rows? rows = null;
        Columns? columns = null;
        Cell? numberCell = null;
        Range? numberCellRange = null;
        Paragraphs? numberParagraphs = null;
        Paragraph? trailingParagraph = null;
        Range? trailingRange = null;
        Paragraph? extraParagraph = null;
        Range? extraRange = null;
        Fields? numberFields = null;
        Field? sequenceField = null;
        Range? sequenceCode = null;
        Cell? centerCell = null;
        Range? centerRange = null;
        OMaths? centerMaths = null;
        OMath? centerMath = null;
        Range? centerMathRange = null;
        Range? typingRange = null;
        var stage = "validate-selection";
        try
        {
            document = selection.Document;
            selectionRange = selection.Range.Duplicate;
            // Runs on every collapsed SelectionChange, including after Apply.
            // Table containment needs no pagination or visual-layout query.
            if (!RangeIsWhollyWithinTable(selectionRange))
                return false;
            selectionTables = selectionRange.Tables;
            if (selectionTables.Count != 1) return false;
            table = selectionTables[1];
            rows = table.Rows;
            columns = table.Columns;
            if (rows.Count != 1 || columns.Count != 3) return false;

            numberCell = table.Cell(1, 3);
            numberCellRange = numberCell.Range.Duplicate;
            if (selection.Start < numberCellRange.Start
                || selection.Start > numberCellRange.End)
                return false;
            numberParagraphs = numberCellRange.Paragraphs;
            if (numberParagraphs.Count <= 1) return false;

            trailingParagraph = numberParagraphs[numberParagraphs.Count];
            trailingRange = trailingParagraph.Range.Duplicate;
            if (selection.Start < trailingRange.Start
                || selection.Start > trailingRange.End
                || !ContainsOnlyStructuralWordText(trailingRange.Text))
                return false;

            // Word's native Enter at the end of the right-cell label splits that
            // cell into two paragraphs and extends the SEQ/bookmark tree across the
            // new empty paragraph. Accept only that exact structural mutation; a
            // user who has typed visible text in any extra paragraph is left alone.
            for (var index = 2; index <= numberParagraphs.Count; index++)
            {
                Release(extraRange); extraRange = null;
                Release(extraParagraph); extraParagraph = null;
                extraParagraph = numberParagraphs[index];
                extraRange = extraParagraph.Range.Duplicate;
                if (!ContainsOnlyStructuralWordText(extraRange.Text)
                    || extraRange.OMaths.Count != 0
                    || extraRange.InlineShapes.Count != 0)
                    return false;
            }

            numberFields = numberCellRange.Fields;
            if (numberFields.Count != 1) return false;
            sequenceField = numberFields[1];
            sequenceCode = sequenceField.Code;
            if (!IsVisualTeXSequenceFieldCode(sequenceCode.Text)) return false;
            if (!TryResolveDirectTableFormulaIdFromNumberCell(
                    document,
                    numberCellRange,
                    out var formulaId))
                return false;
            var metadata = WordOmmlFormulaStore.TryRead(document, formulaId);
            if (metadata is null
                || !metadata.Numbered
                || !string.Equals(
                    metadata.DisplayMode,
                    "block",
                    StringComparison.OrdinalIgnoreCase))
                return false;

            centerCell = table.Cell(1, 2);
            centerRange = centerCell.Range.Duplicate;
            centerMaths = centerRange.OMaths;
            if (centerMaths.Count != 1 || centerRange.Fields.Count != 0)
                return false;
            centerMath = centerMaths[1];
            if (centerMath.Type != WdOMathType.wdOMathDisplay) return false;
            centerMathRange = centerMath.Range.Duplicate;

            stage = "resolve-number-plan";
            var plan = ResolveDirectTableNumberPlan(
                document,
                centerMathRange,
                formulaId,
                plannedOrdinal: null,
                plannedPrefix: null);
            stage = "rebuild-number-cell";
            EnsureDirectTableSequenceNumber(
                document,
                table,
                centerMathRange,
                formulaId,
                (float)FormulaFontSize.ResolveSemanticFontSize(metadata),
                plan.Ordinal,
                plan.Prefix);
            stage = "configure-table-geometry";
            ConfigureNativeOmmlNumberTableGeometry(
                document,
                table,
                centerMathRange);
            stage = "validate-rebuilt-host";
            if (!IsHealthyNativeOmmlDirectTableHost(
                    document,
                    centerMathRange,
                    formulaId,
                    updateField: false))
                throw new InvalidOperationException(
                    "Word did not restore the direct-SEQ number cell after Enter.");

            stage = "create-body-typing-paragraph";
            typingRange = EnsureDeletableTypingParagraphAfterNativeOmmlTable(
                document,
                table,
                CaptureNumberedBodyCharacterFormatting(document, formulaId));
            if (typingRange is null)
                throw new InvalidOperationException(
                    "Word did not expose an ordinary typing paragraph after the numbered OMML table.");
            stage = "move-selection";
            selection.SetRange(typingRange.Start, typingRange.Start);
            selection.Collapse(WdCollapseDirection.wdCollapseStart);
            return true;
        }
        catch (Exception error)
        {
            if (string.Equals(
                    Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                    "1",
                    StringComparison.Ordinal))
                Console.WriteLine(
                    $"[NUMBER END ENTER REPAIR FAILED] stage={stage} type={error.GetType().Name} hresult=0x{error.HResult:X8} message={error.Message}");
            // This is a narrowly scoped user-input repair. Never turn an unusual
            // table or protected document into a SelectionChange failure; the
            // ordinary Word behavior remains available when validation is not exact.
            return false;
        }
        finally
        {
            Release(typingRange);
            Release(centerMathRange);
            Release(centerMath);
            Release(centerMaths);
            Release(centerRange);
            Release(centerCell);
            Release(sequenceCode);
            Release(sequenceField);
            Release(numberFields);
            Release(extraRange);
            Release(extraParagraph);
            Release(trailingRange);
            Release(trailingParagraph);
            Release(numberParagraphs);
            Release(numberCellRange);
            Release(numberCell);
            Release(columns);
            Release(rows);
            Release(table);
            Release(selectionTables);
            Release(selectionRange);
            Release(document);
        }
    }

    private static bool TryResolveDirectTableFormulaIdFromNumberCell(
        Document document,
        Range numberCellRange,
        out string formulaId)
    {
        formulaId = string.Empty;
        Bookmarks? bookmarks = null;
        Bookmark? bookmark = null;
        Range? range = null;
        try
        {
            bookmarks = document.Bookmarks;
            for (var index = 1; index <= bookmarks.Count; index++)
            {
                Release(range); range = null;
                Release(bookmark); bookmark = bookmarks[index];
                var name = bookmark.Name;
                if (!TryFormulaIdFromEquationBookmark(name, out var candidate)
                    && !TryFormulaIdFromBookmark(
                        name,
                        NativeNumberBookmarkPrefix,
                        out candidate)
                    && !TryFormulaIdFromBookmark(
                        name,
                        NativeCaptionBookmarkPrefix,
                        out candidate))
                    continue;
                range = bookmark.Range;
                if (range.Start < numberCellRange.Start
                    || range.End > numberCellRange.End)
                    continue;
                if (formulaId.Length > 0
                    && !string.Equals(
                        formulaId,
                        candidate,
                        StringComparison.OrdinalIgnoreCase))
                    return false;
                formulaId = candidate;
            }
            return formulaId.Length > 0;
        }
        catch
        {
            formulaId = string.Empty;
            return false;
        }
        finally
        {
            Release(range);
            Release(bookmark);
            Release(bookmarks);
        }
    }

    internal static Range? EnsureDeletableTypingParagraphAfterNativeOmmlTable(
        Document document,
        Table table,
        WordCharacterFormatting bodyFormatting)
    {
        Range? tableRange = null;
        Range? immediateProbe = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Range? followingProbe = null;
        Paragraphs? followingParagraphs = null;
        Paragraph? followingParagraph = null;
        Range? followingRange = null;
        try
        {
            tableRange = table.Range;
            var paragraphStart = tableRange.End;
            var contentEnd = document.Content.End;
            if (paragraphStart >= contentEnd) return null;
            immediateProbe = document.Range(
                paragraphStart,
                Math.Min(contentEnd, paragraphStart + 1));
            if ((bool)immediateProbe.get_Information(WdInformation.wdWithInTable))
                return null;
            paragraphs = immediateProbe.Paragraphs;
            if (paragraphs.Count != 1) return null;
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            if (paragraphRange.Start != paragraphStart) return null;

            var immediateIsEmpty = IsPlainNativeOmmlBodyParagraph(
                document,
                paragraphRange,
                allowCompactTailBookmark: true);
            var immediateIsCompact = immediateIsEmpty
                && IsCompactNativeOmmlBodyParagraph(paragraphRange);
            var followingStartsTable = false;
            if (paragraphRange.End < contentEnd)
            {
                followingProbe = document.Range(
                    paragraphRange.End,
                    Math.Min(contentEnd, paragraphRange.End + 1));
                followingStartsTable = (bool)followingProbe.get_Information(
                    WdInformation.wdWithInTable);
            }

            if (immediateIsEmpty && followingStartsTable)
            {
                // This is the one paragraph Word requires between independent
                // tables. Keep it as a 1pt internal separator and create a second,
                // ordinary paragraph for the user's Enter. Deleting the user line
                // later therefore cannot merge the two 1x3 tables into a 2x3 host.
                return SplitNativeOmmlBodySeparatorForTyping(
                    document,
                    paragraphRange, bodyFormatting);
            }

            if (immediateIsCompact)
            {
                // A prior number-end Enter can already have created the ordinary
                // line after the compact separator. Reuse it instead of accumulating
                // a new paragraph on every Enter press.
                if (paragraphRange.End < contentEnd)
                {
                    Release(followingProbe); followingProbe = null;
                    followingProbe = document.Range(
                        paragraphRange.End,
                        Math.Min(contentEnd, paragraphRange.End + 1));
                    if (!(bool)followingProbe.get_Information(
                            WdInformation.wdWithInTable))
                    {
                        followingParagraphs = followingProbe.Paragraphs;
                        if (followingParagraphs.Count == 1)
                        {
                            followingParagraph = followingParagraphs[1];
                            followingRange = followingParagraph.Range.Duplicate;
                            if (followingRange.Start == paragraphRange.End
                                && IsPlainNativeOmmlBodyParagraph(
                                    document,
                                    followingRange,
                                    allowCompactTailBookmark: true))
                                return NormalizeBodyTypingParagraph(
                                    document,
                                    followingRange, bodyFormatting);
                        }
                    }
                }

                if (paragraphRange.End >= contentEnd)
                    return NormalizeBodyTypingParagraph(
                        document,
                        paragraphRange, bodyFormatting);
                return SplitNativeOmmlBodySeparatorForTyping(
                    document,
                    paragraphRange, bodyFormatting);
            }

            if (immediateIsEmpty)
                return NormalizeBodyTypingParagraph(
                    document,
                    paragraphRange, bodyFormatting);

            // Preserve existing text/content after the formula. Insert a new normal
            // paragraph before it rather than moving the user's caret into that text.
            return CreateNormalBodyParagraphAt(document, paragraphStart, bodyFormatting);
        }
        finally
        {
            Release(followingRange);
            Release(followingParagraph);
            Release(followingParagraphs);
            Release(followingProbe);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(immediateProbe);
            Release(tableRange);
        }
    }

    private static Range? SplitNativeOmmlBodySeparatorForTyping(
        Document document,
        Range separatorParagraphRange,
        WordCharacterFormatting bodyFormatting)
    {
        Range? source = null;
        Range? typingProbe = null;
        Paragraphs? typingParagraphs = null;
        Paragraph? typingParagraph = null;
        Range? typingRange = null;
        Range? compactProbe = null;
        Paragraphs? compactParagraphs = null;
        Paragraph? compactParagraph = null;
        Range? compactRange = null;
        try
        {
            source = separatorParagraphRange.Duplicate;
            if (!string.Equals(source.Text, "\r", StringComparison.Ordinal)
                || !IsPlainNativeOmmlBodyParagraph(
                    document,
                    source,
                    allowCompactTailBookmark: true))
                return null;
            var start = source.Start;

            // Inserting *after* this paragraph targets the following table's first
            // cell. Insert before the complete body paragraph instead: Word keeps
            // the new paragraph in the main story, while the original 1pt separator
            // remains immediately before the next table. The user paragraph is thus
            // independently deletable without merging the two 1x3 hosts.
            source.InsertParagraphBefore();

            typingProbe = document.Range(start, start + 1);
            if ((bool)typingProbe.get_Information(WdInformation.wdWithInTable))
                return null;
            typingParagraphs = typingProbe.Paragraphs;
            if (typingParagraphs.Count != 1) return null;
            typingParagraph = typingParagraphs[1];
            typingRange = typingParagraph.Range.Duplicate;
            if (typingRange.Start != start
                || !IsPlainNativeOmmlBodyParagraph(
                    document,
                    typingRange,
                    allowCompactTailBookmark: true))
                return null;
            var normalizedTyping = NormalizeBodyTypingParagraph(
                document,
                typingRange, bodyFormatting);

            compactProbe = document.Range(start + 1, start + 2);
            if ((bool)compactProbe.get_Information(WdInformation.wdWithInTable))
            {
                Release(normalizedTyping);
                return null;
            }
            compactParagraphs = compactProbe.Paragraphs;
            if (compactParagraphs.Count != 1)
            {
                Release(normalizedTyping);
                return null;
            }
            compactParagraph = compactParagraphs[1];
            compactRange = compactParagraph.Range.Duplicate;
            if (compactRange.Start != start + 1
                || !string.Equals(compactRange.Text, "\r", StringComparison.Ordinal))
            {
                Release(normalizedTyping);
                return null;
            }
            CompactNativeOmmlTableSeparatorParagraph(compactRange);
            return normalizedTyping;
        }
        finally
        {
            Release(compactRange);
            Release(compactParagraph);
            Release(compactParagraphs);
            Release(compactProbe);
            Release(typingRange);
            Release(typingParagraph);
            Release(typingParagraphs);
            Release(typingProbe);
            Release(source);
        }
    }

    private static Range? CreateNormalBodyParagraphAt(
        Document document,
        int position,
        WordCharacterFormatting bodyFormatting)
    {
        Range? insertion = null;
        Range? probe = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        try
        {
            var content = document.Content;
            try
            {
                position = Math.Max(
                    content.Start,
                    Math.Min(position, content.End - 1));
            }
            finally { Release(content); }
            insertion = document.Range(position, position);
            insertion.InsertParagraphBefore();
            var contentEnd = document.Content.End;
            probe = document.Range(position, Math.Min(contentEnd, position + 1));
            if ((bool)probe.get_Information(WdInformation.wdWithInTable))
                return null;
            paragraphs = probe.Paragraphs;
            if (paragraphs.Count != 1) return null;
            paragraph = paragraphs[1];
            paragraphRange = paragraph.Range.Duplicate;
            if (paragraphRange.Start != position
                || !IsPlainNativeOmmlBodyParagraph(
                    document,
                    paragraphRange,
                    allowCompactTailBookmark: true))
                return null;
            return NormalizeBodyTypingParagraph(document, paragraphRange, bodyFormatting);
        }
        finally
        {
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(probe);
            Release(insertion);
        }
    }

    internal static Range EnsureBodyTypingParagraphAfterDisplay(
        Document document,
        Range formula,
        WordCharacterFormatting bodyFormatting)
    {
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? owner = null;
        Range? probe = null;
        Range? typing = null;
        Range? insertion = null;
        Range? content = null;
        try
        {
            paragraphs = formula.Paragraphs;
            if (paragraphs.Count != 1)
                throw new InvalidDataException("A display formula must have one complete paragraph owner.");
            paragraph = paragraphs[1];
            owner = paragraph.Range;
            var inTable = RangeIsWhollyWithinTable(owner);
            content = document.Content;
            // Only an empty, unowned paragraph immediately after the complete
            // formula/number paragraph can be reused. Never cross into a new cell.
            if (!inTable && owner.End < content.End)
            {
                probe = document.Range(owner.End, owner.End + 1);
                var nextParagraphs = probe.Paragraphs;
                Paragraph? next = null;
                try
                {
                    if (nextParagraphs.Count == 1)
                    {
                        next = nextParagraphs[1];
                        typing = next.Range;
                        if (typing.Start == owner.End
                            && IsPlainNativeOmmlBodyParagraph(document, typing, allowCompactTailBookmark: false))
                            return NormalizeBodyTypingParagraph(document, typing, bodyFormatting);
                    }
                }
                finally { Release(next); Release(nextParagraphs); }
                Release(typing); typing = null;
            }
            // Split the complete row's terminal paragraph mark, after either a
            // left or a right number. The OLE end alone lies before a right number.
            var terminalLength = (owner.Text ?? string.Empty).EndsWith("\r\a", StringComparison.Ordinal) ? 2 : 1;
            var position = owner.End - terminalLength;
            if (position < formula.End)
                throw new InvalidDataException("The formula has no writable terminal paragraph boundary.");
            insertion = document.Range(position, position);
            Release(probe);
            probe = document.Range(position, position + 1);
            // The last paragraph of a section ends with the section break (\f) instead
            // of a paragraph mark; the new mark goes before it, so the continuation
            // paragraph stays in the formula's section and carries the break.
            if (probe.Text is not ("\r" or "\f"))
                throw new InvalidDataException("The display continuation boundary is not a paragraph mark.");
            insertion.InsertAfter("\r");
            Release(probe);
            probe = document.Range(position + 1, position + 2);
            Release(paragraph); paragraph = null;
            Release(paragraphs);
            paragraphs = probe.Paragraphs;
            if (paragraphs.Count != 1)
                throw new InvalidDataException("Word did not create one local continuation paragraph.");
            paragraph = paragraphs[1];
            typing = paragraph.Range;
            if (typing.Start != position + 1)
                throw new InvalidDataException("Word moved the display continuation outside its captured boundary.");
            return NormalizeBodyTypingParagraph(document, typing, bodyFormatting, allowInsideTable: inTable,
                splitFromFormula: true);
        }
        finally
        {
            Release(content); Release(insertion); Release(typing); Release(probe);
            Release(owner); Release(paragraph); Release(paragraphs);
        }
    }

    // splitFromFormula: the paragraph was just split off the formula's own. It has
    // the frame of the text around it, and a bookmark on it is the split
    // paragraph's; neither makes the empty line someone else's.
    private static bool IsPlainNativeOmmlBodyParagraph(
        Document document,
        Range paragraphRange,
        bool allowCompactTailBookmark,
        bool allowInsideTable = false,
        bool splitFromFormula = false)
    {
        Tables? tables = null;
        InlineShapes? shapes = null;
        OMaths? maths = null;
        Fields? fields = null;
        Frames? frames = null;
        ContentControls? controls = null;
        Bookmarks? bookmarks = null;
        Bookmark? bookmark = null;
        try
        {
            var inTable = RangeIsWhollyWithinTable(paragraphRange);
            if ((inTable && !allowInsideTable)
                || !IsNumberingParagraphAdornment(paragraphRange.Text))
                return false;
            tables = paragraphRange.Tables;
            shapes = paragraphRange.InlineShapes;
            maths = paragraphRange.OMaths;
            fields = paragraphRange.Fields;
            frames = paragraphRange.Frames;
            controls = paragraphRange.ContentControls;
            if (tables.Count != (inTable ? 1 : 0)
                || shapes.Count != 0
                || maths.Count != 0
                || fields.Count != 0
                || (frames.Count != 0 && !splitFromFormula)
                || controls.Count != 0)
                return false;
            if (splitFromFormula) return true;
            bookmarks = paragraphRange.Bookmarks;
            for (var index = 1; index <= bookmarks.Count; index++)
            {
                Release(bookmark); bookmark = bookmarks[index];
                // A bookmark around a stretch of text that began before this
                // paragraph and covers it (often the whole document) does not
                // mark the empty line itself.
                if (bookmark.Start < paragraphRange.Start && bookmark.End >= paragraphRange.End)
                    continue;
                if (!allowCompactTailBookmark
                    || !string.Equals(
                        bookmark.Name,
                        CompactTypingTailBookmarkName,
                        StringComparison.Ordinal))
                    return false;
            }
            return true;
        }
        finally
        {
            Release(controls);
            Release(bookmark);
            Release(bookmarks);
            Release(frames);
            Release(fields);
            Release(maths);
            Release(shapes);
            Release(tables);
        }
    }

    private static bool IsCompactNativeOmmlBodyParagraph(Range paragraphRange)
    {
        Microsoft.Office.Interop.Word.Font? font = null;
        ParagraphFormat? format = null;
        try
        {
            font = paragraphRange.Font;
            format = paragraphRange.ParagraphFormat;
            return font.Size > 0f
                && font.Size <= CompactTypingTailFontSizePoints + 0.25f
                && format.LineSpacingRule == WdLineSpacing.wdLineSpaceExactly
                && format.LineSpacing > 0f
                && format.LineSpacing
                    <= CompactTypingTailLineSpacingPoints + 0.25f;
        }
        catch
        {
            return false;
        }
        finally
        {
            Release(format);
            Release(font);
        }
    }

    internal static Range NormalizeBodyTypingParagraph(
        Document document,
        Range paragraphRange,
        WordCharacterFormatting bodyFormatting,
        bool allowInsideTable = false,
        bool splitFromFormula = false)
    {
        Bookmarks? bookmarks = null;
        Bookmark? bookmark = null;
        Microsoft.Office.Interop.Word.Font? font = null;
        ParagraphFormat? format = null;
        Range? result = null;
        try
        {
            if (!IsPlainNativeOmmlBodyParagraph(document, paragraphRange, allowCompactTailBookmark: true,
                    allowInsideTable: allowInsideTable, splitFromFormula: splitFromFormula))
                throw new InvalidDataException("The typing continuation is not an empty, unowned body paragraph.");
            bookmarks = document.Bookmarks;
            if (bookmarks.Exists(CompactTypingTailBookmarkName))
            {
                bookmark = bookmarks[CompactTypingTailBookmarkName];
                var bookmarkRange = bookmark.Range;
                try
                {
                    if (bookmarkRange.Start >= paragraphRange.Start
                        && bookmarkRange.End <= paragraphRange.End)
                        bookmark.Delete();
                }
                finally { Release(bookmarkRange); }
            }
            object normalStyle = WdBuiltinStyle.wdStyleNormal;
            paragraphRange.set_Style(ref normalStyle);
            bodyFormatting.Apply(paragraphRange);
            font = paragraphRange.Font;
            font.Hidden = 0;
            font.Position = 0;
            font.Color = WdColor.wdColorAutomatic;
            format = paragraphRange.ParagraphFormat;
            format.Reset();
            format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
            format.SpaceBefore = 0f;
            format.SpaceAfter = 0f;
            WordEquationParagraphLayout.ZeroIndents(format);
            result = paragraphRange.Duplicate;
            result.Collapse(WdCollapseDirection.wdCollapseStart);
            var returned = result;
            result = null;
            return returned;
        }
        finally
        {
            Release(result);
            Release(format);
            Release(font);
            Release(bookmark);
            Release(bookmarks);
        }
    }

    internal static Range? EnsureNormalTypingParagraphAfterNativeOmmlTable(
        Document document,
        string formulaId,
        WordCharacterFormatting bodyFormatting,
        out bool directTableMatched)
    {
        directTableMatched = false;
        Table? table = null;
        try
        {
            table = FindNumberedEquationTable(document, formulaId);
            if (table is null || !IsManagedNativeOmmlDirectTable(table))
                return null;
            directTableMatched = true;
            return EnsureDeletableTypingParagraphAfterNativeOmmlTable(
                document,
                table,
                bodyFormatting);
        }
        finally
        {
            Release(table);
        }
    }
}
