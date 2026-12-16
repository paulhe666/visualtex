using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Range = Microsoft.Office.Interop.Word.Range;

namespace VisualTeX.WordVsto;

internal sealed partial class WordFormulaService
{
    // Word's own Cross-reference dialog (References > Cross-reference, type 公式 / Equation) lists a numbered OMML
    // equation by its SEQ field and puts the hidden _Ref bookmark it refers to from the start of the paragraph to that
    // field. For an equation numbered inside its line, the way Word itself numbers one (E=mc^2#(1)), that paragraph is
    // the equation: every kind the dialog inserts (label and number, entire caption, caption text) then shows the whole
    // equation; Word does the same to the equations it numbers itself. Such a REF is put right here: its bookmark moves
    // onto the equation's number, which is what this add-in's own references point at, and the field is written again
    // as this add-in's reference, "(1)". (Mac Word: VTRepairSelectedWordNativeEquationCrossReference.)

    // A REF the dialog writes: a _Ref bookmark with \h (link) and a format switch at most. Others (\p above/below,
    // \n \r \w paragraph numbers) are left alone.
    private static readonly Regex NativeReferenceCode = new(
        @"^\s*REF\s+(?<name>_Ref\d+)(?:\s+\\[hH]|\s+\\\*\s+(?:MERGEFORMAT|CHARFORMAT))*\s*$",
        RegexOptions.CultureInvariant);

    // _Ref bookmarks found not to hold a whole numbered equation (another kind of target, or already the number): not
    // read again on the next selection change in their paragraph.
    private readonly HashSet<string> _checkedNativeReferenceTargets = new(StringComparer.OrdinalIgnoreCase);

    // _Ref bookmarks put right once: never again, so that Undo of the repair gives back what Word inserted and a
    // second Undo takes Word's insertion away (a repair on each selection change would undo the user's Undo).
    private readonly HashSet<string> _repairedNativeReferenceTargets = new(StringComparer.OrdinalIgnoreCase);

    /// Whether the paragraph of the selection holds a field: one count, read on every selection change.
    internal static bool SelectionParagraphHasFields(Selection selection)
    {
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? range = null;
        Fields? fields = null;
        try
        {
            if (selection.StoryType != WdStoryType.wdMainTextStory) return false;
            paragraphs = selection.Paragraphs;
            paragraph = paragraphs.First;
            range = paragraph.Range;
            fields = range.Fields;
            return fields.Count > 0;
        }
        finally
        {
            Release(fields);
            Release(range);
            Release(paragraph);
            Release(paragraphs);
        }
    }

    /// The REF fields in the selection's paragraph that Word's Cross-reference dialog bound to a whole numbered OMML
    /// equation, each made this add-in's reference to the equation's number (one undo step). Returns how many.
    internal int RepairNativeEquationCrossReferences(Document document, Selection selection)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (selection is null) throw new ArgumentNullException(nameof(selection));
        if (selection.StoryType != WdStoryType.wdMainTextStory) return 0;

        // the dialog's REF fields in the paragraph: where each stands (its field characters included) and its bookmark
        var references = new List<(int Start, int End, string Name)>();
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        Fields? fields = null;
        try
        {
            paragraphs = selection.Paragraphs;
            paragraph = paragraphs.First;
            paragraphRange = paragraph.Range;
            fields = paragraphRange.Fields;
            for (var index = 1; index <= fields.Count; index++)
            {
                Field? field = null;
                Range? code = null;
                Range? result = null;
                OMaths? codeMaths = null;
                try
                {
                    field = fields[index];
                    if (field.Type != WdFieldType.wdFieldRef) continue;
                    code = field.Code;
                    var match = NativeReferenceCode.Match(code.Text ?? string.Empty);
                    if (!match.Success) continue;
                    var name = match.Groups["name"].Value;
                    if (_checkedNativeReferenceTargets.Contains(name) || _repairedNativeReferenceTargets.Contains(name)) continue;
                    // (a REF inside an equation is the equation's own)
                    codeMaths = code.OMaths;
                    if (codeMaths.Count > 0) continue;
                    result = field.Result;
                    references.Add((code.Start - 1, result.End + 1, name));
                }
                finally
                {
                    Release(codeMaths);
                    Release(result);
                    Release(code);
                    Release(field);
                }
            }
        }
        finally
        {
            Release(fields);
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
        }
        if (references.Count == 0) return 0;

        // each bookmark that holds a whole numbered equation: the equation's number range
        var numbers = new Dictionary<string, (int Start, int End)>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in references.Select(reference => reference.Name).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (TryWholeEquationNumber(document, name, out var number, out var why)) numbers[name] = number;
            else
            {
                _checkedNativeReferenceTargets.Add(name);
                WordDoubleClickHook.TraceMessage($"native-cross-reference-kept name={name} {why}");
            }
        }
        if (numbers.Count == 0) return 0;

        var caretStart = selection.Start;
        var caretEnd = selection.End;
        return WordFormulaMutationTransaction.Execute(
            _application,
            document,
            "VisualTeX Word Cross-reference to Equation Number",
            () =>
            {
                Bookmarks? bookmarks = null;
                try
                {
                    bookmarks = document.Bookmarks;
                    foreach (var target in numbers)
                    {
                        Range? number = null;
                        Bookmark? moved = null;
                        Range? movedRange = null;
                        try
                        {
                            number = document.Range(target.Value.Start, target.Value.End);
                            // (Add with a name that exists moves that bookmark)
                            moved = bookmarks.Add(target.Key, number);
                            movedRange = moved.Range;
                            if (movedRange.Start != target.Value.Start || movedRange.End != target.Value.End)
                                throw new InvalidDataException("Word did not move its cross-reference bookmark onto the equation number.");
                        }
                        finally
                        {
                            Release(movedRange);
                            Release(moved);
                            Release(number);
                        }
                    }
                }
                finally { Release(bookmarks); }

                // the fields from the last to the first, so that the places of those before stay as read
                var repaired = 0;
                foreach (var reference in references.Where(reference => numbers.ContainsKey(reference.Name)).OrderByDescending(reference => reference.Start))
                {
                    var before = StoryEnd(document);
                    // the number in round brackets, unless the user writes them: an opening one just before the field
                    // (the closing one is typed after it) or a closing one just after it
                    var bracketed =
                        IsOneOf(CharacterAt(document, reference.Start - 1), "(", "（")
                        || IsOneOf(CharacterAt(document, reference.End), ")", "）");
                    // the field rewritten where it is (see RewriteAsDirectReference)
                    Range? whole = null;
                    Fields? inside = null;
                    Field? field = null;
                    Range? code = null;
                    try
                    {
                        whole = document.Range(reference.Start, reference.End);
                        inside = whole.Fields;
                        for (var index = 1; index <= inside.Count && field is null; index++)
                        {
                            var candidate = inside[index];
                            Release(code);
                            code = candidate.Code;
                            if (code.Start - 1 == reference.Start) field = candidate;
                            else Release(candidate);
                        }
                        if (field is null)
                            throw new InvalidDataException("Word's cross-reference field moved before it could be put right.");
                        WordEquationReferenceFields.RewriteAsDirectReference(
                            document,
                            field,
                            reference.Name,
                            bracketed ? string.Empty : "(",
                            bracketed ? string.Empty : ")");
                    }
                    finally
                    {
                        Release(code);
                        Release(field);
                        Release(inside);
                        Release(whole);
                    }
                    _repairedNativeReferenceTargets.Add(reference.Name);
                    var shift = StoryEnd(document) - before;
                    WordDoubleClickHook.TraceMessage(
                        $"native-cross-reference-rewritten name={reference.Name} field=[{reference.Start},{reference.End}] bracketed={bracketed} shift={shift}");
                    var newEnd = reference.End + shift;
                    // the caret where it was in the text around the field (after the new reference if it was in the old)
                    caretStart = caretStart >= reference.End ? caretStart + shift : caretStart > reference.Start ? newEnd : caretStart;
                    caretEnd = caretEnd >= reference.End ? caretEnd + shift : caretEnd > reference.Start ? newEnd : caretEnd;
                    repaired++;
                }
                selection.SetRange(caretStart, Math.Max(caretStart, caretEnd));
                return repaired;
            });
    }

    /// Whether the _Ref bookmark lies in a numbered OMML equation over a part of its number or more, not the number
    /// itself (what Word's and WPS's dialogs make), and that equation's number range.
    private bool TryWholeEquationNumber(Document document, string name, out (int Start, int End) number, out string why)
    {
        number = default;
        why = string.Empty;
        Bookmarks? bookmarks = null;
        Bookmark? bookmark = null;
        Range? target = null;
        Range? numberRange = null;
        Paragraphs? paragraphs = null;
        Paragraph? paragraph = null;
        Range? paragraphRange = null;
        try
        {
            bookmarks = document.Bookmarks;
            if (!bookmarks.Exists(name))
            {
                why = "no bookmark";
                return false;
            }
            bookmark = bookmarks[name];
            target = bookmark.Range;
            why = $"target=[{target.Start},{target.End}]";
            if (target.StoryType != WdStoryType.wdMainTextStory) return false;
            WordFormulaHostDescriptor? host;
            try
            {
                // (the equation looked up by its paragraph: the bookmark may end inside the equation, before its end)
                paragraphs = target.Paragraphs;
                paragraph = paragraphs.First;
                paragraphRange = paragraph.Range;
                host = WordFormulaHostLookup.ResolveLocal(document, paragraphRange, WordFormulaHostKind.Omml);
            }
            catch (Exception error)
            {
                why += $" host error {error.GetType().Name}:{error.Message}";
                return false;
            }
            if (host is null || !host.Display)
            {
                why += host is null ? " no host" : " inline host";
                return false;
            }
            why += $" host=[{host.Range.Start},{host.Range.End}]";
            var numbering = WordFormulaNumberingResolver.ResolveLocal(document, host);
            if (!numbering.Numbered
                || numbering.ContainerKind != WordFormulaNumberingContainerKind.CanonicalNativeOmml
                || numbering.NumberRange is null)
            {
                why += $" numbering={numbering.Numbered}/{numbering.ContainerKind}";
                return false;
            }
            numberRange = WordFormulaHostSemanticReader.CreateRange(document, numbering.NumberRange);
            why += $" number=[{numberRange.Start},{numberRange.End}]";
            // already the number (this add-in's own reference), or some other part of the equation
            if (target.Start == numberRange.Start && target.End == numberRange.End) return false;
            // in the equation and over (a part of) its number: Word's from the equation's start (to the SEQ field for
            // "label and number", over the paragraph for "entire caption"); WPS's "label and number" the SEQ field's
            // count alone ("1" for the number "(1-1)")
            if (target.Start < host.Range.Start || target.End > host.Range.End + 1
                || target.End <= numberRange.Start || target.Start >= numberRange.End) return false;
            number = (numberRange.Start, numberRange.End);
            return true;
        }
        finally
        {
            Release(paragraphRange);
            Release(paragraph);
            Release(paragraphs);
            Release(numberRange);
            Release(target);
            Release(bookmark);
            Release(bookmarks);
        }
    }

    private static int StoryEnd(Document document)
    {
        Range? content = null;
        try
        {
            content = document.Content;
            return content.End;
        }
        finally { Release(content); }
    }

    private static string CharacterAt(Document document, int position)
    {
        if (position < 0) return string.Empty;
        Range? range = null;
        try
        {
            range = document.Range(position, position + 1);
            return range.End > range.Start ? range.Text ?? string.Empty : string.Empty;
        }
        finally { Release(range); }
    }

    private static bool IsOneOf(string text, string first, string second) =>
        string.Equals(text, first, StringComparison.Ordinal) || string.Equals(text, second, StringComparison.Ordinal);
}
