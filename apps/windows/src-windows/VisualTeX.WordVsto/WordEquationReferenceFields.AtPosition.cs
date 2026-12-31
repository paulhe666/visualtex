using Microsoft.Office.Interop.Word;
using Range = Microsoft.Office.Interop.Word.Range;

namespace VisualTeX.WordVsto;

internal static partial class WordEquationReferenceFields
{
    /// <summary>
    /// A REF field made into the reference InsertDirectReference makes, where it stands: its code pointing at the
    /// bookmark with \h and CHARFORMAT, its result in the text's formatting before it, then the suffix after it and the
    /// prefix before it, each placed where the field is once it has been updated. The field never leaves its place and
    /// nothing here reads or moves Word's selection, so text typed meanwhile (Word can take it while it updates the
    /// field) cannot end up on the wrong side of the reference. The caller sets the caret.
    /// </summary>
    internal static void RewriteAsDirectReference(
        Document document,
        Field field,
        string bookmarkName,
        string prefix,
        string suffix)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (field is null) throw new ArgumentNullException(nameof(field));
        if (string.IsNullOrWhiteSpace(bookmarkName))
            throw new ArgumentException("Equation reference bookmark is required.", nameof(bookmarkName));

        Bookmarks? bookmarks = null;
        Range? code = null;
        Range? before = null;
        Range? result = null;
        Range? suffixRange = null;
        Range? prefixRange = null;
        try
        {
            bookmarks = document.Bookmarks;
            if (!bookmarks.Exists(bookmarkName))
                throw new InvalidDataException(
                    $"公式引用目标书签“{bookmarkName}”已不存在。文档内容可能已发生变化。");

            code = field.Code;
            before = document.Range(code.Start - 1, code.Start - 1);
            var formatting = WordCharacterFormatting.Capture(before);
            code.Text = " REF " + bookmarkName + " \\h \\* CHARFORMAT ";
            field.Update();
            if (field.Type != WdFieldType.wdFieldRef
                || !TryReadReferenceBookmark(code.Text, out var rewritten)
                || !string.Equals(rewritten, bookmarkName, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Word did not take the equation reference's field code.");
            field.ShowCodes = false;
            FlattenWpsMathResult(field);
            result = field.Result;
            NormalizeInternalStyle(result);
            formatting.Apply(result);
            if (!HasCurrentReferenceResult(document, bookmarkName, result))
                throw new InvalidDataException(
                    "Word did not materialize the current equation number in the REF field.");

            if (!string.IsNullOrEmpty(suffix))
            {
                var after = result.End + 1;
                suffixRange = document.Range(after, after);
                suffixRange.InsertAfter(suffix);
                NormalizeInternalStyle(suffixRange);
                formatting.Apply(suffixRange);
            }
            if (!string.IsNullOrEmpty(prefix))
            {
                Release(code);
                code = field.Code;
                var start = code.Start - 1;
                prefixRange = document.Range(start, start);
                prefixRange.InsertBefore(prefix);
                NormalizeInternalStyle(prefixRange);
                formatting.Apply(prefixRange);
            }
        }
        finally
        {
            Release(prefixRange);
            Release(suffixRange);
            Release(result);
            Release(before);
            Release(code);
            Release(bookmarks);
        }
    }
}
