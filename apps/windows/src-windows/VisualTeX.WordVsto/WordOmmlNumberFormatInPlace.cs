using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using VisualTeX.WindowsOffice.Contracts;
using VisualTeX.WindowsOffice.VstoShared;
using Range = Microsoft.Office.Interop.Word.Range;

namespace VisualTeX.WordVsto;

/// <summary>
/// A number format change of Word's own numbered equations (#(...) in an OMath) that keeps the heading level: only
/// the separator between the chapter and the counter changes ("1.1" -> "1-1"), and between two continuous formats
/// nothing does. The separator is the literal character just before each number's SEQ field, so the numbers are
/// found by one pass over the document's fields and that character is replaced; the equations themselves are not
/// visited. The full path (WordNativeNumberingAdoptionPlan) captured, planned and rewrote every equation through the
/// equation object model: 54-69 s for 200 equations (2026-12-10).
/// Taken only when it provably covers every number: Word (not WPS), no tracked changes, every SEQ field of the
/// equation series inside an equation (no table label, no caption), as many '#' in the document's text as there are
/// such fields (no typed label waiting to be adopted), every one at the current level with a known separator.
/// </summary>
internal static class WordOmmlNumberFormatInPlace
{
    internal sealed class Plan : IDisposable
    {
        /// <summary>Each SEQ whose separator changes (its position is read when applying: other numbering written
        /// in the same change may move it), the separator before it and the new one.</summary>
        internal List<(Field Sequence, string Expected, string Text)> Edits { get; } = new();
        internal int Count { get; set; }
        internal bool HasReferences { get; set; }
        public void Dispose()
        {
            foreach (var edit in Edits) Release(edit.Sequence);
            Edits.Clear();
        }
    }

    internal static Plan? Prepare(Document document, EquationNumberFormat target)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (OfficeHostEnvironment.IsWps || WordNumberingFieldCollection.HasRevisions(document)) return null;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        // The series is the one the equations' own numbers count (公式 / Equation / another caption label); a SEQ of that
        // series outside an equation (a table label, a caption) leaves the change to the full path.
        var inEquations = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var outside = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var level = target.UsesHeading ? target.HeadingLevel : 0;
        var separator = level > 0 ? target.Separator : string.Empty;
        var plan = new Plan();
        Plan? Fail(string why) { plan.Dispose(); return Refuse(why); }
        var sequences = 0;
        WordNumberingFieldCollection? fields = null;
        Range? content = null;
        try
        {
            fields = WordNumberingFieldCollection.Capture(document);
            for (var index = 1; index <= fields.Count; index++)
            {
                using var entry = fields.TakeEntry(index);
                if (entry.Type is WdFieldType.wdFieldRef or WdFieldType.wdFieldGoToButton)
                {
                    plan.HasReferences = true;
                    continue;
                }
                if (entry.Type != WdFieldType.wdFieldSequence) continue;
                sequences++;
                var match = Regex.Match(entry.Instruction, "^\\s*SEQ\\s+(?:\"(?<q>[^\"]+)\"|(?<u>[^\\s\\\\]+))(?<rest>.*)$",
                    RegexOptions.IgnoreCase | RegexOptions.Singleline);
                if (!match.Success) continue;
                var name = match.Groups["q"].Success ? match.Groups["q"].Value : match.Groups["u"].Value;
                // VisualTeX's and MathType's own series are not Word equation numbers
                if (name.StartsWith("VisualTeX", StringComparison.OrdinalIgnoreCase)
                    || name.StartsWith("MT", StringComparison.Ordinal)) continue;
                OMaths? maths = null;
                try
                {
                    maths = entry.Code.OMaths;
                    if (maths.Count == 0) { outside.Add(name); continue; }
                }
                finally { Release(maths); }
                inEquations.Add(name);
                var rest = match.Groups["rest"].Value;
                // a hidden SEQ (\h) shows nothing and carries no separator
                if (Regex.IsMatch(rest, @"\\h(\s|$)", RegexOptions.IgnoreCase)) return Fail("hidden equation SEQ");
                var levelMatch = Regex.Match(rest, @"\\s\s+(\d)", RegexOptions.IgnoreCase);
                var current = levelMatch.Success ? int.Parse(levelMatch.Groups[1].Value) : 0;
                if (current != level) return Fail($"number at level {current}, target {level}");
                plan.Count++;
                if (level == 0) continue;
                var begin = entry.Code.Start - 1;
                var before = ReadText(document, begin - separator.Length, begin);
                if (string.Equals(before, separator, StringComparison.Ordinal)) continue;
                var old = ReadText(document, begin - 1, begin);
                if (old is not ("." or "-")) return Fail($"separator '{old}'");
                plan.Edits.Add((entry.TakeField(), old, separator));
            }
            if (inEquations.Overlaps(outside)) return Fail("the equation series also numbers text outside equations");
            content = document.Content;
            var hashes = (content.Text ?? string.Empty).Count(character => character == '#');
            if (hashes != plan.Count) return Fail($"{hashes} '#' for {plan.Count} numbers ({sequences} SEQ fields, {fields.Count} fields)");
            WordDoubleClickHook.TraceMessage($"[omml-in-place] numbers={plan.Count} edits={plan.Edits.Count} {clock.ElapsedMilliseconds} ms");
            return plan;
        }
        catch (COMException error)
        {
            return Fail("COM error " + error.Message);
        }
        finally
        {
            Release(content);
            fields?.Dispose();
        }
    }

    private static Plan? Refuse(string why)
    {
        WordDoubleClickHook.TraceMessage($"[omml-in-place] {why}: full path");
        return null;
    }

    /// <summary>Inside the undo record: each separator replaced, from the end of the document to its start.</summary>
    internal static int Apply(Document document, Plan plan)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var live = plan.Edits.Select(edit =>
        {
            Range? code = null;
            try { code = edit.Sequence.Code; return (Start: code.Start - 1 - edit.Expected.Length, edit.Expected, edit.Text); }
            finally { Release(code); }
        }).ToArray();
        foreach (var edit in live.OrderByDescending(item => item.Start))
        {
            Range? range = null;
            try
            {
                range = document.Range(edit.Start, edit.Start + edit.Expected.Length);
                if (!string.Equals(range.Text ?? string.Empty, edit.Expected, StringComparison.Ordinal))
                    throw new InvalidDataException("An equation number changed before its new separator was written.");
                range.Text = edit.Text;
                if (!string.Equals(range.Text ?? string.Empty, edit.Text, StringComparison.Ordinal))
                    throw new InvalidDataException("Word did not keep an equation number's new separator.");
            }
            finally { Release(range); }
        }
        WordDoubleClickHook.TraceMessage($"[omml-in-place] applied {plan.Edits.Count} {clock.ElapsedMilliseconds} ms");
        return plan.Count;
    }

    private static string ReadText(Document document, int start, int end)
    {
        if (end <= start) return string.Empty;
        Range? range = null;
        try
        {
            range = document.Range(start, end);
            return range.Text ?? string.Empty;
        }
        finally { Release(range); }
    }

    private static void Release(object? value)
    {
        if (value is not null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
    }
}
