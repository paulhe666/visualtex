using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using VisualTeX.WindowsOffice.Contracts;
using VisualTeX.WindowsOffice.VstoShared;
using Range = Microsoft.Office.Interop.Word.Range;

namespace VisualTeX.WordVsto;

/// <summary>
/// A number format change of Word's own numbered equations that changes the heading level (continuous (1) to by
/// chapter (1-1), chapter to section, and back). Each number's argument of #(...) - an optional chapter part (a
/// STYLEREF field or literal text), the separator and the SEQ field - is replaced by a number prepared once per kind
/// in a hidden document, as the full path (WordNativeNumberingAdoptionPlan) does, but the numbers are found by one
/// pass over the document's fields instead of the equation object model, and their values are written as Word
/// would compute them instead of one field update per number; three numbers are then evaluated by Word and must
/// keep their values, or every number is evaluated. The full path took about 54 s for 200 equations (2026-12-10).
/// Taken under the same conditions as WordOmmlNumberFormatInPlace (Word, no tracked changes, every SEQ of the series
/// in an equation, one '#' per number); a number whose argument holds anything else leaves it to the full path.
/// </summary>
internal static class WordOmmlNumberLevelInPlace
{
    private sealed class Number
    {
        internal int ContentStart;
        internal int ContentEnd;
        internal int SequenceBegin;
        internal int OrdinalStart;
        internal int Delta;
        // The number's SEQ field (its position is read again when applying: other numbering written in the same
        // change may move it) and the length of the argument before it (the chapter part and separator).
        internal Field? Sequence;
        internal int OffsetBefore;
        internal string Series = string.Empty;
        internal int Ordinal;
        internal string ChapterText = string.Empty;
        internal string Key = string.Empty;
        internal readonly List<(string Name, int Kind, int Start, int End)> Bookmarks = new();
    }

    internal sealed class Plan : IDisposable
    {
        internal readonly List<object> Numbers = new();
        internal readonly Dictionary<string, Range> Prepared = new(StringComparer.Ordinal);
        internal Document? Staging;
        internal bool HasReferences;
        internal int Count => Numbers.Count;

        public void Dispose()
        {
            foreach (var number in Numbers.Cast<Number>()) { Release(number.Sequence); number.Sequence = null; }
            foreach (var range in Prepared.Values) Release(range);
            Prepared.Clear();
            if (Staging is not null)
            {
                try { Staging.Close(WdSaveOptions.wdDoNotSaveChanges); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
                Release(Staging);
                Staging = null;
            }
        }
    }

    private static readonly Regex SequencePattern = new(
        "^\\s*SEQ\\s+(?:\"(?<q>[^\"]+)\"|(?<u>[^\\s\\\\]+))(?<rest>.*)$", RegexOptions.IgnoreCase | RegexOptions.Singleline);

    /// <summary>Outside the undo record. Null: the full path.</summary>
    internal static Plan? Prepare(Document document, EquationNumberFormat target)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (OfficeHostEnvironment.IsWps || WordNumberingFieldCollection.HasRevisions(document)) return null;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var level = target.UsesHeading ? target.HeadingLevel : 0;
        var numbers = new List<Number>();
        var styleRefs = new List<(int Begin, int End)>();
        var inEquations = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var outside = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var plan = new Plan();
        var ok = false;
        WordNumberingFieldCollection? fields = null;
        Range? content = null;
        Bookmarks? documentBookmarks = null;
        var showHidden = true;
        try
        {
            fields = WordNumberingFieldCollection.Capture(document);
            for (var index = 1; index <= fields.Count; index++)
            {
                using var entry = fields.TakeEntry(index);
                if (entry.Type is WdFieldType.wdFieldRef or WdFieldType.wdFieldGoToButton) { plan.HasReferences = true; continue; }
                if (entry.Type == WdFieldType.wdFieldStyleRef)
                {
                    if (!InEquation(entry.Code)) continue;
                    if (!TryFieldEnd(document, entry.Field, entry.Code, out _, out var styleRefEnd)) return Refuse("STYLEREF end not read");
                    styleRefs.Add((entry.Code.Start - 1, styleRefEnd));
                    continue;
                }
                if (entry.Type != WdFieldType.wdFieldSequence) continue;
                var match = SequencePattern.Match(entry.Instruction);
                if (!match.Success) continue;
                var name = match.Groups["q"].Success ? match.Groups["q"].Value : match.Groups["u"].Value;
                if (name.StartsWith("VisualTeX", StringComparison.OrdinalIgnoreCase) || name.StartsWith("MT", StringComparison.Ordinal)) continue;
                if (!InEquation(entry.Code)) { outside.Add(name); continue; }
                inEquations.Add(name);
                if (Regex.IsMatch(match.Groups["rest"].Value, @"\\h(\s|$)", RegexOptions.IgnoreCase)) return Refuse("hidden equation SEQ");
                if (!TryFieldEnd(document, entry.Field, entry.Code, out var ordinalStart, out var end)) return Refuse("SEQ end not read");
                numbers.Add(new Number { SequenceBegin = entry.Code.Start - 1, OrdinalStart = ordinalStart, ContentEnd = end, Series = name, Sequence = entry.TakeField() });
            }
            if (numbers.Count == 0) return Refuse("no numbered equation");
            if (inEquations.Overlaps(outside)) return Refuse("the equation series also numbers text outside equations");
            content = document.Content;
            var hashes = (content.Text ?? string.Empty).Count(character => character == '#');
            if (hashes != numbers.Count) return Refuse($"{hashes} '#' for {numbers.Count} numbers");

            // Each number's argument starts right after the equation's '#': at its STYLEREF, its literal chapter text or
            // its SEQ. Between the STYLEREF and the SEQ only the separator is allowed.
            foreach (var number in numbers)
            {
                var styleRef = styleRefs.LastOrDefault(item => item.End <= number.SequenceBegin && item.Begin > number.SequenceBegin - 64);
                int start;
                if (styleRef.End > 0)
                {
                    var between = ReadText(document, styleRef.End, number.SequenceBegin);
                    if (between.Length != number.SequenceBegin - styleRef.End || between.Length > 3) return Refuse("text between STYLEREF and SEQ");
                    start = styleRef.Begin;
                }
                else
                {
                    // literal chapter text and separator (or nothing): the characters back to the '#'
                    start = -1;
                    for (var back = 1; back <= 24 && number.SequenceBegin - back >= 0; back++)
                    {
                        var text = ReadText(document, number.SequenceBegin - back, number.SequenceBegin);
                        if (text.Length != back) return Refuse("hidden text before an equation number");
                        // '#', then the bracket's own (invisible) start mark, then the argument
                        if (text[0] == '#') { start = number.SequenceBegin - back + 2; break; }
                    }
                    if (start < 0) return Refuse("no '#' before an equation number");
                }
                if (start > number.SequenceBegin || ReadText(document, start - 2, start - 1) != "#")
                    return Refuse("an equation number not right after its '#'");
                number.ContentStart = start;
                number.OffsetBefore = number.SequenceBegin - start;
            }
            // The first number's argument as the equation object model gives it must be the one found here.
            {
                Range? code = null; Paragraphs? paragraphs = null; Paragraph? paragraph = null; Range? paragraphRange = null;
                OMaths? maths = null; OMath? math = null; Range? exact = null; Range? argument = null;
                try
                {
                    code = document.Range(numbers[0].SequenceBegin + 1, numbers[0].SequenceBegin + 2);
                    paragraphs = code.Paragraphs;
                    paragraph = paragraphs[1];
                    paragraphRange = paragraph.Range;
                    maths = paragraphRange.OMaths;
                    for (var index = 1; index <= maths.Count && argument is null; index++)
                    {
                        Release(exact); Release(math);
                        math = maths[index];
                        exact = math.Range;
                        if (exact.Start <= numbers[0].SequenceBegin && exact.End >= numbers[0].ContentEnd)
                            argument = WordNativeOmmlNumbering.TryResolveNumberContentRange(math, exact);
                    }
                    if (argument is null) return Refuse("the first number's equation not found");
                    if (argument.Start != numbers[0].ContentStart || argument.End != numbers[0].ContentEnd)
                        return Refuse($"argument {numbers[0].ContentStart}-{numbers[0].ContentEnd}, equation model {argument.Start}-{argument.End}");
                }
                finally
                {
                    Release(argument); Release(exact); Release(math); Release(maths);
                    Release(paragraphRange); Release(paragraph); Release(paragraphs); Release(code);
                }
            }

            // Bookmarks on a number (a reference's target) are put back where they were: on the whole number, on the
            // ordinal (the SEQ result) or on the chapter part.
            documentBookmarks = document.Bookmarks;
            showHidden = documentBookmarks.ShowHidden;
            if (!showHidden) documentBookmarks.ShowHidden = true;
            foreach (var number in numbers)
            {
                Range? range = null;
                Bookmarks? local = null;
                try
                {
                    range = document.Range(number.ContentStart, number.ContentEnd);
                    local = range.Bookmarks;
                    for (var index = 1; index <= local.Count; index++)
                    {
                        Bookmark? bookmark = null;
                        Range? marked = null;
                        try
                        {
                            bookmark = local[index];
                            marked = bookmark.Range;
                            if (marked.Start == number.ContentStart && marked.End == number.ContentEnd)
                                number.Bookmarks.Add((bookmark.Name, 0, 0, 0));
                            else if (marked.Start >= number.OrdinalStart && marked.End < number.ContentEnd)
                                number.Bookmarks.Add((bookmark.Name, 1, marked.Start - number.OrdinalStart, marked.End - number.OrdinalStart));
                            else if (marked.End <= number.SequenceBegin)
                                number.Bookmarks.Add((bookmark.Name, 2, marked.Start - number.ContentStart, marked.End - number.ContentStart));
                            else
                                return Refuse("a bookmark crosses an equation number's parts");
                        }
                        finally { Release(marked); Release(bookmark); }
                    }
                }
                finally { Release(local); Release(range); }
            }

            // Values and kinds, as WordNativeNumberingAdoptionPlan.PlanFormat counts them.
            var scopes = level > 0
                ? WordEquationHeadings.CaptureHeadingScopesAtPositions(document, target.Id, numbers.Select(item => item.SequenceBegin))
                : new Dictionary<int, ResolvedEquationHeadingScope>();
            var counters = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var automatic = new Dictionary<int, bool>();
            var kinds = new Dictionary<string, (string Series, string? LiteralPrefix, int? Restart)>(StringComparer.Ordinal);
            foreach (var number in numbers)
            {
                scopes.TryGetValue(number.SequenceBegin, out var scope);
                var scopeStart = scope?.ScopeStart ?? int.MinValue;
                var isAutomatic = false;
                if (level > 0 && scope is not null && scopeStart != int.MinValue)
                {
                    if (!automatic.TryGetValue(scopeStart, out isAutomatic))
                        automatic[scopeStart] = isAutomatic = IsAutomaticHeading(document, scopeStart);
                }
                number.ChapterText = level == 0 ? string.Empty : scope?.NumberText ?? "0";
                var key = number.Series + "|" + (level == 0 ? "continuous" : scopeStart.ToString(CultureInfo.InvariantCulture));
                counters.TryGetValue(key, out var preceding);
                number.Ordinal = preceding + 1;
                counters[key] = number.Ordinal;
                var literalPrefix = level > 0 && !isAutomatic ? number.ChapterText : null;
                int? restart = preceding == 0 ? 1 : null;
                number.Key = string.Join("|", number.Series.Length.ToString(CultureInfo.InvariantCulture), number.Series,
                    literalPrefix is null ? "auto" : literalPrefix.Length + ":" + literalPrefix, restart?.ToString(CultureInfo.InvariantCulture) ?? "-");
                if (!kinds.ContainsKey(number.Key)) kinds[number.Key] = (number.Series, literalPrefix, restart);
            }

            // One prepared number per kind (the separator and level are the target's).
            plan.Staging = document.Application.Documents.Add(Visible: false);
            plan.Staging.TrackRevisions = false;
            const string semantic =
                "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>";
            var keys = kinds.Keys.ToArray();
            Range? staged = null;
            try
            {
                staged = plan.Staging.Content;
                staged.Text = string.Concat(Enumerable.Repeat("\uE102\r", keys.Length));
            }
            finally { Release(staged); }
            for (var index = keys.Length - 1; index >= 0; index--)
            {
                Range? slot = null; Range? inserted = null; OMaths? maths = null; OMath? math = null; Range? exact = null;
                try
                {
                    slot = plan.Staging.Range(index * 2, index * 2 + 1);
                    if (slot.Text != "\uE102") throw new InvalidDataException("A prepared equation-number slot lost its boundary.");
                    var kind = kinds[keys[index]];
                    var omml = WordOmmlEquationNumbers.BuildWordNativeNumberedOmml(semantic, kind.Series, numberBookmarkName: null,
                        level, level > 0 ? target.Separator : string.Empty, "1", kind.LiteralPrefix, kind.Restart);
                    inserted = WordOmmlInsertion.ReplaceWithPreparedOmmlDirect(plan.Staging, slot, omml, display: true,
                        mathFontName: plan.Staging.OMathFontName);
                    maths = inserted.OMaths;
                    if (maths.Count != 1) throw new InvalidDataException("A prepared equation number did not make one equation.");
                    math = maths[1];
                    exact = math.Range;
                    plan.Prepared[keys[index]] = WordNativeOmmlNumbering.ResolveNumberContentRange(exact);
                }
                finally { Release(exact); Release(math); Release(maths); Release(inserted); Release(slot); }
            }
            document.Activate();
            plan.Numbers.AddRange(numbers);
            WordDoubleClickHook.TraceMessage($"[omml-level] numbers={numbers.Count} kinds={keys.Length} level={level} {clock.ElapsedMilliseconds} ms");
            ok = true;
            return plan;
        }
        catch (COMException error)
        {
            return Refuse("COM error " + error.Message);
        }
        finally
        {
            if (documentBookmarks is not null && !showHidden)
            {
                try { documentBookmarks.ShowHidden = false; } catch (COMException ignored) { IgnoredErrors.Ignore(ignored); }
            }
            Release(documentBookmarks);
            Release(content);
            fields?.Dispose();
            if (!ok)
            {
                plan.Dispose();
                foreach (var number in numbers) { Release(number.Sequence); number.Sequence = null; }
            }
        }
    }

    /// <summary>
    /// Inside the undo record: every number replaced from the end of the document to its start, its values written
    /// and its bookmarks put back; then three numbers evaluated by Word must keep their values (else every number is).
    /// </summary>
    internal static int Apply(Document document, Plan plan)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var numbers = plan.Numbers.Cast<Number>().ToArray();
        // where each number is now
        foreach (var number in numbers)
        {
            Range? code = null; Range? result = null;
            try
            {
                code = number.Sequence!.Code;
                result = number.Sequence.Result;
                if (result.Start != code.End + 1) throw new InvalidDataException("An equation number changed before its new format was written.");
                number.SequenceBegin = code.Start - 1;
                number.ContentStart = number.SequenceBegin - number.OffsetBefore;
                number.ContentEnd = result.End + 1;
            }
            finally { Release(result); Release(code); }
            if (ReadText(document, number.ContentStart - 2, number.ContentStart - 1) != "#")
                throw new InvalidDataException("An equation number moved away from its '#' before its new format was written.");
        }
        numbers = numbers.OrderBy(number => number.ContentStart).ToArray();
        Bookmarks? bookmarks = null;
        try
        {
            bookmarks = document.Bookmarks;
            for (var index = numbers.Length - 1; index >= 0; index--)
            {
                var number = numbers[index];
                foreach (var mark in number.Bookmarks)
                {
                    Bookmark? bookmark = null;
                    try { bookmark = bookmarks[mark.Name]; bookmark.Delete(); }
                    finally { Release(bookmark); }
                }
                var prepared = plan.Prepared[number.Key];
                var length = prepared.End - prepared.Start;
                Range? target = null;
                try
                {
                    target = document.Range(number.ContentStart, number.ContentEnd);
                    target.FormattedText = prepared.FormattedText;
                }
                finally { Release(target); }
                // (the replaced SEQ is gone)
                Release(number.Sequence);
                number.Sequence = null;
                var end = number.ContentStart + length;
                number.Delta = end - number.ContentEnd;
                number.ContentEnd = end;
                var (ordinalStart, ordinalEnd, sequenceBegin) = WriteValues(document, number, end);
                foreach (var mark in number.Bookmarks)
                {
                    Range? place = null; Bookmark? added = null;
                    try
                    {
                        var ordinalLength = ordinalEnd - ordinalStart;
                        var chapterLength = sequenceBegin - number.ContentStart;
                        place = mark.Kind switch
                        {
                            0 => document.Range(number.ContentStart, end),
                            1 => document.Range(ordinalStart + Math.Min(mark.Start, ordinalLength), ordinalStart + Math.Min(mark.End, ordinalLength)),
                            _ => document.Range(number.ContentStart + Math.Min(mark.Start, chapterLength), number.ContentStart + Math.Min(mark.End, chapterLength)),
                        };
                        added = bookmarks.Add(mark.Name, place);
                    }
                    finally { Release(added); Release(place); }
                }
                if ((numbers.Length - index) % 50 == 0)
                    WordDoubleClickHook.TraceMessage($"[omml-level] written {numbers.Length - index}/{numbers.Length} {clock.ElapsedMilliseconds} ms");
            }
        }
        finally { Release(bookmarks); }

        var checks = new[] { 0, numbers.Length / 2, numbers.Length - 1 }.Distinct();
        var exact = checks.All(index => EvaluatesUnchanged(document, numbers, index));
        if (!exact)
        {
            WordDoubleClickHook.TraceMessage("[omml-level] written values differ from Word's: every number evaluated");
            foreach (var index in Enumerable.Range(0, numbers.Length)) _ = EvaluatesUnchanged(document, numbers, index);
        }
        WordDoubleClickHook.TraceMessage($"[omml-level] applied {numbers.Length} exact={exact} {clock.ElapsedMilliseconds} ms");
        return numbers.Length;
    }

    // The new argument's SEQ shows the number's ordinal and its STYLEREF the chapter, as Word computes them. Returns
    // the ordinal's range and where the SEQ field begins.
    private static (int OrdinalStart, int OrdinalEnd, int SequenceBegin) WriteValues(Document document, Number number, int end)
    {
        Range? argument = null; Fields? fields = null;
        var found = (OrdinalStart: -1, OrdinalEnd: -1, SequenceBegin: -1);
        try
        {
            argument = document.Range(number.ContentStart, end);
            fields = argument.Fields;
            for (var index = 1; index <= fields.Count; index++)
            {
                Field? field = null; Range? result = null;
                try
                {
                    field = fields[index];
                    result = field.Result;
                    var value = field.Type == WdFieldType.wdFieldSequence
                        ? number.Ordinal.ToString(CultureInfo.InvariantCulture)
                        : field.Type == WdFieldType.wdFieldStyleRef ? number.ChapterText : null;
                    if (value is null) throw new InvalidDataException("A prepared equation number holds an unexpected field.");
                    if (!string.Equals(result.Text, value, StringComparison.Ordinal)) result.Text = value;
                    if (field.Type == WdFieldType.wdFieldSequence)
                    {
                        Range? code = null;
                        try { code = field.Code; found = (result.Start, result.End, code.Start - 1); }
                        finally { Release(code); }
                    }
                }
                finally { Release(result); Release(field); }
            }
            if (found.SequenceBegin < 0) throw new InvalidDataException("A written equation number has no SEQ field.");
            return found;
        }
        finally { Release(fields); Release(argument); }
    }

    // One number evaluated by Word (STYLEREF, then SEQ); true when it kept the values written.
    private static bool EvaluatesUnchanged(Document document, Number[] numbers, int index)
    {
        var number = numbers[index];
        var prepared = number;
        Range? argument = null; Fields? fields = null;
        try
        {
            // the argument as replaced, moved by the replacements of the numbers before it
            var shift = numbers.Take(index).Sum(item => item.Delta);
            argument = document.Range(prepared.ContentStart + shift, prepared.ContentEnd + shift);
            fields = argument.Fields;
            var unchanged = true;
            for (var position = 1; position <= fields.Count; position++)
            {
                Field? field = null; Range? result = null;
                try
                {
                    field = fields[position];
                    if (field.Type is not (WdFieldType.wdFieldSequence or WdFieldType.wdFieldStyleRef)) continue;
                    result = field.Result;
                    var before = result.Text;
                    field.Update();
                    Release(result);
                    result = field.Result;
                    if (!string.Equals(before, result.Text, StringComparison.Ordinal)) unchanged = false;
                    if (field.Type == WdFieldType.wdFieldSequence) break;
                }
                finally { Release(result); Release(field); }
            }
            return unchanged;
        }
        finally { Release(fields); Release(argument); }
    }

    private static bool InEquation(Range code)
    {
        OMaths? maths = null;
        try { maths = code.OMaths; return maths.Count > 0; }
        finally { Release(maths); }
    }

    // A field's end (exclusive) for a field with a separator and a result: the end mark follows the result.
    private static bool TryFieldEnd(Document document, Field field, Range code, out int resultStart, out int end)
    {
        end = 0;
        resultStart = 0;
        Range? result = null;
        try
        {
            result = field.Result;
            if (result.Start != code.End + 1 || result.End <= result.Start) return false;
            resultStart = result.Start;
            end = result.End + 1;
            return end <= document.Content.End;
        }
        finally { Release(result); }
    }

    private static bool IsAutomaticHeading(Document document, int position)
    {
        Range? range = null; ListFormat? list = null;
        try { range = document.Range(position, position); list = range.ListFormat; return !string.IsNullOrWhiteSpace(list.ListString); }
        finally { Release(list); Release(range); }
    }

    private static Plan? Refuse(string why)
    {
        WordDoubleClickHook.TraceMessage($"[omml-level] {why}: full path");
        return null;
    }

    private static string ReadText(Document document, int start, int end)
    {
        if (end <= start) return string.Empty;
        Range? range = null;
        try { range = document.Range(start, end); return range.Text ?? string.Empty; }
        finally { Release(range); }
    }

    private static void Release(object? value)
    {
        if (value is not null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
    }
}
