using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using VisualTeX.WindowsOffice.Contracts;
using VisualTeX.WindowsOffice.VstoShared;
using Range = Microsoft.Office.Interop.Word.Range;

namespace VisualTeX.WordVsto;

/// <summary>
/// A new equation number format written into the existing MACROBUTTON numbers in place (MathType's MTPlaceRef,
/// VisualTeX's VisualTeXPlaceRef): the literal text between the number fields and the changed \* style switches are
/// replaced inside each number; a MathType number that gains or loses its chapter or section number also gets that
/// nested field inserted (copied from one number prepared in the target format) or deleted. Every number field is
/// then evaluated in one Word pass (by the caller). Rebuilding every number one by one took 55-95 s for 400 MathType
/// numbers and ran out of memory after 331 s for 400 VisualTeX numbers (2026-12-10). Bookmarks on a number (ZEqnNum,
/// VTEqNum_) span the whole MACROBUTTON and keep their place.
/// Prepare reads and checks every number; Apply reads each number's positions again from its live field (other
/// numbering written in the same change may have moved it) and edits it from its end to its start, the numbers from
/// the end of the document to its start. A number this reader does not recognise leaves the family to the rebuild.
/// </summary>
internal static class WordNumberFormatInPlace
{
    internal sealed class Family
    {
        internal Family(string macro, string chapter, string section, string equation, bool mathTypeSwitches)
        {
            Macro = macro;
            _names = new Dictionary<char, string> { ['C'] = chapter, ['S'] = section, ['E'] = equation };
            MathTypeSwitches = mathTypeSwitches;
        }

        private readonly Dictionary<char, string> _names;
        internal string Macro { get; }
        internal bool MathTypeSwitches { get; }
        internal string SequenceName(char part) => _names[part];

        internal char? PartOf(string sequence)
        {
            foreach (var pair in _names)
                if (string.Equals(pair.Value, sequence, StringComparison.OrdinalIgnoreCase)) return pair.Key;
            return null;
        }

        // MathType writes Arabic/Roman/roman/Alphabetic/alphabetic; VisualTeX writes its own fields in capitals
        // (ARABIC), lower case for the lower-case styles. Word takes the case of the switch's first letter.
        internal string StyleSwitch(char style) => MathTypeSwitches
            ? EquationNumberPattern.MathTypeFormatSwitch(style)
            : style switch { 'I' => "ROMAN", 'i' => "roman", 'A' => "ALPHABETIC", 'a' => "alphabetic", _ => "ARABIC" };
    }

    internal static readonly Family MathType = new("MTPlaceRef", "MTChap", "MTSec", "MTEqn", mathTypeSwitches: true);
    internal static readonly Family VisualTeX = new("VisualTeXPlaceRef", "VisualTeXChapter", "VisualTeXSection", "VisualTeXEquation", mathTypeSwitches: false);

    private const string Structural = "\u0001structural";

    private static readonly Regex StyleSwitchPattern = new(
        @"\\\*\s*(?<word>arabic|roman|alphabetic)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex SequencePattern = new(
        @"^\s*SEQ\s+(?<name>\S+)(?<rest>.*)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline);

    internal sealed class Plan : IDisposable
    {
        internal Plan(Family family, EquationNumberPattern target) { Family = family; Target = target; }
        internal Family Family { get; }
        internal EquationNumberPattern Target { get; }
        internal List<Field> Numbers { get; } = new();
        /// <summary>The numbers (indexes into Numbers) whose chapter/section numbers change.</summary>
        internal HashSet<int> Structural { get; } = new();
        internal bool HasStructural => Structural.Count > 0;
        /// <summary>A MathType number in the target format, staged outside the undo record (structural changes).</summary>
        internal MathTypeEquationNumbering.PreparedNumberFormatRewrite? Prototype { get; set; }
        /// <summary>The paragraphs holding the numbers (where a level change may need MathType's heading breaks).</summary>
        internal List<int> ParagraphStarts { get; } = new();
        /// <summary>VisualTeX level changes: the target format and each number's heading number (chapter[.section]).</summary>
        internal EquationNumberFormat? Format { get; set; }
        internal List<string?> NumberTexts { get; } = new();
        internal int EditCount { get; set; }
        internal int Count => Numbers.Count;
        public void Dispose()
        {
            foreach (var field in Numbers) Release(field);
            Numbers.Clear();
            Prototype?.Dispose();
            Prototype = null;
        }
    }

    /// <summary>The plans of both families, read in one pass over the document's fields.</summary>
    internal sealed class Prepared : IDisposable
    {
        /// <summary>Null: MathType numbers that cannot take the format in place (rebuilt instead).</summary>
        internal Plan? MathType { get; set; }
        /// <summary>Null: VisualTeX numbers that cannot take the format in place (rebuilt instead).</summary>
        internal Plan? VisualTeX { get; set; }
        /// <summary>Whether the document holds a REF or GOTOBUTTON field (a reference to refresh).</summary>
        internal bool HasReferences { get; set; }
        public void Dispose()
        {
            MathType?.Dispose(); MathType = null;
            VisualTeX?.Dispose(); VisualTeX = null;
        }
    }

    /// <summary>
    /// Reads every number of both families (outside the undo record) in one pass over the document's fields. A
    /// family's plan is null when its change cannot be made in place: WPS, tracked changes, a number not recognised,
    /// a VisualTeX number whose chapter/section numbers change (rebuilt with its paragraph's heading state). A
    /// family without numbers has an empty plan.
    /// </summary>
    internal static Prepared Prepare(Document document, EquationNumberPattern target, string formatId)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        using var metric = WordOperationMetrics.Measure("Numbering.FormatInPlace.Prepare");
        var prepared = new Prepared { HasReferences = true };
        if (OfficeHostEnvironment.IsWps || WordNumberingFieldCollection.HasRevisions(document)) return prepared;
        var targetParts = target.Segments.Where(segment => segment.IsNumber).ToArray();
        var families = new[] { MathType, VisualTeX };
        var plans = families.Select(family => (Plan?)new Plan(family, target)).ToArray();
        var visible = new int[families.Length];
        var references = false;
        WordNumberingFieldCollection? fields = null;
        try
        {
            fields = WordNumberingFieldCollection.Capture(document);
            for (var index = 1; index <= fields.Count; index++)
            {
                using var entry = fields.TakeEntry(index);
                if (entry.Type is WdFieldType.wdFieldRef or WdFieldType.wdFieldGoToButton)
                {
                    references = true;
                    continue;
                }
                if (entry.Type == WdFieldType.wdFieldSequence)
                {
                    var sequence = SequencePattern.Match(entry.Instruction);
                    if (!sequence.Success
                        || !Regex.IsMatch(sequence.Groups["rest"].Value, @"\\c(\s|$)", RegexOptions.IgnoreCase))
                        continue;
                    for (var family = 0; family < families.Length; family++)
                        if (families[family].PartOf(sequence.Groups["name"].Value) == 'E') visible[family]++;
                    continue;
                }
                if (entry.Type != WdFieldType.wdFieldMacroButton) continue;
                for (var family = 0; family < families.Length; family++)
                {
                    var plan = plans[family];
                    if (!Regex.IsMatch(entry.Instruction, @"^\s*MACROBUTTON\s+" + families[family].Macro + @"\b", RegexOptions.IgnoreCase))
                        continue;
                    if (plan is null) break;
                    var field = entry.TakeField();
                    plan.Numbers.Add(field);
                    var edits = new List<(int Start, int End, string Expected, string Text)>();
                    var reason = TryPlanNumber(document, families[family], field, target, targetParts, edits,
                        allowStructural: true);
                    if (reason == Structural)
                        plan.Structural.Add(plan.Numbers.Count - 1);
                    else if (reason is not null)
                    {
                        WordDoubleClickHook.TraceMessage($"[format-in-place] {families[family].Macro} number {plan.Numbers.Count}: {reason}: rebuild");
                        plan.Dispose();
                        plans[family] = null;
                    }
                    else plan.EditCount += edits.Count;
                    break;
                }
            }
            for (var family = 0; family < families.Length; family++)
            {
                var plan = plans[family];
                if (plan is null) continue;
                // Every visible equation value must belong to one of these numbers (a VisualTeX number in a table
                // cell is a label of its own, written by the rebuild path).
                if (visible[family] != plan.Numbers.Count)
                {
                    WordDoubleClickHook.TraceMessage($"[format-in-place] {families[family].Macro} numbers={plan.Numbers.Count} visible={visible[family]}: rebuild");
                    plan.Dispose();
                    plans[family] = null;
                    continue;
                }
                if (plan.HasStructural)
                {
                    try
                    {
                        if (plan.Family == MathType)
                        {
                            plan.Prototype = MathTypeEquationNumbering.PreparePrototype(
                                document, plan.Numbers[plan.Structural.Min()], target, formatId);
                            foreach (var number in plan.Numbers) plan.ParagraphStarts.Add(ParagraphStart(number));
                        }
                        else
                        {
                            // VisualTeX keeps the chapter (and section) of each formula in hidden state fields of
                            // its paragraph, written from the heading numbers found here
                            plan.Format = EquationNumberFormat.Resolve(formatId);
                            var starts = plan.Numbers.Select(CodeStart).ToArray();
                            var scopes = plan.Format.UsesHeading
                                ? WordEquationHeadings.CaptureHeadingScopesAtPositions(document, formatId, starts)
                                : new Dictionary<int, ResolvedEquationHeadingScope>();
                            foreach (var start in starts)
                                plan.NumberTexts.Add(scopes.TryGetValue(start, out var scope) ? scope.NumberText : null);
                        }
                    }
                    catch (Exception error) when (error is COMException or InvalidDataException or InvalidOperationException)
                    {
                        WordDoubleClickHook.TraceMessage($"[format-in-place] {families[family].Macro} prototype: {error.Message}: rebuild");
                        plan.Dispose();
                        plans[family] = null;
                        continue;
                    }
                }
                WordDoubleClickHook.TraceMessage(
                    $"[format-in-place] {families[family].Macro} prepared numbers={plan.Numbers.Count} edits={plan.EditCount} structural={plan.Structural.Count}");
            }
            prepared.MathType = plans[0];
            prepared.VisualTeX = plans[1];
            prepared.HasReferences = references;
            plans[0] = plans[1] = null;
            return prepared;
        }
        catch (COMException error)
        {
            WordDoubleClickHook.TraceMessage($"[format-in-place] COM error {error.Message}: rebuild");
            return prepared;
        }
        finally
        {
            fields?.Dispose();
            foreach (var plan in plans) plan?.Dispose();
        }
    }

    private static int ParagraphStart(Field number)
    {
        Range? code = null; Paragraphs? paragraphs = null; Paragraph? paragraph = null; Range? range = null;
        try
        {
            code = number.Code; paragraphs = code.Paragraphs; paragraph = paragraphs[1]; range = paragraph.Range;
            return range.Start;
        }
        finally { Release(range); Release(paragraph); Release(paragraphs); Release(code); }
    }

    private sealed class NumberReading
    {
        internal readonly List<(int Begin, int CodeStart, string Instruction)> Spans = new();
        internal readonly List<(char Part, char Style, string Instruction, int CodeStart)> Parts = new();
        internal List<string> Literals = new();
        internal int CodeEnd;
        internal string Order => new(Parts.Select(item => item.Part).ToArray());
    }

    // A number's nested fields read from Word and checked against its own code text. A nested field's start (its
    // begin mark) is exact; its end is not (an empty result, as the hidden increment's, is reported after the end
    // mark), so each literal is placed by the field that follows it (the closing literal by the end of the code).
    private static string? Read(Document document, Family family, Field number, out NumberReading reading)
    {
        reading = new NumberReading();
        Range? code = null;
        Fields? nested = null;
        try
        {
            code = number.Code;
            reading.CodeEnd = code.End;
            if (!TrySplit(family, code.Text ?? string.Empty, out var codeLiterals, out var codeInstructions))
                return "code not read";
            reading.Literals = codeLiterals;
            nested = code.Fields;
            var owners = WordFieldCode.OwnerEntries(nested, code);
            for (var index = 1 + owners; index <= nested.Count; index++)
            {
                Field? child = null;
                Range? childCode = null;
                try
                {
                    child = nested[index];
                    childCode = child.Code;
                    reading.Spans.Add((childCode.Start - 1, childCode.Start, childCode.Text ?? string.Empty));
                }
                finally { Release(childCode); Release(child); }
            }
            var spans = reading.Spans;
            if (spans.Count < 2) return $"{spans.Count} nested fields";
            if (codeInstructions.Count != spans.Count) return $"{spans.Count} nested fields, code shows {codeInstructions.Count}";
            for (var index = 0; index < spans.Count; index++)
                if (!string.Equals(codeInstructions[index].Trim(), spans[index].Instruction.Trim(), StringComparison.Ordinal))
                    return "nested field order differs from the code";
            // The first nested field is the hidden increment; the others are the visible numbers.
            if (!IsSequence(family, spans[0].Instruction, out var hiddenPart, out var hidden, out _) || hiddenPart != 'E' || !hidden)
                return $"first nested field '{spans[0].Instruction}'";
            for (var index = 1; index < spans.Count; index++)
            {
                if (!IsSequence(family, spans[index].Instruction, out var part, out var isHidden, out var style) || isHidden)
                    return $"nested field '{spans[index].Instruction}'";
                reading.Parts.Add((part, style, spans[index].Instruction, spans[index].CodeStart));
            }
            return null;
        }
        finally
        {
            Release(nested);
            Release(code);
        }
    }

    // The edits that turn one number into the target (its literal gaps and number styles), read from Word now. Null
    // when planned; Structural when its numbers differ from the target's in a way the caller may change in place
    // (chapter/section numbers added or removed, in MathType's order C, S, E); else why not.
    private static string? TryPlanNumber(
        Document document,
        Family family,
        Field number,
        EquationNumberPattern target,
        EquationNumberPattern.Segment[] targetParts,
        List<(int Start, int End, string Expected, string Text)> edits,
        bool allowStructural)
    {
        var failure = Read(document, family, number, out var reading);
        if (failure is not null) return failure;
        var spans = reading.Spans;
        var parts = reading.Parts;
        var order = reading.Order;
        var targetOrder = new string(targetParts.Select(item => item.Part).ToArray());
        if (!string.Equals(order, targetOrder, StringComparison.Ordinal))
            return allowStructural && IsCanonical(order) && IsCanonical(targetOrder)
                ? Structural
                : $"numbers {order}, target {targetOrder}";

        // Literal gaps: before the first number, between numbers, after the last (to the end of the code).
        var codeLiterals = reading.Literals;
        var gaps = new List<(int Start, int End)>();
        for (var index = 1; index < spans.Count; index++)
            gaps.Add((spans[index].Begin - codeLiterals[index].Length, spans[index].Begin));
        gaps.Add((reading.CodeEnd - codeLiterals[spans.Count].Length, reading.CodeEnd));
        for (var index = 0; index < gaps.Count; index++)
            if (!string.Equals(ReadText(document, gaps[index].Start, gaps[index].End), codeLiterals[index + 1], StringComparison.Ordinal))
                return $"literal {index} not where the code shows it";
        var targetLiterals = TargetLiterals(target);

        for (var index = 0; index < gaps.Count; index++)
        {
            var (start, end) = gaps[index];
            var current = codeLiterals[index + 1];
            var wanted = targetLiterals[index];
            if (index == gaps.Count - 1)
            {
                // whitespace Word keeps at the end of a MACROBUTTON instruction stays where it is
                var kept = current.Substring(current.TrimEnd().Length);
                wanted += kept;
            }
            if (!string.Equals(current, wanted, StringComparison.Ordinal))
                edits.Add((start, end, current, wanted));
            if (index < parts.Count)
            {
                var (_, style, instruction, codeStart) = parts[index];
                var targetStyle = targetParts[index].Style;
                if (style == targetStyle) continue;
                var match = StyleSwitchPattern.Match(instruction);
                if (!match.Success) return $"no style switch in '{instruction}'";
                var word = match.Groups["word"];
                edits.Add((codeStart + word.Index, codeStart + word.Index + word.Length, word.Value, family.StyleSwitch(targetStyle)));
            }
        }
        return null;
    }

    // C, S and E each at most once, in that order, ending with E.
    private static bool IsCanonical(string order)
    {
        if (order.Length == 0 || order[order.Length - 1] != 'E') return false;
        var position = -1;
        foreach (var part in order)
        {
            var next = "CSE".IndexOf(part);
            if (next <= position) return false;
            position = next;
        }
        return true;
    }

    // The literal text before the first number, between the numbers and after the last, in order.
    private static List<string> TargetLiterals(EquationNumberPattern target)
    {
        var literals = new List<string>();
        var current = new StringBuilder();
        foreach (var segment in target.Segments)
        {
            if (segment.IsNumber)
            {
                literals.Add(current.ToString());
                current.Clear();
            }
            else current.Append(segment.Text);
        }
        literals.Add(current.ToString());
        return literals;
    }

    private static bool IsSequence(Family family, string instruction, out char part, out bool hidden, out char style)
    {
        part = '\0';
        hidden = false;
        style = '1';
        var match = SequencePattern.Match(instruction);
        if (!match.Success) return false;
        var found = family.PartOf(match.Groups["name"].Value);
        if (found is null) return false;
        part = found.Value;
        var rest = match.Groups["rest"].Value;
        hidden = Regex.IsMatch(rest, @"\\h(\s|$)", RegexOptions.IgnoreCase);
        if (!hidden && !Regex.IsMatch(rest, @"\\c(\s|$)", RegexOptions.IgnoreCase)) return false;
        var switchMatch = StyleSwitchPattern.Match(rest);
        if (switchMatch.Success)
        {
            var word = switchMatch.Groups["word"].Value;
            var upper = char.IsUpper(word[0]);
            style = char.ToLowerInvariant(word[0]) switch
            {
                'r' => upper ? 'I' : 'i',
                'a' when word.Length > 1 && char.ToLowerInvariant(word[1]) == 'l' => upper ? 'A' : 'a',
                _ => '1',
            };
        }
        return true;
    }

    /// <summary>
    /// Inside the undo record: each number, from the end of the document to its start, read again from its live
    /// field, its chapter/section numbers added or removed when they change, then its literal text and styles
    /// edited; then every number's code is read again and must show the target. Returns the number of numbers.
    /// </summary>
    internal static int Apply(Document document, Plan plan)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (plan is null) throw new ArgumentNullException(nameof(plan));
        using var metric = WordOperationMetrics.Measure("Numbering.FormatInPlace.Apply");
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var targetParts = plan.Target.Segments.Where(segment => segment.IsNumber).ToArray();
        var order = Enumerable.Range(0, plan.Numbers.Count)
            .Select(index => (Index: index, Start: CodeStart(plan.Numbers[index])))
            .OrderByDescending(item => item.Start)
            .ToArray();
        var fragments = plan.HasStructural && plan.Family == MathType ? PrototypeFragments(plan) : null;
        using var copies = plan.HasStructural && plan.Family == VisualTeX
            ? new WordVisualTeXParagraphNumbering.BodyFieldCopies()
            : null;
        var stages = new long[4];
        var edited = 0;
        try
        {
            foreach (var (index, _) in order)
            {
                var number = plan.Numbers[index];
                if (plan.Structural.Contains(index) && plan.Family == MathType)
                    ChangeNumbers(document, plan.Family, number, targetParts, fragments!);
                else if (plan.Structural.Contains(index))
                {
                    var mark = clock.ElapsedMilliseconds;
                    ChangeNumbersByCopy(document, plan.Family, number, targetParts);
                    stages[0] += clock.ElapsedMilliseconds - mark; mark = clock.ElapsedMilliseconds;
                    SetHiddenLevel(document, number, plan.Format!.UsesHeading ? plan.Format.HeadingLevel : 0);
                    stages[1] += clock.ElapsedMilliseconds - mark; mark = clock.ElapsedMilliseconds;
                    var host = DisplayObject(document, number);
                    stages[2] += clock.ElapsedMilliseconds - mark; mark = clock.ElapsedMilliseconds;
                    try { WordVisualTeXParagraphNumbering.RewriteHeadingStateInPlace(document, host, plan.Format, plan.NumberTexts[index], copies!); }
                    finally { Release(host); }
                    stages[3] += clock.ElapsedMilliseconds - mark;
                }
                var edits = new List<(int Start, int End, string Expected, string Text)>();
                var reason = TryPlanNumber(document, plan.Family, number, plan.Target, targetParts, edits, allowStructural: false);
                if (reason is not null)
                    throw new InvalidDataException($"An equation number changed before its new format was written ({reason}).");
                foreach (var edit in edits.OrderByDescending(item => item.Start))
                {
                    Range? range = null;
                    try
                    {
                        range = document.Range(edit.Start, edit.End);
                        if (!string.Equals(range.Text ?? string.Empty, edit.Expected, StringComparison.Ordinal))
                            throw new InvalidDataException("An equation number changed before its new format was written.");
                        if (edit.Text.Length == 0) range.Delete();
                        else range.Text = edit.Text;
                    }
                    finally { Release(range); }
                }
                edited += edits.Count;
            }
        }
        finally
        {
            if (fragments is not null)
                foreach (var fragment in fragments.Values) Release(fragment);
        }
        var targetLiterals = TargetLiterals(plan.Target);
        foreach (var number in plan.Numbers)
        {
            Range? code = null;
            try
            {
                code = number.Code;
                if (!ShowsTarget(plan.Family, code.Text ?? string.Empty, targetParts, targetLiterals))
                    throw new InvalidDataException("Word did not keep an equation number in its new format.");
            }
            finally { Release(code); }
        }
        if (plan.HasStructural)
        {
            // the numbers' paragraphs as they are now (the edits moved them), for the heading breaks that follow
            plan.ParagraphStarts.Clear();
            foreach (var number in plan.Numbers) plan.ParagraphStarts.Add(ParagraphStart(number));
        }
        WordDoubleClickHook.TraceMessage(
            $"[format-in-place] {plan.Family.Macro} applied numbers={plan.Count} edits={edited} structural={plan.Structural.Count} {clock.ElapsedMilliseconds} ms (numbers {stages[0]}, hidden {stages[1]}, object {stages[2]}, state {stages[3]})");
        return plan.Count;
    }

    private static int CodeStart(Field number)
    {
        Range? code = null;
        try { code = number.Code; return code.Start; }
        finally { Release(code); }
    }

    // The prepared number's nested fields for the chapter, section and equation number, each with the literal text
    // that follows it: what a number that lacks it receives.
    private static Dictionary<char, Range> PrototypeFragments(Plan plan)
    {
        var fragments = new Dictionary<char, Range>();
        Range? staged = null; Fields? fields = null; Field? outer = null;
        try
        {
            staged = plan.Prototype!.ReadStagedFieldRange(0);
            fields = staged.Fields;
            for (var index = 1; index <= fields.Count && outer is null; index++)
            {
                var field = fields[index];
                if (field.Type == WdFieldType.wdFieldMacroButton) outer = field;
                else Release(field);
            }
            if (outer is null) throw new InvalidDataException("The prepared MathType number has no MTPlaceRef.");
            var failure = Read(staged.Document, plan.Family, outer, out var reading);
            if (failure is not null) throw new InvalidDataException("The prepared MathType number is not readable: " + failure);
            for (var index = 0; index < reading.Parts.Count; index++)
            {
                var begin = reading.Spans[index + 1].Begin;
                var end = index + 2 < reading.Spans.Count ? reading.Spans[index + 2].Begin : reading.CodeEnd;
                fragments[reading.Parts[index].Part] = staged.Document.Range(begin, end);
            }
            return fragments;
        }
        catch
        {
            foreach (var fragment in fragments.Values) Release(fragment);
            throw;
        }
        finally { Release(outer); Release(fields); Release(staged); }
    }

    // A number's chapter/section numbers added or removed in place: a nested number field the target lacks is deleted
    // with the literal text after it; one it lacks is inserted, with the prototype's literal after it, before the
    // next number field the target keeps (the equation number at the latest). The literals are set afterwards.
    private static void ChangeNumbers(
        Document document, Family family, Field number, EquationNumberPattern.Segment[] targetParts, Dictionary<char, Range> fragments)
    {
        var targetOrder = new string(targetParts.Select(item => item.Part).ToArray());
        var failure = Read(document, family, number, out var reading);
        if (failure is not null) throw new InvalidDataException("An equation number changed before its new format was written: " + failure);
        // A field the target lacks goes with Word's own Field.Delete (a range delete across field marks inside
        // another field's code is not kept as asked); the text that followed it is set with the literals afterwards.
        for (var index = reading.Parts.Count - 1; index >= 0; index--)
        {
            if (targetOrder.IndexOf(reading.Parts[index].Part) >= 0) continue;
            var nested = NestedField(number, reading.Spans[index + 1].CodeStart);
            try { nested.Delete(); }
            finally { Release(nested); }
        }
        for (var index = targetOrder.Length - 1; index >= 0; index--)
        {
            failure = Read(document, family, number, out reading);
            if (failure is not null) throw new InvalidDataException("A changed equation number is not readable: " + failure);
            var part = targetOrder[index];
            if (reading.Order.IndexOf(part) >= 0) continue;
            var before = -1;
            for (var next = index + 1; next < targetOrder.Length && before < 0; next++)
            {
                var existing = reading.Order.IndexOf(targetOrder[next]);
                if (existing >= 0) before = reading.Spans[existing + 1].Begin;
            }
            if (before < 0) throw new InvalidDataException("An equation number has no equation counter to keep.");
            Range? insertion = null;
            try
            {
                insertion = document.Range(before, before);
                insertion.FormattedText = fragments[part].FormattedText;
            }
            finally { Release(insertion); }
        }
        failure = Read(document, family, number, out reading);
        if (failure is not null || !string.Equals(reading.Order, targetOrder, StringComparison.Ordinal))
            throw new InvalidDataException(
                $"Word did not keep an equation number's new chapter/section numbers ({failure ?? reading.Order}, target {targetOrder}).");
    }

    // A VisualTeX number's chapter/section numbers added or removed in place. A missing one is a copy of the number's
    // own equation field (its formatting kept) renamed to the chapter/section series; its style and the literal
    // text around it are set afterwards.
    private static void ChangeNumbersByCopy(Document document, Family family, Field number, EquationNumberPattern.Segment[] targetParts)
    {
        var targetOrder = new string(targetParts.Select(item => item.Part).ToArray());
        var failure = Read(document, family, number, out var reading);
        if (failure is not null) throw new InvalidDataException("An equation number changed before its new format was written: " + failure);
        for (var index = reading.Parts.Count - 1; index >= 0; index--)
        {
            if (targetOrder.IndexOf(reading.Parts[index].Part) >= 0) continue;
            var nested = NestedField(number, reading.Spans[index + 1].CodeStart);
            try { nested.Delete(); }
            finally { Release(nested); }
        }
        for (var index = targetOrder.Length - 1; index >= 0; index--)
        {
            failure = Read(document, family, number, out reading);
            if (failure is not null) throw new InvalidDataException("A changed equation number is not readable: " + failure);
            var part = targetOrder[index];
            if (reading.Order.IndexOf(part) >= 0) continue;
            var before = -1;
            for (var next = index + 1; next < targetOrder.Length && before < 0; next++)
            {
                var existing = reading.Order.IndexOf(targetOrder[next]);
                if (existing >= 0) before = reading.Spans[existing + 1].Begin;
            }
            var equation = reading.Order.IndexOf('E');
            if (before < 0 || equation < 0) throw new InvalidDataException("An equation number has no equation counter to keep.");
            var source = NestedField(number, reading.Spans[equation + 1].CodeStart);
            Range? sourceCode = null; Range? sourceResult = null; Range? copied = null; Range? insertion = null;
            try
            {
                sourceCode = source.Code;
                sourceResult = source.Result;
                if (sourceResult.Start != sourceCode.End + 1)
                    throw new InvalidDataException("An equation number's counter has no result to copy.");
                copied = document.Range(sourceCode.Start - 1, sourceResult.End + 1);
                insertion = document.Range(before, before);
                insertion.FormattedText = copied.FormattedText;
            }
            finally { Release(insertion); Release(copied); Release(sourceResult); Release(sourceCode); Release(source); }
            // the copy is the field that now begins where the next kept number began: give it the part's series
            var inserted = NestedField(number, before + 1);
            Range? code = null; Range? name = null;
            try
            {
                code = inserted.Code;
                var text = code.Text ?? string.Empty;
                var at = text.IndexOf(family.SequenceName('E'), StringComparison.OrdinalIgnoreCase);
                if (at < 0) throw new InvalidDataException("The copied equation counter has no series name.");
                name = document.Range(code.Start + at, code.Start + at + family.SequenceName('E').Length);
                name.Text = family.SequenceName(part);
            }
            finally { Release(name); Release(code); Release(inserted); }
        }
        failure = Read(document, family, number, out reading);
        if (failure is not null || !string.Equals(reading.Order, targetOrder, StringComparison.Ordinal))
            throw new InvalidDataException(
                $"Word did not keep an equation number's new chapter/section numbers ({failure ?? reading.Order}, target {targetOrder}).");
    }

    // VisualTeX's hidden increment restarts at the heading level of the format (\s level), or never (continuous).
    private static void SetHiddenLevel(Document document, Field number, int level)
    {
        var failure = Read(document, VisualTeX, number, out var reading);
        if (failure is not null) throw new InvalidDataException("A changed equation number is not readable: " + failure);
        var hidden = NestedField(number, reading.Spans[0].CodeStart);
        Range? code = null; Range? edit = null;
        try
        {
            code = hidden.Code;
            var text = code.Text ?? string.Empty;
            var current = Regex.Match(text, @"\\s\s+(\d+)\s*", RegexOptions.IgnoreCase);
            if (level == 0)
            {
                if (!current.Success) return;
                edit = document.Range(code.Start + current.Index, code.Start + current.Index + current.Length);
                // (Range.Delete inside a hidden field's code took 18 ms a number; replacing the text does not)
                edit.Text = string.Empty;
            }
            else if (current.Success)
            {
                var digits = current.Groups[1];
                if (digits.Value == level.ToString(System.Globalization.CultureInfo.InvariantCulture)) return;
                edit = document.Range(code.Start + digits.Index, code.Start + digits.Index + digits.Length);
                edit.Text = level.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            else
            {
                var at = Regex.Match(text, @"\\h(\s|$)", RegexOptions.IgnoreCase);
                if (!at.Success) throw new InvalidDataException("A VisualTeX number's hidden counter has no \\h switch.");
                edit = document.Range(code.Start + at.Index, code.Start + at.Index);
                edit.Text = "\\s " + level.ToString(System.Globalization.CultureInfo.InvariantCulture) + " ";
            }
        }
        finally { Release(edit); Release(code); Release(hidden); }
    }

    // The display formula's OLE object in a VisualTeX number's paragraph: the last one before the number.
    private static Range DisplayObject(Document document, Field number)
    {
        Range? code = null; Paragraphs? paragraphs = null; Paragraph? paragraph = null; Range? paragraphRange = null;
        InlineShapes? shapes = null;
        try
        {
            code = number.Code;
            paragraphs = code.Paragraphs; paragraph = paragraphs[1]; paragraphRange = paragraph.Range;
            shapes = paragraphRange.InlineShapes;
            Range? found = null;
            for (var index = 1; index <= shapes.Count; index++)
            {
                InlineShape? shape = null; Range? range = null;
                try
                {
                    shape = shapes[index]; range = shape.Range;
                    if (range.End <= code.Start) { Release(found); found = range; range = null; }
                }
                finally { Release(range); Release(shape); }
            }
            return found ?? throw new InvalidDataException("A VisualTeX number's paragraph has no formula object before it.");
        }
        finally { Release(shapes); Release(paragraphRange); Release(paragraph); Release(paragraphs); Release(code); }
    }

    // The nested field of a number whose code starts at codeStart.
    private static Field NestedField(Field number, int codeStart)
    {
        Range? code = null; Fields? nested = null;
        try
        {
            code = number.Code;
            nested = code.Fields;
            for (var index = 1; index <= nested.Count; index++)
            {
                var field = nested[index];
                Range? childCode = null;
                try
                {
                    childCode = field.Code;
                    if (childCode.Start == codeStart) { var found = field; field = null!; return found; }
                }
                finally { Release(childCode); if (field is not null) Release(field); }
            }
            throw new InvalidDataException("An equation number's nested field moved.");
        }
        finally { Release(nested); Release(code); }
    }

    // A number's code (nested fields as U+0013 code [U+0014 result] U+0015) split into the literal text around the
    // nested fields and their instructions: literals[0] is the macro's own switches before the first nested field,
    // literals[i] the text after nested field i-1 (the last one runs to the end of the code).
    private static bool TrySplit(Family family, string code, out List<string> literals, out List<string> instructions)
    {
        literals = new List<string>();
        instructions = new List<string>();
        var macro = code.IndexOf(family.Macro, StringComparison.OrdinalIgnoreCase);
        if (macro < 0) return false;
        var text = code.Substring(macro + family.Macro.Length);
        var literal = new StringBuilder();
        for (var index = 0; index < text.Length;)
        {
            if (text[index] != '\u0013') { literal.Append(text[index]); index++; continue; }
            var end = text.IndexOf('\u0015', index + 1);
            if (end < 0) return false;
            var body = text.Substring(index + 1, end - index - 1);
            if (body.IndexOf('\u0013') >= 0) return false;
            var separate = body.IndexOf('\u0014');
            if (separate >= 0) body = body.Substring(0, separate);
            literals.Add(literal.ToString());
            literal.Clear();
            instructions.Add(body);
            index = end + 1;
        }
        literals.Add(literal.ToString());
        return true;
    }

    // The number's code read back as the target's literals and numbers, the hidden increment first.
    private static bool ShowsTarget(Family family, string code, EquationNumberPattern.Segment[] targetParts, List<string> targetLiterals)
    {
        if (!TrySplit(family, code, out var literals, out var instructions)) return false;
        literals[literals.Count - 1] = literals[literals.Count - 1].TrimEnd();
        if (instructions.Count != targetParts.Length + 1) return false;
        if (!IsSequence(family, instructions[0], out var first, out var hidden, out _) || first != 'E' || !hidden) return false;
        for (var index = 0; index < targetParts.Length; index++)
        {
            if (!IsSequence(family, instructions[index + 1], out var part, out var isHidden, out var style)
                || isHidden || part != targetParts[index].Part || style != targetParts[index].Style)
                return false;
        }
        for (var index = 0; index < targetLiterals.Count; index++)
        {
            var wanted = index == targetLiterals.Count - 1 ? targetLiterals[index].TrimEnd() : targetLiterals[index];
            if (!string.Equals(literals[index + 1], wanted, StringComparison.Ordinal)) return false;
        }
        return true;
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
