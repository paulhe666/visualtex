using System.Globalization;
using System.Text;
using VisualTeX.WindowsOffice.VstoShared;

namespace VisualTeX.WordVsto;

/// <summary>
/// MathType's equation number format, read and written as MathType 6.9 / 7.9 do (WordCmds: MTEqnNumFormat,
/// MTEqnNumFormatDlg). The document keeps it in the custom document property MTEquationNumber2: a pattern in
/// which #C, #S and #E followed by 1, I, i, A or a are the chapter, section and equation numbers and every other
/// character is literal, e.g. "(#C1-#E1)" -> (1-1), "（#C1.#S1-#E1）" -> （1.1-1）.
///
/// Parse follows MTEqnNumFormat.InsertEquationNumber character for character (a '#' that starts no token is
/// literal text); MathTypeDialogShows follows MTEqnNumFormatDlg (UserForm_Initialize -> InitFormatSettings,
/// UpdatePreview -> GetFormat), the form's controls starting unticked with an empty separator as measured. Both
/// were checked against MathType 6.9 itself on 30 formats (Insert Equation Number output, dialog screenshots).
/// </summary>
internal sealed class EquationNumberPattern
{
    internal const string DocumentPropertyName = "MTEquationNumber2";
    internal const string CustomDocumentPropertyName = "MTCustomEquationNumber";
    // MTLib.WriteDocPropString splits longer text over "name 1", "name 2", ...; VisualTeX keeps one property.
    internal const int MaxLength = 255;

    private const string Parts = "CSE";
    private const string Styles = "1IiAa";
    private const string DialogEnclosureStarts = "([{<";
    private const string DialogEnclosureEnds = ")]}>";

    internal readonly struct Segment
    {
        private Segment(string text, char part, char style)
        {
            Text = text;
            Part = part;
            Style = style;
        }

        /// <summary>Literal text, or empty for a number.</summary>
        internal string Text { get; }
        /// <summary>'C', 'S' or 'E' for a number; '\0' for literal text.</summary>
        internal char Part { get; }
        /// <summary>'1', 'I', 'i', 'A' or 'a' for a number.</summary>
        internal char Style { get; }
        internal bool IsNumber => Part != '\0';

        internal static Segment Literal(string text) => new(text, '\0', '\0');
        internal static Segment Number(char part, char style) => new(string.Empty, part, style);
    }

    private EquationNumberPattern(string text, IReadOnlyList<Segment> segments)
    {
        Text = text;
        Segments = segments;
    }

    internal string Text { get; }
    internal IReadOnlyList<Segment> Segments { get; }

    internal bool Has(char part) => Segments.Any(segment => segment.Part == part);

    /// <summary>VisualTeX's heading scope: 2 with a section number, 1 with a chapter number, else 0.</summary>
    internal int HeadingLevel => Has('S') ? 2 : Has('C') ? 1 : 0;

    /// <summary>The literal text before the first number and after the last (a reference's brackets).</summary>
    internal string Opening => Segments.Count > 0 && !Segments[0].IsNumber ? Segments[0].Text : string.Empty;
    internal string Closing => Segments.Count > 1 && !Segments[Segments.Count - 1].IsNumber
        ? Segments[Segments.Count - 1].Text
        : string.Empty;

    internal static EquationNumberPattern Parse(string? text)
    {
        var format = text ?? string.Empty;
        var segments = new List<Segment>();
        var literal = new StringBuilder();
        var position = 0;
        while (position < format.Length)
        {
            var character = format[position];
            if (character == '#'
                && position + 2 < format.Length
                && Parts.IndexOf(format[position + 1]) >= 0
                && Styles.IndexOf(format[position + 2]) >= 0)
            {
                if (literal.Length > 0)
                {
                    segments.Add(Segment.Literal(literal.ToString()));
                    literal.Clear();
                }
                segments.Add(Segment.Number(format[position + 1], format[position + 2]));
                position += 3;
                continue;
            }
            // InsertNumberComponent writes '#' for a '#' that starts no token and goes on after it.
            literal.Append(character);
            position++;
        }
        if (literal.Length > 0) segments.Add(Segment.Literal(literal.ToString()));
        return new EquationNumberPattern(format, segments);
    }

    /// <summary>The Word field format switch MathType writes for a number style (MTEqnNumFormat.InsertComponentField).</summary>
    internal static string MathTypeFormatSwitch(char style) => style switch
    {
        '1' => "Arabic",
        'I' => "Roman",
        'i' => "roman",
        'A' => "Alphabetic",
        'a' => "alphabetic",
        _ => throw new ArgumentOutOfRangeException(nameof(style)),
    };

    internal static string MathTypeSequenceName(char part) => part switch
    {
        'C' => "MTChap",
        'S' => "MTSec",
        'E' => "MTEqn",
        _ => throw new ArgumentOutOfRangeException(nameof(part)),
    };

    /// <summary>
    /// The instruction of MathType's MACROBUTTON MTPlaceRef after the macro name, as Insert Equation Number writes it
    /// (MTEqnNum.InsertEqnNum + MTEqnNumFormat.InsertEquationNumber): the outer MERGEFORMAT switch, the hidden equation
    /// increment, then the format's literal text and one current-value SEQ field per number.
    /// </summary>
    internal IReadOnlyList<(bool IsField, string Value)> MathTypePlaceRefParts()
    {
        var parts = new List<(bool IsField, string Value)>
        {
            (false, " \\* MERGEFORMAT "),
            (true, " SEQ MTEqn \\h \\* MERGEFORMAT "),
        };
        foreach (var segment in Segments)
        {
            parts.Add(segment.IsNumber
                ? (true, $" SEQ {MathTypeSequenceName(segment.Part)} \\c \\* {MathTypeFormatSwitch(segment.Style)} \\* MERGEFORMAT ")
                : (false, segment.Text));
        }
        return parts;
    }

    /// <summary>
    /// A shown number without this format's opening and closing text (（1-1） -> 1-1), and without the round
    /// brackets of a number written in a preset format.
    /// </summary>
    internal string Bare(string? shown)
    {
        var text = (shown ?? string.Empty).Trim();
        if (Opening.Length > 0 && text.StartsWith(Opening, StringComparison.Ordinal)) text = text.Substring(Opening.Length);
        if (Closing.Length > 0 && text.EndsWith(Closing, StringComparison.Ordinal)) text = text.Substring(0, text.Length - Closing.Length);
        return text.Trim().Trim('(', ')').Trim();
    }

    private const string Brackets = "()[]{}<>（）【】〔〕［］｛｝〈〉《》「」『』";

    /// <summary>A number given by name (an agent's request, a target's text) without its brackets, of any kind.</summary>
    internal static string WithoutBrackets(string? text) =>
        (text ?? string.Empty).Trim().Trim(Brackets.ToCharArray()).Trim();

    /// <summary>The number as Word shows it for the given counter values.</summary>
    internal string Format(int chapter, int section, int equation)
    {
        var text = new StringBuilder();
        foreach (var segment in Segments)
        {
            if (!segment.IsNumber)
            {
                text.Append(segment.Text);
                continue;
            }
            var value = segment.Part switch { 'C' => chapter, 'S' => section, _ => equation };
            text.Append(FormatNumber(value, segment.Style));
        }
        return text.ToString();
    }

    internal static string FormatNumber(int value, char style) => style switch
    {
        'I' => Roman(value),
        'i' => Roman(value).ToLowerInvariant(),
        'A' => Alphabetic(value),
        'a' => Alphabetic(value).ToLowerInvariant(),
        _ => value.ToString(CultureInfo.InvariantCulture),
    };

    // Word's \* ROMAN (0 shows as 0, as Word does for an empty counter).
    private static string Roman(int value)
    {
        if (value <= 0) return value.ToString(CultureInfo.InvariantCulture);
        var numerals = new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
            (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") };
        var text = new StringBuilder();
        foreach (var (amount, numeral) in numerals)
            while (value >= amount) { text.Append(numeral); value -= amount; }
        return text.ToString();
    }

    // Word's \* ALPHABETIC: A..Z, then AA, BB, ... (the letter repeated).
    private static string Alphabetic(int value)
    {
        if (value <= 0) return value.ToString(CultureInfo.InvariantCulture);
        var letter = (char)('A' + (value - 1) % 26);
        return new string(letter, (value - 1) / 26 + 1);
    }

    /// <summary>
    /// What MathType's Format Equation Numbers dialog shows for a document holding this format: Simple Format
    /// with the format rebuilt from its boxes, or Advanced Format with the text as it is.
    /// </summary>
    internal static (bool Simple, string Shown) MathTypeDialogShows(string? text)
    {
        var format = text ?? string.Empty;
        var state = new DialogState();
        var simple = InitFormatSettings(format, state);
        return simple ? (true, GetFormat(state)) : (false, format);
    }

    private sealed class DialogState
    {
        internal bool Chapter, Section, Equation, Enclosure, SeparatorOn;
        internal int EnclosureIndex, ChapterStyle, SectionStyle, EquationStyle;
        internal string Separator = string.Empty;
    }

    // MTEqnNumFormatDlg.InitFormatSettings (1-based VBA positions kept as in the source).
    private static bool InitFormatSettings(string format, DialogState state)
    {
        var result = false;
        var pos1 = format.Length > 0 ? DialogEnclosureStarts.IndexOf(format[0]) + 1 : 0;
        if (pos1 == 0)
            state.Enclosure = false;
        else if (format[format.Length - 1] == DialogEnclosureEnds[pos1 - 1])
        {
            state.Enclosure = true;
            state.EnclosureIndex = pos1 - 1;
            pos1 = 1;
        }
        pos1++;
        while (pos1 <= format.Length)
        {
            var pos2 = format.IndexOf('#', pos1 - 1) + 1;
            if (pos2 <= 0)
            {
                if (!state.Enclosure || pos1 < format.Length) result = false;
                return result;
            }
            var token = format.Substring(pos1 - 1, pos2 - pos1);
            if (!state.SeparatorOn && token.Length > 0)
            {
                state.SeparatorOn = true;
                state.Separator = token;
            }
            else if (!string.Equals(state.Separator, token, StringComparison.Ordinal))
                return false;
            pos2++;
            var part = pos2 <= format.Length ? Parts.IndexOf(format[pos2 - 1]) + 1 : 0;
            if (part <= 0) return false;
            pos2++;
            var style = pos2 <= format.Length ? Styles.IndexOf(format[pos2 - 1]) + 1 : 0;
            if (style <= 0) return false;
            switch (part)
            {
                case 1: state.Chapter = true; state.ChapterStyle = style - 1; break;
                case 2: state.Section = true; state.SectionStyle = style - 1; break;
                default: state.Equation = true; state.EquationStyle = style - 1; break;
            }
            result = true;
            pos2++;
            pos1 = pos2;
        }
        return result;
    }

    // MTEqnNumFormatDlg.GetFormat in Simple mode.
    private static string GetFormat(DialogState state)
    {
        var separator = state.SeparatorOn ? state.Separator : string.Empty;
        var format = new StringBuilder();
        if (state.Enclosure) format.Append(DialogEnclosureStarts[state.EnclosureIndex]);
        if (state.Chapter)
        {
            format.Append("#C").Append(Styles[state.ChapterStyle]);
            if (state.Section || state.Equation) format.Append(separator);
        }
        if (state.Section)
        {
            format.Append("#S").Append(Styles[state.SectionStyle]);
            if (state.Equation) format.Append(separator);
        }
        if (state.Equation) format.Append("#E").Append(Styles[state.EquationStyle]);
        if (state.Enclosure) format.Append(DialogEnclosureEnds[state.EnclosureIndex]);
        return format.ToString();
    }

    /// <summary>
    /// Why a format cannot be a document's custom equation number format, or null when it can. MathType users
    /// must see it as it is: the format MathType's dialog would show differently is refused.
    /// </summary>
    internal static string? Problem(string? text)
    {
        var format = text ?? string.Empty;
        if (format.Length == 0)
            return OfficePluginLanguage.Text("编号格式为空。", "The number format is empty.");
        if (format.Length > MaxLength)
            return OfficePluginLanguage.Text("编号格式太长。", "The number format is too long.");
        if (format.Trim().Length != format.Length)
            return OfficePluginLanguage.Text("编号格式不能以空格开头或结尾。", "The number format cannot start or end with a space.");
        foreach (var character in format)
        {
            if (char.IsControl(character))
                return OfficePluginLanguage.Text("编号格式中有控制字符。", "The number format holds a control character.");
            if (character == '\\')
                return OfficePluginLanguage.Text("编号格式不能含 \\。", "The number format cannot contain \\.");
        }
        var pattern = Parse(format);
        if (format.Count(character => character == '#') != pattern.Segments.Count(segment => segment.IsNumber))
            return OfficePluginLanguage.Text(
                "# 只能写成 #C、#S、#E 后接 1、I、i、A 或 a。",
                "# must be #C, #S or #E followed by 1, I, i, A or a.");
        if (!pattern.Has('E'))
            return OfficePluginLanguage.Text("编号格式缺少公式号 #E。", "The number format has no equation number #E.");
        foreach (var part in Parts)
        {
            if (pattern.Segments.Count(segment => segment.Part == part) > 1)
                return OfficePluginLanguage.Text("每种编号只能出现一次。", "Each number can appear only once.");
        }
        // VisualTeX counts a section within its chapter (Heading 1, then Heading 2).
        if (pattern.Has('S') && !pattern.Has('C'))
            return OfficePluginLanguage.Text("节号 #S 需要同时有章号 #C。", "A section number #S needs the chapter number #C.");
        // A number is written closing text first (its closing bracket), then the rest before it.
        if (pattern.Segments[pattern.Segments.Count - 1].IsNumber)
            return OfficePluginLanguage.Text("编号格式需以文字结尾（如右括号）。", "The number format must end with text, such as a closing bracket.");
        var (_, shown) = MathTypeDialogShows(format);
        if (!string.Equals(shown, format, StringComparison.Ordinal))
            return OfficePluginLanguage.Text(
                $"MathType 会把这个格式显示为 {shown}。",
                $"MathType would show this format as {shown}.");
        return null;
    }
}
