//! MathType's equation number format (the custom document property
//! MTEquationNumber2), read as MathType 6.9 / 7.9 read it: a pattern in which
//! #C, #S and #E followed by 1, I, i, A or a are the chapter, section and
//! equation numbers and every other character is literal, e.g. "(#C1-#E1)" ->
//! (1-1). The same rules as the Word add-in (VTWordNumberFormat.bas) and the
//! Windows add-in (EquationNumberPattern.cs), which were checked against
//! MathType itself on 30 formats.

/// The custom document property MathType keeps the format in.
pub(crate) const DOCUMENT_PROPERTY: &str = "MTEquationNumber2";
/// Set to "1" by MathType's dialog for a format it shows as Advanced.
pub(crate) const CUSTOM_PROPERTY: &str = "MTCustomEquationNumber";
/// MTLib.WriteDocPropString splits longer text over several properties;
/// VisualTeX keeps one.
const MAX_LENGTH: usize = 255;
const PARTS: &str = "CSE";
const STYLES: &str = "1IiAa";
const DIALOG_ENCLOSURE_STARTS: [char; 4] = ['(', '[', '{', '<'];
const DIALOG_ENCLOSURE_ENDS: [char; 4] = [')', ']', '}', '>'];
/// Where a picture number's current-value SEQ field goes in its label
/// (U+FFFC OBJECT REPLACEMENT CHARACTER, refused in formats).
pub(crate) const NUMBER_SLOT: char = '\u{FFFC}';

/// One piece of a format: literal text, or a number (part C, S or E and its
/// style 1, I, i, A or a).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Segment {
    Text(String),
    Number { part: char, style: char },
}

/// MTEqnNumFormat.InsertEquationNumber: a '#' that starts no token is literal.
pub(crate) fn segments(pattern: &str) -> Vec<Segment> {
    let chars: Vec<char> = pattern.chars().collect();
    let mut result = Vec::new();
    let mut literal = String::new();
    let mut index = 0;
    while index < chars.len() {
        if chars[index] == '#'
            && index + 2 < chars.len()
            && PARTS.contains(chars[index + 1])
            && STYLES.contains(chars[index + 2])
        {
            if !literal.is_empty() {
                result.push(Segment::Text(std::mem::take(&mut literal)));
            }
            result.push(Segment::Number { part: chars[index + 1], style: chars[index + 2] });
            index += 3;
            continue;
        }
        literal.push(chars[index]);
        index += 1;
    }
    if !literal.is_empty() {
        result.push(Segment::Text(literal));
    }
    result
}

fn has(segments: &[Segment], wanted: char) -> bool {
    segments.iter().any(|segment| matches!(segment, Segment::Number { part, .. } if *part == wanted))
}

/// 2 with a section number, 1 with a chapter number, else 0.
pub(crate) fn heading_level(pattern: &str) -> u32 {
    let segments = segments(pattern);
    if has(&segments, 'S') {
        2
    } else if has(&segments, 'C') {
        1
    } else {
        0
    }
}

/// The literal text before the first number and after the last (a
/// reference's brackets).
pub(crate) fn brackets(pattern: &str) -> (String, String) {
    let segments = segments(pattern);
    let opening = match segments.first() {
        Some(Segment::Text(text)) => text.clone(),
        _ => String::new(),
    };
    let closing = match segments.last() {
        Some(Segment::Text(text)) if segments.len() > 1 => text.clone(),
        _ => String::new(),
    };
    (opening, closing)
}

/// The separator Word's own equations use under a custom format: a dash when
/// the format separates the equation number with one, else a full stop.
pub(crate) fn word_separator(pattern: &str) -> &'static str {
    let segments = segments(pattern);
    for index in 1..segments.len() {
        if !matches!(segments[index], Segment::Number { part: 'E', .. }) {
            continue;
        }
        return match &segments[index - 1] {
            Segment::Text(text) if text.chars().any(|c| matches!(c, '-' | '\u{2013}' | '\u{2014}' | '\u{FF0D}')) => "-",
            _ => ".",
        };
    }
    "."
}

/// The number style of the equation number ('1' when none).
pub(crate) fn equation_style(pattern: &str) -> char {
    segments(pattern)
        .iter()
        .find_map(|segment| match segment {
            Segment::Number { part: 'E', style } => Some(*style),
            _ => None,
        })
        .unwrap_or('1')
}

/// A number as Word's \* ROMAN, \* roman, \* ALPHABETIC (A..Z, then AA,
/// BB, ...) and \* alphabetic switches show it; 0 as 0.
pub(crate) fn format_number(value: u32, style: char) -> String {
    if value == 0 {
        return "0".to_string();
    }
    let text = match style {
        'I' | 'i' => {
            let numerals = [
                (1000, "M"),
                (900, "CM"),
                (500, "D"),
                (400, "CD"),
                (100, "C"),
                (90, "XC"),
                (50, "L"),
                (40, "XL"),
                (10, "X"),
                (9, "IX"),
                (5, "V"),
                (4, "IV"),
                (1, "I"),
            ];
            let mut rest = value;
            let mut text = String::new();
            for (amount, numeral) in numerals {
                while rest >= amount {
                    text.push_str(numeral);
                    rest -= amount;
                }
            }
            text
        }
        'A' | 'a' => {
            let letter = char::from(b'A' + ((value - 1) % 26) as u8);
            std::iter::repeat(letter).take(((value - 1) / 26 + 1) as usize).collect()
        }
        _ => return value.to_string(),
    };
    if style == 'i' || style == 'a' {
        text.to_ascii_lowercase()
    } else {
        text
    }
}

/// The format switch word VisualTeX writes for a number style.
pub(crate) fn switch_word(style: char) -> &'static str {
    match style {
        'I' => "ROMAN",
        'i' => "roman",
        'A' => "ALPHABETIC",
        'a' => "alphabetic",
        _ => "ARABIC",
    }
}

/// The number style of a SEQ instruction's \* switch ('1' for none or
/// ARABIC), None for a switch VisualTeX does not write. WPS may spell "*" as
/// U+2217.
pub(crate) fn instruction_style(instruction: &str) -> Option<char> {
    let normalized = instruction.replace('\u{2217}', "*");
    for piece in normalized.split("\\*").skip(1) {
        let word = piece.trim_start().split_whitespace().next().unwrap_or("");
        if word.eq_ignore_ascii_case("MERGEFORMAT") || word.eq_ignore_ascii_case("CHARFORMAT") {
            continue;
        }
        let upper = word.starts_with(|c: char| c.is_ascii_uppercase());
        return match word.to_ascii_lowercase().as_str() {
            "arabic" => Some('1'),
            "roman" => Some(if upper { 'I' } else { 'i' }),
            "alphabetic" => Some(if upper { 'A' } else { 'a' }),
            _ => None,
        };
    }
    Some('1')
}

/// The five presets as MathType formats of their own: (mode, separator) ->
/// format.
pub(crate) fn preset_pattern(mode: &str, separator: &str) -> String {
    let dash = if separator == "-" { "-" } else { "." };
    match mode {
        "chapter" => format!("(#C1{dash}#E1)"),
        "section" => format!("(#C1.#S1{dash}#E1)"),
        _ => "(#E1)".to_string(),
    }
}

/// The preset (mode, separator) a format is, if it is one.
pub(crate) fn preset_of(pattern: &str) -> Option<(&'static str, &'static str)> {
    match pattern {
        "(#E1)" => Some(("sequence", ".")),
        "(#C1.#E1)" => Some(("chapter", ".")),
        "(#C1-#E1)" => Some(("chapter", "-")),
        "(#C1.#S1.#E1)" => Some(("section", ".")),
        "(#C1.#S1-#E1)" => Some(("section", "-")),
        _ => None,
    }
}

/// What MathType's Format Equation Numbers dialog shows for a document
/// holding this format (MTEqnNumFormatDlg.InitFormatSettings + GetFormat,
/// 1-based positions as in its source): (Simple, the format rebuilt from its
/// boxes) or (Advanced, the text as it is).
pub(crate) fn mathtype_dialog_shows(pattern: &str) -> (bool, String) {
    let format: Vec<char> = pattern.chars().collect();
    let length = format.len();
    let mut enclosure = false;
    let mut enclosure_index = 0;
    let (mut chapter, mut section, mut equation) = (false, false, false);
    let (mut chapter_style, mut section_style, mut equation_style) = (0, 0, 0);
    let mut separator_on = false;
    let mut separator = String::new();
    let mut simple = false;
    let mut pos1 = if length > 0 {
        DIALOG_ENCLOSURE_STARTS.iter().position(|c| *c == format[0]).map(|index| index + 1).unwrap_or(0)
    } else {
        0
    };
    if pos1 > 0 && format[length - 1] == DIALOG_ENCLOSURE_ENDS[pos1 - 1] {
        enclosure = true;
        enclosure_index = pos1 - 1;
        pos1 = 1;
    }
    pos1 += 1;
    let decided = 'read: {
        while pos1 <= length {
            let Some(found) = format[pos1 - 1..].iter().position(|c| *c == '#') else {
                if !enclosure || pos1 < length {
                    simple = false;
                }
                break 'read simple;
            };
            let mut pos2 = pos1 + found;
            let token: String = format[pos1 - 1..pos2 - 1].iter().collect();
            if !separator_on && !token.is_empty() {
                separator_on = true;
                separator = token;
            } else if separator != token {
                break 'read false;
            }
            pos2 += 1;
            let part = if pos2 <= length { PARTS.find(format[pos2 - 1]).map(|i| i + 1).unwrap_or(0) } else { 0 };
            if part == 0 {
                break 'read false;
            }
            pos2 += 1;
            let style = if pos2 <= length { STYLES.find(format[pos2 - 1]).map(|i| i + 1).unwrap_or(0) } else { 0 };
            if style == 0 {
                break 'read false;
            }
            match part {
                1 => (chapter, chapter_style) = (true, style - 1),
                2 => (section, section_style) = (true, style - 1),
                _ => (equation, equation_style) = (true, style - 1),
            }
            simple = true;
            pos2 += 1;
            pos1 = pos2;
        }
        simple
    };
    if !decided {
        return (false, pattern.to_string());
    }
    let styles: Vec<char> = STYLES.chars().collect();
    let separator = if separator_on { separator } else { String::new() };
    let mut shown = String::new();
    if enclosure {
        shown.push(DIALOG_ENCLOSURE_STARTS[enclosure_index]);
    }
    if chapter {
        shown.push_str("#C");
        shown.push(styles[chapter_style]);
        if section || equation {
            shown.push_str(&separator);
        }
    }
    if section {
        shown.push_str("#S");
        shown.push(styles[section_style]);
        if equation {
            shown.push_str(&separator);
        }
    }
    if equation {
        shown.push_str("#E");
        shown.push(styles[equation_style]);
    }
    if enclosure {
        shown.push(DIALOG_ENCLOSURE_ENDS[enclosure_index]);
    }
    (true, shown)
}

/// .NET char.IsWhiteSpace.
fn is_white_space(character: char) -> bool {
    character.is_whitespace() || matches!(character as u32, 133 | 160 | 5760 | 8192..=8202 | 8232 | 8233 | 8239 | 8287 | 12288)
}

/// Why a format cannot be a document's custom equation number format, None
/// when it can. MathType users must see it as it is: a format MathType's
/// dialog would show differently is refused.
pub(crate) fn problem(pattern: &str) -> Option<String> {
    if pattern.is_empty() {
        return Some("编号格式为空。".to_string());
    }
    if pattern.encode_utf16().count() > MAX_LENGTH {
        return Some("编号格式太长。".to_string());
    }
    if pattern.starts_with(is_white_space) || pattern.ends_with(is_white_space) {
        return Some("编号格式不能以空格开头或结尾。".to_string());
    }
    for character in pattern.chars() {
        if character.is_control() || character == NUMBER_SLOT {
            return Some("编号格式中有控制字符。".to_string());
        }
        if character == '\\' {
            return Some("编号格式不能含 \\。".to_string());
        }
    }
    let segments = segments(pattern);
    let numbers = segments.iter().filter(|segment| matches!(segment, Segment::Number { .. })).count();
    if pattern.chars().filter(|c| *c == '#').count() != numbers {
        return Some("# 只能写成 #C、#S、#E 后接 1、I、i、A 或 a。".to_string());
    }
    if !has(&segments, 'E') {
        return Some("编号格式缺少公式号 #E。".to_string());
    }
    for part in PARTS.chars() {
        let count = segments
            .iter()
            .filter(|segment| matches!(segment, Segment::Number { part: p, .. } if *p == part))
            .count();
        if count > 1 {
            return Some("每种编号只能出现一次。".to_string());
        }
    }
    // VisualTeX counts a section within its chapter (Heading 1, then Heading 2).
    if has(&segments, 'S') && !has(&segments, 'C') {
        return Some("节号 #S 需要同时有章号 #C。".to_string());
    }
    if matches!(segments.last(), Some(Segment::Number { .. })) {
        return Some("编号格式需以文字结尾（如右括号）。".to_string());
    }
    let (_, shown) = mathtype_dialog_shows(pattern);
    if shown != pattern {
        return Some(format!("MathType 会把这个格式显示为 {shown}。"));
    }
    None
}

/// The text of a picture formula's number for a chapter or section number
/// ("3", "3.2", "" when continuous) with NUMBER_SLOT where its current-value
/// SEQ field goes (VTImageNumberLabel).
pub(crate) fn label(pattern: &str, heading_prefix: &str) -> String {
    let mut parts = heading_prefix.split('.');
    let chapter: u32 = parts.next().and_then(|value| value.trim().parse().ok()).unwrap_or(0);
    let section: u32 = parts.next().and_then(|value| value.trim().parse().ok()).unwrap_or(0);
    segments(pattern)
        .iter()
        .map(|segment| match segment {
            Segment::Text(text) => text.clone(),
            Segment::Number { part: 'C', style } => format_number(chapter, *style),
            Segment::Number { part: 'S', style } => format_number(section, *style),
            Segment::Number { .. } => NUMBER_SLOT.to_string(),
        })
        .collect()
}

/// A label's text before and after its number's SEQ field.
pub(crate) fn split_label(label: &str) -> (String, String) {
    match label.split_once(NUMBER_SLOT) {
        Some((before, after)) => (before.to_string(), after.to_string()),
        None => (label.to_string(), String::new()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// MathType 6.9 in Word 16 (2026-12-10, the Windows add-in's
    /// EquationNumberPatternTests): the format, what the numbers show for the
    /// counters (1,1,1) (1,1,2) (1,2,1) (2,1,1), Simple, what the dialog shows.
    const MEASURED: &[(&str, [&str; 4], bool, &str)] = &[
        ("(#E1)", ["(1)", "(2)", "(1)", "(1)"], true, "(#E1)"),
        ("(#C1.#E1)", ["(1.1)", "(1.2)", "(1.1)", "(2.1)"], true, "(#C1.#E1)"),
        ("(#C1-#E1)", ["(1-1)", "(1-2)", "(1-1)", "(2-1)"], true, "(#C1-#E1)"),
        ("(#C1.#S1.#E1)", ["(1.1.1)", "(1.1.2)", "(1.2.1)", "(2.1.1)"], true, "(#C1.#S1.#E1)"),
        ("(#C1.#S1-#E1)", ["(1.1-1)", "(1.1-2)", "(1.2-1)", "(2.1-1)"], false, "(#C1.#S1-#E1)"),
        ("(#S1.#E1)", ["(1.1)", "(1.2)", "(2.1)", "(1.1)"], true, "(#S1.#E1)"),
        ("\u{FF08}#E1\u{FF09}", ["\u{FF08}1\u{FF09}", "\u{FF08}2\u{FF09}", "\u{FF08}1\u{FF09}", "\u{FF08}1\u{FF09}"], false, "\u{FF08}#E1\u{FF09}"),
        ("\u{FF08}#C1-#E1\u{FF09}", ["\u{FF08}1-1\u{FF09}", "\u{FF08}1-2\u{FF09}", "\u{FF08}1-1\u{FF09}", "\u{FF08}2-1\u{FF09}"], false, "\u{FF08}#C1-#E1\u{FF09}"),
        ("\u{FF08}#C1.#E1\u{FF09}", ["\u{FF08}1.1\u{FF09}", "\u{FF08}1.2\u{FF09}", "\u{FF08}1.1\u{FF09}", "\u{FF08}2.1\u{FF09}"], false, "\u{FF08}#C1.#E1\u{FF09}"),
        ("\u{FF08}#C1.#S1-#E1\u{FF09}", ["\u{FF08}1.1-1\u{FF09}", "\u{FF08}1.1-2\u{FF09}", "\u{FF08}1.2-1\u{FF09}", "\u{FF08}2.1-1\u{FF09}"], false, "\u{FF08}#C1.#S1-#E1\u{FF09}"),
        ("\u{3010}#C1-#E1\u{3011}", ["\u{3010}1-1\u{3011}", "\u{3010}1-2\u{3011}", "\u{3010}1-1\u{3011}", "\u{3010}2-1\u{3011}"], false, "\u{3010}#C1-#E1\u{3011}"),
        ("\u{3014}#C1.#E1\u{3015}", ["\u{3014}1.1\u{3015}", "\u{3014}1.2\u{3015}", "\u{3014}1.1\u{3015}", "\u{3014}2.1\u{3015}"], false, "\u{3014}#C1.#E1\u{3015}"),
        ("[#C1.#E1]", ["[1.1]", "[1.2]", "[1.1]", "[2.1]"], true, "[#C1.#E1]"),
        ("{#E1}", ["{1}", "{2}", "{1}", "{1}"], true, "{#E1}"),
        ("<#C1-#E1>", ["<1-1>", "<1-2>", "<1-1>", "<2-1>"], true, "<#C1-#E1>"),
        ("\u{5F0F}#E1", ["\u{5F0F}1", "\u{5F0F}2", "\u{5F0F}1", "\u{5F0F}1"], true, "#E1"),
        ("\u{5F0F}(#C1-#E1)", ["\u{5F0F}(1-1)", "\u{5F0F}(1-2)", "\u{5F0F}(1-1)", "\u{5F0F}(2-1)"], false, "\u{5F0F}(#C1-#E1)"),
        ("Eq. (#E1)", ["Eq. (1)", "Eq. (2)", "Eq. (1)", "Eq. (1)"], false, "Eq. (#E1)"),
        ("#E1", ["1", "2", "1", "1"], true, "#E1"),
        ("#C1-#E1", ["1-1", "1-2", "1-1", "2-1"], true, "#C1-#E1"),
        ("(#CI.#Ea)", ["(I.a)", "(I.b)", "(I.a)", "(II.a)"], true, "(#CI.#Ea)"),
        ("(#Ci-#EA)", ["(i-A)", "(i-B)", "(i-A)", "(ii-A)"], true, "(#Ci-#EA)"),
        ("(#C1\u{2013}#E1)", ["(1\u{2013}1)", "(1\u{2013}2)", "(1\u{2013}1)", "(2\u{2013}1)"], true, "(#C1\u{2013}#E1)"),
        ("\u{FF08}#C1\u{FF0E}#E1\u{FF09}", ["\u{FF08}1\u{FF0E}1\u{FF09}", "\u{FF08}1\u{FF0E}2\u{FF09}", "\u{FF08}1\u{FF0E}1\u{FF09}", "\u{FF08}2\u{FF0E}1\u{FF09}"], false, "\u{FF08}#C1\u{FF0E}#E1\u{FF09}"),
        ("( #E1 )", ["( 1 )", "( 2 )", "( 1 )", "( 1 )"], false, "( #E1 )"),
        ("(#E1.#C1)", ["(1.1)", "(2.1)", "(1.1)", "(1.2)"], true, "(#C1.#E1)"),
        ("(#C1.#E1.#S1)", ["(1.1.1)", "(1.2.1)", "(1.1.2)", "(2.1.1)"], true, "(#C1.#S1.#E1)"),
        ("(#C1:#E1)", ["(1:1)", "(1:2)", "(1:1)", "(2:1)"], true, "(#C1:#E1)"),
        ("(#C1-#S1.#E1)", ["(1-1.1)", "(1-1.2)", "(1-2.1)", "(2-1.1)"], false, "(#C1-#S1.#E1)"),
        ("(#C1 - #E1)", ["(1 - 1)", "(1 - 2)", "(1 - 1)", "(2 - 1)"], true, "(#C1 - #E1)"),
    ];

    fn shown(pattern: &str, chapter: u32, section: u32, equation: u32) -> String {
        segments(pattern)
            .iter()
            .map(|segment| match segment {
                Segment::Text(text) => text.clone(),
                Segment::Number { part: 'C', style } => format_number(chapter, *style),
                Segment::Number { part: 'S', style } => format_number(section, *style),
                Segment::Number { style, .. } => format_number(equation, *style),
            })
            .collect()
    }

    #[test]
    fn numbers_show_as_mathtype_wrote_them() {
        for (format, numbers, _, _) in MEASURED {
            let got: Vec<String> =
                [(1, 1, 1), (1, 1, 2), (1, 2, 1), (2, 1, 1)].iter().map(|(c, s, e)| shown(format, *c, *s, *e)).collect();
            assert_eq!(got, numbers.to_vec(), "{format}");
        }
    }

    #[test]
    fn the_dialog_reads_formats_as_mathtype_does() {
        for (format, _, simple, dialog) in MEASURED {
            assert_eq!(mathtype_dialog_shows(format), (*simple, dialog.to_string()), "{format}");
            if dialog != format {
                assert!(problem(format).is_some(), "{format}");
            }
        }
    }

    #[test]
    fn formats_mathtype_shows_otherwise_or_visualtex_cannot_number_are_refused() {
        for format in ["", " (#E1)", "(#E1) ", "(#C1)", "(#E1#E1)", "(#S1.#E1)", "(#C1-#E1", "(#E1\\)", "(#X1-#E1)", "#E1"] {
            assert!(problem(format).is_some(), "{format:?}");
        }
        for format in ["(#E1)", "\u{FF08}#C1-#E1\u{FF09}", "(#CI.#Ea)", "\u{5F0F}(#C1-#E1)", "Eq. (#E1)"] {
            assert_eq!(problem(format), None, "{format}");
        }
        assert!(problem(&"(#E1)".repeat(60)).is_some());
    }

    #[test]
    fn labels_place_the_number_between_the_literal_text() {
        assert_eq!(label("\u{FF08}#C1-#E1\u{FF09}", "3"), "\u{FF08}3-\u{FFFC}\u{FF09}");
        assert_eq!(label("(#CI.#S1-#Ea)", "2.4"), "(II.4-\u{FFFC})");
        assert_eq!(label("(#E1)", ""), "(\u{FFFC})");
        assert_eq!(split_label("\u{FF08}3-\u{FFFC}\u{FF09}"), ("\u{FF08}3-".to_string(), "\u{FF09}".to_string()));
        assert_eq!(brackets("\u{5F0F}(#C1-#E1)"), ("\u{5F0F}(".to_string(), ")".to_string()));
        assert_eq!(heading_level("\u{FF08}#C1.#S1-#E1\u{FF09}"), 2);
        assert_eq!(word_separator("(#C1\u{2013}#E1)"), "-");
        assert_eq!(word_separator("(#C1:#E1)"), ".");
        assert_eq!(equation_style("(#C1-#Ei)"), 'i');
        assert_eq!(format_number(27, 'A'), "AA");
        assert_eq!(format_number(14, 'i'), "xiv");
        assert_eq!(instruction_style(" SEQ VisualTeXEquation \\c \\* roman "), Some('i'));
        assert_eq!(instruction_style(" SEQ VisualTeXEquation \\c \\* ARABIC \\* MERGEFORMAT "), Some('1'));
        assert_eq!(instruction_style(" SEQ VisualTeXEquation \\c \\\u{2217} ALPHABETIC "), Some('A'));
        assert_eq!(instruction_style(" SEQ VisualTeXEquation \\c \\* CardText "), None);
        assert_eq!(preset_of(&preset_pattern("section", "-")), Some(("section", "-")));
    }
}
