//! VisualTeX: clean-ups of formula readings (LaTeX the editors reject or that does not compile, and
//! the recogniser's habits), and the lone-script rule for inline readings.

/// Old-style font switches as the formula model writes them (`{ \cal L }`, `{ \bf x }`) become the
/// commands every VisualTeX renderer knows (`\mathcal{L}`, `\mathbf{x}`): a switch that opens a
/// brace group turns the group into the command's argument. Other text is kept byte for byte.
pub fn modern_font_commands(latex: &str) -> String {
    const SWITCHES: [(&str, &str); 6] =
        [("cal", "\\mathcal"), ("bf", "\\mathbf"), ("it", "\\mathit"), ("rm", "\\mathrm"), ("sf", "\\mathsf"), ("tt", "\\mathtt")];
    let c: Vec<char> = latex.chars().collect();
    let mut out = String::with_capacity(latex.len());
    let mut i = 0;
    while i < c.len() {
        if c[i] == '{' && (i == 0 || c[i - 1] != '\\') {
            // `{`, spaces, `\name`, a non-letter
            let mut j = i + 1;
            while j < c.len() && c[j] == ' ' {
                j += 1;
            }
            if j < c.len() && c[j] == '\\' {
                let start = j + 1;
                let mut end = start;
                while end < c.len() && c[end].is_ascii_alphabetic() {
                    end += 1;
                }
                let name: String = c[start..end].iter().collect();
                if let Some((_, command)) = SWITCHES.iter().find(|(n, _)| *n == name) {
                    // the matching `}`
                    let mut depth = 1;
                    let mut k = end;
                    while k < c.len() {
                        match c[k] {
                            '\\' => k += 1,
                            '{' => depth += 1,
                            '}' => {
                                depth -= 1;
                                if depth == 0 {
                                    break;
                                }
                            }
                            _ => {}
                        }
                        k += 1;
                    }
                    if k < c.len() {
                        let inner: String = c[end..k].iter().collect();
                        // a group that is an argument stays a group: after a script sign, after another
                        // argument (`\frac { a } { \bf p }`) or after a command (`\frac { \bf p }`, `\hat`)
                        let before = out.trim_end();
                        let script = before.ends_with(['^', '_', '}']) || ends_with_control_word(before);
                        if script {
                            out.push_str("{ ");
                        }
                        out.push_str(command);
                        out.push_str(" { ");
                        out.push_str(modern_font_commands(inner.trim()).as_str());
                        out.push_str(" }");
                        if script {
                            out.push_str(" }");
                        }
                        i = k + 1;
                        continue;
                    }
                }
            }
        }
        out.push(c[i]);
        i += 1;
    }
    out
}

/// Whether `s` ends with a command that takes an argument (`\frac`, `\hat`, `\sqrt`, ...).
fn ends_with_control_word(s: &str) -> bool {
    const TAKES_ARGUMENT: &[&str] = &[
        "frac", "dfrac", "tfrac", "cfrac", "binom", "sqrt", "hat", "bar", "vec", "tilde", "dot", "ddot", "dddot", "check",
        "breve", "acute", "grave", "mathring", "widehat", "widetilde", "overline", "underline", "overrightarrow",
        "overleftarrow", "overbrace", "underbrace", "text", "mathrm", "mathbf", "mathit", "mathsf", "mathtt", "mathcal",
        "mathbb", "boldsymbol", "bm", "operatorname", "overset", "underset", "stackrel", "xrightarrow", "xleftarrow", "boxed",
    ];
    let t = s.trim_end_matches(|c: char| c.is_ascii_alphabetic());
    t.ends_with('\\') && !t.ends_with("\\\\") && TAKES_ARGUMENT.contains(&&s[t.len()..])
}

/// The clean-ups every formula reading gets: modern font commands, braced accent arguments, legacy font
/// switches, plain dotless letters and full stops, trailing thin-space commas.
pub fn tidy_latex(latex: &str) -> String {
    let s = modern_font_commands(latex);
    let s = brace_accent_arguments(&s);
    let s = legacy_font_switches(&s);
    let s = plain_dotless_letters(&s);
    let s = plain_full_stops(&s);
    trailing_thin_space_commas(&s)
}

/// Old font switches the model writes for one letter: `\cal S` (in LaTeX the switch would run to
/// the end of the group, making every later letter calligraphic) becomes `\mathcal{S}`;
/// `\mathrm { \boldmath ~ k ~ }` (`\boldmath` is not allowed in math) becomes `\mathbf{k}`.
pub fn legacy_font_switches(latex: &str) -> String {
    static RE: std::sync::OnceLock<(regex::Regex, regex::Regex)> = std::sync::OnceLock::new();
    let (cal, bold) = RE.get_or_init(|| {
        (
            regex::Regex::new(r"\\cal\s+(?P<x>[A-Za-z])\b").unwrap(),
            regex::Regex::new(r"\\(?:mathrm|text)\s*\{\s*\\boldmath\s*(?:~\s*)?(?P<x>[A-Za-z0-9]|\\[A-Za-z]+)\s*(?:~\s*)?\}").unwrap(),
        )
    });
    let s = cal.replace_all(latex, r"\mathcal{$x}");
    bold.replace_all(&s, |c: &regex::Captures| {
        let x = &c["x"];
        if x.starts_with('\\') { format!("\\boldsymbol{{{x}}}") } else { format!("\\mathbf{{{x}}}") }
    })
    .into_owned()
}

/// A thin space `\,` at the very end of a cell, a row or the formula (only closing braces before `&`,
/// `\\`, `\end` or the end): spacing there draws nothing, it is the comma the recogniser saw
/// (`\text{（均匀分布）} \, }` at a cases row end; measured on both benches: 3 pages right, none
/// broken, 2026-12-02).
pub fn trailing_thin_space_commas(latex: &str) -> String {
    let b = latex.as_bytes();
    let mut out = String::with_capacity(latex.len());
    let mut i = 0;
    while i < b.len() {
        if b[i] == b'\\' && b.get(i + 1) == Some(&b',') && (i == 0 || b[i - 1] != b'\\') {
            let mut j = i + 2;
            while j < b.len() && (b[j] == b' ' || b[j] == b'}' || b[j] == b'\n') {
                j += 1;
            }
            let rest = &latex[j..];
            if j >= b.len() || rest.starts_with("\\\\") || rest.starts_with("\\end") || rest.starts_with('&') || rest.starts_with("\\tag") {
                out.push(',');
                i += 2;
                continue;
            }
        }
        let ch = latex[i..].chars().next().unwrap();
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}

/// `\.` not followed by a letter or a brace (a text-mode dot accent, an error in math): the full
/// stop the recogniser meant (`\text{下落阶段} \.` at a row end).
pub fn plain_full_stops(latex: &str) -> String {
    static STOP: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    // (not the second backslash of a row break `\\`)
    let re = STOP.get_or_init(|| regex::Regex::new(r"(?P<pre>^|[^\\])\\\.(?P<next>[^A-Za-z{]|$)").unwrap());
    re.replace_all(latex, "$pre.$next").into_owned()
}

/// `\imath` and `\jmath` (dotless i and j) as plain `i` and `j`: the recogniser writes them for an
/// ordinary italic i or j now and then (an exponent `e^{-ikx}` read as `e^{-\imath kx}`; seen on the
/// Kardar rows), and a formula wants the dotless letters only under an accent, where they are kept.
pub fn plain_dotless_letters(latex: &str) -> String {
    static DOTLESS: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    let re = DOTLESS.get_or_init(|| {
        regex::Regex::new(r"(?P<accent>\\(?:hat|vec|bar|tilde|dot|ddot|check|breve|acute|grave|widehat|widetilde)\s*\{?\s*)?\\(?P<l>[ij])(?:math)?\b").unwrap()
    });
    re.replace_all(latex, |c: &regex::Captures| match c.name("accent") {
        Some(a) => format!("{}\\{}math", a.as_str(), &c["l"]),
        None => c["l"].to_string(),
    })
    .into_owned()
}

/// An accent written straight before a font command (`\hat \mathbf { r }`): in LaTeX the accent
/// would take `\mathbf` alone, and the editors reject it; the font command and its argument get
/// braces (`\hat { \mathbf { r } }`).
pub fn brace_accent_arguments(latex: &str) -> String {
    static ACCENT: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    let re = ACCENT.get_or_init(|| {
        regex::Regex::new(
            r"\\(?P<accent>hat|bar|vec|tilde|dot|ddot|dddot|check|breve|acute|grave|mathring|widehat|widetilde|overline|underline|overrightarrow|overleftarrow)\s+(?P<arg>\\(?:mathbf|mathrm|mathit|mathsf|mathtt|mathcal|mathbb|mathfrak|mathscr|boldsymbol|bm)\s*\{[^{}]*\})",
        )
        .unwrap()
    });
    re.replace_all(latex, r"\$accent { $arg }").into_owned()
}

/// An inline formula that is only a script without a base (`^ { h }`, `^ \mathrm { a }`): the
/// model's reading of a lone italic letter in running text. Returns the letter part, or None.
pub fn lone_script_argument(latex: &str) -> Option<String> {
    let t = latex.trim();
    // an empty base group in front (`{ } ^ { a }`) changes nothing
    let t = t.strip_prefix('{').map(str::trim_start).and_then(|r| r.strip_prefix('}')).map(str::trim_start).unwrap_or(t);
    let rest = t.strip_prefix('^').or_else(|| t.strip_prefix('_'))?.trim();
    let inner = if let Some(g) = rest.strip_prefix('{').and_then(|r| r.strip_suffix('}')) { g.trim() } else { rest };
    if inner.is_empty() || inner.contains(['^', '_', '{', '}']) && !inner.starts_with("\\math") {
        return None;
    }
    // spacing around a lone digit (`^ { 4 ~ }`) is no part of it
    let words: Vec<&str> = inner.split_whitespace().filter(|w| !matches!(*w, "~" | "\\," | "\\;" | "\\:" | "\\!")).collect();
    if words.is_empty() {
        return None;
    }
    let inner = words.join(" ");
    // letters/digits (spaced as the model writes them), or one \mathxx { .. } / \command
    let simple = words.iter().all(|w| w.chars().all(|ch| ch.is_ascii_alphanumeric()));
    let command = inner.starts_with('\\') && !inner[1..].contains('\\');
    (simple || command).then_some(inner)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dotless_letters_plain_unless_accented() {
        assert_eq!(plain_dotless_letters(r"e ^ { - \imath k x } + \jmath"), r"e ^ { - i k x } + j");
        assert_eq!(plain_dotless_letters(r"\hat { \imath }"), r"\hat { \imath }");
        assert_eq!(plain_dotless_letters(r"\sum _ { \i } x _ { \i } \in \iota"), r"\sum _ { i } x _ { i } \in \iota");
        assert_eq!(legacy_font_switches(r"\cal S _ { N } = \beta \cal H }"), r"\mathcal{S} _ { N } = \beta \mathcal{H} }");
        assert_eq!(legacy_font_switches(r"u ( \mathrm { \boldmath ~ k ~ } ) + \mathrm { \boldmath ~ \alpha ~ }"), r"u ( \mathbf{k} ) + \boldsymbol{\alpha}");
    }

    #[test]
    fn font_switches_become_commands() {
        assert_eq!(modern_font_commands(r"{ \cal L } = \bar { \psi } { \bf E }"), r"\mathcal { L } = \bar { \psi } { \mathbf { E } }");
        assert_eq!(modern_font_commands(r"E _ { \bf p }"), r"E _ { \mathbf { p } }");
        assert_eq!(modern_font_commands(r"\frac { 1 } { \bf p }"), r"\frac { 1 } { \mathbf { p } }");
        assert_eq!(modern_font_commands(r"\{ \bf x \} {\boldsymbol v} {\calX}"), r"\{ \bf x \} {\boldsymbol v} {\calX}");
    }

    #[test]
    fn stops_and_commas() {
        assert_eq!(plain_full_stops(r"x \. \\ y \."), r"x . \\ y .");
        assert_eq!(plain_full_stops(r"\.{a} \.b"), r"\.{a} \.b");
        assert_eq!(plain_full_stops(r"a \\. b"), r"a \\. b");
        assert_eq!(trailing_thin_space_commas(r"{ a \, } \\ { b \, } \end{cases}"), r"{ a , } \\ { b , } \end{cases}");
        assert_eq!(trailing_thin_space_commas(r"a \, b \\, c"), r"a \, b \\, c");
        assert_eq!(trailing_thin_space_commas(r"x = 1 \,"), r"x = 1 ,");
    }

    #[test]
    fn accents_over_font_commands() {
        assert_eq!(brace_accent_arguments(r"\hat \mathbf { r }, \vec \boldsymbol { p }"), r"\hat { \mathbf { r } }, \vec { \boldsymbol { p } }");
        assert_eq!(brace_accent_arguments(r"\hat { \mathbf { r } } + \hat x"), r"\hat { \mathbf { r } } + \hat x");
    }

    #[test]
    fn lone_scripts() {
        assert_eq!(lone_script_argument("^ { h }").as_deref(), Some("h"));
        assert_eq!(lone_script_argument(r"^ \mathrm { a }").as_deref(), Some(r"\mathrm { a }"));
        assert_eq!(lone_script_argument("^ { 6 3 }").as_deref(), Some("6 3"));
        assert_eq!(lone_script_argument("^ { 4 ~ }").as_deref(), Some("4"));
        assert_eq!(lone_script_argument("{ } ^ { a }").as_deref(), Some("a"));
        assert_eq!(lone_script_argument("{ x } ^ { a }"), None);
        assert_eq!(lone_script_argument("^ { ~ 2 }").as_deref(), Some("2"));
        assert_eq!(lone_script_argument("x ^ { 2 }"), None);
        assert_eq!(lone_script_argument("^ { a ^ { 2 } }"), None);
    }
}
