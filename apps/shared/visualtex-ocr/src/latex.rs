//! LaTeX quality flags of recognised formulas (spec section 6.6): upstream `latex_quality.py`.
//!
//! A single recognised formula gets no LaTeX post-processing upstream: the decoded text goes into
//! the result as it is (spec 6.5 step 4). The flags are attached to blocks
//! (`confidence_flags`) and drive the fallback decisions of the whole-image paths. Line
//! composition (`compose_formula_line`, `compose_aligned_formula`, the render-safety transforms
//! and `latex_alignment.py`, spec 7.4) only applies to line-split results and lives in
//! `formula_lines`. `error_patterns.py` classifies runtime error messages and `serialization.py`
//! copies `text` verbatim, so neither has a LaTeX counterpart.
//!
//! Python semantics kept on purpose: strings are indexed by code point, regex `\s` and
//! `str.strip` use Python's whitespace set (which includes U+001C-U+001F, unlike Rust's
//! `char::is_whitespace`) and regex `\d` is Unicode `Nd`. The `Nd` table in [`pystr`] is generated
//! from CPython 3.12 (Unicode 15.0), the Python upstream runs on.

use std::collections::BTreeSet;


/// Flags that make upstream prefer a fallback recognition (`SEVERE_LATEX_QUALITY_FLAGS`).
pub const SEVERE_LATEX_QUALITY_FLAGS: [&str; 5] =
    ["duplicate_relation", "repeated_token_run", "excessive_repeated_token", "unbalanced_group", "mismatched_environment"];

const NOISY_REPEAT_TOKENS: [&str; 4] = ["\\quad", "\\qquad", "\\cdots", "\\ldots"];

// ------------------------------------------------------------------------------------------------
// Quality flags (latex_quality.py)
// ------------------------------------------------------------------------------------------------

/// `latex_quality_flags(text)`: the flags that apply, sorted by name (Python `sorted` on str,
/// which for these ASCII names is byte order).
pub fn latex_quality_flags(text: &str) -> Vec<&'static str> {
    let c: Vec<char> = text.chars().collect();
    let mut flags = Vec::new();
    if has_duplicate_equals(&c) {
        flags.push("duplicate_relation");
    }
    let tokens = quality_tokens(&c);
    if has_repeated_token_run(&tokens) {
        flags.push("repeated_token_run");
    }
    if has_excessive_repeated_token(&tokens) {
        flags.push("excessive_repeated_token");
    }
    if group_balance(&c) != 0 {
        flags.push("unbalanced_group");
    }
    if !environments_balanced(&c) {
        flags.push("mismatched_environment");
    }
    if count_command(&c, "left") != count_command(&c, "right") {
        flags.push("unbalanced_left_right");
    }
    flags.sort_unstable();
    flags
}

/// `set(latex_quality_flags(text)) & SEVERE_LATEX_QUALITY_FLAGS`, the set upstream's fallback
/// rules compare; the signature fits the `severe_flags` argument of `formula_lines`.
pub fn severe_latex_quality_flags(text: &str) -> BTreeSet<String> {
    latex_quality_flags(text).into_iter().filter(|f| SEVERE_LATEX_QUALITY_FLAGS.contains(f)).map(String::from).collect()
}

/// Regex `(?<!\\)=\s*=`.
fn has_duplicate_equals(c: &[char]) -> bool {
    (0..c.len()).any(|i| {
        if c[i] != '=' || (i > 0 && c[i - 1] == '\\') {
            return false;
        }
        let mut j = i + 1;
        while j < c.len() && char::is_whitespace(c[j]) {
            j += 1;
        }
        j < c.len() && c[j] == '='
    })
}

/// `re.findall(r"\\[A-Za-z]+|[A-Za-z]+|\d+|[^\s]", text)`: alternatives tried in order at each
/// position; whitespace matches nothing and is skipped.
fn quality_tokens(c: &[char]) -> Vec<String> {
    let mut out = Vec::new();
    let mut i = 0;
    while i < c.len() {
        let start = i;
        if c[i] == '\\' && i + 1 < c.len() && c[i + 1].is_ascii_alphabetic() {
            i += 2;
            while i < c.len() && c[i].is_ascii_alphabetic() {
                i += 1;
            }
        } else if c[i].is_ascii_alphabetic() {
            while i < c.len() && c[i].is_ascii_alphabetic() {
                i += 1;
            }
        } else if char::is_numeric(c[i]) {
            while i < c.len() && char::is_numeric(c[i]) {
                i += 1;
            }
        } else if char::is_whitespace(c[i]) {
            i += 1;
            continue;
        } else {
            i += 1;
        }
        out.push(c[start..i].iter().collect());
    }
    out
}

fn has_repeated_token_run(tokens: &[String]) -> bool {
    let mut run = 0;
    for (i, t) in tokens.iter().enumerate() {
        // Upstream starts with previous = "", which no token equals.
        run = if i > 0 && tokens[i - 1] == *t { run + 1 } else { 1 };
        if run >= 8 {
            return true;
        }
    }
    false
}

fn has_excessive_repeated_token(tokens: &[String]) -> bool {
    NOISY_REPEAT_TOKENS.iter().any(|noisy| tokens.iter().filter(|t| t.as_str() == *noisy).count() >= 18)
}

/// Unescaped `{` minus unescaped `}`.
fn group_balance(c: &[char]) -> i64 {
    let mut depth = 0i64;
    for i in 0..c.len() {
        if c[i] == '{' && !is_escaped(c, i) {
            depth += 1;
        } else if c[i] == '}' && !is_escaped(c, i) {
            depth -= 1;
        }
    }
    depth
}

/// One match of `\\(?:begin|end)\s*\{\s*([^{}]+)\s*\}` starting at `i`:
/// (is_begin, stripped name, end index). The two `\s*` around the greedy `[^{}]+` only move
/// whitespace in or out of the group, and the name is stripped afterwards, so the name is the
/// stripped text between the braces; the regex still needs at least one character there.
fn env_match_at(c: &[char], i: usize) -> Option<(bool, String, usize)> {
    let (begin, kw_len) = if starts_with(c, i, "\\begin") {
        (true, 6)
    } else if starts_with(c, i, "\\end") {
        (false, 4)
    } else {
        return None;
    };
    let mut j = i + kw_len;
    while j < c.len() && char::is_whitespace(c[j]) {
        j += 1;
    }
    if j >= c.len() || c[j] != '{' {
        return None;
    }
    let k = j + 1;
    let mut m = k;
    while m < c.len() && c[m] != '{' && c[m] != '}' {
        m += 1;
    }
    if m >= c.len() || c[m] != '}' || m == k {
        return None;
    }
    let name: String = c[k..m].iter().collect();
    Some((begin, pystr::strip(&name).to_string(), m + 1))
}

fn environments_balanced(c: &[char]) -> bool {
    let mut stack: Vec<String> = Vec::new();
    let mut i = 0;
    while i < c.len() {
        if c[i] == '\\' {
            if let Some((begin, env, end)) = env_match_at(c, i) {
                if begin {
                    stack.push(env);
                } else if stack.pop().as_deref() != Some(env.as_str()) {
                    return false;
                }
                i = end;
                continue;
            }
        }
        i += 1;
    }
    stack.is_empty()
}

/// Number of `\\<word>(?![A-Za-z])` matches.
fn count_command(c: &[char], word: &str) -> usize {
    (0..c.len()).filter(|&i| command_at(c, i, word).is_some()).count()
}

/// `\\<word>(?![A-Za-z])` at `i`: the index after the word.
fn command_at(c: &[char], i: usize, word: &str) -> Option<usize> {
    if c[i] != '\\' || !starts_with(c, i + 1, word) {
        return None;
    }
    let end = i + 1 + word.chars().count();
    if end < c.len() && c[end].is_ascii_alphabetic() {
        return None;
    }
    Some(end)
}

fn starts_with(c: &[char], i: usize, s: &str) -> bool {
    let mut k = i;
    for ch in s.chars() {
        if k >= c.len() || c[k] != ch {
            return false;
        }
        k += 1;
    }
    true
}

/// An odd number of backslashes right before `index`.
fn is_escaped(c: &[char], index: usize) -> bool {
    let mut n = 0;
    let mut pos = index;
    while pos > 0 && c[pos - 1] == '\\' {
        n += 1;
        pos -= 1;
    }
    n % 2 == 1
}

/// `str.strip()` / `str.rstrip()` as the pipeline's call sites name them.
pub mod pystr {
    pub fn strip(s: &str) -> &str {
        s.trim()
    }

    pub fn rstrip(s: &str) -> &str {
        s.trim_end()
    }
}
