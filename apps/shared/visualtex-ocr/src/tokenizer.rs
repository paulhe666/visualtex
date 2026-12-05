//! Formula tokenizer decode (spec sections 1.5 and 6.5).
//!
//! Upstream decodes with `XLMRobertaTokenizerFast.decode(ids, skip_special_tokens=True)` and then
//! `.strip()`s the result. That is tokenizers 0.21.4 `Tokenizer::decode` (drop special tokens, map
//! ids to token strings, ByteLevel decoder, lossy UTF-8) followed by transformers'
//! `clean_up_tokenization` replacements, because `tokenizer_config.json` sets
//! `clean_up_tokenization_spaces: true`. Recognition never encodes, so only the decode side is
//! implemented; it is small and avoids the `tokenizers` crate and its native dependencies.

use std::collections::{HashMap, HashSet};
use std::path::Path;

use serde_json::Value;

use crate::{Error, Result};

/// The decode half of the formula model's tokenizer.
#[derive(Clone, Debug)]
pub struct FormulaTokenizer {
    /// Bytes each id contributes after the ByteLevel decoder, or `None` for ids that are skipped
    /// (special tokens, and ids with no token).
    pieces: Vec<Option<Vec<u8>>>,
    clean_up_spaces: bool,
}

impl FormulaTokenizer {
    /// Load `tokenizer.json` and `tokenizer_config.json` from the model directory.
    pub fn from_dir(dir: &Path) -> Result<Self> {
        let tokenizer = read_json(&dir.join("tokenizer.json"))?;
        // transformers' default for `clean_up_tokenization_spaces` is False when the key is absent.
        let clean_up = match std::fs::read(dir.join("tokenizer_config.json")) {
            Ok(bytes) => parse_json(&bytes, "tokenizer_config.json")?
                .get("clean_up_tokenization_spaces")
                .and_then(Value::as_bool)
                .unwrap_or(false),
            Err(_) => false,
        };
        Self::from_json(&tokenizer, clean_up)
    }

    /// Build from a parsed `tokenizer.json`.
    pub fn from_json(json: &Value, clean_up_spaces: bool) -> Result<Self> {
        let bad = |m: &str| Error::Model(format!("tokenizer.json: {m}"));
        if json.pointer("/model/type").and_then(Value::as_str) != Some("BPE") {
            return Err(bad("expected a BPE model"));
        }
        if json.pointer("/decoder/type").and_then(Value::as_str) != Some("ByteLevel") {
            return Err(bad("expected a ByteLevel decoder"));
        }
        let vocab = json.pointer("/model/vocab").and_then(Value::as_object).ok_or_else(|| bad("no vocab"))?;
        let mut model: HashMap<u64, &str> = HashMap::with_capacity(vocab.len());
        for (token, id) in vocab {
            model.insert(id.as_u64().ok_or_else(|| bad("non-integer id"))?, token.as_str());
        }
        let mut added: HashMap<u64, &str> = HashMap::new();
        let mut special: HashSet<&str> = HashSet::new();
        for t in json.get("added_tokens").and_then(Value::as_array).into_iter().flatten() {
            let (Some(id), Some(content)) = (t.get("id").and_then(Value::as_u64), t.get("content").and_then(Value::as_str)) else {
                return Err(bad("malformed added token"));
            };
            added.insert(id, content);
            if t.get("special").and_then(Value::as_bool).unwrap_or(false) {
                special.insert(content);
            }
        }
        let max_id = model.keys().chain(added.keys()).copied().max().unwrap_or(0) as usize;
        let byte_of = byte_decoder();
        let pieces = (0..=max_id as u64)
            .map(|id| {
                // tokenizers looks in the added vocabulary first, then the model, and skips a
                // token when its *string* is a special token.
                let token = added.get(&id).or_else(|| model.get(&id))?;
                if special.contains(token) {
                    return None;
                }
                // ByteLevel `decode_chain`: a token maps char by char through the GPT-2 table;
                // if any char is outside it, the whole token contributes its raw UTF-8 bytes.
                let mapped: Option<Vec<u8>> = token.chars().map(|c| byte_of.get(&c).copied()).collect();
                Some(mapped.unwrap_or_else(|| token.as_bytes().to_vec()))
            })
            .collect();
        Ok(Self { pieces, clean_up_spaces })
    }

    /// `tokenizer.decode(ids, skip_special_tokens=True)` (no final strip). Ids outside the
    /// vocabulary are skipped, as tokenizers does.
    pub fn decode(&self, ids: &[i64]) -> String {
        let mut bytes = Vec::with_capacity(ids.len() * 4);
        for &id in ids {
            if let Some(Some(piece)) = usize::try_from(id).ok().and_then(|i| self.pieces.get(i)) {
                bytes.extend_from_slice(piece);
            }
        }
        let text = String::from_utf8_lossy(&bytes).into_owned();
        if self.clean_up_spaces {
            clean_up_tokenization(&text)
        } else {
            text
        }
    }

    /// What upstream stores as the formula text: `decode(ids, skip_special_tokens=True).strip()`
    /// with Python's whitespace set.
    pub fn decode_text(&self, ids: &[i64]) -> String {
        crate::latex::pystr::strip(&self.decode(ids)).to_string()
    }

    /// Number of ids the tokenizer knows (1200 for the MathCraft model).
    pub fn vocab_len(&self) -> usize {
        self.pieces.len()
    }
}

/// transformers `PreTrainedTokenizerBase.clean_up_tokenization`: English punctuation spacing,
/// applied in this order with Python's non-overlapping `str.replace`.
pub fn clean_up_tokenization(text: &str) -> String {
    text.replace(" .", ".")
        .replace(" ?", "?")
        .replace(" !", "!")
        .replace(" ,", ",")
        .replace(" ' ", "'")
        .replace(" n't", "n't")
        .replace(" 'm", "'m")
        .replace(" 's", "'s")
        .replace(" 've", "'ve")
        .replace(" 're", "'re")
}

/// GPT-2 `bytes_to_unicode`, inverted: printable Latin-1 bytes map to themselves, the other 68
/// bytes to U+0100.. in byte order.
fn byte_decoder() -> HashMap<char, u8> {
    let mut map = HashMap::with_capacity(256);
    let mut next = 256u32;
    for b in 0u32..256 {
        let printable = (0x21..=0x7E).contains(&b) || (0xA1..=0xAC).contains(&b) || (0xAE..=0xFF).contains(&b);
        let c = if printable {
            b
        } else {
            next += 1;
            next - 1
        };
        map.insert(char::from_u32(c).expect("valid code point"), b as u8);
    }
    map
}

fn read_json(path: &Path) -> Result<Value> {
    let bytes = std::fs::read(path).map_err(|e| Error::Model(format!("{}: {e}", path.display())))?;
    parse_json(&bytes, &path.display().to_string())
}

/// Upstream reads the model JSON files as `utf-8-sig`, so a BOM is allowed.
pub(crate) fn parse_json(bytes: &[u8], what: &str) -> Result<Value> {
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    serde_json::from_slice(bytes).map_err(|e| Error::Model(format!("{what}: {e}")))
}
