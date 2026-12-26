//! Keeps VBA source intact when the target code page cannot represent every character.
//!
//! Module streams inside `vbaProject.bin` are stored in an ANSI code page (e.g. CP936), while workspace
//! files are UTF-8. Characters missing from the code page are rewritten as `ChrW(...)` when they sit in an
//! ordinary string literal, and as `?` (what the VBE itself does) anywhere else.

use crate::ovba::dir_stream::{decode_mbcs, encode_mbcs};
use regex::Regex;
use std::collections::{HashMap, VecDeque};

/// VBA rejects physical lines longer than this.
const MAX_VBA_LINE_CHARS: usize = 1023;

/// A character outside comments that had to be replaced with `?`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct LossyChar {
    pub line: usize,
    pub ch: char,
}

fn is_representable(text: &str, code_page: u16) -> bool {
    text.is_ascii() || decode_mbcs(&encode_mbcs(text, code_page), code_page) == text
}

fn char_ok(c: char, code_page: u16) -> bool {
    is_representable(c.encode_utf8(&mut [0u8; 4]), code_page)
}

/// Replaces every character the code page cannot represent with `?`.
pub fn replace_unmappable(text: &str, code_page: u16) -> String {
    if is_representable(text, code_page) {
        return text.to_string();
    }
    text.chars()
        .map(|c| if char_ok(c, code_page) { c } else { '?' })
        .collect()
}

/// Lists every character of a single-line text that the code page cannot represent.
pub fn lossy_chars(text: &str, code_page: u16) -> Vec<LossyChar> {
    text.chars()
        .filter(|c| !char_ok(*c, code_page))
        .map(|ch| LossyChar { line: 1, ch })
        .collect()
}

/// Turns the inner text of a string literal (quotes still doubled) into a parenthesised `ChrW` expression.
fn literal_to_expression(inner: &str, code_page: u16) -> String {
    let mut parts: Vec<String> = Vec::new();
    let mut run = String::new();
    for c in inner.chars() {
        if char_ok(c, code_page) {
            run.push(c);
            continue;
        }
        if !run.is_empty() {
            parts.push(format!("\"{}\"", std::mem::take(&mut run)));
        }
        for unit in c.encode_utf16(&mut [0u16; 2]) {
            parts.push(format!("ChrW({})", unit));
        }
    }
    if !run.is_empty() {
        parts.push(format!("\"{}\"", run));
    }
    format!("({})", parts.join(" & "))
}

/// Rewrites `code` (LF line endings) so it survives encoding into `code_page`. The number of lines never
/// changes. Returns the rewritten code and the non-comment characters that were lost.
pub fn make_code_page_safe(code: &str, code_page: u16) -> (String, Vec<LossyChar>) {
    if is_representable(code, code_page) {
        return (code.to_string(), Vec::new());
    }
    // Statements whose literals must stay constant expressions, so `ChrW(...)` would not compile there.
    let constant_only = Regex::new(
        r"(?i)^\s*#|^\s*Attribute\s|(?:^|:)\s*(?:(?:Public|Private|Global)\s+)?Const\s|^\s*(?:(?:Public|Private|Friend|Static)\s+)*(?:Declare|Sub|Function|Property|Event)\s",
    )
    .unwrap();
    let rem_comment = Regex::new(r"(?i)^\s*Rem(?:\s|$)").unwrap();

    let mut lossy = Vec::new();
    let mut out: Vec<String> = Vec::new();
    let mut continues = false;
    let mut constant_ctx = false;
    let mut comment_ctx = false;

    for (idx, line) in code.split('\n').enumerate() {
        if !continues {
            constant_ctx = constant_only.is_match(line);
            comment_ctx = rem_comment.is_match(line);
        }

        // Split the line into string literals, plain code and a trailing comment.
        let mut rewritten = String::new();
        let mut fallback = String::new();
        let mut line_lossy = Vec::new();
        let mut fallback_lossy = Vec::new();
        let mut chars = line.chars().peekable();
        while let Some(c) = chars.next() {
            if !comment_ctx && c == '"' {
                let mut inner = String::new();
                let mut closed = false;
                while let Some(s) = chars.next() {
                    if s != '"' {
                        inner.push(s);
                    } else if chars.peek() == Some(&'"') {
                        chars.next();
                        inner.push_str("\"\"");
                    } else {
                        closed = true;
                        break;
                    }
                }
                let quoted = format!("\"{}{}", inner, if closed { "\"" } else { "" });
                if is_representable(&inner, code_page) {
                    rewritten.push_str(&quoted);
                    fallback.push_str(&quoted);
                    continue;
                }
                let lost: Vec<LossyChar> = inner
                    .chars()
                    .filter(|c| !char_ok(*c, code_page))
                    .map(|ch| LossyChar { line: idx + 1, ch })
                    .collect();
                let plain = replace_unmappable(&quoted, code_page);
                fallback.push_str(&plain);
                fallback_lossy.extend(lost.iter().cloned());
                if closed && !constant_ctx {
                    rewritten.push_str(&literal_to_expression(&inner, code_page));
                } else {
                    rewritten.push_str(&plain);
                    line_lossy.extend(lost);
                }
                continue;
            }
            if c == '\'' {
                comment_ctx = true;
            }
            let safe = if char_ok(c, code_page) {
                c
            } else {
                if !comment_ctx {
                    line_lossy.push(LossyChar { line: idx + 1, ch: c });
                    fallback_lossy.push(LossyChar { line: idx + 1, ch: c });
                }
                '?'
            };
            rewritten.push(safe);
            fallback.push(safe);
        }

        if rewritten != fallback && rewritten.chars().count() > MAX_VBA_LINE_CHARS {
            rewritten = fallback;
            line_lossy = fallback_lossy;
        }
        out.push(rewritten);
        lossy.extend(line_lossy);
        // A trailing ` _` continues the statement (and also a comment) on the next line.
        continues = line.trim_end().ends_with(" _");
    }
    (out.join("\n"), lossy)
}

/// Undoes [`make_code_page_safe`] for every line of `packaged` that still equals the rewritten form of a
/// line in `original`. Lines edited inside Office are left exactly as they are.
pub fn restore_original_lines(packaged: &str, original: &str, code_page: u16) -> String {
    let (safe, _) = make_code_page_safe(original, code_page);
    if safe == original {
        return packaged.to_string();
    }
    let mut by_safe: HashMap<String, VecDeque<&str>> = HashMap::new();
    for (s, o) in safe.split('\n').zip(original.split('\n')) {
        if s != o {
            by_safe.entry(s.to_string()).or_default().push_back(o);
            // Packages built by earlier versions contain HTML entities such as `&#10003;` instead
            let legacy = decode_mbcs(&encode_mbcs(o, code_page), code_page);
            if legacy != s {
                by_safe.entry(legacy).or_default().push_back(o);
            }
        }
    }
    packaged
        .split('\n')
        .map(|line| match by_safe.get_mut(line) {
            Some(q) if q.len() > 1 => q.pop_front().unwrap_or(line),
            Some(q) => q.front().copied().unwrap_or(line),
            None => line,
        })
        .collect::<Vec<_>>()
        .join("\n")
}

/// Formats a build warning for characters that could not be kept, or `None` when nothing was lost.
pub fn lossy_warning(file: &str, code_page: u16, lossy: &[LossyChar]) -> Option<String> {
    if lossy.is_empty() {
        return None;
    }
    let shown: Vec<String> = lossy
        .iter()
        .take(5)
        .map(|l| format!("第 {} 行「{}」(U+{:04X})", l.line, l.ch, l.ch as u32))
        .collect();
    Some(format!(
        "{}: {} 个字符无法用代码页 {} 表示，编译产物中已替换为 ?：{}{}",
        file,
        lossy.len(),
        code_page,
        shown.join("、"),
        if lossy.len() > 5 { " 等" } else { "" }
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn string_literals_become_chrw_and_restore() {
        let src = "x = \"✓ 已\"\"开\"\"启\" ' 注释 ✓\ny = \"中文\"\nz = \"a😀\"";
        let (safe, lossy) = make_code_page_safe(src, 936);
        assert_eq!(
            safe,
            "x = (ChrW(10003) & \" 已\"\"开\"\"启\") ' 注释 ?\ny = \"中文\"\nz = (\"a\" & ChrW(55357) & ChrW(56832))"
        );
        assert!(lossy.is_empty());
        assert_eq!(restore_original_lines(&safe, src, 936), src);
        let legacy = decode_mbcs(&encode_mbcs(src, 936), 936);
        assert!(legacy.contains("&#10003;"));
        assert_eq!(restore_original_lines(&legacy, src, 936), src);
    }

    #[test]
    fn constant_contexts_fall_back_and_are_reported() {
        let src = "Private Const A = _\n    \"✓\"\nSub S(Optional x As String = \"✓\")\nIf a = \"✓\" Then Exit Sub";
        let (safe, lossy) = make_code_page_safe(src, 936);
        assert_eq!(
            safe,
            "Private Const A = _\n    \"?\"\nSub S(Optional x As String = \"?\")\nIf a = (ChrW(10003)) Then Exit Sub"
        );
        assert_eq!(lossy.iter().map(|l| l.line).collect::<Vec<_>>(), vec![2, 3]);
        assert!(lossy_warning("m.bas", 936, &lossy).unwrap().contains("U+2713"));
    }

    #[test]
    fn characters_the_encoder_silently_folds_are_detected() {
        // Shift-JIS encodes the yen sign as a backslash
        let (safe, _) = make_code_page_safe("x = \"¥\"", 932);
        assert_eq!(safe, "x = (ChrW(165))");
    }

    #[test]
    fn overlong_lines_and_restored_edits() {
        let long = format!("x = \"{}\"", "✓".repeat(200));
        let (safe, lossy) = make_code_page_safe(&long, 936);
        assert_eq!(safe, format!("x = \"{}\"", "?".repeat(200)));
        assert_eq!(lossy.len(), 200);
        // Lines sharing one rewritten form are restored in order; edited lines stay untouched
        assert_eq!(restore_original_lines("' ?\n' ?\nnew", "' ✓\n' ✗", 936), "' ✓\n' ✗\nnew");
    }
}
