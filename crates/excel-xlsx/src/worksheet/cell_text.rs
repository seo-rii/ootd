//! Cell text in SpreadsheetML.
//!
//! XML cannot hold most control characters and reads a carriage return as a line feed, so the
//! format spells such a character `_xHHHH_` and the literal text `_x000D_` as `_x005F_x000D_`.

use office_common::decode_spreadsheet_text;
use quick_xml::escape::partial_escape;
use std::borrow::Cow;

/// The text a cell's `<v>` or `<t>` stands for.
pub(super) fn decode_cell_text(text: String) -> String {
    match decode_spreadsheet_text(&text) {
        Cow::Borrowed(_) => text,
        Cow::Owned(decoded) => decoded,
    }
}

pub(super) fn is_escape_sequence(text: &str) -> bool {
    let bytes = text.as_bytes();
    bytes.len() >= 7
        && bytes[0] == b'_'
        && bytes[1] == b'x'
        && bytes[2..6].iter().all(u8::is_ascii_hexdigit)
        && bytes[6] == b'_'
}

/// The XML content that stands for a cell's text.
pub(super) fn encode_cell_text(text: &str) -> Cow<'_, str> {
    let needs_escape = |ch: char| {
        (ch < '\u{20}' && !matches!(ch, '\t' | '\n')) || matches!(ch, '\u{fffe}' | '\u{ffff}')
    };
    if !text.contains(needs_escape) && !text.contains("_x") {
        return partial_escape(text);
    }
    let mut encoded = String::with_capacity(text.len() + 16);
    for (index, ch) in text.char_indices() {
        if needs_escape(ch) {
            encoded.push_str(&format!("_x{:04X}_", u32::from(ch)));
        } else if ch == '_' && is_escape_sequence(&text[index..]) {
            encoded.push_str("_x005F_");
        } else {
            encoded.push(ch);
        }
    }
    Cow::Owned(partial_escape(&encoded).into_owned())
}

/// Whether a `<t>` element needs `xml:space="preserve"` for Excel to keep all of its text.
pub(super) fn text_needs_space_preserved(text: &str) -> bool {
    text.starts_with([' ', '\t', '\n'])
        || text.ends_with([' ', '\t', '\n'])
        || text.contains(['\t', '\n'])
        || text.contains("  ")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn control_characters_and_literal_escapes_round_trip() {
        for (text, encoded) in [
            ("plain", "plain"),
            ("a\r\nb", "a_x000D_\nb"),
            ("a_x000D_b", "a_x005F_x000D_b"),
            ("a_x00zz_b", "a_x00zz_b"),
            ("\u{1}<&>", "_x0001_&lt;&amp;&gt;"),
            ("tab\tstays", "tab\tstays"),
            ("_x005F_", "_x005F_x005F_"),
        ] {
            assert_eq!(encode_cell_text(text), encoded, "{text:?}");
            let unescaped = quick_xml::escape::unescape(encoded).expect("valid XML text");
            assert_eq!(decode_cell_text(unescaped.into_owned()), text);
        }
        // A surrogate pair is one character, and half of one is left as it is spelled.
        assert_eq!(decode_cell_text("_xD83D__xDE00_".to_string()), "\u{1f600}");
        assert_eq!(decode_cell_text("_xD83D_".to_string()), "_xD83D_");
    }

    #[test]
    fn text_that_excel_would_trim_is_preserved() {
        for (text, preserved) in [
            ("a b", false),
            (" a", true),
            ("a ", true),
            ("a\nb", true),
            ("a  b", true),
            ("", false),
        ] {
            assert_eq!(text_needs_space_preserved(text), preserved, "{text:?}");
        }
    }
}
