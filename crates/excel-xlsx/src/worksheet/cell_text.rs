//! Cell text in SpreadsheetML.
//!
//! XML cannot hold most control characters and reads a carriage return as a line feed, so the
//! format spells such a character `_xHHHH_` and the literal text `_x000D_` as `_x005F_x000D_`.

use office_common::decode_spreadsheet_text;
use quick_xml::escape::partial_escape;
use std::borrow::Cow;

/// The text a cell's `<v>` or `<t>` stands for.
pub(crate) fn decode_cell_text(text: String) -> String {
    match decode_spreadsheet_text(&text) {
        Cow::Borrowed(_) => text,
        Cow::Owned(decoded) => decoded,
    }
}

fn is_escape_sequence(text: &str) -> bool {
    let bytes = text.as_bytes();
    bytes.len() >= 7
        && bytes[0] == b'_'
        && bytes[1] == b'x'
        && bytes[2..6].iter().all(u8::is_ascii_hexdigit)
        && bytes[6] == b'_'
}

/// Whether XML cannot hold a character at all, or reads it as another one.
fn has_no_xml_form(ch: char) -> bool {
    (ch < '\u{20}' && !matches!(ch, '\t' | '\n')) || matches!(ch, '\u{fffe}' | '\u{ffff}')
}

/// The text with the characters that XML cannot hold spelled out.
pub(crate) fn encode_control_characters(text: &str) -> Cow<'_, str> {
    if !text.contains(has_no_xml_form) && !text.contains("_x") {
        return Cow::Borrowed(text);
    }
    let mut encoded = String::with_capacity(text.len() + 16);
    for (index, ch) in text.char_indices() {
        if has_no_xml_form(ch) {
            encoded.push_str(&format!("_x{:04X}_", u32::from(ch)));
        } else if ch == '_' && is_escape_sequence(&text[index..]) {
            encoded.push_str("_x005F_");
        } else {
            encoded.push(ch);
        }
    }
    Cow::Owned(encoded)
}

/// The XML content that stands for a cell's text.
pub(crate) fn encode_cell_text(text: &str) -> Cow<'_, str> {
    match encode_control_characters(text) {
        Cow::Borrowed(text) => partial_escape(text),
        Cow::Owned(encoded) => Cow::Owned(partial_escape(&encoded).into_owned()),
    }
}

/// The text of a name, a label, or a filter's value in an attribute, where line breaks are spelled
/// like the other control characters.
pub(super) fn encode_attribute_text(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    for (index, ch) in text.char_indices() {
        if has_no_xml_form(ch) || matches!(ch, '\t' | '\n') {
            output.push_str(&format!("_x{:04x}_", u32::from(ch)));
        } else if ch == '_' && is_escape_sequence(&text[index..]) {
            output.push_str("_x005f_");
        } else {
            output.push(ch);
        }
    }
    output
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
    fn attributes_spell_every_character_that_xml_changes() {
        for (text, encoded) in [
            ("plain", "plain"),
            ("a\tb\r\nc", "a_x0009_b_x000d__x000a_c"),
            ("\u{1b}\u{fffe}\u{ffff}", "_x001b__xfffe__xffff_"),
            ("_x0041_", "_x005f_x0041_"),
        ] {
            assert_eq!(encode_attribute_text(text), encoded, "{text:?}");
            assert_eq!(decode_cell_text(encoded.to_string()), text);
        }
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
