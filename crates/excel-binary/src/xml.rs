//! Writes XML.

use std::fmt::{Display, Write};

pub(crate) const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
pub(crate) const RELATIONSHIPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A document that is written from its start to its end.
#[derive(Debug, Clone)]
pub(crate) struct Xml {
    text: String,
    open: Vec<&'static str>,
    /// Whether the last element still takes attributes.
    in_tag: bool,
}

impl Xml {
    pub fn new() -> Self {
        Self {
            text: "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n".to_string(),
            open: Vec::new(),
            in_tag: false,
        }
    }

    /// A piece of a document, which other pieces stand around.
    pub fn piece() -> Self {
        Self {
            text: String::new(),
            open: Vec::new(),
            in_tag: false,
        }
    }

    /// A piece that was written elsewhere.
    pub fn finished(text: String) -> Self {
        Self {
            text,
            ..Self::piece()
        }
    }

    /// The same document with other names for its elements, of which only the start differs.
    pub fn with_prefix(self, old: &str, new: &str) -> Self {
        debug_assert!(self.open.is_empty() && !self.in_tag);
        let text = self.text.replace(&format!("<{old}:"), &format!("<{new}:"));
        Self::finished(text.replace(&format!("</{old}:"), &format!("</{new}:")))
    }

    fn finish_tag(&mut self) {
        if std::mem::take(&mut self.in_tag) {
            self.text.push('>');
        }
    }

    /// Starts an element.
    pub fn start(&mut self, name: &'static str) -> &mut Self {
        self.finish_tag();
        self.text.push('<');
        self.text.push_str(name);
        self.open.push(name);
        self.in_tag = true;
        self
    }

    /// Gives an attribute to the element that was started last.
    pub fn attribute(&mut self, name: &str, value: impl Display) -> &mut Self {
        debug_assert!(self.in_tag);
        let start = self.text.len();
        let _ = write!(self.text, " {name}=\"{value}\"");
        let value_start = start + name.len() + 3;
        let value = &self.text[value_start..self.text.len() - 1];
        if value.contains(['&', '<', '>', '"', '\n', '\r', '\t']) || !value.chars().all(is_allowed)
        {
            let escaped = escape(value, true);
            self.text.truncate(value_start);
            self.text.push_str(&escaped);
            self.text.push('"');
        }
        self
    }

    /// Gives an attribute if there is a value for it.
    pub fn optional(&mut self, name: &str, value: Option<impl Display>) -> &mut Self {
        if let Some(value) = value {
            self.attribute(name, value);
        }
        self
    }

    /// Gives a yes or no attribute if it is not what the format takes for granted.
    pub fn flag(&mut self, name: &str, value: bool, default: bool) -> &mut Self {
        if value != default {
            self.attribute(name, u8::from(value));
        }
        self
    }

    pub fn text(&mut self, text: &str) -> &mut Self {
        self.finish_tag();
        self.text.push_str(&escape(text, false));
        self
    }

    /// Puts a finished piece into the element.
    pub fn insert(&mut self, piece: Xml) -> &mut Self {
        debug_assert!(piece.open.is_empty() && !piece.in_tag);
        if !piece.text.is_empty() {
            self.finish_tag();
            self.text.push_str(&piece.text);
        }
        self
    }

    /// Ends the element that was started last.
    pub fn end(&mut self) -> &mut Self {
        let name = self.open.pop().expect("an element to end");
        if std::mem::take(&mut self.in_tag) {
            self.text.push_str("/>");
        } else {
            self.text.push_str("</");
            self.text.push_str(name);
            self.text.push('>');
        }
        self
    }

    /// An element with a text in it. Those of spreadsheets, which have no prefix, say that spaces
    /// around the text count. Those of drawings and charts cannot, and Excel keeps their spaces.
    pub fn element(&mut self, name: &'static str, text: &str) -> &mut Self {
        self.start(name);
        let has_spaces = text.trim_matches([' ', '\t', '\n', '\r']).len() != text.len();
        if has_spaces && !name.contains(':') {
            self.attribute("xml:space", "preserve");
        }
        self.text(text).end()
    }

    /// An element with one attribute that is called `val`.
    pub fn value(&mut self, name: &'static str, value: impl Display) -> &mut Self {
        self.start(name).attribute("val", value).end()
    }

    pub fn is_empty(&self) -> bool {
        self.text.is_empty()
    }

    pub fn into_bytes(self) -> Vec<u8> {
        debug_assert!(self.open.is_empty(), "{:?}", self.open);
        self.text.into_bytes()
    }

    #[cfg(test)]
    pub fn as_str(&self) -> &str {
        &self.text
    }
}

fn is_allowed(character: char) -> bool {
    !matches!(character, '\0'..='\u{8}' | '\u{b}' | '\u{c}' | '\u{e}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}')
}

fn escape(text: &str, is_attribute: bool) -> String {
    let mut escaped = String::with_capacity(text.len());
    for character in text.chars() {
        match character {
            '&' => escaped.push_str("&amp;"),
            '<' => escaped.push_str("&lt;"),
            '>' => escaped.push_str("&gt;"),
            '"' if is_attribute => escaped.push_str("&quot;"),
            '\t' | '\n' if is_attribute => {
                let _ = write!(escaped, "&#{};", u32::from(character));
            }
            '\r' => escaped.push_str("&#13;"),
            character if is_allowed(character) => escaped.push(character),
            _ => escaped.push(char::REPLACEMENT_CHARACTER),
        }
    }
    escaped
}

/// A text of the type `ST_Xstring`: characters that XML does not allow are written by number.
pub(crate) fn xstring(text: &str) -> String {
    let mut written = String::with_capacity(text.len());
    for (index, character) in text.char_indices() {
        if !is_allowed(character) || character == '\r' || is_escape(&text[index..]) {
            let _ = write!(written, "_x{:04X}_", u32::from(character));
        } else {
            written.push(character);
        }
    }
    written
}

/// Whether a text begins with what would be read as a character by number.
fn is_escape(text: &str) -> bool {
    let bytes = text.as_bytes();
    bytes.len() >= 7
        && bytes.starts_with(b"_x")
        && bytes[6] == b'_'
        && bytes[2..6].iter().all(u8::is_ascii_hexdigit)
}

/// A number, as short as it can be without losing anything.
pub(crate) fn number(value: f64) -> String {
    if value == 0.0 {
        return "0".to_string();
    }
    if (1e-5..1e15).contains(&value.abs()) {
        return value.to_string();
    }
    let written = format!("{value:E}");
    match written.split_once('E') {
        Some((digits, exponent)) if !exponent.starts_with('-') => format!("{digits}E+{exponent}"),
        _ => written,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn elements_have_attributes_and_text() {
        let mut xml = Xml::piece();
        xml.start("a")
            .attribute("b", "1 < \"2\"\n")
            .flag("c", true, false);
        xml.flag("d", true, true).optional("e", None::<u8>);
        xml.element("t", " x & y")
            .element("a:t", " z")
            .value("v", 3)
            .end();
        assert_eq!(
            xml.as_str(),
            "<a b=\"1 &lt; &quot;2&quot;&#10;\" c=\"1\"><t xml:space=\"preserve\"> x &amp; y</t>\
             <a:t> z</a:t><v val=\"3\"/></a>"
        );
    }

    #[test]
    fn characters_that_xml_does_not_allow_are_written_by_number() {
        assert_eq!(xstring("a\u{1}b\r\n"), "a_x0001_b_x000D_\n");
        assert_eq!(xstring("_x0041_ _x41_"), "_x005F_x0041_ _x41_");
        assert_eq!(xstring("ä_"), "ä_");
    }

    #[test]
    fn numbers_keep_their_digits() {
        for (value, text) in [
            (0.1 + 0.2, "0.30000000000000004"),
            (1e20, "1E+20"),
            (-2.5e-9, "-2.5E-9"),
            (1_234_567.0, "1234567"),
            (-0.0, "0"),
        ] {
            assert_eq!(number(value), text);
        }
    }
}
