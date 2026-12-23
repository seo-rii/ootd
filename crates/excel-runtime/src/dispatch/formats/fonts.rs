//! How much room text takes, for sizes that are fitted to it.
//!
//! This reads no font file. It has the widths of the letters of three fonts, and takes other fonts
//! for one of them, wider or narrower. Excel measures with the fonts and the screen of its machine,
//! so what it fits differs from one machine to another, too.

use excel_xlsx::CellFont;

/// The size of a font for which nothing says one, in points.
const DEFAULT_SIZE: f64 = 11.0;
const PIXELS_PER_POINT: f64 = 96.0 / 72.0;
/// The pixels of a font of 11 points.
const PIXELS_OF_11: f64 = 15.0;

/// The widths of the characters from space to `~` in thousandths of the font's size.
type Advances = [u16; 95];

// Those of Carlito, Liberation Sans, and Liberation Serif, which are made to be as wide as Calibri,
// Arial, and Times New Roman.
const CALIBRI: Advances = [
    226, 326, 401, 498, 507, 715, 682, 221, 303, 303, 498, 498, 250, 306, 252, 386, 507, 507, 507,
    507, 507, 507, 507, 507, 507, 507, 268, 268, 498, 498, 498, 463, 894, 579, 544, 533, 615, 488,
    459, 631, 623, 252, 319, 520, 420, 855, 646, 662, 517, 673, 543, 459, 487, 642, 567, 890, 519,
    487, 468, 307, 386, 307, 498, 498, 291, 479, 525, 423, 525, 498, 305, 471, 525, 229, 239, 455,
    229, 799, 525, 527, 525, 525, 349, 391, 335, 525, 452, 715, 433, 453, 395, 314, 460, 314, 498,
];
const CALIBRI_BOLD: Advances = [
    226, 326, 438, 498, 507, 729, 705, 233, 312, 312, 498, 498, 258, 306, 267, 430, 507, 507, 507,
    507, 507, 507, 507, 507, 507, 507, 276, 276, 498, 498, 498, 463, 898, 606, 561, 529, 630, 488,
    459, 637, 631, 267, 331, 547, 423, 874, 659, 676, 532, 686, 563, 473, 495, 653, 591, 906, 551,
    520, 478, 325, 430, 325, 498, 498, 300, 494, 537, 418, 537, 503, 316, 474, 537, 246, 255, 480,
    246, 813, 537, 538, 537, 537, 355, 399, 347, 537, 473, 745, 459, 474, 397, 344, 475, 344, 498,
];
const ARIAL: Advances = [
    278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556,
    556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667,
    611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667,
    667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500,
    222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];
const ARIAL_BOLD: Advances = [
    278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556,
    556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667,
    611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667,
    667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556,
    278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584,
];
const TIMES: Advances = [
    250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278, 500, 500, 500,
    500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444, 921, 722, 667, 667, 722, 611,
    556, 722, 722, 333, 389, 722, 611, 889, 722, 722, 556, 722, 667, 556, 611, 722, 722, 944, 722,
    722, 611, 333, 278, 333, 469, 500, 333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500,
    278, 778, 500, 500, 500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541,
];
const TIMES_BOLD: Advances = [
    250, 333, 555, 500, 500, 1000, 833, 278, 333, 333, 500, 570, 250, 333, 250, 278, 500, 500, 500,
    500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500, 930, 722, 667, 722, 722, 667,
    611, 778, 778, 389, 500, 778, 667, 944, 722, 778, 611, 778, 722, 556, 667, 722, 722, 1000, 722,
    722, 667, 333, 278, 333, 581, 500, 333, 500, 556, 444, 556, 444, 333, 500, 556, 278, 333, 556,
    278, 833, 556, 500, 556, 556, 444, 389, 333, 556, 500, 722, 500, 500, 444, 394, 220, 394, 520,
];

/// The letters without accents that stand for U+00C0 to U+017F.
const LATIN: &str = "AAAAAAMCEEEEIIIIDNOOOOO+OUUUUYPbaaaaaamceeeeiiiionooooo+ouuuuypyAaAaAaCcCcCcCcDdDdEeEeEeEeEeGgGgGgGgHhHhIiIiIiIiIiUnJjKkkLlLlLlLlLlNnNnNnnNnOoOoOoWmRrRrRrSsSsSsSsTtTtTtUuUuUuUuUuUuWwYyYZzZzZzf";

/// The font whose letters another font's are like.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Shape {
    Calibri,
    Arial,
    Times,
    /// All characters are this wide.
    Fixed(f64),
}

/// How high a line of text is, in pixels, by the pixels of the font.
#[derive(Debug, Clone, Copy, PartialEq)]
enum LineHeight {
    /// Both parts of the font rounded, and two pixels.
    Parts { ascent: f64, descent: f64 },
    /// So many times the font, and some pixels.
    Times(f64, f64),
}

const CALIBRI_LINES: LineHeight = LineHeight::Parts {
    ascent: 0.952,
    descent: 0.2686,
};
const LATIN_LINES: LineHeight = LineHeight::Times(1.225, 1.6);

#[derive(Debug, Clone, Copy, PartialEq)]
struct Family {
    shape: Shape,
    /// How wide the letters are next to those of `shape`.
    scale: f64,
    /// How wide a digit is next to the size of the font.
    digit: f64,
    line: LineHeight,
}

fn family(name: &str) -> Family {
    use Shape::{Arial, Calibri, Fixed, Times};
    let (shape, scale, digit, line) = match name.to_lowercase().as_str() {
        "arial" | "arial cyr" | "arial unicode ms" | "helvetica" | "liberation sans"
        | "ms sans serif" => (Arial, 1.0, 0.556, LATIN_LINES),
        "arial narrow" => (Arial, 0.82, 0.456, LATIN_LINES),
        "century gothic" => (Arial, 1.06, 0.554, LATIN_LINES),
        "verdana" | "dejavu sans" => (Arial, 1.144, 0.636, LATIN_LINES),
        "tahoma" | "trebuchet ms" | "franklin gothic book" => (Arial, 0.97, 0.546, LATIN_LINES),
        "segoe ui" | "malgun gothic" | "맑은 고딕" | "microsoft yahei" | "微软雅黑" => {
            (Arial, 0.97, 0.546, LineHeight::Times(1.33, 2.5))
        }
        "yu gothic" | "游ゴシック" => (Arial, 0.97, 0.546, LineHeight::Times(1.55, 2.0)),
        "ms pgothic"
        | "ｍｓ ｐゴシック"
        | "simsun"
        | "宋体"
        | "dotum"
        | "돋움"
        | "gulim"
        | "굴림" => (Arial, 0.97, 0.546, LineHeight::Times(1.0, 3.0)),
        "ms gothic" | "ｍｓ ゴシック" => (Fixed(0.5), 1.0, 0.5, LineHeight::Times(1.0, 3.0)),
        "times new roman" | "liberation serif" => (Times, 1.0, 0.5, LATIN_LINES),
        "cambria" | "constantia" | "book antiqua" | "palatino linotype" | "century" => {
            (Times, 1.08, 0.554, LATIN_LINES)
        }
        "georgia" => (Times, 1.16, 0.614, LATIN_LINES),
        "courier new" | "liberation mono" => (Fixed(0.6), 1.0, 0.6, LATIN_LINES),
        "consolas" => (Fixed(0.55), 1.0, 0.55, LATIN_LINES),
        "lucida console" | "lucida sans typewriter" => (Fixed(0.602), 1.0, 0.602, LATIN_LINES),
        _ => (Calibri, 1.0, 0.507, CALIBRI_LINES),
    };
    Family {
        shape,
        scale,
        digit,
        line,
    }
}

/// Whether a character fills a square, as those of East Asian scripts do.
fn is_square(character: char) -> bool {
    matches!(u32::from(character),
        0x1100..=0x115F | 0x2E80..=0xA4CF | 0xAC00..=0xD7A3 | 0xF900..=0xFAFF | 0xFE30..=0xFE6F
            | 0xFF01..=0xFF60 | 0xFFE0..=0xFFE6 | 0x1F300..=0x1FAFF | 0x20000..=0x3FFFF)
}

/// A font at one size, with what its characters take in pixels.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct TextFont {
    family: Family,
    pixels: f64,
    advances: &'static Advances,
}

impl TextFont {
    pub(super) fn new(font: &CellFont) -> Self {
        let family = family(font.name.as_deref().unwrap_or_default());
        Self {
            family,
            pixels: (font.size.unwrap_or(DEFAULT_SIZE) * PIXELS_PER_POINT)
                .round()
                .max(1.0),
            advances: match (family.shape, font.bold) {
                (Shape::Calibri, false) => &CALIBRI,
                (Shape::Calibri, true) => &CALIBRI_BOLD,
                (Shape::Times, false) => &TIMES,
                (Shape::Times, true) => &TIMES_BOLD,
                (_, false) => &ARIAL,
                (_, true) => &ARIAL_BOLD,
            },
        }
    }

    /// Whether this is the font that Excel has started workbooks with since 2007. At this size its
    /// letters do not have the widths that rounding gives.
    fn is_calibri_11(&self) -> bool {
        self.family.shape == Shape::Calibri && self.pixels == PIXELS_OF_11
    }

    /// The width of a digit, which the widths of columns count in when this is the font of the
    /// default style.
    pub(super) fn digit_width(&self) -> f64 {
        if self.is_calibri_11() {
            7.0
        } else {
            (self.family.digit * self.pixels).round().max(1.0)
        }
    }

    pub(super) fn line_height(&self) -> f64 {
        match self.family.line {
            LineHeight::Parts { ascent, descent } => {
                (ascent * self.pixels).round() + (descent * self.pixels).round() + 2.0
            }
            LineHeight::Times(scale, more) => (scale * self.pixels + more).floor(),
        }
    }

    pub(super) fn character_width(&self, character: char) -> f64 {
        let fixed = match self.family.shape {
            Shape::Fixed(width) => Some((width * self.pixels).round()),
            _ => None,
        };
        let ascii = |character: char| match character {
            ' '..='~' => self.advances[character as usize - 32],
            _ => 0,
        };
        let thousandths = match character {
            'i' | 'l' if self.is_calibri_11() && self.advances == &CALIBRI => return 4.0,
            'M' if self.is_calibri_11() && self.advances == &CALIBRI => return 12.0,
            'U' if self.is_calibri_11() && self.advances == &CALIBRI => return 9.0,
            'x' | '$' if self.is_calibri_11() => return 7.0,
            'e' if self.is_calibri_11() => return 8.0,
            '\0'..='\u{1F}' | '\u{7F}'..='\u{9F}' | '\u{AD}' => return 0.0,
            // Marks that go over other letters, and characters that show nothing.
            '\u{300}'..='\u{36F}'
            | '\u{200B}'..='\u{200F}'
            | '\u{202A}'..='\u{202E}'
            | '\u{2060}'..='\u{2064}'
            | '\u{FE00}'..='\u{FE0F}'
            | '\u{FEFF}' => return 0.0,
            _ if is_square(character) => return self.pixels,
            _ if fixed.is_some() => return fixed.unwrap_or_default(),
            '0'..='9' => return self.digit_width(),
            '\u{C0}'..='\u{17F}' => {
                let index = character as usize - 0xC0;
                return self.character_width(char::from(LATIN.as_bytes()[index]));
            }
            ' '..='~' => ascii(character),
            '\u{A0}' => ascii(' '),
            '\u{2018}' | '\u{2019}' | '\u{B7}' | '\u{2024}' => ascii('\''),
            '\u{201C}' | '\u{201D}' => ascii('"'),
            '\u{2014}' | '\u{2026}' | '\u{2030}' | '\u{2122}' => 950,
            '\u{FF61}'..='\u{FF9F}' => 500,
            _ if character.is_uppercase() => ascii('N'),
            _ => ascii('o'),
        };
        (f64::from(thousandths) / 1000.0 * self.family.scale * self.pixels).round()
    }

    /// The width of text on one line.
    pub(super) fn text_width(&self, text: &str) -> f64 {
        text.chars()
            .map(|character| self.character_width(character))
            .sum()
    }

    /// How many lines text takes when it may be `room` wide, and how wide the widest of them is.
    pub(super) fn wrapped(&self, text: &str, room: f64) -> (u32, f64) {
        let mut lines = 0;
        let mut widest = 0.0_f64;
        for paragraph in text.split('\n') {
            // How far the line goes, and how far without the spaces at its end.
            let (mut end, mut end_of_word) = (0.0, 0.0);
            let mut rest = paragraph;
            while !rest.is_empty() {
                let (word, next) = split_word(rest);
                rest = next;
                let shown = self.text_width(word.trim_end_matches(' '));
                if end > 0.0 && end + shown > room {
                    lines += 1;
                    widest = widest.max(end_of_word);
                    end = 0.0;
                }
                if shown > room {
                    // A word that is too long goes on in the next line.
                    for character in word.chars() {
                        let width = self.character_width(character);
                        if end > 0.0 && end + width > room {
                            lines += 1;
                            widest = widest.max(end);
                            end = 0.0;
                        }
                        end += width;
                    }
                    end_of_word = end;
                } else {
                    end_of_word = end + shown;
                    end += self.text_width(word);
                }
            }
            lines += 1;
            widest = widest.max(end_of_word);
        }
        (lines, widest)
    }
}

/// Splits text after the first place where a line can end: spaces, a hyphen, or a character of an
/// East Asian script.
fn split_word(text: &str) -> (&str, &str) {
    let mut has_spaces = false;
    let mut last = None;
    for (index, character) in text.char_indices() {
        if has_spaces && character != ' ' {
            return text.split_at(index);
        }
        if character != ' ' && (last == Some('-') || last.is_some_and(is_square)) {
            return text.split_at(index);
        }
        if last.is_some() && is_square(character) {
            return text.split_at(index);
        }
        has_spaces = character == ' ';
        last = Some(character);
    }
    (text, "")
}

#[cfg(test)]
mod tests {
    use super::*;

    fn font(name: &str, size: f64, bold: bool) -> TextFont {
        TextFont::new(&CellFont {
            name: Some(name.to_string()),
            size: Some(size),
            bold,
            ..CellFont::default()
        })
    }

    #[test]
    fn digits_are_as_wide_as_in_files_that_excel_wrote() {
        for (name, size, width) in [
            ("Calibri", 8.0, 6.0),
            ("Calibri", 10.0, 7.0),
            ("Calibri", 11.0, 7.0),
            ("Calibri", 12.0, 8.0),
            ("Aptos Narrow", 11.0, 7.0),
            ("Arial", 8.0, 6.0),
            ("Arial", 10.0, 7.0),
            ("Arial", 12.0, 9.0),
            ("Arial", 18.0, 13.0),
            ("Cambria", 11.0, 8.0),
            ("Century Gothic", 9.0, 7.0),
            ("맑은 고딕", 11.0, 8.0),
            ("宋体", 11.0, 8.0),
        ] {
            assert_eq!(
                font(name, size, false).digit_width(),
                width,
                "{name} {size}"
            );
        }
    }

    #[test]
    fn lines_are_as_high_as_in_files_that_excel_wrote() {
        for (name, heights) in [
            (
                "Calibri",
                &[
                    (8.0, 15.0),
                    (10.0, 17.0),
                    (11.0, 20.0),
                    (12.0, 21.0),
                    (13.0, 23.0),
                    (14.0, 25.0),
                    (16.0, 28.0),
                    (18.0, 31.0),
                    (20.0, 35.0),
                    (22.0, 38.0),
                ][..],
            ),
            (
                "Arial",
                &[
                    (8.0, 15.0),
                    (9.0, 16.0),
                    (10.0, 17.0),
                    (11.0, 19.0),
                    (13.0, 22.0),
                    (14.0, 24.0),
                    (16.0, 27.0),
                    (18.0, 31.0),
                ],
            ),
            (
                "Times New Roman",
                &[(12.0, 21.0), (16.0, 27.0), (18.0, 31.0), (26.0, 44.0)],
            ),
            ("Verdana", &[(10.0, 17.0), (12.0, 21.0)]),
            ("맑은 고딕", &[(11.0, 22.0)]),
            ("游ゴシック", &[(11.0, 25.0)]),
            ("宋体", &[(11.0, 18.0)]),
        ] {
            for &(size, height) in heights {
                assert_eq!(
                    font(name, size, false).line_height(),
                    height,
                    "{name} {size}"
                );
            }
        }
    }

    #[test]
    fn widths_of_text_are_those_that_excel_measured() {
        // Columns that Excel fitted to these are 7 pixels wider.
        let calibri = font("Calibri", 11.0, false);
        for (text, width) in [
            ("Fax", 21.0),
            ("State", 32.0),
            ("Hello", 33.0),
            ("World", 38.0),
            ("1234567", 49.0),
            ("Total Sales", 66.0),
            ("http://a.b/", 67.0),
        ] {
            assert_eq!(calibri.text_width(text), width, "{text}");
        }
        let arial = font("Arial", 10.0, false);
        assert_eq!(arial.text_width("Attn Line"), 52.0);
        assert_eq!(arial.text_width("ShipAgency"), 70.0);
        let bold = font("Calibri", 11.0, true);
        assert_eq!(bold.text_width("Division A"), 62.0);
        // Accents take no room, and characters of East Asian scripts fill a square.
        assert_eq!(calibri.text_width("é\u{301}"), calibri.text_width("e"));
        assert_eq!(calibri.text_width("하천"), 30.0);
        assert_eq!(font("Courier New", 10.0, false).text_width("iWé."), 32.0);
    }

    #[test]
    fn text_is_wrapped_between_words_and_within_long_ones() {
        let font = font("Calibri", 11.0, false);
        let wide = |text: &str| font.text_width(text);
        assert_eq!(font.wrapped("", 50.0), (1, 0.0));
        assert_eq!(font.wrapped("one two", 200.0), (1, wide("one two")));
        assert_eq!(font.wrapped("one two", 35.0), (2, wide("two")));
        assert_eq!(font.wrapped("one\ntwo ", 200.0), (2, wide("two")));
        assert_eq!(font.wrapped("one\n", 200.0), (2, wide("one")));
        assert_eq!(font.wrapped("well-known", 45.0), (2, wide("known")));
        assert_eq!(font.wrapped("1234567", 21.0), (3, 21.0));
        assert_eq!(font.wrapped("가나다 라", 35.0), (2, 33.0));
        // What was fitted to its lines keeps them.
        let (lines, widest) = font.wrapped("Phone # with area code", 90.0);
        assert_eq!(
            font.wrapped("Phone # with area code", widest),
            (lines, widest)
        );
    }
}
