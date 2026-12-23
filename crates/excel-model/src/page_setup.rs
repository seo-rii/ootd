//! How a sheet is printed: its paper, margins, scaling, headers, and footers.
//!
//! The print area and the rows and columns that repeat on each page are defined names.

use crate::WorksheetData;

/// The distances from the edges of the paper, in inches.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct PageMargins {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

impl Default for PageMargins {
    fn default() -> Self {
        Self {
            left: 0.7,
            right: 0.7,
            top: 0.75,
            bottom: 0.75,
            header: 0.3,
            footer: 0.3,
        }
    }
}

/// Where notes are printed.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PrintedNotes {
    #[default]
    None,
    AsDisplayed,
    AtEnd,
}

/// What is printed in the place of an error value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PrintedErrors {
    #[default]
    Displayed,
    Blank,
    Dash,
    NotAvailable,
}

/// The pages that headers and footers are for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PageKind {
    /// Every page, or the odd ones where even pages differ.
    Odd,
    Even,
    First,
}

/// The third of a header or a footer that a text is in.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PageSection {
    Left,
    Center,
    Right,
}

/// A header and a footer with the codes of their three sections, as in `&LName&RPage &P`.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct PageTexts {
    pub header: String,
    pub footer: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct HeadersFooters {
    pub odd: PageTexts,
    pub even: PageTexts,
    pub first: PageTexts,
    pub even_differs: bool,
    pub first_differs: bool,
    pub scales_with_document: bool,
    pub aligns_with_margins: bool,
}

impl Default for HeadersFooters {
    fn default() -> Self {
        Self {
            odd: PageTexts::default(),
            even: PageTexts::default(),
            first: PageTexts::default(),
            even_differs: false,
            first_differs: false,
            scales_with_document: true,
            aligns_with_margins: true,
        }
    }
}

impl HeadersFooters {
    pub fn texts(&self, kind: PageKind) -> &PageTexts {
        match kind {
            PageKind::Odd => &self.odd,
            PageKind::Even => &self.even,
            PageKind::First => &self.first,
        }
    }

    pub fn texts_mut(&mut self, kind: PageKind) -> &mut PageTexts {
        match kind {
            PageKind::Odd => &mut self.odd,
            PageKind::Even => &mut self.even,
            PageKind::First => &mut self.first,
        }
    }
}

/// How a sheet is printed.
#[derive(Debug, Clone, PartialEq)]
pub struct PageSetup {
    pub margins: PageMargins,
    pub is_centered_horizontally: bool,
    pub is_centered_vertically: bool,
    pub prints_gridlines: bool,
    pub prints_headings: bool,
    pub paper_size: u32,
    pub is_landscape: bool,
    /// In percent. A sheet that fits a number of pages does not use it.
    pub scale: u32,
    pub fits_pages: bool,
    /// The pages that the sheet fits, or zero for as many as it takes.
    pub pages_wide: u32,
    pub pages_tall: u32,
    /// The number of the first page, or nothing where it follows from what is printed before.
    pub first_page_number: Option<i32>,
    pub goes_over_then_down: bool,
    pub is_black_and_white: bool,
    pub is_draft: bool,
    pub notes: PrintedNotes,
    pub errors: PrintedErrors,
    /// In dots per inch, or a negative number for a quality that the printer defines.
    pub horizontal_quality: i32,
    pub vertical_quality: i32,
    pub headers_footers: HeadersFooters,
}

impl Default for PageSetup {
    fn default() -> Self {
        Self {
            margins: PageMargins::default(),
            is_centered_horizontally: false,
            is_centered_vertically: false,
            prints_gridlines: false,
            prints_headings: false,
            paper_size: 1,
            is_landscape: false,
            scale: 100,
            fits_pages: false,
            pages_wide: 1,
            pages_tall: 1,
            first_page_number: None,
            goes_over_then_down: false,
            is_black_and_white: false,
            is_draft: false,
            notes: PrintedNotes::default(),
            errors: PrintedErrors::default(),
            horizontal_quality: 600,
            vertical_quality: 600,
            headers_footers: HeadersFooters::default(),
        }
    }
}

impl WorksheetData {
    pub fn page_setup(&self) -> &PageSetup {
        &self.structural_owners.page_setup
    }

    /// Changes how the sheet is printed.
    pub fn change_page_setup(&mut self, change: impl FnOnce(&mut PageSetup)) -> bool {
        let mut setup = self.structural_owners.page_setup.clone();
        change(&mut setup);
        if setup == self.structural_owners.page_setup {
            return false;
        }
        self.structural_owners.page_setup = setup;
        self.layout_changes.page_setup = true;
        true
    }
}

/// The left, center, and right texts of a header or a footer. What comes before the first section
/// code is in the center, and a section that comes twice has both texts.
pub fn page_sections(text: &str) -> [String; 3] {
    let mut sections = [const { String::new() }; 3];
    let mut current = PageSection::Center as usize;
    let mut chars = text.chars();
    while let Some(ch) = chars.next() {
        if ch != '&' {
            sections[current].push(ch);
            continue;
        }
        match chars.next() {
            Some('L') => current = PageSection::Left as usize,
            Some('C') => current = PageSection::Center as usize,
            Some('R') => current = PageSection::Right as usize,
            // The name of a font can have an ampersand.
            Some('"') => {
                sections[current].push_str("&\"");
                for ch in chars.by_ref() {
                    sections[current].push(ch);
                    if ch == '"' {
                        break;
                    }
                }
            }
            code => {
                sections[current].push('&');
                sections[current].extend(code);
            }
        }
    }
    sections
}

/// The header or the footer that has another text in one of its sections.
pub fn with_page_section(text: &str, section: PageSection, new: &str) -> String {
    let mut sections = page_sections(text);
    sections[section as usize] = new.to_string();
    let mut joined = String::new();
    for (code, text) in ["&L", "&C", "&R"].into_iter().zip(sections) {
        if !text.is_empty() {
            joined.push_str(code);
            joined.push_str(&text);
        }
    }
    joined
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_header_comes_apart_into_its_sections_and_back() {
        for (text, expected) in [
            ("", ["", "", ""]),
            ("Page &P", ["", "Page &P", ""]),
            ("&LName&C&A&RPage &P of &N", ["Name", "&A", "Page &P of &N"]),
            ("&A&RPage &P", ["", "&A", "Page &P"]),
            // Section codes work in any order, and one that comes again goes on.
            ("&Rr&La&Cc&Lb", ["ab", "c", "r"]),
            ("&LR&&D&&C", ["R&&D&&C", "", ""]),
            ("&C&\"A&C,Bold\"&12x&\"", ["", "&\"A&C,Bold\"&12x&\"", ""]),
            ("&Lend&", ["end&", "", ""]),
        ] {
            assert_eq!(page_sections(text), expected, "{text}");
        }
        assert_eq!(
            with_page_section("Page &P", PageSection::Left, "x"),
            "&Lx&CPage &P"
        );
        assert_eq!(
            with_page_section("&Lx&CPage &P", PageSection::Center, ""),
            "&Lx"
        );
        assert_eq!(with_page_section("&Rx", PageSection::Right, ""), "");
    }
}
