//! How a sheet is printed: `PageSetup`, with `Page` and `HeaderFooter` for the pages that differ.

use super::super::calc::{
    FormulaEvalError, FormulaEvaluator, format_rect_address_with_flags,
    formula_sheet_address_qualifier,
};
use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{
    Place, argument, bool_arg, integer_arg, no_arguments, number, number_arg, refused,
};
use excel_model::{
    PageKind, PageSection, PageSetup, PrintedErrors, PrintedNotes, page_sections, text_length,
    with_page_section,
};
use office_common::{
    ExcelLimits, NameScope, OmArray, OmError, OmResult, OmValue, Rect, SheetId, SheetKind,
    WorkbookHandle,
};

const PRINT_AREA: &str = "_xlnm.Print_Area";
const PRINT_TITLES: &str = "_xlnm.Print_Titles";

const POINTS_PER_INCH: f64 = 72.0;
/// The first margin, in inches, that is too wide for Excel.
const MARGIN_END: f64 = 49.0;
const XL_AUTOMATIC: i32 = -4105;
/// The most characters of a header or a footer, codes included.
const LONGEST_HEADER: usize = 255;
const LAST_PAGE_NUMBER: i32 = 32767;
/// The last paper that has a number of its own, and the one for a size that the user chose.
const LAST_PAPER: i32 = 118;
const PAPER_USER: i32 = 256;

/// `XlPrintLocation`.
const NOTES: [(PrintedNotes, i32); 3] = [
    (PrintedNotes::None, -4142),
    (PrintedNotes::AtEnd, 1),
    (PrintedNotes::AsDisplayed, 16),
];

/// `XlPrintErrors`, from zero on.
const ERRORS: [PrintedErrors; 4] = [
    PrintedErrors::Displayed,
    PrintedErrors::Blank,
    PrintedErrors::Dash,
    PrintedErrors::NotAvailable,
];

/// The members that have no place in the file of a chart sheet.
const WORKSHEET_ONLY: [&str; 16] = [
    "CenterHorizontally",
    "CenterVertically",
    "FitToPagesTall",
    "FitToPagesWide",
    "Order",
    "PrintArea",
    "PrintComments",
    "PrintErrors",
    "PrintGridlines",
    "PrintHeadings",
    "PrintNotes",
    "PrintTitleColumns",
    "PrintTitleRows",
    "Zoom",
    "EvenPage",
    "FirstPage",
];

/// What an object stands for in the page setup of a sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PagePart {
    Setup,
    /// The headers and footers of the first or the even pages.
    Page(PageKind),
    Text(PageKind, PageText),
}

/// A third of a header or a footer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct PageText {
    section: PageSection,
    is_footer: bool,
}

impl PagePart {
    fn name(self) -> &'static str {
        match self {
            Self::Setup => "PageSetup",
            Self::Page(_) => "Page",
            Self::Text(..) => "HeaderFooter",
        }
    }
}

/// The part of a page that a member such as `LeftHeader` names.
fn page_text(member: &str) -> Option<PageText> {
    let (section, is_footer) = match member {
        "LeftHeader" => (PageSection::Left, false),
        "CenterHeader" => (PageSection::Center, false),
        "RightHeader" => (PageSection::Right, false),
        "LeftFooter" => (PageSection::Left, true),
        "CenterFooter" => (PageSection::Center, true),
        "RightFooter" => (PageSection::Right, true),
        _ => return None,
    };
    Some(PageText { section, is_footer })
}

fn read_text(setup: &PageSetup, kind: PageKind, text: PageText) -> String {
    let texts = setup.headers_footers.texts(kind);
    let whole = if text.is_footer {
        &texts.footer
    } else {
        &texts.header
    };
    let [left, center, right] = page_sections(whole);
    match text.section {
        PageSection::Left => left,
        PageSection::Center => center,
        PageSection::Right => right,
    }
}

fn write_text(
    setup: &mut PageSetup,
    kind: PageKind,
    text: PageText,
    value: &OmValue,
    label: &str,
) -> OmResult<()> {
    let new = match value {
        OmValue::Text(text) => text.clone(),
        OmValue::Empty | OmValue::Null => String::new(),
        OmValue::Number(number) => number.to_string(),
        _ => return Err(OmError::type_mismatch(format!("{label} must be text"))),
    };
    let texts = setup.headers_footers.texts_mut(kind);
    let whole = if text.is_footer {
        &mut texts.footer
    } else {
        &mut texts.header
    };
    let changed = with_page_section(whole, text.section, &new);
    if text_length(&changed) > LONGEST_HEADER {
        return Err(refused(
            label,
            "makes the header or the footer longer than 255 characters",
        ));
    }
    *whole = changed;
    Ok(())
}

/// Points of inches, without what the conversion adds in the last digits.
fn points(inches: f64) -> f64 {
    (inches * POINTS_PER_INCH * 1e9).round() / 1e9
}

fn margin(value: &OmValue, label: &str) -> OmResult<f64> {
    let inches = number_arg(value, label)? / POINTS_PER_INCH;
    // Fifteen digits are what Excel keeps, so that 10.8 points are 0.15 inches.
    let inches = format!("{inches:.14e}").parse().unwrap_or(inches);
    if (0.0..MARGIN_END).contains(&inches) {
        Ok(inches)
    } else {
        Err(refused(label, "is not between 0 and 49 inches"))
    }
}

/// A margin by the member that has it.
fn margin_of<'a>(setup: &'a mut PageSetup, member: &str) -> Option<&'a mut f64> {
    let margins = &mut setup.margins;
    Some(match member {
        "LeftMargin" => &mut margins.left,
        "RightMargin" => &mut margins.right,
        "TopMargin" => &mut margins.top,
        "BottomMargin" => &mut margins.bottom,
        "HeaderMargin" => &mut margins.header,
        "FooterMargin" => &mut margins.footer,
        _ => return None,
    })
}

/// A setting that is on or off by the member that has it.
fn flag_of<'a>(setup: &'a mut PageSetup, member: &str) -> Option<&'a mut bool> {
    Some(match member {
        "CenterHorizontally" => &mut setup.is_centered_horizontally,
        "CenterVertically" => &mut setup.is_centered_vertically,
        "PrintGridlines" => &mut setup.prints_gridlines,
        "PrintHeadings" => &mut setup.prints_headings,
        "BlackAndWhite" => &mut setup.is_black_and_white,
        "Draft" => &mut setup.is_draft,
        "OddAndEvenPagesHeaderFooter" => &mut setup.headers_footers.even_differs,
        "DifferentFirstPageHeaderFooter" => &mut setup.headers_footers.first_differs,
        "ScaleWithDocHeaderFooter" => &mut setup.headers_footers.scales_with_document,
        "AlignMarginsHeaderFooter" => &mut setup.headers_footers.aligns_with_margins,
        _ => return None,
    })
}

/// One of the numbers that an enumeration has.
fn choice<T: Copy>(values: &[(T, i32)], value: &OmValue, label: &str) -> OmResult<T> {
    let chosen = integer_arg(value, label)?;
    values
        .iter()
        .find(|(_, number)| *number == chosen)
        .map(|(value, _)| *value)
        .ok_or_else(|| refused(label, "is not one of its constants"))
}

fn within(value: &OmValue, first: i32, last: i32, label: &str) -> OmResult<u32> {
    let chosen = integer_arg(value, label)?;
    if (first..=last).contains(&chosen) {
        Ok(chosen.unsigned_abs())
    } else {
        Err(refused(
            label,
            &format!("is not between {first} and {last}"),
        ))
    }
}

/// A count of pages, where False is for as many as it takes.
fn page_count(value: &OmValue, label: &str) -> OmResult<u32> {
    match value {
        OmValue::Bool(false) => Ok(0),
        OmValue::Bool(true) => Err(refused(label, "must be a number of pages or False")),
        value => within(value, 1, LAST_PAGE_NUMBER, label),
    }
}

fn reported_page_count(count: u32) -> OmValue {
    if count == 0 {
        OmValue::Bool(false)
    } else {
        number(count)
    }
}

fn quality(value: &OmValue, label: &str) -> OmResult<i32> {
    let quality = integer_arg(value, label)?;
    // The negative ones are for a draft and three grades that the printer has.
    if (-4..0).contains(&quality) || quality > 0 {
        Ok(quality)
    } else {
        Err(refused(label, "is not a print quality"))
    }
}

fn addresses(areas: &[Rect]) -> String {
    areas
        .iter()
        .map(|area| format_rect_address_with_flags(*area, true, true))
        .collect::<Vec<_>>()
        .join(",")
}

fn is_whole_rows(area: &Rect) -> bool {
    area.col_first == 1 && area.col_last == ExcelLimits::MAX_COLUMN_INDEX
}

fn is_whole_columns(area: &Rect) -> bool {
    area.row_first == 1 && area.row_last == ExcelLimits::MAX_ROW_INDEX
}

/// Whether a value turns a print area or titles off.
fn is_off(value: &OmValue) -> bool {
    match value {
        OmValue::Empty | OmValue::Null | OmValue::Bool(false) => true,
        OmValue::Text(text) => text.trim().is_empty(),
        _ => false,
    }
}

impl ExcelRuntime {
    /// `Worksheet.PageSetup` and `Chart.PageSetup`.
    pub(crate) fn sheet_page_setup(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        label: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        no_arguments(label, args)?;
        let kind = self.worksheet_model(workbook, sheet_id)?.kind;
        if !matches!(kind, SheetKind::Worksheet | SheetKind::ChartSheet) {
            return Err(OmError::unsupported(format!(
                "{label} is not implemented for macro and dialog sheets"
            )));
        }
        Ok(self.page_object(Place { workbook, sheet_id }, PagePart::Setup))
    }

    fn page_object(&mut self, place: Place, part: PagePart) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::PageSetup {
            workbook: place.workbook,
            sheet_id: place.sheet_id,
            part,
        }))
    }

    fn page_setup(&self, place: Place) -> OmResult<PageSetup> {
        Ok(self
            .runtime_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet(place.sheet_id)?
            .page_setup()
            .clone())
    }

    /// Refuses what a chart sheet does not have.
    fn check_page_member(&self, place: Place, member: &str, label: &str) -> OmResult<()> {
        let kind = self.worksheet_model(place.workbook, place.sheet_id)?.kind;
        if kind == SheetKind::ChartSheet && WORKSHEET_ONLY.contains(&member) {
            return Err(OmError::unsupported(format!(
                "{label} is not implemented for chart sheets"
            )));
        }
        Ok(())
    }

    pub(crate) fn dispatch_get_page_setup(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: PagePart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        let mut setup = self.page_setup(place)?;
        if part == PagePart::Setup && member == "PrintQuality" {
            return match argument(args, 0) {
                None => {
                    let both = [setup.horizontal_quality, setup.vertical_quality];
                    Ok(OmValue::Array(OmArray::new(
                        1,
                        2,
                        both.map(number).to_vec(),
                    )?))
                }
                Some(index) => Ok(number(match within(index, 1, 2, &label)? {
                    1 => setup.horizontal_quality,
                    _ => setup.vertical_quality,
                })),
            };
        }
        no_arguments(&label, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            _ => {}
        }
        let not_implemented = || OmError::unsupported(format!("{label} is not implemented"));
        match part {
            PagePart::Setup => {}
            PagePart::Page(kind) => {
                let text = page_text(member).ok_or_else(not_implemented)?;
                return Ok(self.page_object(place, PagePart::Text(kind, text)));
            }
            PagePart::Text(kind, text) if member == "Text" => {
                return Ok(OmValue::Text(read_text(&setup, kind, text)));
            }
            PagePart::Text(..) => return Err(not_implemented()),
        }
        self.check_page_member(place, member, &label)?;
        if let Some(text) = page_text(member) {
            return Ok(OmValue::Text(read_text(&setup, PageKind::Odd, text)));
        }
        if let Some(margin) = margin_of(&mut setup, member) {
            return Ok(number(points(*margin)));
        }
        if let Some(flag) = flag_of(&mut setup, member) {
            return Ok(OmValue::Bool(*flag));
        }
        Ok(match member {
            "Orientation" => number(if setup.is_landscape { 2 } else { 1 }),
            "PaperSize" => number(setup.paper_size),
            "Zoom" if setup.fits_pages => OmValue::Bool(false),
            // Zero is for a scale that Excel picks, which is all of it.
            "Zoom" => number(if setup.scale == 0 { 100 } else { setup.scale }),
            "FitToPagesWide" => reported_page_count(setup.pages_wide),
            "FitToPagesTall" => reported_page_count(setup.pages_tall),
            "FirstPageNumber" => number(setup.first_page_number.unwrap_or(XL_AUTOMATIC)),
            "Order" => number(if setup.goes_over_then_down { 2 } else { 1 }),
            "PrintComments" => number(
                NOTES
                    .iter()
                    .find(|(notes, _)| *notes == setup.notes)
                    .map_or(0, |(_, value)| *value),
            ),
            "PrintNotes" => OmValue::Bool(setup.notes == PrintedNotes::AtEnd),
            "PrintErrors" => number(
                ERRORS
                    .iter()
                    .position(|errors| *errors == setup.errors)
                    .map_or(0, |place| place as u32),
            ),
            "EvenPage" => self.page_object(place, PagePart::Page(PageKind::Even)),
            "FirstPage" => self.page_object(place, PagePart::Page(PageKind::First)),
            "Parent" => OmValue::Object(self.register_sheet_object_handle(workbook, sheet_id)?),
            "PrintArea" => {
                OmValue::Text(addresses(&self.printed_areas(place, PRINT_AREA, &label)?))
            }
            "PrintTitleRows" | "PrintTitleColumns" => {
                let is_title = if member == "PrintTitleRows" {
                    is_whole_rows
                } else {
                    is_whole_columns
                };
                let mut areas = self.printed_areas(place, PRINT_TITLES, &label)?;
                areas.retain(is_title);
                OmValue::Text(addresses(&areas))
            }
            _ => return Err(not_implemented()),
        })
    }

    pub(crate) fn dispatch_set_page_setup(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: PagePart,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        self.editable_workbook(workbook)?;
        let mut setup = self.page_setup(place)?;
        if member != "PrintQuality" {
            no_arguments(&label, args)?;
        }
        let is_name = matches!(member, "PrintArea" | "PrintTitleRows" | "PrintTitleColumns");
        // What a file has with more digits or in other words stays when it is set to what it is.
        if part == PagePart::Setup
            && !is_name
            && self
                .dispatch_get_page_setup(workbook, sheet_id, part, member, args)
                .is_ok_and(|old| old == *value)
        {
            return Ok(());
        }
        let not_writable = || OmError::unsupported(format!("{label} is not writable"));
        match part {
            PagePart::Setup => {
                self.check_page_member(place, member, &label)?;
                match member {
                    "PrintArea" => return self.set_print_area(place, value, &label),
                    "PrintTitleRows" | "PrintTitleColumns" => {
                        return self.set_print_titles(
                            place,
                            member == "PrintTitleRows",
                            value,
                            &label,
                        );
                    }
                    _ => {}
                }
                if let Some(text) = page_text(member) {
                    write_text(&mut setup, PageKind::Odd, text, value, &label)?;
                } else if let Some(changed) = margin_of(&mut setup, member) {
                    *changed = margin(value, &label)?;
                } else if let Some(flag) = flag_of(&mut setup, member) {
                    *flag = bool_arg(value, &label)?;
                } else {
                    set_page_member(&mut setup, member, value, args, &label)?;
                }
            }
            PagePart::Text(kind, text) if member == "Text" => {
                write_text(&mut setup, kind, text, value, &label)?;
            }
            PagePart::Page(_) | PagePart::Text(..) => return Err(not_writable()),
        }
        let runtime = self.runtime_workbook_mut(workbook)?;
        let changed = runtime
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .change_page_setup(|old| *old = setup);
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    /// The areas on a sheet that a formula of references gives. An error such as `#REF!` is none.
    fn referred_areas(&self, place: Place, formula: &str, label: &str) -> OmResult<Vec<Rect>> {
        if formula.contains("#REF!") {
            return Ok(Vec::new());
        }
        let runtime = self.runtime_workbook(place.workbook)?;
        let context = self.calc_context(place.workbook)?;
        let areas = FormulaEvaluator::new(&runtime.loaded.state, &context)
            .evaluate_reference_text(place.sheet_id, formula);
        self.commit_calc_context(&context);
        match areas {
            Ok(areas)
                if areas
                    .iter()
                    .all(|(sheet_id, _)| *sheet_id == place.sheet_id) =>
            {
                Ok(areas.into_iter().map(|(_, area)| area).collect())
            }
            Ok(_) => Err(refused(label, "refers to another worksheet")),
            Err(FormulaEvalError::Unsupported) => Err(OmError::unsupported(format!(
                "{label} cannot evaluate {formula}"
            ))),
            Err(_) => Ok(Vec::new()),
        }
    }

    fn printed_areas(&self, place: Place, name: &str, label: &str) -> OmResult<Vec<Rect>> {
        let scope = NameScope::Worksheet(place.sheet_id);
        let state = &self.runtime_workbook(place.workbook)?.loaded.state;
        match state.lookup_name_in_scope(scope, name) {
            Some(found) => {
                let formula = found.refers_to.text.trim_start_matches('=').to_string();
                self.referred_areas(place, &formula, label)
            }
            None => Ok(Vec::new()),
        }
    }

    /// The areas that a setting names by an A1 text.
    fn named_areas(&self, place: Place, value: &OmValue, label: &str) -> OmResult<Vec<Rect>> {
        let OmValue::Text(text) = value else {
            return Err(OmError::type_mismatch(format!("{label} must be text")));
        };
        let no_range = || refused(label, "is not a range of the worksheet");
        if text.contains('(') {
            return Err(no_range());
        }
        let areas = self
            .referred_areas(place, text.trim().trim_start_matches('='), label)
            .map_err(|_| no_range())?;
        if areas.is_empty() {
            return Err(no_range());
        }
        Ok(areas)
    }

    fn set_print_area(&mut self, place: Place, value: &OmValue, label: &str) -> OmResult<()> {
        let areas = if is_off(value) {
            Vec::new()
        } else {
            self.named_areas(place, value, label)?
        };
        self.set_printed_areas(place, PRINT_AREA, &areas)
    }

    fn set_print_titles(
        &mut self,
        place: Place,
        are_rows: bool,
        value: &OmValue,
        label: &str,
    ) -> OmResult<()> {
        let mut areas = self.printed_areas(place, PRINT_TITLES, label)?;
        areas.retain(if are_rows {
            is_whole_columns
        } else {
            is_whole_rows
        });
        if !is_off(value) {
            let named = self.named_areas(place, value, label)?;
            let [area] = named.as_slice() else {
                return Err(refused(label, "must be one block of rows or columns"));
            };
            // Part of a row or a column stands for all of it.
            let whole = if are_rows {
                Rect {
                    col_first: 1,
                    col_last: ExcelLimits::MAX_COLUMN_INDEX,
                    ..*area
                }
            } else {
                Rect {
                    row_first: 1,
                    row_last: ExcelLimits::MAX_ROW_INDEX,
                    ..*area
                }
            };
            areas.push(whole);
        }
        // Excel writes the columns before the rows.
        areas.sort_by_key(is_whole_rows);
        self.set_printed_areas(place, PRINT_TITLES, &areas)
    }

    fn set_printed_areas(&mut self, place: Place, name: &str, areas: &[Rect]) -> OmResult<()> {
        let sheet = self.worksheet_model(place.workbook, place.sheet_id)?;
        let sheet = formula_sheet_address_qualifier(&sheet.name);
        let formula = areas
            .iter()
            .map(|area| {
                let address = format_rect_address_with_flags(*area, true, true);
                format!("{sheet}{address}")
            })
            .collect::<Vec<_>>()
            .join(",");
        let scope = NameScope::Worksheet(place.sheet_id);
        let state = &self.runtime_workbook(place.workbook)?.loaded.state;
        let old = state.lookup_name_in_scope(scope, name);
        // The same areas in other words, such as a quoted name of the sheet, are no change.
        if let Some(old) = old.map(|name| name.refers_to.text.clone())
            && !old.contains('(')
            && self.referred_areas(place, old.trim_start_matches('='), name)? == areas
            && !areas.is_empty()
        {
            return Ok(());
        }
        self.set_built_in_name(place.workbook, scope, name, formula)
    }
}

/// Changes the settings that are neither margins nor texts nor on or off.
fn set_page_member(
    setup: &mut PageSetup,
    member: &str,
    value: &OmValue,
    args: &[OmValue],
    label: &str,
) -> OmResult<()> {
    match member {
        "Orientation" => setup.is_landscape = choice(&[(false, 1), (true, 2)], value, label)?,
        "PaperSize" => {
            let paper = integer_arg(value, label)?;
            if !(1..=LAST_PAPER).contains(&paper) && paper != PAPER_USER {
                return Err(refused(label, "is not a paper size"));
            }
            setup.paper_size = paper.unsigned_abs();
        }
        "Zoom" => match value {
            OmValue::Bool(false) => setup.fits_pages = true,
            OmValue::Bool(true) => return Err(refused(label, "must be a percentage or False")),
            value => {
                setup.scale = within(value, 10, 400, label)?;
                setup.fits_pages = false;
            }
        },
        // Excel keeps these while `Zoom` is a percentage, and uses them once it is False.
        "FitToPagesWide" => setup.pages_wide = page_count(value, label)?,
        "FitToPagesTall" => setup.pages_tall = page_count(value, label)?,
        "FirstPageNumber" => {
            let first = integer_arg(value, label)?;
            setup.first_page_number = match first {
                XL_AUTOMATIC => None,
                first if first.abs() <= LAST_PAGE_NUMBER => Some(first),
                _ => return Err(refused(label, "is out of range")),
            };
        }
        "Order" => setup.goes_over_then_down = choice(&[(false, 1), (true, 2)], value, label)?,
        "PrintComments" => setup.notes = choice(&NOTES, value, label)?,
        "PrintNotes" => {
            setup.notes = if bool_arg(value, label)? {
                PrintedNotes::AtEnd
            } else {
                PrintedNotes::None
            };
        }
        "PrintErrors" => {
            let place = within(value, 0, 3, label)?;
            setup.errors = ERRORS[place as usize];
        }
        "PrintQuality" => {
            let quality = quality(value, label)?;
            match argument(args, 0) {
                None => (setup.horizontal_quality, setup.vertical_quality) = (quality, quality),
                Some(index) => match within(index, 1, 2, label)? {
                    1 => setup.horizontal_quality = quality,
                    _ => setup.vertical_quality = quality,
                },
            }
        }
        _ => return Err(OmError::unsupported(format!("{label} is not writable"))),
    }
    Ok(())
}
