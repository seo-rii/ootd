//! What a cell shows: its value under the number format of its style.

use super::format_languages::Language;
use super::number_format::{is_date_format, is_number_format, shown_text};
use super::*;
use excel_model::WorksheetData;
use excel_xlsx::{NumberFormat, StylesheetSummary};
use office_common::StyleId;

/// The number formats of a workbook's cells.
pub(crate) struct CellFormats<'a> {
    styles: Option<&'a StylesheetSummary>,
    context: CalcContext,
}

impl<'a> CellFormats<'a> {
    pub(crate) fn new(styles: Option<&'a StylesheetSummary>, context: CalcContext) -> Self {
        Self { styles, context }
    }

    pub(super) fn context(&self) -> &CalcContext {
        &self.context
    }

    /// The number of the format that a cell has, stored or not. A style that is not in the
    /// stylesheet formats nothing.
    pub(crate) fn number(&self, worksheet: &WorksheetData, key: (u32, u32)) -> u64 {
        let style = match worksheet.cells.get(&key) {
            Some(cell) => cell.style_id,
            None => worksheet.inherited_style(key),
        };
        self.styles
            .and_then(|styles| {
                styles
                    .cell_xfs
                    .get(style.map_or(0, |style| style.0 as usize))
            })
            .map_or(0, |format| format.num_fmt_id)
    }

    pub(crate) fn code(&self, number: u64) -> &'a str {
        self.styles
            .and_then(|styles| styles.custom_num_fmts.get(&number))
            .map(String::as_str)
            .or_else(|| Language::from(self.context.locale().language).built_in_format(number))
            .unwrap_or_else(|| built_in_number_format(number))
    }

    /// Whether the format with a number shows numbers as dates or times.
    pub(crate) fn shows_dates(&self, number: u64) -> bool {
        is_date_format(self.code(number), self.context.locale())
    }

    /// `Range.NumberFormat` of the cells of a style.
    pub(crate) fn style_number_format(&self, style: StyleId) -> &'a str {
        self.code(
            self.styles
                .and_then(|styles| styles.cell_xf(style))
                .map_or(0, |format| format.num_fmt_id),
        )
    }

    /// The number format that a code asks for, or `None` when it is not one. A code that has a
    /// number of its own everywhere is that number, as in the files that Excel writes.
    pub(crate) fn number_format_of(&self, code: &str) -> Option<NumberFormat> {
        if code.eq_ignore_ascii_case("General") {
            return Some(NumberFormat::BuiltIn(0));
        }
        if code.is_empty() || !is_number_format(code, self.context.locale()) {
            return None;
        }
        let is_free = |number: &u64| {
            self.styles
                .is_none_or(|styles| !styles.custom_num_fmts.contains_key(number))
        };
        // The numbers of currency formats stand for the currency of the reader.
        let number = (1..=4)
            .chain(9..=22)
            .chain(37..=40)
            .chain(45..=49)
            .find(|number| built_in_number_format(*number) == code)
            .filter(is_free);
        Some(number.map_or_else(
            || NumberFormat::Custom(code.to_string()),
            NumberFormat::BuiltIn,
        ))
    }

    /// `Range.Text` of one cell, as a column wide enough for it shows it.
    pub(crate) fn text(&self, worksheet: &WorksheetData, key: (u32, u32)) -> String {
        let Some(cell) = worksheet.cells.get(&key) else {
            return String::new();
        };
        self.value_text(&cell.value, self.number(worksheet, key))
    }

    /// A value as the number format with a number shows it.
    pub(crate) fn value_text(&self, value: &CellValue, number: u64) -> String {
        if let CellValue::Error(error) = value {
            return formula_cell_error_text(error).to_string();
        }
        let value = match formula_value_probe_from_cell_value(value.clone()) {
            FormulaValueProbe::Blank => return String::new(),
            FormulaValueProbe::Bool(value) => return if value { "TRUE" } else { "FALSE" }.into(),
            value => value,
        };
        let defined = self
            .styles
            .is_some_and(|styles| styles.custom_num_fmts.contains_key(&number));
        let locale = self.context.locale();
        let (year_first, year_first_with_time) = match locale.language {
            RuntimeLanguage::Japanese => ("yyyy/mm/dd", "yyyy/mm/dd h:mm"),
            RuntimeLanguage::SimplifiedChinese | RuntimeLanguage::TraditionalChinese => {
                ("yyyy/m/d", "yyyy/m/d h:mm")
            }
            _ => ("yyyy-mm-dd", "yyyy-mm-dd h:mm"),
        };
        let code = match (number, locale.date_order) {
            // The system's short date.
            (14, RuntimeDateOrder::DayMonthYear) if !defined => "dd/mm/yyyy",
            (14, RuntimeDateOrder::YearMonthDay) if !defined => year_first,
            (22, RuntimeDateOrder::DayMonthYear) if !defined => "dd/mm/yyyy h:mm",
            (22, RuntimeDateOrder::YearMonthDay) if !defined => year_first_with_time,
            _ => self.code(number),
        };
        // A format that cannot be read shows the value as it is.
        let code = if is_number_format(code, locale) {
            code
        } else {
            "General"
        };
        shown_text(&value, code, self.context.date_system(), locale)
            // A date outside the calendar fills the cell.
            .unwrap_or_else(|_| "########".to_string())
    }
}

/// The format codes that files name by number alone, as an en-US Excel spells them. The numbers
/// that East Asian Excels give their own dates and times do not say which language they are in, so
/// those show digits unless the runtime stands for such an Excel.
fn built_in_number_format(number: u64) -> &'static str {
    match number {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "$#,##0_);($#,##0)",
        6 => "$#,##0_);[Red]($#,##0)",
        7 => "$#,##0.00_);($#,##0.00)",
        8 => "$#,##0.00_);[Red]($#,##0.00)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "m/d/yyyy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yyyy h:mm",
        27 | 31 | 34 | 35 | 36 | 50 | 52 | 53 | 55 | 56 | 57 => "yyyy-mm-dd",
        28 | 29 | 51 | 54 | 58 => "mm-dd",
        30 => "mm-dd-yy",
        32 => "h:mm",
        33 => "h:mm:ss",
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        41 => "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
        42 => "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
        43 => "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
        44 => "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => "General",
    }
}
