//! What cells hold after a macro writes to them.

use super::*;
use crate::{RuntimeClock, RuntimeDateOrder, RuntimeEnvironment, RuntimeLocale};
use std::time::{Duration, UNIX_EPOCH};

struct Sheet {
    runtime: ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
}

/// 15 June 2026, at noon.
const NOW: u64 = 1_781_524_800;

impl Sheet {
    fn new() -> Self {
        Self::in_locale(RuntimeLocale::default())
    }

    fn in_locale(locale: RuntimeLocale) -> Self {
        let mut runtime = ExcelRuntime::new();
        runtime.set_environment(RuntimeEnvironment {
            clock: RuntimeClock::Fixed(UNIX_EPOCH + Duration::from_secs(NOW)),
            locale,
            ..RuntimeEnvironment::default()
        });
        Self::open(runtime, synthetic_workbook_bytes())
    }

    fn open(mut runtime: ExcelRuntime, bytes: Vec<u8>) -> Self {
        let workbook = runtime
            .open_workbook(OpenWorkbookSpec {
                bytes,
                format_hint: Some(FileFormat::Xlsx),
                profile: ExcelProfile::Excel365,
                read_only: false,
            })
            .expect("open workbook");
        let sheet = expect_object_handle(
            runtime
                .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
                .expect("ActiveSheet"),
        );
        Self {
            runtime,
            workbook,
            sheet,
        }
    }

    fn range(&mut self, address: &str) -> ObjectHandle {
        expect_object_handle(
            self.runtime
                .dispatch_invoke(self.sheet, "Range", &[OmValue::Text(address.to_string())])
                .unwrap_or_else(|error| panic!("Range({address}): {error:?}")),
        )
    }

    fn set(&mut self, address: &str, member: &str, value: impl Into<OmValue>) {
        let range = self.range(address);
        self.runtime
            .dispatch_set(range, member, value.into(), &[])
            .unwrap_or_else(|error| panic!("{address}.{member}: {error:?}"));
    }

    fn get(&mut self, address: &str, member: &str) -> Vec<OmValue> {
        let range = self.range(address);
        match self.runtime.dispatch_get(range, member, &[]) {
            Ok(OmValue::Array(array)) => array.values,
            Ok(value) => vec![value],
            Err(error) => panic!("{address}.{member}: {error:?}"),
        }
    }

    fn one(&mut self, address: &str, member: &str) -> OmValue {
        self.get(address, member).remove(0)
    }

    /// Enters text in a cell that has no number format, and checks its value and its format.
    fn check(&mut self, member: &str, entries: &[(&str, OmValue, &str)]) {
        for (text, value, format) in entries {
            self.set("K1", "NumberFormat", t("General"));
            self.set("K1", member, t(text));
            let actual = self.one("K1", "Value2");
            let is_equal = match (&actual, value) {
                (OmValue::Number(actual), OmValue::Number(value)) => {
                    (actual - value).abs() <= value.abs() * 1e-12
                }
                _ => actual == *value,
            };
            assert!(is_equal, "{text}: expected {value:?}, got {actual:?}");
            assert_eq!(self.one("K1", "NumberFormat"), t(format), "{text}");
        }
    }
}

fn t(text: &str) -> OmValue {
    OmValue::Text(text.to_string())
}

fn n(number: f64) -> OmValue {
    OmValue::Number(number)
}

fn array(rows: usize, cols: usize, values: Vec<OmValue>) -> OmValue {
    OmValue::Array(OmArray::new(rows, cols, values).expect("array"))
}

fn texts(values: &[&str]) -> Vec<OmValue> {
    values
        .iter()
        .map(|value| OmValue::Text(value.to_string()))
        .collect()
}

#[test]
fn one_formula_for_a_range_is_relative_to_its_first_cell() {
    let mut sheet = Sheet::new();
    for member in ["Formula", "Formula2", "FormulaLocal"] {
        sheet.set("K2:L3", member, OmValue::Text("=M2*$M$1+M$1".to_string()));
        assert_eq!(
            sheet.get("K2:L3", "Formula"),
            texts(&[
                "=M2*$M$1+M$1",
                "=N2*$M$1+N$1",
                "=M3*$M$1+M$1",
                "=N3*$M$1+N$1",
            ]),
            "{member}"
        );
        sheet.set("K2:L3", member, OmValue::Text("plain".to_string()));
    }
    // Several areas follow the first cell of the first one.
    sheet.set("K5:K6,L8", "Formula", OmValue::Text("=M5".to_string()));
    assert_eq!(sheet.get("K5:K6", "Formula"), texts(&["=M5", "=M6"]));
    assert_eq!(sheet.get("L8", "Formula"), texts(&["=N8"]));
    sheet.set(
        "K10:K11",
        "FormulaR1C1",
        OmValue::Text("=RC[1]".to_string()),
    );
    assert_eq!(sheet.get("K10:K11", "Formula"), texts(&["=L10", "=L11"]));
}

#[test]
fn text_becomes_the_number_that_excel_reads() {
    let mut sheet = Sheet::new();
    sheet.check(
        "Value",
        &[
            ("12", n(12.0), "General"),
            (" 12 ", n(12.0), "General"),
            ("-1.5", n(-1.5), "General"),
            ("+.5", n(0.5), "General"),
            ("007", n(7.0), "General"),
            ("(5)", n(-5.0), "General"),
            ("1,234", n(1234.0), "#,##0"),
            ("1,234.5", n(1234.5), "#,##0.00"),
            ("1,2345", n(12_345.0), "#,##0"),
            ("1,23", t("1,23"), "General"),
            ("$5", n(5.0), "$#,##0_);[Red]($#,##0)"),
            ("-$5.25", n(-5.25), "$#,##0.00_);[Red]($#,##0.00)"),
            ("($1,000)", n(-1000.0), "$#,##0_);[Red]($#,##0)"),
            ("5%", n(0.05), "0%"),
            ("12.5%", n(0.125), "0.00%"),
            ("1e3", n(1000.0), "0.00E+00"),
            ("1E-2", n(0.01), "0.00E+00"),
            ("1 1/2", n(1.5), "# ?/?"),
            ("0 3/16", n(0.1875), "# ??/??"),
            // Excel keeps 15 digits.
            (
                "1234567890123456789",
                n(1_234_567_890_123_450_000.0),
                "General",
            ),
            ("0.1234567890123456", n(0.123_456_789_012_345), "General"),
            ("1.2.3", t("1.2.3"), "General"),
            ("--5", t("--5"), "General"),
            ("5-", t("5-"), "General"),
            ("5 apples", t("5 apples"), "General"),
            ("1e999", t("1e999"), "General"),
            (".", t("."), "General"),
            ("A1", t("A1"), "General"),
            ("=", t("="), "General"),
        ],
    );
}

#[test]
fn text_becomes_the_date_or_time_that_excel_reads() {
    let mut sheet = Sheet::new();
    let (day, minute) = (45_322.0, 1.0 / 1440.0);
    sheet.check(
        "Value2",
        &[
            ("1/31/2024", n(day), "m/d/yyyy"),
            ("1/31/24", n(day), "m/d/yyyy"),
            ("1-31-2024", n(day), "m/d/yyyy"),
            ("2024-01-31", n(day), "m/d/yyyy"),
            ("2024/1/31", n(day), "m/d/yyyy"),
            ("31-Jan-24", n(day), "d-mmm-yy"),
            ("31 january 2024", n(day), "d-mmm-yy"),
            ("Jan 31, 2024", n(day), "d-mmm-yy"),
            ("January 31, 2024", n(day), "d-mmm-yy"),
            // The year of today is 2026.
            ("1/31", n(day + 731.0), "d-mmm"),
            ("31-Jan", n(day + 731.0), "d-mmm"),
            ("Jan 31", n(day + 731.0), "d-mmm"),
            ("MARCH1", n(46_082.0), "d-mmm"),
            ("SEPT2", n(46_267.0), "d-mmm"),
            // There is no such day, so the number is a year.
            ("1/45", n(16_438.0), "mmm-yy"),
            ("Feb 30", n(10_990.0), "mmm-yy"),
            ("1/2024", n(day - 30.0), "mmm-yy"),
            ("Jan 2024", n(day - 30.0), "mmm-yy"),
            ("Jan-24", n(46_046.0), "d-mmm"),
            ("2/29/1900", n(60.0), "m/d/yyyy"),
            ("13:30", n(810.0 * minute), "h:mm"),
            ("1:30 PM", n(810.0 * minute), "h:mm AM/PM"),
            ("1:30 p", n(810.0 * minute), "h:mm AM/PM"),
            ("12 am", n(0.0), "h:mm AM/PM"),
            ("1:30:15", n(90.25 * minute), "h:mm:ss"),
            ("1:30:15 AM", n(90.25 * minute), "h:mm:ss AM/PM"),
            ("26:30", n(1590.0 * minute), "[h]:mm:ss"),
            ("1:30.5", n(1.5 * minute + 0.5 / 86_400.0), "mm:ss.0"),
            ("1/31/2024 13:30", n(day + 810.0 * minute), "m/d/yyyy h:mm"),
            (
                "Jan 31, 2024 1:30 PM",
                n(day + 810.0 * minute),
                "m/d/yyyy h:mm",
            ),
            // The month comes first, and these are no dates.
            ("31/1/2024", t("31/1/2024"), "General"),
            ("2/30/2024", t("2/30/2024"), "General"),
            ("1/1/1899", t("1/1/1899"), "General"),
            ("2024-01", t("2024-01"), "General"),
            ("2024/01", t("2024/01"), "General"),
            ("1:30PM", t("1:30PM"), "General"),
            ("13:30 PM", t("13:30 PM"), "General"),
            ("1:60", t("1:60"), "General"),
            ("Janus 5", t("Janus 5"), "General"),
            ("1/2/3/4", t("1/2/3/4"), "General"),
            ("1//2", t("1//2"), "General"),
            ("1/2/", t("1/2/"), "General"),
            ("555-1234", t("555-1234"), "General"),
            ("5é", t("5é"), "General"),
            ("é1/2", t("é1/2"), "General"),
            ("1/2 é", t("1/2 é"), "General"),
            ("5월 5", t("5월 5"), "General"),
        ],
    );
}

#[test]
fn text_becomes_the_logical_error_or_formula_that_excel_reads() {
    let mut sheet = Sheet::new();
    sheet.check(
        "Value",
        &[
            ("TRUE", OmValue::Bool(true), "General"),
            ("false", OmValue::Bool(false), "General"),
            ("#N/A", OmValue::Error(CellError::NA), "General"),
            ("#div/0!", OmValue::Error(CellError::Div0), "General"),
            ("#1", t("#1"), "General"),
        ],
    );
    sheet.set("K2:K3", "Value", t("=M2+1"));
    assert_eq!(sheet.get("K2:K3", "Formula"), texts(&["=M2+1", "=M3+1"]));
    sheet.set("K2", "Value", t(""));
    assert_eq!(sheet.one("K2", "Value2"), OmValue::Empty);
    sheet.set("L1", "Formula", t("3/4/2024"));
    assert_eq!(sheet.one("L1", "Value2"), n(45_355.0));
}

#[test]
fn a_prefix_or_the_text_format_keeps_text() {
    let mut sheet = Sheet::new();
    sheet.set("K1", "Value", t("'=1+1"));
    assert_eq!(sheet.one("K1", "Value2"), t("=1+1"));
    assert_eq!(sheet.one("K1", "HasFormula"), OmValue::Bool(false));
    assert_eq!(sheet.one("K1", "PrefixCharacter"), t("'"));
    assert_eq!(sheet.one("K1", "NumberFormat"), t("General"));
    sheet.set("K1", "Value", t("12"));
    assert_eq!(sheet.one("K1", "Value2"), n(12.0));
    assert_eq!(sheet.one("K1", "PrefixCharacter"), t(""));

    sheet.set("K2:K4", "NumberFormat", t("@"));
    sheet.set("K2", "Value", t("007"));
    sheet.set("K3", "Value", t("=A1"));
    sheet.set("K4", "Value", t("1/2/2024"));
    assert_eq!(
        sheet.get("K2:K4", "Value2"),
        texts(&["007", "=A1", "1/2/2024"])
    );
    assert_eq!(sheet.one("K3", "HasFormula"), OmValue::Bool(false));
    sheet.set("K2", "Value", n(7.0));
    assert_eq!(sheet.one("K2", "Value2"), n(7.0));
}

#[test]
fn a_number_format_stays_when_a_cell_has_one() {
    let mut sheet = Sheet::new();
    sheet.set("K1:K2", "NumberFormat", t("0.000"));
    sheet.set("K1", "Value", t("1/31/2024"));
    sheet.set("K2", "Value", t("5%"));
    assert_eq!(sheet.get("K1:K2", "Value2"), [n(45_322.0), n(0.05)]);
    assert_eq!(sheet.one("K1:K2", "NumberFormat"), t("0.000"));
}

#[test]
fn an_array_repeats_or_leaves_na_in_a_larger_range() {
    let mut sheet = Sheet::new();
    let na = || OmValue::Error(CellError::NA);
    sheet.set("K1:L2", "Value", array(1, 2, texts(&["1/31/2024", "=M1"])));
    assert_eq!(
        sheet.get("K1:L2", "Formula"),
        [n(45_322.0), t("=M1"), n(45_322.0), t("=M1")]
    );
    assert_eq!(sheet.one("K1:K2", "NumberFormat"), t("m/d/yyyy"));
    sheet.set("K1:L2", "Value", array(2, 1, vec![n(1.0), n(2.0)]));
    assert_eq!(
        sheet.get("K1:L2", "Value2"),
        [n(1.0), n(1.0), n(2.0), n(2.0)]
    );
    let square = || array(2, 2, vec![n(1.0), n(2.0), n(3.0), n(4.0)]);
    sheet.set("K1:M3", "Value", square());
    assert_eq!(
        sheet.get("K1:M3", "Value2"),
        [n(1.0), n(2.0), na(), n(3.0), n(4.0), na(), na(), na(), na()]
    );
    sheet.set("K5,M5:N5", "Value", square());
    assert_eq!(sheet.one("K5", "Value2"), n(1.0));
    assert_eq!(sheet.get("M5:N5", "Value2"), [n(1.0), n(2.0)]);
}

#[test]
fn local_members_read_text_as_the_locale_writes_it() {
    let mut sheet = Sheet::in_locale(RuntimeLocale {
        decimal_separator: ',',
        group_separator: '.',
        date_order: RuntimeDateOrder::DayMonthYear,
        ..RuntimeLocale::default()
    });
    sheet.check(
        "FormulaLocal",
        &[
            ("1,5", n(1.5), "General"),
            ("1.234,5", n(1234.5), "#,##0.00"),
            ("31/1/2024", n(45_322.0), "m/d/yyyy"),
            ("31.1.2024", n(45_322.0), "m/d/yyyy"),
        ],
    );
    // A macro writes as in the United States, whatever the locale.
    sheet.check(
        "Value",
        &[
            ("1.5", n(1.5), "General"),
            ("1/31/2024", n(45_322.0), "m/d/yyyy"),
            ("31.1.2024", t("31.1.2024"), "General"),
        ],
    );
}

#[test]
fn whole_columns_get_empty_and_too_many_cells_are_refused() {
    let mut sheet = Sheet::new();
    sheet.set("K1", "Value", n(1.0));
    let all = sheet.range("A:XFD");
    let error = sheet
        .runtime
        .dispatch_set(all, "Value", n(1.0), &[])
        .expect_err("too many cells");
    assert_eq!(error.code, OmErrorCode::Unsupported);
    sheet.set("A:XFD", "Value", t(""));
    assert_eq!(sheet.one("K1", "Value2"), OmValue::Empty);
}

#[test]
fn replaced_text_is_entered_again() {
    let mut sheet = Sheet::new();
    let entries = ["x5", "'x5", "a1/31/2024", "=M1&\"x\"", "plain"];
    for (row, text) in (1..).zip(entries) {
        sheet.set(&format!("K{row}"), "Value", t(text));
    }
    let replace = |sheet: &mut Sheet, what: &str| {
        let range = sheet.range("K1:K5");
        let args = [t(what), t("")];
        sheet.runtime.dispatch_invoke(range, "Replace", &args)
    };
    assert_eq!(replace(&mut sheet, "x"), Ok(OmValue::Bool(true)));
    assert_eq!(replace(&mut sheet, "a"), Ok(OmValue::Bool(true)));
    assert_eq!(replace(&mut sheet, "zz"), Ok(OmValue::Bool(false)));
    assert_eq!(
        sheet.get("K1:K5", "Value2"),
        [n(5.0), t("5"), n(45_322.0), OmValue::Empty, t("plin")]
    );
    assert_eq!(sheet.one("K3", "NumberFormat"), t("m/d/yyyy"));
    assert_eq!(sheet.one("K4", "Formula"), t("=M1&\"\""));
}

#[test]
fn entered_formats_and_prefixes_are_saved() {
    let mut sheet = Sheet::new();
    sheet.set("K1", "Value", t("1/31/2024"));
    sheet.set("K2", "Value", t("'007"));
    let bytes = sheet
        .runtime
        .save_workbook(
            sheet.workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save");
    let mut again = Sheet::open(ExcelRuntime::new(), bytes);
    assert_eq!(again.one("K1", "Value2"), n(45_322.0));
    assert_eq!(again.one("K1", "NumberFormat"), t("m/d/yyyy"));
    assert_eq!(again.one("K2", "Value2"), t("007"));
    assert_eq!(again.one("K2", "PrefixCharacter"), t("'"));
}
