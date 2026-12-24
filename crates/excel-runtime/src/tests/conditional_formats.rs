//! `Range.FormatConditions` and `Range.DisplayFormat` from the object model to the saved file and
//! back.

use super::real_file_shapes::text;
use super::tables::{Book, n, t};
use super::validations::book_of;
use super::*;

const SHEET: &str = "xl/worksheets/sheet1.xml";
const STYLES: &str = "xl/styles.xml";
const MISSING: OmValue = OmValue::Missing;
const NULL: OmValue = OmValue::Null;

/// `XlFormatConditionType`.
const CELL_VALUE: f64 = 1.0;
const EXPRESSION: f64 = 2.0;
const TEXT_STRING: f64 = 9.0;
const TIME_PERIOD: f64 = 11.0;

/// `XlFormatConditionOperator`.
const BETWEEN: f64 = 1.0;
const NOT_BETWEEN: f64 = 2.0;
const EQUAL: f64 = 3.0;
const NOT_EQUAL: f64 = 4.0;
const GREATER: f64 = 5.0;
const LESS: f64 = 6.0;
const GREATER_EQUAL: f64 = 7.0;

/// Colors as Excel counts them, which is from blue to red.
const RED: f64 = 255.0;
const GREEN: f64 = 65_280.0;
const BLUE: f64 = 16_711_680.0;
const WHITE: f64 = 16_777_215.0;

fn yes(value: bool) -> OmValue {
    OmValue::Bool(value)
}

impl Book {
    fn conditions(&mut self, address: &str) -> ObjectHandle {
        let range = self.range(address);
        self.object(range, "FormatConditions")
    }

    fn condition(&mut self, address: &str, index: f64) -> ObjectHandle {
        let conditions = self.conditions(address);
        self.item(conditions, "Item", n(index))
    }

    fn count(&mut self, address: &str) -> OmValue {
        let conditions = self.conditions(address);
        self.get(conditions, "Count")
    }

    fn add(&mut self, address: &str, member: &str, args: &[OmValue]) -> ObjectHandle {
        let conditions = self.conditions(address);
        expect_object_handle(self.call(conditions, member, args))
    }

    /// Adds a rule that fills its cells with a color.
    fn fill_where(&mut self, address: &str, args: &[OmValue], color: f64) -> ObjectHandle {
        let rule = self.add(address, "Add", args);
        let interior = self.object(rule, "Interior");
        self.set(interior, "Color", n(color));
        rule
    }

    fn error(&mut self, object: ObjectHandle, member: &str, args: &[OmValue]) -> OmErrorCode {
        self.runtime
            .dispatch_invoke(object, member, args)
            .expect_err(member)
            .code
    }

    fn set_error(&mut self, object: ObjectHandle, member: &str, value: OmValue) -> OmErrorCode {
        self.runtime
            .dispatch_set(object, member, value, &[])
            .expect_err(member)
            .code
    }

    /// The colors that the cells show, in reading order.
    fn fills(&mut self, address: &str) -> Vec<f64> {
        let range = self.range(address);
        let count = expect_number(self.get(range, "Count")) as u32;
        (1..=count)
            .map(|index| {
                let cell = self.cell(range, f64::from(index));
                let display = self.object(cell, "DisplayFormat");
                let interior = self.object(display, "Interior");
                expect_number(self.get(interior, "Color"))
            })
            .collect()
    }

    fn cell(&mut self, range: ObjectHandle, index: f64) -> ObjectHandle {
        let cell = self.runtime.dispatch_get(range, "Cells", &[n(index)]);
        expect_object_handle(cell.expect("Cells"))
    }

    fn formula_of(&mut self, address: &str, index: f64) -> String {
        let rule = self.condition(address, index);
        expect_text(self.get(rule, "Formula1"))
    }
}

#[test]
fn a_new_rule_is_saved_and_read_back() {
    let mut book = Book::new(&["5"]);
    let rule = book.add(
        "A1:A3,C1",
        "Add",
        &[n(CELL_VALUE), n(BETWEEN), t("1"), t("=$D$1&\"<\"")],
    );
    let font = book.object(rule, "Font");
    for (member, value) in [
        ("Bold", yes(true)),
        ("Italic", yes(false)),
        ("Underline", n(2.0)),
        ("Color", n(RED)),
    ] {
        assert_eq!(book.get(font, member), NULL, "{member}");
        book.set(font, member, value);
    }
    let interior = book.object(rule, "Interior");
    assert_eq!(book.get(interior, "Color"), NULL);
    book.set(interior, "ThemeColor", n(5.0));
    book.set(interior, "TintAndShade", n(0.5));
    let left = expect_object_handle(
        book.runtime
            .dispatch_get(rule, "Borders", &[n(-4131.0)])
            .expect("left border"),
    );
    book.set(left, "LineStyle", n(1.0));
    book.set(left, "Color", n(BLUE));
    book.set(rule, "NumberFormat", t("0.0"));

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.ends_with(concat!(
            r#"</sheetData><conditionalFormatting sqref="A1:A3 C1">"#,
            r#"<cfRule type="cellIs" dxfId="8" priority="1" stopIfTrue="1" operator="between"><formula>1</formula><formula>$D$1&amp;"&lt;"</formula></cfRule>"#,
            r#"</conditionalFormatting></worksheet>"#
        )),
        "{xml}"
    );
    let xml = text(&package, STYLES);
    // Each change of the look added a format, of which the last one is in use.
    assert!(xml.contains(r#"<dxfs count="9">"#), "{xml}");
    let dxf = concat!(
        r#"<dxf><font><b/><i val="0"/><u/><color rgb="FFFF0000"/></font>"#,
        r#"<numFmt numFmtId="164" formatCode="0.0"/>"#,
        r#"<fill><patternFill><bgColor theme="4" tint="0.5"/></patternFill></fill>"#,
        r#"<border><left style="thin"><color rgb="FF0000FF"/></left></border></dxf></dxfs>"#,
    );
    assert!(xml.contains(dxf), "{xml}");

    assert_eq!(again.count("A2"), n(1.0));
    assert_eq!(again.count("B1:B9"), n(0.0));
    let rule = again.condition("A1:C3", 1.0);
    for (member, value) in [
        ("Type", n(CELL_VALUE)),
        ("Operator", n(BETWEEN)),
        ("Formula1", t("1")),
        ("Formula2", t("=$D$1&\"<\"")),
        ("Priority", n(1.0)),
        ("StopIfTrue", yes(true)),
        ("PTCondition", yes(false)),
        ("ScopeType", n(0.0)),
        ("NumberFormat", t("0.0")),
    ] {
        assert_eq!(again.get(rule, member), value, "{member}");
    }
    assert_eq!(again.address(rule, "AppliesTo"), "A1:A3,C1");
    let font = again.object(rule, "Font");
    for (member, value) in [
        ("Bold", yes(true)),
        ("Italic", yes(false)),
        ("Strikethrough", NULL),
        ("Underline", n(2.0)),
        ("Color", n(RED)),
        ("Name", NULL),
    ] {
        assert_eq!(again.get(font, member), value, "{member}");
    }
    let interior = again.object(rule, "Interior");
    assert_eq!(again.get(interior, "ThemeColor"), n(5.0));
    assert_eq!(again.get(interior, "TintAndShade"), n(0.5));
    let borders = again.object(rule, "Borders");
    assert_eq!(again.get(borders, "LineStyle"), NULL);
    let left = again.item(borders, "Item", n(7.0));
    assert_eq!(again.get(left, "LineStyle"), n(1.0));
    assert_eq!(again.get(left, "Color"), n(BLUE));
    let right = again.item(borders, "Item", n(10.0));
    assert_eq!(again.get(right, "LineStyle"), NULL);
}

#[test]
fn rules_take_turns() {
    let mut book = Book::new(&["5|5"]);
    let colors = [RED, GREEN, BLUE];
    let rules = colors.map(|color| {
        let args = [n(CELL_VALUE), n(GREATER), t("1")];
        book.fill_where("A1:B1", &args, color)
    });
    let order = |book: &mut Book| {
        let priorities = rules.map(|rule| expect_number(book.get(rule, "Priority")));
        (priorities, book.fills("A1")[0])
    };
    assert_eq!(order(&mut book), ([1.0, 2.0, 3.0], RED));
    book.call(rules[2], "SetFirstPriority", &[]);
    assert_eq!(order(&mut book), ([2.0, 3.0, 1.0], BLUE));
    book.set(rules[1], "Priority", n(2.0));
    assert_eq!(order(&mut book), ([3.0, 2.0, 1.0], BLUE));
    book.call(rules[2], "SetLastPriority", &[]);
    assert_eq!(order(&mut book), ([2.0, 1.0, 3.0], GREEN));
    let first = book.condition("A1", 1.0);
    let interior = book.object(first, "Interior");
    assert_eq!(book.get(interior, "Color"), n(GREEN));

    book.call(rules[1], "Delete", &[]);
    assert_eq!(
        book.error(rules[1], "SetFirstPriority", &[]),
        OmErrorCode::NotFound
    );
    assert_eq!(book.get(rules[0], "Priority"), n(1.0));
    assert_eq!(book.count("A1:B1"), n(2.0));
    // The object of a rule stays good over a save and over edits of other cells.
    save_in_place(&mut book);
    let row = book.range("1:1");
    book.call(row, "Insert", &[]);
    assert_eq!(book.address(rules[2], "AppliesTo"), "A2:B2");
    let conditions = book.conditions("B2");
    book.call(conditions, "Delete", &[]);
    assert_eq!(book.address(rules[2], "AppliesTo"), "A2");
    assert_eq!(book.count("A2:B2"), n(2.0));
    book.call(rules[0], "Delete", &[]);
    book.call(rules[2], "Delete", &[]);
    let xml = book.sheet_xml();
    assert!(!xml.contains("conditionalFormatting"), "{xml}");
}

/// Saves the workbook and goes on with it.
fn save_in_place(book: &mut Book) {
    book.runtime
        .save_workbook(
            book.workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save");
}

#[test]
fn rules_that_say_more_than_one_thing_mix() {
    let mut book = Book::new(&["5"]);
    let cell = book.range("A1");
    let own = book.object(cell, "Font");
    book.set(own, "Italic", yes(true));
    book.set(own, "Color", n(GREEN));
    let args = [n(CELL_VALUE), n(EQUAL), t("5")];
    let first = book.fill_where("A1", &args, RED);
    let second = book.fill_where("A1", &args, BLUE);
    let font = book.object(second, "Font");
    book.set(font, "Bold", yes(true));
    book.set(font, "Italic", yes(false));
    book.set(second, "NumberFormat", t("0.00"));
    let shown = |book: &mut Book| {
        let display = book.object(cell, "DisplayFormat");
        let font = book.object(display, "Font");
        [
            book.get(font, "Bold"),
            book.get(font, "Italic"),
            book.get(font, "Color"),
            book.get(display, "NumberFormat"),
            n(book.fills("A1")[0]),
        ]
    };
    assert_eq!(
        shown(&mut book),
        [yes(false), yes(true), n(GREEN), t("General"), n(RED)]
    );
    book.set(first, "StopIfTrue", yes(false));
    assert_eq!(
        shown(&mut book),
        [yes(true), yes(false), n(GREEN), t("0.00"), n(RED)]
    );
    // The cell itself is as it was.
    assert_eq!(book.get(own, "Bold"), yes(false));
    assert_eq!(book.get(cell, "NumberFormat"), t("General"));
    let display = book.object(cell, "DisplayFormat");
    let font = book.object(display, "Font");
    assert_eq!(
        book.set_error(font, "Bold", yes(true)),
        OmErrorCode::Unsupported
    );
    assert_eq!(
        book.set_error(display, "WrapText", yes(true)),
        OmErrorCode::Unsupported
    );
    assert_eq!(book.get(display, "WrapText"), yes(false));

    let borders = book.object(second, "Borders");
    book.set(borders, "LineStyle", n(1.0));
    let lines = book.object(display, "Borders");
    let top = book.item(lines, "Item", n(8.0));
    assert_eq!(book.get(top, "LineStyle"), n(1.0));
}

#[test]
fn conditions_hold_where_excel_says() {
    let mut book = Book::new(&["1|a|x", "2|b|y", "3|A|x", "7||", "7|Tea time|7"]);
    book.set_value("D1", yes(true));
    book.set_formula("D2", "=1/0");
    book.set_value("D3", t("'7"));
    let cases: Vec<(&str, Vec<OmValue>, &[f64])> = vec![
        (
            "A1:A5",
            vec![n(CELL_VALUE), n(BETWEEN), t("3"), t("2")],
            &[2.0, 3.0],
        ),
        (
            "A1:A5",
            vec![n(CELL_VALUE), n(NOT_BETWEEN), t("3"), t("2")],
            &[1.0, 4.0, 5.0],
        ),
        (
            "A1:A5",
            vec![n(CELL_VALUE), n(LESS), t("=$A$3")],
            &[1.0, 2.0],
        ),
        // Text comes after every number, and logical values after every text.
        (
            "D1:D3",
            vec![n(CELL_VALUE), n(GREATER), t("100")],
            &[1.0, 3.0],
        ),
        ("D1:D3", vec![n(CELL_VALUE), n(EQUAL), t("7")], &[]),
        ("B1:B5", vec![n(CELL_VALUE), n(EQUAL), t("a")], &[1.0, 3.0]),
        // An empty cell is zero to a number and no text to a text.
        ("B1:B5", vec![n(CELL_VALUE), n(EQUAL), t("0")], &[4.0]),
        (
            "B1:B5",
            vec![n(CELL_VALUE), n(NOT_EQUAL), t("b")],
            &[1.0, 3.0, 4.0, 5.0],
        ),
        (
            "B1:B5",
            vec![n(EXPRESSION), MISSING, t("=$A1>2")],
            &[3.0, 4.0, 5.0],
        ),
        ("B1:B5", vec![n(EXPRESSION), MISSING, t("=$B1")], &[]),
        (
            "A1:A5",
            vec![n(EXPRESSION), MISSING, t("=A1-7")],
            &[1.0, 2.0, 3.0],
        ),
        (
            "A1:A5",
            vec![n(EXPRESSION), MISSING, t("=A2>A1")],
            &[1.0, 2.0, 3.0],
        ),
        ("B1:B5", vec![n(10.0)], &[4.0]),
        ("B1:B5", vec![n(13.0)], &[1.0, 2.0, 3.0, 5.0]),
        ("D1:D3", vec![n(16.0)], &[2.0]),
        ("D1:D3", vec![n(17.0)], &[1.0, 3.0]),
        (
            "B1:B5",
            vec![n(TEXT_STRING), MISSING, MISSING, MISSING, t("T"), n(0.0)],
            &[5.0],
        ),
        (
            "B1:B5",
            vec![n(TEXT_STRING), MISSING, MISSING, MISSING, t("A"), n(1.0)],
            &[2.0, 4.0],
        ),
        (
            "B1:B5",
            vec![n(TEXT_STRING), MISSING, MISSING, MISSING, t("te"), n(2.0)],
            &[5.0],
        ),
        (
            "B1:B5",
            vec![n(TEXT_STRING), MISSING, MISSING, MISSING, t("ME"), n(3.0)],
            &[5.0],
        ),
    ];
    for (address, args, expected) in cases {
        book.fill_where(address, &args, RED);
        let holds = |fills: Vec<f64>| {
            (1..)
                .zip(fills)
                .filter(|(_, color)| *color == RED)
                .map(|(place, _)| f64::from(place))
                .collect::<Vec<_>>()
        };
        assert_eq!(holds(book.fills(address)), expected, "{address} {args:?}");
        let conditions = book.conditions(address);
        book.call(conditions, "Delete", &[]);
    }
}

#[test]
fn conditions_go_by_the_last_calculation() {
    let mut book = Book::new(&["1"]);
    let application = book.runtime.root_application();
    book.set(application, "Calculation", n(-4135.0));
    book.set_formula("B1", "=A1*2");
    book.calculate();
    let args = [n(EXPRESSION), MISSING, t("=$B1>5")];
    book.fill_where("B1:C1", &args, RED);
    book.set_value("A1", n(5.0));
    assert_eq!(book.value("B1"), n(2.0));
    assert_eq!(book.fills("B1:C1"), [WHITE, WHITE]);
    book.calculate();
    assert_eq!(book.value("B1"), n(10.0));
    assert_eq!(book.fills("B1:C1"), [RED, RED]);
}

#[test]
fn values_are_compared_with_each_other() {
    let mut book = Book::new(&["1|a", "2|b", "3|A", "4|", "10|c"]);
    let fill = |book: &mut Book, rule| {
        let interior = book.object(rule, "Interior");
        book.set(interior, "Color", n(RED));
    };
    let mut check = |address: &str, member: &str, sets: &[(&str, OmValue)], expected: &str| {
        let rule = book.add(address, member, &[]);
        fill(&mut book, rule);
        for (member, value) in sets {
            book.set(rule, member, value.clone());
            assert_eq!(book.get(rule, member), *value, "{member}");
        }
        let fills = book.fills(address).into_iter();
        let shown = fills
            .map(|color| if color == RED { 'x' } else { '-' })
            .collect::<String>();
        assert_eq!(shown, expected, "{member} {sets:?}");
        // It is the same after a save.
        let (_, mut again) = book.reopened();
        let kept = again.condition(address, 1.0);
        for (member, value) in sets {
            assert_eq!(again.get(kept, member), *value, "{member}");
        }
        book.call(rule, "Delete", &[]);
    };
    check("A1:A5", "AddTop10", &[], "xxxxx");
    check("A1:A5", "AddTop10", &[("Rank", n(2.0))], "---xx");
    check(
        "A1:A5",
        "AddTop10",
        &[("TopBottom", n(0.0)), ("Rank", n(1.0))],
        "x----",
    );
    check(
        "A1:A5",
        "AddTop10",
        &[("Percent", yes(true)), ("Rank", n(50.0))],
        "---xx",
    );
    // The average is 4.
    check("A1:A5", "AddAboveAverage", &[], "----x");
    check(
        "A1:A5",
        "AddAboveAverage",
        &[("AboveBelow", n(1.0))],
        "xxx--",
    );
    check(
        "A1:A5",
        "AddAboveAverage",
        &[("AboveBelow", n(2.0))],
        "---xx",
    );
    check(
        "A1:A5",
        "AddAboveAverage",
        &[("AboveBelow", n(3.0))],
        "xxxx-",
    );
    check("B1:B5", "AddUniqueValues", &[], "-x--x");
    check(
        "B1:B5",
        "AddUniqueValues",
        &[("DupeUnique", n(1.0))],
        "x-x--",
    );

    let rule = book.add("A1:A5", "AddAboveAverage", &[]);
    assert_eq!(
        book.set_error(rule, "NumStdDev", n(1.0)),
        OmErrorCode::InvalidArgument
    );
    book.set(rule, "AboveBelow", n(4.0));
    book.set(rule, "NumStdDev", n(2.0));
    let xml = book.sheet_xml();
    assert!(
        xml.contains(r#"type="aboveAverage" priority="1" stopIfTrue="1" stdDev="2"/>"#),
        "{xml}"
    );
    let range = book.range("A1");
    let display = book.object(range, "DisplayFormat");
    let interior = book.object(display, "Interior");
    let error = book.runtime.dispatch_get(interior, "Color", &[]);
    assert_eq!(
        error.expect_err("deviations").code,
        OmErrorCode::Unsupported
    );
}

#[test]
fn a_color_scale_fills_between_its_colors() {
    let mut book = Book::new(&["0|x", "5", "10", "20"]);
    let scale = book.add("A1:B4", "AddColorScale", &[n(3.0)]);
    let criteria = book.object(scale, "ColorScaleCriteria");
    assert_eq!(book.get(criteria, "Count"), n(3.0));
    for (index, color) in [(1.0, 0.0), (2.0, RED), (3.0, WHITE)] {
        let criterion = book.item(criteria, "Item", n(index));
        assert_eq!(book.get(criterion, "Index"), n(index));
        let shade = book.object(criterion, "FormatColor");
        book.set(shade, "Color", n(color));
    }
    // The middle one is at half of the values, which is 7.5.
    let middle = book.item(criteria, "Item", n(2.0));
    assert_eq!(book.get(middle, "Type"), n(5.0));
    assert_eq!(book.get(middle, "Value"), n(50.0));
    assert_eq!(
        book.fills("A1:A4"),
        [0.0, 170.0, RED + 51.0 * 65_792.0, WHITE]
    );
    // Text has no place on a scale.
    assert_eq!(book.fills("B1:B2"), [WHITE, WHITE]);

    book.set(middle, "Type", n(3.0));
    assert_eq!(book.fills("A2:A3"), [128.0, RED]);
    book.set_value("D1", n(5.0));
    book.set(middle, "Type", n(0.0));
    book.set(middle, "Value", t("=$D$1"));
    assert_eq!(book.get(middle, "Value"), t("=$D$1"));
    assert_eq!(book.fills("A2"), [RED]);
    let first = book.item(criteria, "Item", n(1.0));
    for (criterion, member, value) in [
        (middle, "Type", n(1.0)),
        (middle, "Type", n(6.0)),
        (middle, "Value", t("=D1")),
        (middle, "Value", t("=Sheet1!$D$1")),
        (middle, "Value", t("five")),
        (first, "Value", n(1.0)),
        (first, "Type", n(2.0)),
        (scale, "StopIfTrue", yes(true)),
    ] {
        assert_eq!(
            book.set_error(criterion, member, value.clone()),
            OmErrorCode::InvalidArgument,
            "{member} {value:?}"
        );
    }
    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(concat!(
            r#"<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="num" val="$D$1"/><cfvo type="max"/>"#,
            r#"<color rgb="FF000000"/><color rgb="FFFF0000"/><color rgb="FFFFFFFF"/></colorScale></cfRule>"#
        )),
        "{xml}"
    );
    assert_eq!(again.fills("A2"), [RED]);
}

#[test]
fn a_data_bar_is_saved_in_both_places() {
    let mut book = Book::new(&["1", "-2"]);
    let bar = book.add("A1:A2", "AddDatabar", &[]);
    let color = book.object(bar, "BarColor");
    book.set(color, "Color", n(GREEN));
    let low = book.object(bar, "MinPoint");
    assert_eq!(book.get(low, "Type"), n(6.0));
    book.call(low, "Modify", &[n(3.0), n(5.0)]);
    let high = book.object(bar, "MaxPoint");
    book.call(high, "Modify", &[n(4.0), t("=MAX($A$1:$A$2)")]);
    let border = book.object(bar, "BarBorder");
    assert_eq!(book.get(border, "Type"), n(0.0));
    book.set(border, "Type", n(1.0));
    let shade = book.object(border, "Color");
    assert_eq!(book.get(shade, "Color"), n(GREEN));
    let negative = book.object(bar, "NegativeBarFormat");
    assert_eq!(book.get(negative, "ColorType"), n(0.0));
    let shade = book.object(negative, "Color");
    assert_eq!(book.get(shade, "Color"), n(RED));
    book.set(shade, "Color", n(BLUE));
    book.set(negative, "BorderColorType", n(0.0));
    let axis = book.object(bar, "AxisColor");
    book.set(axis, "ColorIndex", n(3.0));
    let settings = [
        ("BarFillType", n(0.0)),
        ("AxisPosition", n(1.0)),
        ("Direction", n(-5004.0)),
        ("ShowValue", yes(false)),
        ("PercentMin", n(10.0)),
        ("PercentMax", n(80.0)),
    ];
    for (member, value) in &settings {
        book.set(bar, member, value.clone());
    }
    assert_eq!(
        book.set_error(bar, "PercentMin", n(81.0)),
        OmErrorCode::InvalidArgument
    );

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    let id = "{0E1C5D3A-7B42-4F60-9D18-000000000001}";
    for expected in [
        format!(
            r#"<cfRule type="dataBar" priority="1"><dataBar minLength="10" maxLength="80" showValue="0"><cfvo type="percent" val="5"/><cfvo type="formula" val="MAX($A$1:$A$2)"/><color rgb="FF00FF00"/></dataBar><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}"><x14:id>{id}</x14:id></ext></extLst></cfRule>"#
        ),
        format!(
            r#"<x14:cfRule type="dataBar" id="{id}"><x14:dataBar minLength="10" maxLength="80" showValue="0" border="1" gradient="0" direction="rightToLeft" negativeBarBorderColorSameAsPositive="0" axisPosition="middle"><x14:cfvo type="percent"><xm:f>5</xm:f></x14:cfvo><x14:cfvo type="formula"><xm:f>MAX($A$1:$A$2)</xm:f></x14:cfvo><x14:borderColor rgb="FF00FF00"/><x14:negativeFillColor rgb="FF0000FF"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FFFF0000"/></x14:dataBar></x14:cfRule><xm:sqref>A1:A2</xm:sqref>"#
        ),
    ] {
        assert!(xml.contains(&expected), "missing {expected} in {xml}");
    }
    let bar = again.condition("A1", 1.0);
    for (member, value) in settings {
        assert_eq!(again.get(bar, member), value, "{member}");
    }
    // A bar leaves the format of its cells alone.
    assert_eq!(again.fills("A1:A2"), [WHITE, WHITE]);
    let conditions = again.conditions("A1:A2");
    again.call(conditions, "Delete", &[]);
    let xml = again.sheet_xml();
    assert!(xml.ends_with("</sheetData></worksheet>"), "{xml}");
}

#[test]
fn icon_sets_are_chosen_and_mixed() {
    let mut book = Book::new(&["1", "2", "3"]);
    let icons = book.add("A1:A3", "AddIconSetCondition", &[]);
    let root = expect_object_handle(book.get(book.sheet, "Parent"));
    let sets = book.object(root, "IconSets");
    assert_eq!(book.get(sets, "Count"), n(20.0));
    let set = book.item(sets, "Item", n(9.0));
    book.set(icons, "IconSet", OmValue::Object(set));
    let chosen = book.object(icons, "IconSet");
    assert_eq!(book.get(chosen, "ID"), n(9.0));
    assert_eq!(book.get(chosen, "Count"), n(4.0));
    book.set(icons, "ShowIconOnly", yes(true));
    let criteria = book.object(icons, "IconCriteria");
    assert_eq!(book.get(criteria, "Count"), n(4.0));
    let second = book.item(criteria, "Item", n(2.0));
    assert_eq!(book.get(second, "Value"), n(25.0));
    assert_eq!(book.get(second, "Icon"), n(26.0));
    book.set(icons, "ReverseOrder", yes(true));
    assert_eq!(book.get(second, "Icon"), n(25.0));
    book.set(second, "Type", n(0.0));
    book.set(second, "Value", n(1.5));
    book.set(second, "Operator", n(GREATER));
    let first = book.item(criteria, "Item", n(1.0));
    assert_eq!(
        book.set_error(first, "Value", n(1.0)),
        OmErrorCode::InvalidArgument
    );
    let xml = book.sheet_xml();
    assert!(
        xml.contains(r#"<iconSet iconSet="4Arrows" showValue="0" reverse="1"><cfvo type="percent" val="0"/><cfvo type="num" gte="0" val="1.5"/>"#),
        "{xml}"
    );
    assert!(!xml.contains("x14"), "{xml}");

    // An icon of another set makes the rule one that only the extensions can state.
    book.set(second, "Icon", n(42.0));
    let last = book.item(criteria, "Item", n(4.0));
    book.set(last, "Icon", n(-1.0));
    let chosen = book.object(icons, "IconSet");
    assert_eq!(book.get(chosen, "ID"), n(-1.0));
    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    for expected in [
        r#"<x14:iconSet iconSet="4Arrows" showValue="0" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num" gte="0"><xm:f>1.5</xm:f></x14:cfvo>"#,
        r#"<x14:cfIcon iconSet="4Arrows" iconId="3"/><x14:cfIcon iconSet="3Stars" iconId="2"/><x14:cfIcon iconSet="4Arrows" iconId="1"/><x14:cfIcon iconSet="NoIcons" iconId="0"/>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }
    assert!(!xml.contains("<conditionalFormatting"), "{xml}");
    let icons = again.condition("A1", 1.0);
    let criteria = again.object(icons, "IconCriteria");
    for (index, icon) in [(1.0, 1.0), (2.0, 42.0), (3.0, 26.0), (4.0, -1.0)] {
        let criterion = again.item(criteria, "Item", n(index));
        assert_eq!(again.get(criterion, "Icon"), n(icon), "{index}");
    }
    let boxes = expect_object_handle(again.get(again.sheet, "Parent"));
    let boxes = expect_object_handle(
        again
            .runtime
            .dispatch_get(boxes, "IconSets", &[n(20.0)])
            .expect("boxes"),
    );
    again.set(icons, "IconSet", OmValue::Object(boxes));
    let xml = again.sheet_xml();
    assert!(
        xml.contains(
            r#"<x14:iconSet iconSet="5Boxes" showValue="0"><x14:cfvo type="percent"><xm:f>0</xm:f>"#
        ),
        "{xml}"
    );
}

#[test]
fn relative_references_start_from_the_active_cell() {
    let mut book = Book::new(&["1|2"]);
    book.select("B2");
    let args = [n(EXPRESSION), MISSING, t("=A2>$A$1")];
    let rule = book.fill_where("C4:C6", &args, RED);
    let xml = book.sheet_xml();
    assert!(xml.contains("<formula>B4&gt;$A$1</formula>"), "{xml}");
    assert_eq!(book.formula_of("C6", 1.0), "=A2>$A$1");
    let range = book.range("C5:D6");
    book.call(rule, "ModifyAppliesToRange", &[OmValue::Object(range)]);
    let xml = book.sheet_xml();
    assert!(
        xml.contains(r#"sqref="C5:D6"><cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>B5&gt;$A$1</formula>"#),
        "{xml}"
    );
    book.call(
        rule,
        "Modify",
        &[n(CELL_VALUE), n(GREATER_EQUAL), t("=$B2")],
    );
    let xml = book.sheet_xml();
    assert!(
        xml.contains(r#"<cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="greaterThanOrEqual"><formula>$B5</formula>"#),
        "{xml}"
    );
    book.call(rule, "Modify", &[n(EXPRESSION), MISSING, t("=1")]);
    assert_eq!(book.formula_of("C5", 1.0), "=1");
    // Texts and days are formulas about the first cell.
    let args = [n(TEXT_STRING), MISSING, MISSING, MISSING, t("a\"b"), n(2.0)];
    let text_rule = book.add("D8:D9", "Add", &args);
    assert_eq!(
        book.get(text_rule, "Formula1"),
        t(r#"=LEFT(B2,LEN("a""b"))="a""b""#)
    );
    book.set(text_rule, "TextOperator", n(0.0));
    book.set(text_rule, "Text", t("c"));
    let args = [
        n(TIME_PERIOD),
        MISSING,
        MISSING,
        MISSING,
        MISSING,
        MISSING,
        n(1.0),
    ];
    let day = book.add("D8:D9", "Add", &args);
    book.set(day, "DateOperator", n(6.0));
    let xml = book.sheet_xml();
    for expected in [
        r#"<cfRule type="containsText" priority="2" stopIfTrue="1" operator="containsText" text="c"><formula>NOT(ISERROR(SEARCH("c",D8)))</formula>"#,
        r#"<cfRule type="timePeriod" priority="3" stopIfTrue="1" timePeriod="tomorrow"><formula>FLOOR(D8,1)=TODAY()+1</formula>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }
}

#[test]
fn a_rule_about_another_worksheet_goes_to_the_extensions() {
    let mut book = Book::new(&["1", "2"]);
    let args = [n(EXPRESSION), MISSING, t("=Sheet1!$A1>1")];
    let rule = book.fill_where("A1:A2", &args, RED);
    let font = book.object(rule, "Font");
    book.set(font, "Bold", yes(true));
    assert_eq!(book.fills("A1:A2"), [WHITE, RED]);
    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    let expected = r#"<xm:f>Sheet1!$A1&gt;1</xm:f><x14:dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>A1:A2</xm:sqref>"#;
    assert!(
        xml.contains(&expected.replace(
            "<x14:dxf>",
            "<x14:dxf xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        )),
        "{xml}"
    );
    assert_eq!(again.fills("A1:A2"), [WHITE, RED]);

    // One that comes to name a worksheet takes its format along.
    let args = [n(CELL_VALUE), n(GREATER), t("5")];
    let rule = again.fill_where("B1:B2", &args, GREEN);
    let args = [n(CELL_VALUE), n(LESS), t("=Sheet1!$A$2")];
    again.call(rule, "Modify", &args);
    let xml = again.sheet_xml();
    assert!(!xml.contains("<conditionalFormatting"), "{xml}");
    assert_eq!(again.fills("B1:B2"), [GREEN, GREEN]);
}

#[test]
fn copies_bring_their_rules_and_cuts_move_them() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting sqref="A1:A2"><cfRule type="expression" priority="1"><formula>$C1</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="E1:F9"><cfRule type="expression" priority="2"><formula>$Z1</formula></cfRule></conditionalFormatting>"#;
    let rules = |book: &mut Book, cells: &[&str]| {
        let shown = |cell: &&str| match book.count(cell) {
            OmValue::Number(1.0) => {
                book.select(cell);
                book.formula_of(cell, 1.0)
            }
            count => format!("{}", expect_number(count)),
        };
        cells.iter().map(shown).collect::<Vec<_>>().join(" ")
    };
    // The third row of the source has no rule, and the copy takes off the one there.
    let mut book = book_of(sheet);
    let (source, target) = (book.range("A1:A3"), book.range("E5"));
    book.call(source, "Copy", &[OmValue::Object(target)]);
    assert_eq!(
        rules(&mut book, &["E4", "E5", "E6", "E7", "E8", "F6"]),
        "=$Z4 =$C5 =$C6 0 =$Z8 =$Z6"
    );
    let xml = book.sheet_xml();
    assert!(
        xml.contains(r#"sqref="A1:A2 E5:E6"><cfRule type="expression" priority="1"><formula>$C1<"#),
        "{xml}"
    );

    for (paste, expected) in [
        (-4104.0, "=$C5"), // xlPasteAll
        (6.0, "=$Z5"),     // xlPasteValidation
        (7.0, "=$C5"),     // xlPasteAllExceptBorders
        (-4122.0, "=$C5"), // xlPasteFormats
        (-4163.0, "=$Z5"), // xlPasteValues
        (-4123.0, "=$Z5"), // xlPasteFormulas
    ] {
        let mut book = book_of(sheet);
        let (source, target) = (book.range("A1"), book.range("E5"));
        book.call(source, "Copy", &[]);
        book.call(target, "PasteSpecial", &[n(paste)]);
        assert_eq!(rules(&mut book, &["E5"]), expected, "{paste}");
    }

    let mut book = book_of(sheet);
    let (source, target) = (book.range("E1:E3"), book.range("A2"));
    book.call(source, "Cut", &[OmValue::Object(target)]);
    // The rule still reads the cells as far to the right as before.
    assert_eq!(
        rules(&mut book, &["A1", "A2", "A4", "E1", "E4", "F1"]),
        "=$C1 =$Z2 =$Z4 0 =$Z4 =$Z1"
    );

    let mut book = book_of(sheet);
    let filled = book.range("A2:C4");
    book.call(filled, "FillDown", &[]);
    let filled = book.range("D1:F1");
    book.call(filled, "FillRight", &[]);
    assert_eq!(
        rules(&mut book, &["A4", "A5", "D1", "E1", "F1", "E2"]),
        "=$C4 0 0 0 0 =$Z2"
    );
    let cleared = book.range("A2");
    book.call(cleared, "ClearContents", &[]);
    assert_eq!(rules(&mut book, &["A2"]), "=$C2");
    book.call(cleared, "ClearFormats", &[]);
    assert_eq!(rules(&mut book, &["A1", "A2", "A3"]), "=$C1 0 =$C3");
    let cleared = book.range("A3");
    book.call(cleared, "Clear", &[]);
    assert_eq!(rules(&mut book, &["A3", "A4"]), "0 =$C4");
}

#[test]
fn rules_and_their_formats_go_to_another_workbook() {
    let mut book = Book::new(&["1", "2"]);
    let args = [n(CELL_VALUE), n(EQUAL), t("2")];
    book.fill_where("A1:A2", &args, BLUE);
    book.add("A1:A2", "AddDatabar", &[]);
    let args = [n(EXPRESSION), MISSING, t("=Sheet1!$A$1=1")];
    book.fill_where("B1", &args, RED);
    let other = book
        .runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("other workbook");
    let first = expect_object_handle(
        book.runtime
            .dispatch_get(other.0, "Worksheets", &[n(1.0)])
            .expect("worksheet"),
    );
    let target = expect_object_handle(
        book.runtime
            .dispatch_invoke(first, "Range", &[t("H20")])
            .expect("range"),
    );
    // This one looks at the workbook that it comes from, where A1 is 1.
    let named = book.range("B1");
    book.call(named, "Copy", &[OmValue::Object(target)]);
    let conditions = book.object(target, "FormatConditions");
    let rule = book.item(conditions, "Item", n(1.0));
    assert_eq!(book.get(rule, "Formula1"), t("=[1]Sheet1!$A$1=1"));
    let display = book.object(target, "DisplayFormat");
    let interior = book.object(display, "Interior");
    assert_eq!(book.get(interior, "Color"), n(RED));
    let source = book.range("A1:A2");
    book.call(source, "Copy", &[OmValue::Object(target)]);
    let copied = expect_object_handle(
        book.runtime
            .dispatch_invoke(first, "Range", &[t("H20:H21")])
            .expect("range"),
    );
    let conditions = book.object(copied, "FormatConditions");
    assert_eq!(book.get(conditions, "Count"), n(2.0));
    let rule = book.item(conditions, "Item", n(1.0));
    let interior = book.object(rule, "Interior");
    assert_eq!(book.get(interior, "Color"), n(BLUE));
    let second = book.cell(copied, 2.0);
    let display = book.object(second, "DisplayFormat");
    let interior = book.object(display, "Interior");
    assert_eq!(book.get(interior, "Color"), n(BLUE));
}

#[test]
fn a_rule_whose_cells_are_cut_to_another_worksheet_keeps_its_look() {
    let mut book = Book::new(&["1", "2"]);
    for (cell, formula) in [("A1", "=$B$1=\"\""), ("A2", "=$B$2=\"\"")] {
        let args = [n(EXPRESSION), MISSING, t(formula)];
        book.fill_where(cell, &args, RED);
    }
    let sheets = book
        .runtime
        .dispatch_get(book.workbook.0, "Worksheets", &[]);
    let sheets = expect_object_handle(sheets.expect("Worksheets"));
    let other = expect_object_handle(book.call(sheets, "Add", &[]));
    let mut cut = |from: &str, to: &str| {
        let to = book.runtime.dispatch_invoke(other, "Range", &[t(to)]);
        let from = book.range(from);
        book.call(from, "Cut", &[to.expect("range")]);
    };
    // The cell that one rule looks at goes, and so does the cell that has the other one.
    cut("B1", "D4");
    cut("A2", "A9");
    let name = expect_text(book.get(other, "Name"));
    assert_eq!(book.formula_of("A1", 1.0), format!("={name}!$D$4=\"\""));
    assert_eq!(book.fills("A1"), [RED]);
    let (package, mut again) = book.reopened();
    let sheet = text(&package, SHEET);
    let formula = format!("<xm:f>{name}!$D$4=\"\"</xm:f>");
    assert!(sheet.contains(&formula), "{sheet}");
    let fill = "<fill><patternFill><bgColor rgb=\"FFFF0000\"/></patternFill></fill></x14:dxf>";
    assert!(sheet.contains(fill), "{sheet}");
    assert!(!sheet.contains("<cfRule"), "{sheet}");
    // Both look at the other worksheet, where the cells are empty, too.
    for (sheet, cell, expected) in [
        ("Sheet1", "A1", format!("={name}!$D$4=\"\"")),
        (&name, "A9", "=Sheet1!$B$2=\"\"".to_string()),
    ] {
        let place = again.workbook.0;
        let sheet = again.runtime.dispatch_get(place, "Worksheets", &[t(sheet)]);
        let sheet = expect_object_handle(sheet.expect("worksheet"));
        let cell = again.runtime.dispatch_invoke(sheet, "Range", &[t(cell)]);
        let cell = expect_object_handle(cell.expect("range"));
        let conditions = again.object(cell, "FormatConditions");
        let rule = again.item(conditions, "Item", n(1.0));
        assert_eq!(again.get(rule, "Formula1"), t(&expected));
        let display = again.object(cell, "DisplayFormat");
        let interior = again.object(display, "Interior");
        assert_eq!(again.get(interior, "Color"), n(RED));
    }
}

#[test]
fn what_excel_refuses_is_refused_and_changes_nothing() {
    let mut book = Book::new(&["1"]);
    let args = [n(CELL_VALUE), n(EQUAL), t("2")];
    let rule = book.fill_where("A1:A2", &args, BLUE);
    let before = book.sheet_xml();
    let conditions = book.conditions("A1");
    let string = |operator: f64| {
        vec![
            n(TEXT_STRING),
            MISSING,
            MISSING,
            MISSING,
            t("a"),
            n(operator),
        ]
    };
    for args in [
        vec![],
        vec![n(CELL_VALUE)],
        vec![n(CELL_VALUE), n(EQUAL)],
        vec![n(CELL_VALUE), n(BETWEEN), t("1")],
        vec![n(CELL_VALUE), n(9.0), t("1")],
        vec![n(CELL_VALUE), n(EQUAL), t("")],
        vec![n(EXPRESSION), MISSING, t("A1>1")],
        vec![n(EXPRESSION), MISSING, t("=SUM(")],
        vec![n(EXPRESSION), MISSING, t("=Table1[a]>1")],
        vec![n(3.0)],
        vec![n(7.0)],
        string(4.0),
        string(0.0)[..4].to_vec(),
    ] {
        let code = book.error(conditions, "Add", &args);
        assert_eq!(code, OmErrorCode::InvalidArgument, "{args:?}");
    }
    assert_eq!(
        book.error(conditions, "AddColorScale", &[n(4.0)]),
        OmErrorCode::InvalidArgument
    );
    assert_eq!(
        book.error(conditions, "Item", &[n(2.0)]),
        OmErrorCode::InvalidArgument
    );
    let font = book.object(rule, "Font");
    let borders = book.object(rule, "Borders");
    for (object, member, value) in [
        (rule, "Priority", n(0.0)),
        (font, "Size", n(20.0)),
        (font, "Name", t("Arial")),
        (borders, "Weight", n(4.0)),
        (borders, "LineStyle", n(-4119.0)),
        (rule, "NumberFormat", t("[bad")),
    ] {
        assert_eq!(
            book.set_error(object, member, value),
            OmErrorCode::InvalidArgument,
            "{member}"
        );
    }
    assert_eq!(
        book.set_error(rule, "Rank", n(1.0)),
        OmErrorCode::Unsupported
    );
    let inside = book.runtime.dispatch_get(borders, "Item", &[n(11.0)]);
    assert_eq!(
        inside.expect_err("inside").code,
        OmErrorCode::InvalidArgument
    );
    assert_eq!(book.sheet_xml(), before);
}

#[test]
fn cells_that_a_table_may_format_do_not_tell_their_look() {
    let mut book = Book::new(&["a", "1", "2"]);
    book.add_table("A1:A3", 1.0);
    let args = [n(CELL_VALUE), n(EQUAL), t("1")];
    book.fill_where("A2:A3", &args, RED);
    // The rule has the last word where it holds.
    assert_eq!(book.fills("A2"), [RED]);
    let cell = book.range("A3");
    let display = book.object(cell, "DisplayFormat");
    for part in ["Interior", "Font", "Borders"] {
        let part = book.object(display, part);
        let error = book.runtime.dispatch_get(part, "Color", &[]);
        assert_eq!(error.expect_err("style").code, OmErrorCode::Unsupported);
    }
    assert_eq!(book.get(display, "NumberFormat"), t("General"));
}
