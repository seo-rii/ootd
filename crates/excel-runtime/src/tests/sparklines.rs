//! Sparklines, which go with the cells that they are in.

use super::moved_references::{book_of, part_text};
use super::structural_edits::Book;
use super::*;

fn t(text: &str) -> OmValue {
    OmValue::Text(text.to_string())
}

/// Two rows of numbers with a sparkline each, in one group with dates, and a sparkline of a third
/// row in a group of its own.
fn charted() -> Book {
    let group = |attributes: &str, dates: &str, rows: &[u32]| {
        let sparklines = rows.iter().map(|row| {
            format!(r#"<x14:sparkline><xm:f>Sheet1!A{row}:C{row}</xm:f><xm:sqref>D{row}</xm:sqref></x14:sparkline>"#)
        });
        format!(
            r#"<x14:sparklineGroup {attributes}><x14:colorSeries theme="4"/>{dates}<x14:sparklines>{}</x14:sparklines></x14:sparklineGroup>"#,
            sparklines.collect::<String>()
        )
    };
    let rows = (1..=4).map(|row| {
        format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}"><v>5</v></c><c r="C{row}"><v>3</v></c></row>"#)
    });
    let content = format!(
        r#"<sheetData>{}</sheetData><extLst><ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">{}{}</x14:sparklineGroups></ext></extLst>"#,
        rows.collect::<String>(),
        group(r#"type="column""#, "<xm:f>Sheet1!A1:C1</xm:f>", &[2, 3]),
        group(r#"high="1""#, "", &[4]),
    );
    book_of(&content, "<sheetData/>", "")
}

impl Book {
    /// The groups of a worksheet, as they are after a save, each with its cells and what these
    /// show.
    fn sparklines(&mut self, sheet: &str) -> Vec<String> {
        let part = match sheet {
            "Sheet1" => "xl/worksheets/sheet1.xml",
            _ => "xl/worksheets/sheet2.xml",
        };
        let xml = part_text(&self.save(), part);
        let between = |xml: &str, start: &str, end: &str| {
            let (_, rest) = xml.split_once(start)?;
            Some(rest.split_once(end)?.0.to_string())
        };
        let groups = xml.split("<x14:sparklineGroup ").skip(1).map(|group| {
            let (group, _) = group.split_once("</x14:sparklineGroup>").expect("group");
            let look = group.split('>').next().expect("tag");
            let sparklines = group.split("<x14:sparkline>").skip(1).map(|sparkline| {
                let cell = between(sparkline, "<xm:sqref>", "</xm:sqref>").expect("cell");
                let data = between(sparkline, "<xm:f>", "</xm:f>");
                format!(" {cell}={}", data.unwrap_or_default())
            });
            format!("{look}:{}", sparklines.collect::<String>())
        });
        groups.collect()
    }

    fn copy_cells(&mut self, from: (&str, &str), to: (&str, &str)) {
        let (source, target) = (self.cells(from.0, from.1), self.cells(to.0, to.1));
        self.runtime
            .dispatch_invoke(source, "Copy", &[OmValue::Object(target)])
            .expect("copy");
    }

    fn act_on(&mut self, address: &str, member: &str) {
        let range = self.cells("Sheet1", address);
        self.runtime
            .dispatch_invoke(range, member, &[])
            .expect(member);
    }
}

const COLUMN: &str = r#"type="column": D2=Sheet1!A2:C2 D3=Sheet1!A3:C3"#;
const HIGH: &str = r#"high="1": D4=Sheet1!A4:C4"#;

#[test]
fn copied_sparklines_show_the_cells_beside_them() {
    let mut book = charted();
    // Over the one of the other group, too.
    book.copy_cells(("Sheet1", "D3"), ("Sheet1", "D4:D5"));
    assert_eq!(
        book.sparklines("Sheet1"),
        [format!("{COLUMN} D4=Sheet1!A4:C4 D5=Sheet1!A5:C5")]
    );
    // Cells without one take the others away, but not when only their values are pasted.
    book.arm("Copy", ("Sheet1", "A1"));
    book.paste_special(("Sheet1", "D4"), &[OmValue::Number(-4163.0)]);
    book.copy_cells(("Sheet1", "A1"), ("Sheet1", "D5"));
    assert_eq!(
        book.sparklines("Sheet1"),
        [format!("{COLUMN} D4=Sheet1!A4:C4")]
    );
    // A copy that would show cells left of the first column shows none.
    book.copy_cells(("Sheet1", "D2:D3"), ("Sheet1", "B8"));
    assert_eq!(
        book.sparklines("Sheet1"),
        [format!("{COLUMN} D4=Sheet1!A4:C4 B8= B9=")]
    );
}

#[test]
fn copies_on_another_worksheet_are_a_group_there() {
    let mut book = charted();
    book.copy_cells(("Sheet1", "D2:D4"), ("Data", "E12"));
    assert_eq!(
        book.sparklines("Data"),
        [
            r#"type="column": E12=Sheet1!B12:D12 E13=Sheet1!B13:D13"#,
            r#"high="1": E14=Sheet1!B14:D14"#
        ]
    );
    let xml = part_text(&book.save(), "xl/worksheets/sheet2.xml");
    assert!(
        xml.contains(r#"<x14:colorSeries theme="4"/><xm:f>Sheet1!A1:C1</xm:f><x14:sparklines>"#),
        "{xml}"
    );
    assert_eq!(book.sparklines("Sheet1"), [COLUMN, HIGH]);
    // They have formulas of their own.
    book.rename("Sheet1", "New name");
    let groups = book.sparklines("Data");
    assert_eq!(groups[1], r#"high="1": E14='New name'!B14:D14"#);
}

#[test]
fn filled_cells_get_sparklines() {
    let mut book = charted();
    book.act_on("D2:D6", "FillDown");
    assert_eq!(
        book.sparklines("Sheet1"),
        [
            r#"type="column": D2=Sheet1!A2:C2 D3=Sheet1!A3:C3 D4=Sheet1!A4:C4 D5=Sheet1!A5:C5 D6=Sheet1!A6:C6"#
        ]
    );
    book.act_on("A2:D2", "FillRight");
    assert!(!book.sparklines("Sheet1")[0].contains(" D2="));
}

#[test]
fn cut_sparklines_show_what_they_did() {
    let mut book = charted();
    // Without what it shows, with it, and what it shows alone.
    book.cut(("Sheet1", "D2"), ("Sheet1", "H9"));
    book.cut(("Sheet1", "A3:D3"), ("Sheet1", "F20"));
    book.cut(("Sheet1", "A4:C4"), ("Data", "B2"));
    assert_eq!(
        book.sparklines("Sheet1"),
        [
            r#"type="column": H9=Sheet1!A2:C2 I20=Sheet1!F20:H20"#,
            r#"high="1": D4=Data!B2:D2"#,
        ]
    );
    book.cut(("Sheet1", "F20:I20"), ("Data", "A7"));
    assert_eq!(book.sparklines("Data"), [r#"type="column": D7=Data!A7:C7"#]);
    assert_eq!(
        book.sparklines("Sheet1"),
        [
            r#"type="column": H9=Sheet1!A2:C2"#,
            r#"high="1": D4=Data!B2:D2"#
        ]
    );
}

#[test]
fn sparklines_that_lose_their_cells_show_nothing() {
    let mut book = charted();
    book.copy_cells(("Sheet1", "D2"), ("Data", "D2"));
    let rows = book.cells("Sheet1", "A2:C2");
    book.runtime
        .dispatch_invoke(rows, "Delete", &[OmValue::Number(-4162.0)])
        .expect("Delete");
    assert_eq!(
        book.sparklines("Sheet1"),
        [
            r#"type="column": D2= D3=Sheet1!A2:C2"#,
            r#"high="1": D4=Sheet1!A3:C3"#
        ]
    );
    assert_eq!(book.sparklines("Data"), [r#"type="column": D2="#]);
}

#[test]
fn clearing_and_sorting_leave_sparklines_where_they_are() {
    let mut book = charted();
    book.act_on("D2:D4", "ClearContents");
    book.act_on("D2:D4", "ClearFormats");
    book.act_on("D2:D4", "Clear");
    let (range, key) = (book.cells("Sheet1", "A1:D4"), book.cells("Sheet1", "A1"));
    book.runtime
        .dispatch_invoke(range, "Sort", &[OmValue::Object(key), OmValue::Number(2.0)])
        .expect("Sort");
    assert_eq!(book.sparklines("Sheet1"), [COLUMN, HIGH]);
}

#[test]
fn copies_for_another_workbook_go_without_sparklines() {
    let mut book = charted();
    let workbooks = book.runtime.root_application();
    let workbooks = book
        .runtime
        .dispatch_get(workbooks, "Workbooks", &[])
        .expect("Workbooks");
    let other = book
        .runtime
        .dispatch_invoke(expect_object_handle(workbooks), "Add", &[])
        .expect("Add");
    let sheets = book
        .runtime
        .dispatch_get(
            expect_object_handle(other),
            "Worksheets",
            &[OmValue::Number(1.0)],
        )
        .expect("worksheet");
    let target = book
        .runtime
        .dispatch_invoke(expect_object_handle(sheets), "Range", &[t("A1")])
        .expect("range");
    let source = book.cells("Sheet1", "A2:D2");
    let error = book
        .runtime
        .dispatch_invoke(source, "Cut", std::slice::from_ref(&target))
        .expect_err("a sparkline cannot go to another workbook");
    assert_eq!(error.code, OmErrorCode::Unsupported);
    let source = book.cells("Sheet1", "A2:D2");
    book.runtime
        .dispatch_invoke(source, "Copy", &[target])
        .expect("Copy");
    assert_eq!(book.sparklines("Sheet1"), [COLUMN, HIGH]);
}
