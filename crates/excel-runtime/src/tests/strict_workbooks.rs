//! Strict workbooks take the edits that Transitional ones take, and stay Strict.

use super::linked_books::Pair;
use super::moved_references::{package_of, relationships};
use super::structural_edits::{Book, assert_contains, part_text};
use super::*;

const STRICT: &str = "http://purl.oclc.org/ooxml/";
const TRANSITIONAL: &str = "http://schemas.openxmlformats.org/";

/// The names of these workbooks in both dialects.
const NAMES: [(&str, &str); 5] = [
    ("spreadsheetml/2006/main", "spreadsheetml/main"),
    ("drawingml/2006/", "drawingml/"),
    (
        "officeDocument/2006/relationships",
        "officeDocument/relationships",
    ),
    (
        "officeDocument/2006/docPropsVTypes",
        "officeDocument/docPropsVTypes",
    ),
    (
        "officeDocument/2006/extended-properties",
        "officeDocument/extendedProperties",
    ),
];

fn strict_text(text: &str) -> String {
    let text = NAMES.iter().fold(text.to_string(), |text, (from, to)| {
        text.replace(&format!("{TRANSITIONAL}{from}"), &format!("{STRICT}{to}"))
    });
    // VML has no other type.
    text.replace(
        &format!("{STRICT}officeDocument/relationships/vmlDrawing"),
        &format!("{TRANSITIONAL}officeDocument/2006/relationships/vmlDrawing"),
    )
}

/// The Strict workbook that says the same.
fn strict(package: &OpcPackage) -> OpcPackage {
    let mut strict = package.clone();
    for part in package.parts() {
        let Ok(text) = std::str::from_utf8(&part.bytes) else {
            continue;
        };
        let mut text = strict_text(text);
        if part.name == "xl/workbook.xml" {
            text = text.replacen("<workbook ", "<workbook conformance=\"strict\" ", 1);
        }
        strict
            .replace_part_bytes(&part.name, text.into_bytes())
            .expect("replace part");
    }
    strict
}

const CHART: &str = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1:$B$2</c:f></c:strRef></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent1"><a:shade val="50%"/></a:schemeClr></a:solidFill></c:spPr><c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f></c:numRef></c:val></c:ser><c:gapWidth val="150"/><c:axId val="10"/><c:axId val="20"/></c:barChart><c:catAx><c:axId val="10"/></c:catAx><c:valAx><c:axId val="20"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#;

const DRAWING: &str = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink="Data!$A$2"><xdr:nvSpPr><xdr:cNvPr id="3" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;

const CHART_PART: &str = "xl/charts/chart1.xml";
const DRAWING_PART: &str = "xl/drawings/drawing1.xml";

/// The worksheets Sheet1 and Data. The latter has the cells of the chart and the drawing.
fn workbook_with_chart() -> OpcPackage {
    let data = r#"<sheetData><row r="1"><c r="A1" t="str"><v>Item</v></c><c r="B1" t="str"><v>Total</v></c></row><row r="2"><c r="A2" t="str"><v>a</v></c><c r="B2"><v>3</v></c></row><row r="3"><c r="A3" t="str"><v>b</v></c><c r="B3"><v>4</v></c></row></sheetData><drawing r:id="rId1"/>"#;
    package_of(
        r#"<sheetData><row r="1"><c r="A1"><f>SUM(Data!B2:B3)</f><v>7</v></c></row></sheetData>"#,
        data,
        r#"<definedName name="Total">Data!$B$2:$B$3</definedName>"#,
        &[
            (
                "xl/worksheets/_rels/sheet2.xml.rels",
                "",
                &relationships("drawing", "../drawings/drawing1.xml"),
            ),
            (
                DRAWING_PART,
                "application/vnd.openxmlformats-officedocument.drawing+xml",
                DRAWING,
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels",
                "",
                &relationships("chart", "../charts/chart1.xml"),
            ),
            (
                CHART_PART,
                "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
                CHART,
            ),
        ],
    )
}

fn contents(package: &OpcPackage) -> Vec<(String, String)> {
    let parts = package.parts().iter();
    parts
        .map(|part| (part.name.clone(), part_text(package, &part.name)))
        .collect()
}

fn open(package: &OpcPackage) -> Book {
    Book::open(package.to_bytes().expect("bytes"))
}

/// Does the same with a workbook and its Strict form, and compares what is saved.
fn check(package: &OpcPackage, edit: impl Fn(&mut Book)) -> OpcPackage {
    let saved = [package.clone(), strict(package)].map(|package| {
        let mut book = open(&package);
        edit(&mut book);
        book.save()
    });
    let [transitional, saved] = saved;
    let names = |package: &OpcPackage| {
        let parts = package.parts().iter();
        parts.map(|part| part.name.clone()).collect::<Vec<_>>()
    };
    assert_eq!(names(&saved), names(&transitional));
    let expected = strict(&transitional);
    for part in expected.parts() {
        // How a percentage is written is up to the part.
        let plain = |text: String| text.replace(r#"val="50000""#, r#"val="50%""#);
        assert_eq!(
            plain(part_text(&saved, &part.name)),
            plain(part_text(&expected, &part.name)),
            "{}",
            part.name
        );
    }
    saved
}

fn insert_row(book: &mut Book, sheet: &str) {
    let row = book.cells(sheet, "A1:XFD1");
    let inserted = book.runtime.dispatch_invoke(row, "Insert", &[]);
    inserted.expect("insert row");
}

fn set(book: &mut Book, (sheet, address): (&str, &str), value: f64) {
    let cell = book.cells(sheet, address);
    let written = book
        .runtime
        .dispatch_set(cell, "Value2", OmValue::Number(value), &[]);
    written.expect("write a cell");
}

#[test]
fn a_strict_workbook_that_does_not_change_keeps_its_bytes() {
    let package = strict(&workbook_with_chart());
    let saved = open(&package).save();
    assert_eq!(contents(&saved), contents(&package));
}

#[test]
fn rows_and_columns_move_strict_charts_and_drawings() {
    let package = workbook_with_chart();
    let saved = check(&package, |book| {
        insert_row(book, "Data");
        let column = book.cells("Data", "A1:A1048576");
        let deleted = book.runtime.dispatch_invoke(column, "Delete", &[]);
        deleted.expect("delete column");
        assert_eq!(book.formula("Sheet1", "A1"), "=SUM(Data!A3:A4)");
    });
    assert_contains(
        &part_text(&saved, DRAWING_PART),
        &["<xdr:row>5</xdr:row>", "<xdr:col>2</xdr:col>", "#REF!"],
        &[TRANSITIONAL],
    );
    assert_contains(
        &part_text(&saved, CHART_PART),
        &[
            "<c:f>Data!$A$2:$A$3</c:f>",
            "<c:f>Data!$A$3:$A$4</c:f>",
            r#"<a:shade val="50%"/>"#,
        ],
        &[TRANSITIONAL],
    );
}

#[test]
fn a_strict_workbook_takes_sheets_names_and_cells() {
    let package = workbook_with_chart();
    check(&package, |book| {
        set(book, ("Data", "B2"), 10.0);
        book.calculate();
        book.rename("Data", "Q1 Data");
        book.copy_sheet("Q1 Data", "Sheet1");
        book.delete_sheet("Sheet1");
    });
    let saved = check(&package, |book| {
        let sheets = book
            .runtime
            .dispatch_get(book.workbook.0, "Worksheets", &[]);
        let sheets = expect_object_handle(sheets.expect("Worksheets"));
        let added = book.runtime.dispatch_invoke(sheets, "Add", &[]);
        added.expect("add worksheet");
    });
    let workbook = part_text(&saved, "xl/workbook.xml");
    assert_contains(&workbook, &[r#"conformance="strict""#], &[TRANSITIONAL]);
}

#[test]
fn a_strict_chart_is_an_object() {
    let package = workbook_with_chart();
    let saved = check(&package, |book| {
        let sheet = book.worksheet("Data");
        let mut get = |object, member, arguments: &[OmValue]| {
            let value = book.runtime.dispatch_get(object, member, arguments);
            expect_object_handle(value.expect(member))
        };
        let charts = get(sheet, "ChartObjects", &[]);
        let chart = book
            .runtime
            .dispatch_invoke(charts, "Item", &[OmValue::Number(1.0)]);
        let chart = expect_object_handle(chart.expect("Item"));
        let moved = book
            .runtime
            .dispatch_set(chart, "Left", OmValue::Number(36.0), &[]);
        moved.expect("Left");
    });
    let drawing = part_text(&saved, DRAWING_PART);
    assert_contains(
        &drawing,
        &["<xdr:colOff>457200</xdr:colOff>"],
        &[TRANSITIONAL],
    );
}

#[test]
fn a_strict_chart_sheet_can_be_copied() {
    let bytes = synthetic_workbook_with_embedded_chart_bytes();
    let bytes = convert_embedded_chart_workbook_to_chart_sheet(&bytes);
    let package = OpcPackage::from_bytes(&bytes).expect("package");
    let saved = check(&package, |book| {
        let sheets = [OmValue::Number(1.0)];
        let sheet = book
            .runtime
            .dispatch_get(book.workbook.0, "Sheets", &sheets);
        let sheet = expect_object_handle(sheet.expect("Sheets"));
        let copied = book
            .runtime
            .dispatch_invoke(sheet, "Copy", &[OmValue::Object(sheet)]);
        copied.expect("copy chart sheet");
    });
    let sheets = saved.parts().iter();
    let sheets = sheets.filter(|part| part.name.starts_with("xl/chartsheets/sheet"));
    assert_eq!(sheets.count(), 2);
}

#[test]
fn sheets_go_from_one_dialect_to_the_other() {
    let transitional = workbook_with_chart();
    let strict = strict(&transitional);
    for (source, target, foreign) in [
        (&strict, &transitional, STRICT),
        (&transitional, &strict, TRANSITIONAL),
    ] {
        let mut pair = Pair::new(source, "/tmp/source.xlsx", target, "/tmp/target.xlsx");
        pair.send("Copy", "Data", "Sheet1");
        let saved = pair.target().save();
        let charts = saved.parts().iter();
        let charts = charts.filter(|part| part.name.starts_with("xl/charts/chart"));
        assert_eq!(charts.count(), 2);
        for part in saved.parts() {
            let text = String::from_utf8_lossy(&part.bytes);
            let text = ["package/2006", "markup-compatibility/2006"]
                .iter()
                .fold(text.into_owned(), |text, common| {
                    text.replace(&format!("{TRANSITIONAL}{common}"), "")
                });
            assert!(!text.contains(foreign), "{}: {text}", part.name);
        }
    }
}

#[test]
fn a_sheet_of_a_strict_workbook_goes_to_a_new_transitional_one() {
    let package = strict(&workbook_with_chart());
    let mut pair = Pair::new(&package, "/tmp/source.xlsx", &package, "/tmp/target.xlsx");
    pair.send_to_new("Copy", "Data");
    let model = pair.book.runtime.workbook_model(pair.target);
    assert_eq!(model.expect("model").format, FileFormat::Xlsx);
    for part in pair.target().save().parts() {
        let text = String::from_utf8_lossy(&part.bytes);
        assert!(
            !text.contains(STRICT) && !text.contains("conformance"),
            "{text}"
        );
    }
}

#[test]
fn a_strict_workbook_can_be_saved_as_a_transitional_one() {
    let transitional = workbook_with_chart();
    let mut package = strict(&transitional);
    let types = part_text(&package, "[Content_Types].xml")
        .replace("spreadsheetml.sheet.main+xml", "spreadsheetml.main+xml");
    package
        .replace_part_bytes("[Content_Types].xml", types.into_bytes())
        .expect("content types");
    let book = open(&package);
    let save_as = |format| {
        let spec = SaveWorkbookSpec {
            format,
            profile: ExcelProfile::Excel365,
            lossless: true,
        };
        book.runtime.save_workbook(book.workbook, spec)
    };
    let saved = |format| {
        let bytes = save_as(format).expect("save");
        OpcPackage::from_bytes(&bytes).expect("package")
    };
    assert_eq!(contents(&saved(FileFormat::StrictXlsx)), contents(&package));
    let saved = saved(FileFormat::Xlsx);
    for part in transitional.parts() {
        let expected = String::from_utf8_lossy(&part.bytes).replace("50%", "50000");
        assert_eq!(part_text(&saved, &part.name), expected, "{}", part.name);
    }
    assert_eq!(
        open(&transitional)
            .runtime
            .save_workbook(
                open(&transitional).workbook,
                SaveWorkbookSpec {
                    format: FileFormat::StrictXlsx,
                    profile: ExcelProfile::Excel365,
                    lossless: true,
                }
            )
            .expect_err("a Transitional workbook does not become a Strict one")
            .code,
        OmErrorCode::Unsupported
    );
}

#[test]
fn a_transitional_part_of_a_strict_workbook_is_an_error() {
    let transitional = workbook_with_chart();
    for part in [
        "xl/worksheets/sheet2.xml",
        "xl/drawings/_rels/drawing1.xml.rels",
    ] {
        let mut package = strict(&transitional);
        let content = part_text(&transitional, part).into_bytes();
        package.replace_part_bytes(part, content).expect("replace");
        let opened = ExcelRuntime::new().open_workbook(OpenWorkbookSpec {
            bytes: package.to_bytes().expect("bytes"),
            format_hint: None,
            profile: ExcelProfile::Excel365,
            read_only: false,
        });
        assert_eq!(opened.expect_err(part).code, OmErrorCode::Parse);
    }
}
