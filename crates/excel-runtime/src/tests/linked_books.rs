//! Worksheets that go into another workbook, and what then refers from one workbook to the other.

use super::moved_references::{formulas, package_of, part_text, relationships};
use super::structural_edits::{Book, MAIN};
use super::*;
use std::path::PathBuf;

const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const LINK_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
pub(super) const TABLE_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
pub(super) const LINK: &str = "xl/externalLinks/externalLink1.xml";

pub(super) fn t(text: &str) -> OmValue {
    OmValue::Text(text.to_string())
}

pub(super) fn assert_has(xml: &str, expected: &str) {
    assert!(xml.contains(expected), "{expected}\nis not in\n{xml}");
}

/// Two workbooks that are open together. Methods of [`Book`] are for the one that is current.
pub(super) struct Pair {
    pub(super) book: Book,
    pub(super) source: WorkbookHandle,
    pub(super) target: WorkbookHandle,
}

impl Pair {
    pub(super) fn new(
        source: &OpcPackage,
        source_path: &str,
        target: &OpcPackage,
        target_path: &str,
    ) -> Self {
        let mut book = Book::open(source.to_bytes().expect("bytes"));
        let source = book.workbook;
        let target = book
            .runtime
            .open_workbook(OpenWorkbookSpec {
                bytes: target.to_bytes().expect("bytes"),
                format_hint: None,
                profile: ExcelProfile::Excel365,
                read_only: false,
            })
            .expect("open the other workbook");
        for (workbook, path) in [(source, source_path), (target, target_path)] {
            let runtime = book.runtime.runtime_workbook_mut(workbook);
            let path = (!path.is_empty()).then(|| PathBuf::from(path));
            runtime.expect("workbook").source_path = path;
        }
        Self {
            book,
            source,
            target,
        }
    }

    pub(super) fn source(&mut self) -> &mut Book {
        self.book.workbook = self.source;
        &mut self.book
    }

    pub(super) fn target(&mut self) -> &mut Book {
        self.book.workbook = self.target;
        &mut self.book
    }

    /// Copies or moves a worksheet to the place before another one in the target.
    pub(super) fn send(&mut self, method: &str, sheet: &str, before: &str) {
        let before = OmValue::Object(self.target().worksheet(before));
        let sheet = self.source().worksheet(sheet);
        self.book
            .runtime
            .dispatch_invoke(sheet, method, &[before])
            .expect("copy or move the worksheet");
    }

    /// Copies or moves a worksheet to a new workbook, which is the target then.
    pub(super) fn send_to_new(&mut self, method: &str, sheet: &str) {
        let sheet = self.source().worksheet(sheet);
        let runtime = &mut self.book.runtime;
        runtime
            .dispatch_invoke(sheet, method, &[])
            .expect("copy or move the worksheet");
        self.target = runtime.active_workbook.expect("active workbook");
    }
}

impl Book {
    pub(super) fn value_at(&mut self, sheet: &str, address: &str) -> OmValue {
        let cell = self.cells(sheet, address);
        let value = self.runtime.dispatch_get(cell, "Value2", &[]);
        value.expect("Value2")
    }

    pub(super) fn values_down(&mut self, sheet: &str, column: &str, count: usize) -> Vec<OmValue> {
        (1..=count)
            .map(|row| self.value_at(sheet, &format!("{column}{row}")))
            .collect()
    }
}

/// A part for a link to another workbook, whose one sheet has a value in one cell.
pub(super) fn link(sheet: &str, address: &str, value: u32) -> String {
    let row = address.trim_start_matches(char::is_alphabetic);
    format!(
        r#"<externalLink xmlns="{MAIN}"><externalBook xmlns:r="{OFFICE}" r:id="rId1"><sheetNames><sheetName val="{sheet}"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="{row}"><cell r="{address}"><v>{value}</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>"#
    )
}

fn link_target(target: &str) -> String {
    relationships("externalLinkPath", target).replace("/>", " TargetMode=\"External\"/>")
}

/// The package with links to these files, `[1]` and so on.
pub(super) fn with_links(mut package: OpcPackage, links: &[(&str, String)]) -> OpcPackage {
    let mut types = part_text(&package, "[Content_Types].xml");
    let mut rels = part_text(&package, "xl/_rels/workbook.xml.rels");
    let mut list = String::new();
    for (number, (target, xml)) in (1..).zip(links) {
        let name = format!("externalLink{number}.xml");
        let parts = [
            (format!("xl/externalLinks/{name}"), xml.clone()),
            (
                format!("xl/externalLinks/_rels/{name}.rels"),
                link_target(target),
            ),
        ];
        for (name, content) in parts {
            package
                .add_part(OpcPart {
                    name,
                    content_type: None,
                    compression: Default::default(),
                    bytes: content.into_bytes().into(),
                })
                .expect("add part");
        }
        types = types.replace(
            "</Types>",
            &format!(
                r#"<Override PartName="/xl/externalLinks/{name}" ContentType="{LINK_TYPE}"/></Types>"#
            ),
        );
        rels = rels.replace(
            "</Relationships>",
            &format!(
                r#"<Relationship Id="rId5{number}" Type="{OFFICE}/externalLink" Target="externalLinks/{name}"/></Relationships>"#
            ),
        );
        list.push_str(&format!(r#"<externalReference r:id="rId5{number}"/>"#));
    }
    let workbook = part_text(&package, "xl/workbook.xml").replace(
        "</sheets>",
        &format!("</sheets><externalReferences>{list}</externalReferences>"),
    );
    for (name, content) in [
        ("[Content_Types].xml", types),
        ("xl/_rels/workbook.xml.rels", rels),
        ("xl/workbook.xml", workbook),
    ] {
        package
            .replace_part_bytes(name, content.into_bytes())
            .expect("replace part");
    }
    package
}

pub(super) const DATA: &str = r#"<sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"><v>0.5</v></c><c r="C1"><v>99</v></c></row><row r="2"><c r="A2"><v>7</v></c><c r="B2" t="inlineStr"><is><t>x&amp;y</t></is></c></row></sheetData>"#;

pub(super) fn plain_target() -> OpcPackage {
    package_of("<sheetData/>", "<sheetData/>", "", &[])
}

#[test]
fn a_copy_in_another_workbook_refers_to_the_worksheets_that_stay_behind() {
    let content = formulas(
        "A",
        &[
            "Data!A1*2",
            "SUM(Data!$A$1:$B$2,Sheet1!B9)",
            "Data!Local+1",
            "Rate+1",
            "SUM(Sheet1:Data!B1)",
            "Data!B2&amp;\"Data!A1\"",
            "Data!D4",
        ],
    );
    let names = r#"<definedName name="Local" localSheetId="1">Data!$A$2</definedName><definedName name="Rate">Data!$B$1</definedName><definedName name="Unused">Data!$C$1</definedName>"#;
    let source = package_of(&content, DATA, names, &[]);
    let mut pair = Pair::new(
        &source,
        "/books/Plan One.xlsx",
        &plain_target(),
        "/Books/Sum.xlsx",
    );
    pair.send("Copy", "Sheet1", "Data");
    let book = pair.target();
    let expected = [
        "=[1]Data!A1*2",
        "=SUM([1]Data!$A$1:$B$2,'Sheet1 (2)'!B9)",
        "=[1]Data!Local+1",
        "=Rate+1",
        "=SUM([1]Sheet1:Data!B1)",
        "=[1]Data!B2&\"Data!A1\"",
        "=[1]Data!D4",
    ];
    assert_eq!(book.column("Sheet1 (2)", "A", 7), expected);
    let saved = book.save();
    let link = part_text(&saved, LINK);
    assert_has(
        &link,
        r#"<sheetNames><sheetName val="Sheet1"/><sheetName val="Data"/></sheetNames><definedNames><definedName name="Local" refersTo="=Data!$A$2" sheetId="1"/></definedNames><sheetDataSet><sheetData sheetId="0"/><sheetData sheetId="1"><row r="1"><cell r="A1"><v>5</v></cell><cell r="B1"><v>0.5</v></cell></row><row r="2"><cell r="A2"><v>7</v></cell><cell r="B2" t="str"><v>x&amp;y</v></cell></row></sheetData></sheetDataSet>"#,
    );
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    assert_has(&rels, r#"Target="Plan%20One.xlsx" TargetMode="External""#);
    let workbook = part_text(&saved, "xl/workbook.xml");
    assert_has(&workbook, "</externalReferences><definedNames>");
    assert_has(
        &workbook,
        r#"<definedName name="Rate">[1]Data!$B$1</definedName></definedNames>"#,
    );

    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    assert_eq!(book.column("Sheet1 (2)", "A", 7), expected);
    book.calculate();
    let number = OmValue::Number;
    let values = book.values_down("Sheet1 (2)", "A", 7);
    assert_eq!(values[..4], [10.0, 12.5, 8.0, 1.5].map(number));
    assert_eq!(values[5], t("x&yData!A1"));
    assert_eq!(values[6], number(0.0));

    // The other workbook did not change.
    let names = part_text(&pair.source().save(), "xl/workbook.xml");
    assert!(!names.contains("externalReference"), "{names}");
}

#[test]
fn copies_from_one_workbook_share_a_link_that_learns_what_they_need() {
    let content = formulas("A", &["Data!A1", "Data!A2"]);
    let source = package_of(&content, DATA, "", &[]);
    let mut pair = Pair::new(&source, "/a/One.xlsx", &plain_target(), "/b/c/Sum.xlsx");
    pair.send("Copy", "Sheet1", "Data");
    // Another value and another cell.
    let cell = pair.source().cells("Data", "A1");
    let runtime = &mut pair.book.runtime;
    let set = runtime.dispatch_set(cell, "Value", OmValue::Number(6.0), &[]);
    set.expect("Value");
    let cell = pair.source().cells("Sheet1", "A2");
    let runtime = &mut pair.book.runtime;
    let set = runtime.dispatch_set(cell, "Formula", t("=Data!B2"), &[]);
    set.expect("Formula");
    pair.send("Copy", "Sheet1", "Data");
    let saved = pair.target().save();
    assert!(!saved.contains("xl/externalLinks/externalLink2.xml"));
    assert_has(
        &part_text(&saved, LINK),
        r#"<row r="1"><cell r="A1"><v>6</v></cell></row><row r="2"><cell r="A2"><v>7</v></cell><cell r="B2" t="str"><v>x&amp;y</v></cell></row>"#,
    );
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    assert_has(&rels, r#"Target="/a/One.xlsx""#);
    let book = pair.target();
    assert_eq!(book.formula("Sheet1 (2)", "A2"), "=[1]Data!A2");
    assert_eq!(book.formula("Sheet1 (3)", "A2"), "=[1]Data!B2");
}

#[test]
fn links_of_a_copy_get_the_numbers_of_the_other_workbook() {
    let content = formulas(
        "A",
        &[
            "[1]Old!A1",
            "'[2]Data'!A1+[2]Gone!A1",
            "[3]Prices!A1+[3]!Total",
            "SUM([3]!Items[Price])",
        ],
    );
    let content = format!(
        r#"{content}<dataValidations count="1"><dataValidation type="list" sqref="C1"><formula1>[3]Prices!$A$1:$A$2</formula1></dataValidation></dataValidations>"#
    );
    let two_sheets =
        link("Data", "A1", 1).replace("</sheetNames>", r#"<sheetName val="Gone"/></sheetNames>"#);
    let source = with_links(
        package_of(&content, DATA, "", &[]),
        &[
            ("Old.xlsx", link("Old", "A1", 11)),
            ("../out/Sum.xlsx", two_sheets),
            (
                "file:///C:\\Lists\\My%20Prices.xlsx",
                link("Prices", "A1", 3),
            ),
        ],
    );
    let target = with_links(
        package_of("<sheetData/>", DATA, "", &[]),
        &[(
            "file:///c:\\lists\\my%20prices.xlsx",
            link("Prices", "A2", 4),
        )],
    );
    let mut pair = Pair::new(&source, "/in/One.xlsx", &target, "/out/Sum.xlsx");
    pair.send("Copy", "Sheet1", "Data");
    let book = pair.target();
    assert_eq!(
        book.column("Sheet1 (2)", "A", 4),
        [
            "=[2]Old!A1",
            "=Data!A1+#REF!",
            "=[1]Prices!A1+[1]!Total",
            "=SUM([1]!Items[Price])",
        ]
    );
    let saved = book.save();
    assert_has(
        &part_text(&saved, "xl/worksheets/sheet3.xml"),
        "<formula1>[1]Prices!$A$1:$A$2</formula1>",
    );
    assert_has(
        &part_text(&saved, LINK),
        r#"<sheetData sheetId="0"><row r="1"><cell r="A1"><v>3</v></cell></row><row r="2"><cell r="A2"><v>4</v></cell></row></sheetData>"#,
    );
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink2.xml.rels");
    assert_has(&rels, r#"Target="/in/Old.xlsx" TargetMode="External""#);
    assert!(!saved.contains("xl/externalLinks/externalLink3.xml"));
    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    book.calculate();
    assert_eq!(book.value_at("Sheet1 (2)", "A1"), OmValue::Number(11.0));
}

#[test]
fn what_stays_behind_refers_to_worksheets_that_moved() {
    let content = formulas("A", &["Data!A1*2", "SUM(Items[Price])", "All+1", "B1"]);
    let content = format!(
        r#"{content}<extLst><ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!C1:C2</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"#
    );
    let data = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Price</t></is></c><c r="C1"><v>99</v></c></row><row r="2"><c r="A2"><v>7</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#;
    let table = |name: &str| {
        format!(
            r#"<table xmlns="{MAIN}" id="1" name="{name}" displayName="{name}" ref="A1:A2"><autoFilter ref="A1:A2"/><tableColumns count="1"><tableColumn id="1" name="Price"/></tableColumns></table>"#
        )
    };
    let table = table("Items");
    let table_rels = relationships("table", "../tables/table1.xml");
    let parts = [
        (
            "xl/worksheets/_rels/sheet2.xml.rels",
            "",
            table_rels.as_str(),
        ),
        ("xl/tables/table1.xml", TABLE_TYPE, table.as_str()),
    ];
    let names = r#"<definedName name="All">SUM(Data!$A$2:$C$2)</definedName><definedName name="Own" localSheetId="1">Data!$A$1</definedName>"#;
    let source = package_of(&content, data, names, &parts);
    let target = package_of("<sheetData/>", data, "", &parts);
    let mut pair = Pair::new(&source, "", &target, "/b/Sum.xlsx");
    pair.send("Move", "Data", "Data");
    let book = pair.source();
    let new_name = "Items2";
    let expected = [
        "='[1]Data (2)'!A1*2".to_string(),
        format!("=SUM([1]!{new_name}[Price])"),
        "=All+1".to_string(),
        "=B1".to_string(),
    ];
    assert_eq!(book.column("Sheet1", "A", 4), expected);
    assert_eq!(book.refers_to("All"), "=SUM('[1]Data (2)'!$A$2:$C$2)");
    let saved = book.save();
    assert_has(
        &part_text(&saved, "xl/worksheets/sheet1.xml"),
        "<xm:f>'[1]Data (2)'!C1:C2</xm:f>",
    );
    let link = part_text(&saved, LINK);
    assert_has(
        &link,
        r#"<sheetName val="Sheet1"/><sheetName val="Data (2)"/><sheetName val="Data"/>"#,
    );
    assert_has(
        &link,
        r#"<sheetData sheetId="0"/><sheetData sheetId="1"><row r="1"><cell r="A1" t="str"><v>Price</v></cell><cell r="C1"><v>99</v></cell></row><row r="2"><cell r="A2"><v>7</v></cell></row></sheetData><sheetData sheetId="2"/>"#,
    );
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    assert_has(&rels, r#"Target="/b/Sum.xlsx""#);
    let table = part_text(&pair.target().save(), "xl/tables/table2.xml");
    assert_has(&table, &format!(r#"name="{new_name}""#));
}

#[test]
fn a_move_that_nothing_refers_to_makes_no_link() {
    let source = package_of(&formulas("A", &["A2+1"]), DATA, "", &[]);
    let mut pair = Pair::new(&source, "/a/One.xlsx", &plain_target(), "/a/Sum.xlsx");
    pair.send("Move", "Data", "Sheet1");
    for book in [pair.source, pair.target] {
        pair.book.workbook = book;
        assert!(!pair.book.save().contains(LINK));
    }
}

#[test]
fn a_place_that_is_lost_already_names_its_workbook_too() {
    let names = r#"<definedName name="Gone">Data!#REF!</definedName>"#;
    let source = package_of(&formulas("A", &["A2+1"]), DATA, names, &[]);
    let mut pair = Pair::new(&source, "/a/One.xlsx", &plain_target(), "/a/Sum.xlsx");
    pair.send("Move", "Data", "Sheet1");
    let book = pair.source();
    assert_eq!(book.refers_to("Gone"), "='[1]Data (2)'!#REF!");
    let link = part_text(&book.save(), LINK);
    assert_has(&link, r#"<sheetName val="Data (2)"/>"#);
}

#[test]
fn a_new_workbook_looks_like_the_one_its_worksheets_come_from() {
    let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="9"/><name val="Verdana"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>"#;
    let content =
        r#"<sheetData><row r="1"><c r="A1" s="1"><f>Data!A1</f><v>5</v></c></row></sheetData>"#;
    let rels = "xl/_rels/workbook.xml.rels";
    let parts = [(
        "xl/styles.xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
        styles,
    )];
    let mut source = package_of(content, DATA, "", &parts);
    let with_styles = part_text(&source, rels).replace(
        "</Relationships>",
        &format!(r#"<Relationship Id="rId30" Type="{OFFICE}/styles" Target="styles.xml"/></Relationships>"#),
    );
    let workbook = part_text(&source, "xl/workbook.xml");
    let workbook = workbook.replace("<sheets>", r#"<workbookPr date1904="1"/><sheets>"#);
    for (name, content) in [("xl/workbook.xml", workbook), (rels, with_styles)] {
        source
            .replace_part_bytes(name, content.into_bytes())
            .expect("replace part");
    }
    let mut pair = Pair::new(&source, "/a/One.xlsx", &plain_target(), "");
    pair.send_to_new("Copy", "Sheet1");
    let book = pair.target();
    assert_eq!(book.formula("Sheet1", "A1"), "=[1]Data!A1");
    let saved = book.save();
    let workbook = part_text(&saved, "xl/workbook.xml");
    assert_has(&workbook, r#"date1904="1""#);
    assert_eq!(workbook.matches("<sheet ").count(), 1);
    assert_has(&part_text(&saved, "xl/styles.xml"), "Verdana");
    let sheet = part_text(&saved, "xl/worksheets/sheet2.xml");
    assert_has(&sheet, r#"<c r="A1" s="1"><f>[1]Data!A1</f><v>5</v></c>"#);
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    assert_has(&rels, r#"Target="/a/One.xlsx""#);

    // A move leaves the rest behind with a link to the new workbook.
    pair.send_to_new("Move", "Data");
    let name = pair
        .book
        .runtime
        .dispatch_get(pair.target.0, "Name", &[])
        .expect("Name");
    let saved = pair.source().save();
    assert_eq!(pair.source().formula("Sheet1", "A1"), "=[1]Data!A1");
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    assert_has(&rels, &format!(r#"Target="{}""#, expect_text(name)));
}

#[test]
fn shapes_of_a_copy_run_the_macros_of_their_workbook() {
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/><xdr:sp macro="[0]!Report" textlink="Data!$A$1"><xdr:nvSpPr><xdr:cNvPr id="2" name="Go"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#;
    let rels = relationships("drawing", "../drawings/drawing1.xml");
    let parts = [
        ("xl/worksheets/_rels/sheet1.xml.rels", "", rels.as_str()),
        (
            "xl/drawings/drawing1.xml",
            "application/vnd.openxmlformats-officedocument.drawing+xml",
            drawing,
        ),
        (
            "xl/vbaProject.bin",
            "application/vnd.ms-office.vbaProject",
            "macros",
        ),
    ];
    let content = r#"<sheetData/><drawing r:id="rId1"/>"#;
    let mut source = package_of(content, DATA, "", &parts);
    let types = part_text(&source, "[Content_Types].xml").replace(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    );
    source
        .replace_part_bytes("[Content_Types].xml", types.into_bytes())
        .expect("content types");
    let mut pair = Pair::new(&source, "/a/One.xlsm", &plain_target(), "/a/Sum.xlsx");
    pair.send("Copy", "Sheet1", "Data");
    let saved = pair.target().save();
    assert_has(
        &part_text(&saved, "xl/drawings/drawing1.xml"),
        r#"macro="[1]!Report" textlink="[1]Data!$A$1""#,
    );
    assert_has(&part_text(&saved, LINK), r#"<cell r="A1"><v>5</v></cell>"#);
}

/// A workbook whose first worksheet has a threaded comment. The people are those with these ids.
fn threaded(people: &[&str]) -> OpcPackage {
    const THREADS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    const KIND: &str = "http://schemas.microsoft.com/office/2017/10/relationships";
    let sheet_rels = relationships(
        "threadedComment",
        "../threadedComments/threadedComment1.xml",
    )
    .replace(OFFICE, KIND);
    let threads = format!(
        r#"<ThreadedComments xmlns="{THREADS}"><threadedComment ref="B2" personId="{{A}}" id="{{1}}"><text>First</text></threadedComment></ThreadedComments>"#
    );
    let people = people.iter().map(|id| {
        format!(
            r#"<person displayName="{id} &amp; Co" id="{{{id}}}" userId="{id}" providerId="None"/>"#
        )
    });
    let persons = format!(
        r#"<personList xmlns="{THREADS}" xmlns:x="{MAIN}">{}</personList>"#,
        people.collect::<String>()
    );
    let parts = [
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            "",
            sheet_rels.as_str(),
        ),
        (
            "xl/threadedComments/threadedComment1.xml",
            "application/vnd.ms-excel.threadedcomments+xml",
            threads.as_str(),
        ),
        (
            "xl/persons/person.xml",
            "application/vnd.ms-excel.person+xml",
            persons.as_str(),
        ),
    ];
    let mut package = package_of("<sheetData/>", "<sheetData/>", "", &parts);
    let rels = "xl/_rels/workbook.xml.rels";
    let content = part_text(&package, rels).replace(
        "</Relationships>",
        &format!(r#"<Relationship Id="rId40" Type="{KIND}/person" Target="persons/person.xml"/></Relationships>"#),
    );
    package
        .replace_part_bytes(rels, content.into_bytes())
        .expect("replace relationships");
    package
}

#[test]
fn the_people_of_threaded_comments_come_along() {
    let source = threaded(&["A", "B"]);
    for (target, expected) in [
        (plain_target(), ["A", "B"].as_slice()),
        (threaded(&["C", "B"]), &["C", "B", "A"]),
        (threaded(&[]), &["A", "B"]),
    ] {
        let mut pair = Pair::new(&source, "/a/One.xlsx", &target, "/a/Sum.xlsx");
        pair.send("Copy", "Sheet1", "Data");
        pair.send("Copy", "Sheet1", "Data");
        let saved = pair.target().save();
        let persons = part_text(&saved, "xl/persons/person.xml");
        let names = persons.split("displayName=\"").skip(1);
        let names = names.map(|name| name.split('"').next().expect("name"));
        let expected = expected.iter().map(|id| format!("{id} &amp; Co"));
        assert_eq!(names.collect::<Vec<_>>(), expected.collect::<Vec<_>>());
        assert_eq!(
            part_text(&saved, "xl/_rels/workbook.xml.rels")
                .matches("relationships/person")
                .count(),
            1
        );
    }
}

#[test]
fn unusual_workbooks_can_give_their_worksheets_away() {
    // Some templates have a target that never was there.
    let drawing_rels = relationships("image", "../media/image1.png").replace(
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rId2" Type="{OFFICE}/image" Target="NULL"/></Relationships>"#
        ),
    );
    let sheet_rels = relationships("drawing", "../drawings/drawing1.xml");
    let parts = [
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            "",
            sheet_rels.as_str(),
        ),
        (
            "xl/drawings/drawing1.xml",
            "application/vnd.openxmlformats-officedocument.drawing+xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>"#,
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            "",
            drawing_rels.as_str(),
        ),
        // A picture is no XML, whatever it looks like.
        ("xl/media/image1.png", "image/png", "<a [6] &"),
    ];
    let content = r#"<sheetData><row r="1"><c r="A1"><f>A1+Data!A1</f><v>1</v></c><c r="B1"><f>SUM(Data!A1:Data!B2)</f></c></row></sheetData><drawing r:id="rId1"/>"#;
    let names = r#"<definedName name="Local" localSheetId="2">Data!$A$1</definedName><definedName name="Own" localSheetId="0">Sheet1!$A$1</definedName>"#;
    let mut package = package_of(content, DATA, names, &parts);
    // The workbook iterates, its first worksheet is hidden, there is a module without a part, and
    // the relationship parts have no content type.
    for (part, edits) in [
        (
            "xl/workbook.xml",
            [
                (r#"sheetId="1""#, r#"sheetId="1" state="hidden""#),
                (
                    r#"<sheet name="Data""#,
                    r#"<sheet name="Module1" sheetId="9" r:id=""/><sheet name="Data""#,
                ),
                (
                    "</workbook>",
                    r#"<calcPr iterate="1" iterateCount="3"/></workbook>"#,
                ),
            ]
            .as_slice(),
        ),
        (
            "[Content_Types].xml",
            &[(r#"Extension="rels""#, r#"Extension="other""#)],
        ),
    ] {
        let text = part_text(&package, part);
        let text = edits.iter().fold(text, |text, (old, new)| {
            assert!(text.contains(old), "{old} is not in {text}");
            text.replacen(old, new, 1)
        });
        package
            .replace_part_bytes(part, text.into_bytes())
            .expect("replace part");
    }

    let mut pair = Pair::new(&package, "/a/One.xlsx", &plain_target(), "");
    pair.send_to_new("Copy", "Sheet1");
    let saved = pair.target().save();
    let workbook = part_text(&saved, "xl/workbook.xml");
    assert!(!workbook.contains("hidden"), "{workbook}");
    assert_has(&workbook, r#"iterate="1" iterateCount="3""#);
    assert_has(
        &part_text(&saved, "xl/drawings/_rels/drawing1.xml.rels"),
        r#"Target="NULL""#,
    );
    assert_has(&part_text(&saved, "xl/media/image1.png"), "<a [6] &");
    // A range reads what is between its ends as well.
    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    assert_eq!(book.formula("Sheet1", "B1"), "=SUM([1]Data!A1:[1]Data!B2)");
    book.calculate();
    assert_eq!(book.value_at("Sheet1", "B1"), OmValue::Number(12.5));

    pair.send_to_new("Move", "Sheet1");
    let saved = pair.source().save();
    let workbook = part_text(&saved, "xl/workbook.xml");
    assert_has(&workbook, r#"<sheet name="Module1" sheetId="9" r:id=""/>"#);
    assert_has(
        &workbook,
        r#"<definedNames><definedName name="Local" localSheetId="1">Data!$A$1</definedName></definedNames>"#,
    );
}
