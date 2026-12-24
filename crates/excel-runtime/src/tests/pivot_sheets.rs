//! Worksheets with pivot tables, or with their sources, that are copied, moved, and deleted.

use super::linked_books::{Pair, plain_target};
use super::moved_references::{package_of, part_text, relationships};
use super::structural_edits::{Book, MAIN, assert_contains};
use super::*;
use std::collections::BTreeMap;

const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SPREADSHEET: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const CACHE: &str = "xl/pivotCache/pivotCacheDefinition1.xml";
const PIVOT_TABLE: &str = "xl/pivotTables/pivotTable1.xml";
const CELLS: &str = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Total</t></is></c></row><row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c></row></sheetData>"#;
/// Where the pivot table is, with the cells that it shows.
const SHOWN: &str = r#"<sheetData><row r="3"><c r="A3" t="inlineStr"><is><t>Row Labels</t></is></c></row><row r="4"><c r="A4"><v>3</v></c></row></sheetData>"#;

fn cache_definition(source: &str) -> String {
    format!(
        r#"<pivotCacheDefinition xmlns="{MAIN}" xmlns:r="{OFFICE}" r:id="rId1" recordCount="1"><cacheSource type="worksheet"><worksheetSource {source}/></cacheSource><cacheFields count="2"><cacheField name="Item" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="3" maxValue="3"/></cacheField><cacheField name="Total" numFmtId="165"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="4" maxValue="4"/></cacheField></cacheFields></pivotCacheDefinition>"#
    )
}

fn pivot_table(name: &str, cache_id: u32) -> String {
    format!(
        r#"<pivotTableDefinition xmlns="{MAIN}" name="{name}" cacheId="{cache_id}" dataCaption="Values"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow" showAll="0"/><pivotField dataField="1" numFmtId="165" showAll="0"/></pivotFields><dataFields count="1"><dataField name="Sum of Total" fld="1" numFmtId="165"/></dataFields></pivotTableDefinition>"#
    )
}

/// A workbook whose Sheet1 shows a pivot table, with these other things.
fn pivot_package(source: &str, names: &str, more: &[(&str, &str, &str)]) -> OpcPackage {
    with_data(CELLS, source, names, more)
}

fn with_data(data: &str, source: &str, names: &str, more: &[(&str, &str, &str)]) -> OpcPackage {
    let cache = cache_definition(source);
    let pivot = pivot_table("PivotTable1", 7);
    let records = format!(r#"<pivotCacheRecords xmlns="{MAIN}" count="0"/>"#);
    let to_records = relationships("pivotCacheRecords", "pivotCacheRecords1.xml");
    let to_cache = relationships(
        "pivotCacheDefinition",
        "../pivotCache/pivotCacheDefinition1.xml",
    );
    let to_pivot = relationships("pivotTable", "../pivotTables/pivotTable1.xml");
    let types = |kind: &str| format!("{SPREADSHEET}.{kind}+xml");
    let (cache_type, records_type) = (types("pivotCacheDefinition"), types("pivotCacheRecords"));
    let pivot_type = types("pivotTable");
    let mut parts = BTreeMap::from([
        (CACHE, (cache_type.as_str(), cache.as_str())),
        (
            "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
            ("", to_records.as_str()),
        ),
        (
            "xl/pivotCache/pivotCacheRecords1.xml",
            (records_type.as_str(), records.as_str()),
        ),
        (PIVOT_TABLE, (pivot_type.as_str(), pivot.as_str())),
        (
            "xl/pivotTables/_rels/pivotTable1.xml.rels",
            ("", to_cache.as_str()),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            ("", to_pivot.as_str()),
        ),
    ]);
    parts.extend(more.iter().map(|&(name, kind, xml)| (name, (kind, xml))));
    let parts = parts.into_iter();
    let parts = parts.map(|(name, (kind, xml))| (name, kind, xml));
    let mut package = package_of(SHOWN, data, names, &parts.collect::<Vec<_>>());
    replace(
        &mut package,
        "xl/workbook.xml",
        "</workbook>",
        r#"<pivotCaches><pivotCache cacheId="7" r:id="rId30"/></pivotCaches></workbook>"#,
    );
    let entry = format!(
        r#"<Relationship Id="rId30" Type="{OFFICE}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>"#
    );
    replace(
        &mut package,
        "xl/_rels/workbook.xml.rels",
        "</Relationships>",
        &entry,
    );
    package
}

fn replace(package: &mut OpcPackage, part: &str, old: &str, new: &str) {
    let xml = part_text(package, part);
    assert!(xml.contains(old), "{old} is not in {xml}");
    package
        .replace_part_bytes(part, xml.replace(old, new).into_bytes())
        .expect("replace part");
}

fn open(package: &OpcPackage) -> Book {
    Book::open(package.to_bytes().expect("bytes"))
}

/// The names of the parts about pivot tables.
fn pivot_parts(package: &OpcPackage) -> Vec<String> {
    let names = package.parts().iter().map(|part| part.name.clone());
    let mut names = names
        .filter(|name| name.contains("pivot") && !name.contains("_rels"))
        .map(|name| name.rsplit_once('/').expect("folder").1.to_string())
        .collect::<Vec<_>>();
    names.sort();
    names
}

/// The element of a cache that tells where its data is, and the relationships of the cache.
fn source_of(package: &OpcPackage, cache: &str) -> (String, String) {
    let xml = part_text(package, cache);
    let source = xml.split("<worksheetSource ").nth(1).expect("source");
    let source = source.split("/>").next().expect("end").to_string();
    let relationships = cache.replace("pivotCache/", "pivotCache/_rels/") + ".rels";
    let relationships = part_text(package, &relationships);
    let external = relationships.split("<Relationship ");
    let external = external.filter(|entry| entry.contains("External"));
    (source, external.collect())
}

const ELSEWHERE: &str = "xmlns:r=";

#[test]
fn a_deleted_worksheet_takes_its_pivot_tables_along() {
    let mut source = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]);
    let types = r#"<Override PartName="/xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>"#;
    replace(&mut source, "[Content_Types].xml", "</Types>", types);
    let mut book = open(&source);
    book.delete_sheet("Sheet1");
    let package = book.save();
    assert_eq!(pivot_parts(&package), Vec::<String>::new());
    assert_contains(
        &part_text(&package, "xl/workbook.xml"),
        &["<sheet name=\"Data\""],
        &["pivotCache"],
    );
    for part in ["xl/_rels/workbook.xml.rels", "[Content_Types].xml"] {
        assert_contains(&part_text(&package, part), &[], &["pivot"]);
    }
    book.reopen();
}

#[test]
fn a_cache_stays_while_another_pivot_table_shows_it() {
    let second = pivot_table("PivotTable2", 7);
    let to_cache = relationships(
        "pivotCacheDefinition",
        "../pivotCache/pivotCacheDefinition1.xml",
    );
    let to_pivot = relationships("pivotTable", "../pivotTables/pivotTable2.xml");
    let pivot_type = format!("{SPREADSHEET}.pivotTable+xml");
    let more = [
        ("xl/pivotTables/pivotTable2.xml", &*pivot_type, &*second),
        ("xl/pivotTables/_rels/pivotTable2.xml.rels", "", &*to_cache),
        ("xl/worksheets/_rels/sheet2.xml.rels", "", &*to_pivot),
    ];
    let source = r#"ref="A1:B2" sheet="Sheet1""#;
    let mut book = open(&pivot_package(source, "", &more));
    book.delete_sheet("Sheet1");
    let package = book.save();
    let left = [
        "pivotCacheDefinition1.xml",
        "pivotCacheRecords1.xml",
        "pivotTable2.xml",
    ];
    assert_eq!(pivot_parts(&package), left);
    // The source of the cache is gone, which the pivot table finds out when it is refreshed.
    assert_eq!(source_of(&package, CACHE), (source.into(), String::new()));
    book.reopen();
}

#[test]
fn a_copy_in_the_same_workbook_shows_the_same_cache() {
    let mut book = open(&pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]));
    book.copy_sheet("Sheet1", "Data");
    book.copy_sheet("Data", "Data");
    book.rename("Data", "It's new");
    let package = book.save();
    let parts = [
        "pivotCacheDefinition1.xml",
        "pivotCacheRecords1.xml",
        "pivotTable1.xml",
        "pivotTable2.xml",
    ];
    assert_eq!(pivot_parts(&package), parts);
    assert_eq!(
        part_text(&package, "xl/pivotTables/pivotTable2.xml"),
        pivot_table("PivotTable1", 7)
    );
    let source = r#"ref="A1:B2" sheet="It's new""#;
    assert_eq!(source_of(&package, CACHE), (source.into(), String::new()));

    // The pivot table of the copy is known: its cells cannot move.
    let mut book = book.reopen();
    for book in [&mut book.reopen(), &mut book] {
        let row = book.cells("Sheet1 (2)", "A4:XFD4");
        let error = book.runtime.dispatch_invoke(row, "Insert", &[]);
        assert_eq!(error.expect_err("insert").code, OmErrorCode::Unsupported);
    }
}

#[test]
fn a_copy_in_another_workbook_has_a_cache_of_the_source_that_stays() {
    let source = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]);
    let mut target = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]);
    let cell = r#"<c r="A4"><v>3</v></c>"#;
    replace(&mut target, "xl/worksheets/sheet1.xml", cell, "");
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &target, "/other/Sum.xlsx");
    pair.send("Copy", "Sheet1", "Data");
    let package = pair.target().save();
    assert_eq!(pivot_parts(&package).len(), 6);
    assert_contains(
        &part_text(&package, "xl/workbook.xml"),
        &[r#"<pivotCache cacheId="7" r:id="rId30"/><pivotCache cacheId="8" r:id="#],
        &[],
    );
    assert_contains(
        &part_text(&package, "xl/pivotTables/pivotTable2.xml"),
        &[r#"name="PivotTable1" cacheId="8""#],
        &[],
    );
    let (range, link) = source_of(&package, "xl/pivotCache/pivotCacheDefinition2.xml");
    assert_contains(
        &range,
        &[r#"ref="A1:B2" sheet="Data" r:id=""#, ELSEWHERE],
        &[],
    );
    let target = r#"Target="/books/Plan.xlsx""#;
    assert_contains(&link, &["/externalLinkPath\"", target], &[]);
    // Neither the other cache nor the workbook that the copy comes from is another one.
    let source = (r#"ref="A1:B2" sheet="Data""#.to_string(), String::new());
    assert_eq!(source_of(&package, CACHE), source);
    assert_eq!(source_of(&pair.source().save(), CACHE), source);
    pair.target().reopen();
}

#[test]
fn worksheets_that_go_together_keep_their_cache_and_its_source() {
    let source = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]);
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &plain_target(), "");
    let sheets = pair.source().workbook.0;
    let runtime = &mut pair.book.runtime;
    let sheets = runtime.dispatch_get(sheets, "Worksheets", &[]);
    let sheets = expect_object_handle(sheets.expect("Worksheets"));
    runtime
        .dispatch_invoke(sheets, "Copy", &[])
        .expect("copy the worksheets");
    pair.target = runtime.active_workbook.expect("active workbook");
    let package = pair.target().save();
    assert_eq!(pivot_parts(&package).len(), 3);
    let source = (r#"ref="A1:B2" sheet="Data""#.to_string(), String::new());
    assert_eq!(source_of(&package, CACHE), source);
    pair.target().reopen();
}

#[test]
fn caches_follow_a_source_that_moves_to_another_workbook() {
    let source = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]);
    let path = "/books/Plan.xlsx";
    let mut pair = Pair::new(&source, path, &plain_target(), "/books/Sum.xlsx");
    pair.source().rename("Data", "Numbers");
    pair.send("Move", "Numbers", "Data");
    pair.target().rename("Data", "Later");
    let package = pair.source().save();
    let (range, link) = source_of(&package, CACHE);
    assert_contains(&range, &[r#"ref="A1:B2" sheet="Numbers" r:id=""#], &[]);
    assert_contains(&link, &[r#"Target="Sum.xlsx""#], &[]);

    // A source in another workbook is no worksheet of this one.
    let mut book = open(&package);
    let sheets = book.worksheet("Sheet1");
    let copy = book
        .runtime
        .dispatch_invoke(sheets, "Copy", &[OmValue::Object(sheets)]);
    copy.expect("copy worksheet");
    book.rename("Sheet1 (2)", "Numbers");
    book.rename("Numbers", "Other");
    assert_eq!(source_of(&book.save(), CACHE), (range, link));
}

#[test]
fn a_pivot_table_that_moves_leaves_no_cache_behind() {
    let source = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]);
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &plain_target(), "");
    pair.send_to_new("Move", "Sheet1");
    assert_eq!(pivot_parts(&pair.source().save()), Vec::<String>::new());
    let package = pair.target().save();
    assert_eq!(pivot_parts(&package).len(), 3);
    let (range, link) = source_of(&package, CACHE);
    assert_contains(&range, &[r#"sheet="Data" r:id=""#], &[]);
    assert_contains(&link, &[r#"Target="/books/Plan.xlsx""#], &[]);
    assert_contains(
        &part_text(&package, "xl/workbook.xml"),
        &[r#"</sheets><pivotCaches><pivotCache cacheId="1" r:id="#],
        &[],
    );
    pair.source().reopen();
    pair.target().reopen();
}

#[test]
fn caches_follow_tables_and_names_between_workbooks() {
    let table = format!(
        r#"<table xmlns="{MAIN}" id="1" name="Table1" displayName="Table1" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Total"/></tableColumns></table>"#
    );
    let to_table = relationships("table", "../tables/table1.xml");
    let table_type = format!("{SPREADSHEET}.table+xml");
    let more = [
        ("xl/tables/table1.xml", &*table_type, &*table),
        ("xl/worksheets/_rels/sheet2.xml.rels", "", &*to_table),
    ];
    let names = r#"<definedName name="Whole">Data!$A$1:$B$2</definedName>"#;
    let data = format!(r#"{CELLS}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#);
    for name in ["Table1", "Whole"] {
        let source = format!(r#"name="{name}""#);
        let source = with_data(&data, &source, names, &more);
        // The table of the copy has a name that the target does not have yet.
        let target = with_data(&data, r#"name="Table1""#, "", &more);
        let elsewhere = format!(r#"name="{name}" r:id=""#);
        let place = r#"Target="Plan.xlsx""#;

        let mut pair = Pair::new(&source, "/books/Plan.xlsx", &target, "/books/Sum.xlsx");
        pair.send("Copy", "Sheet1", "Data");
        let package = pair.target().save();
        let (range, link) = source_of(&package, "xl/pivotCache/pivotCacheDefinition2.xml");
        assert_contains(&range, &[&elsewhere], &[]);
        assert_contains(&link, &[place], &[]);
        let own = (r#"name="Table1""#.to_string(), String::new());
        assert_eq!(source_of(&package, CACHE), own);

        let mut pair = Pair::new(&source, "/books/Plan.xlsx", &target, "/books/Sum.xlsx");
        pair.send("Move", "Data", "Sheet1");
        let (range, link) = source_of(&pair.source().save(), CACHE);
        let new_name = if name == "Table1" { "Table12" } else { name };
        let elsewhere = format!(r#"name="{new_name}" r:id=""#);
        assert_contains(&range, &[&elsewhere], &[]);
        assert_contains(&link, &[r#"Target="Sum.xlsx""#], &[]);
        assert_eq!(source_of(&pair.target().save(), CACHE), own);

        let mut pair = Pair::new(&source, "/books/Plan.xlsx", &target, "/books/Sum.xlsx");
        let sheets = pair.source().workbook.0;
        let before = OmValue::Object(pair.target().worksheet("Data"));
        let runtime = &mut pair.book.runtime;
        let sheets = runtime.dispatch_get(sheets, "Worksheets", &[]);
        let sheets = expect_object_handle(sheets.expect("Worksheets"));
        runtime
            .dispatch_invoke(sheets, "Copy", &[before])
            .expect("copy the worksheets");
        let package = pair.target().save();
        let copy = source_of(&package, "xl/pivotCache/pivotCacheDefinition2.xml");
        assert_eq!(copy, (format!(r#"name="{new_name}""#), String::new()));
        pair.target().reopen();
    }
}

#[test]
fn number_formats_of_pivot_tables_get_the_numbers_of_the_other_workbook() {
    let styles = |formats: &str| {
        format!(
            r#"<styleSheet xmlns="{MAIN}"><numFmts count="1">{formats}</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"#
        )
    };
    let with_styles = |mut package: OpcPackage, formats: &str| {
        package
            .add_part(OpcPart {
                name: "xl/styles.xml".to_string(),
                content_type: None,
                compression: Default::default(),
                bytes: styles(formats).into_bytes().into(),
            })
            .expect("styles");
        let kind = format!("{SPREADSHEET}.styles+xml");
        let entry =
            format!(r#"<Override PartName="/xl/styles.xml" ContentType="{kind}"/></Types>"#);
        replace(&mut package, "[Content_Types].xml", "</Types>", &entry);
        let entry = format!(
            r#"<Relationship Id="rId40" Type="{OFFICE}/styles" Target="styles.xml"/></Relationships>"#
        );
        let relationships = "xl/_rels/workbook.xml.rels";
        replace(&mut package, relationships, "</Relationships>", &entry);
        package
    };
    let source = with_styles(
        pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]),
        r#"<numFmt numFmtId="165" formatCode="0.0&quot; kg&quot;"/>"#,
    );
    let target = with_styles(
        plain_target(),
        r#"<numFmt numFmtId="165" formatCode="0.000"/>"#,
    );
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &target, "/books/Sum.xlsx");
    pair.send("Copy", "Sheet1", "Data");
    let package = pair.target().save();
    assert_contains(
        &part_text(&package, "xl/styles.xml"),
        &[
            r#"numFmtId="165" formatCode="0.000""#,
            r#"numFmtId="166" formatCode="0.0&quot; kg&quot;""#,
        ],
        &[],
    );
    for part in [PIVOT_TABLE, CACHE] {
        assert_contains(
            &part_text(&package, part),
            &[r#"numFmtId="166""#],
            &[r#"numFmtId="165""#],
        );
    }
    assert_contains(&part_text(&package, CACHE), &[r#"numFmtId="0""#], &[]);
}

#[test]
fn pivot_charts_follow_the_worksheet_of_their_pivot_table() {
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:pivotSource><c:name>[Old.xlsx]Sheet1!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$B$4:$B$5</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#;
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#;
    let to_drawing = relationships("drawing", "../drawings/drawing1.xml");
    let to_chart = relationships("chart", "../charts/chart1.xml");
    let more = [
        (
            "xl/charts/chart1.xml",
            "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
            chart,
        ),
        (
            "xl/drawings/drawing1.xml",
            "application/vnd.openxmlformats-officedocument.drawing+xml",
            drawing,
        ),
        ("xl/drawings/_rels/drawing1.xml.rels", "", &*to_chart),
        ("xl/worksheets/_rels/sheet2.xml.rels", "", &*to_drawing),
    ];
    let data = format!(r#"{CELLS}<drawing r:id="rId1"/>"#);
    let source = with_data(&data, r#"ref="A1:B2" sheet="Data""#, "", &more);

    let mut book = open(&source);
    book.rename("Sheet1", "R & D's");
    let xml = part_text(&book.save(), "xl/charts/chart1.xml");
    let name = "<c:name>[Old.xlsx]R &amp; D's!PivotTable1</c:name>";
    assert_contains(&xml, &[name, "'R &amp; D''s'!$B$4:$B$5"], &[]);

    // Without its pivot table, it is a chart like others.
    book.delete_sheet("R & D's");
    let package = book.save();
    let xml = part_text(&package, "xl/charts/chart1.xml");
    assert_contains(&xml, &["<c:f>#REF!</c:f>"], &["pivotSource", "PivotTable1"]);
    book.reopen();

    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &plain_target(), "");
    pair.send_to_new("Copy", "Data");
    let xml = part_text(&pair.target().save(), "xl/charts/chart1.xml");
    assert_contains(&xml, &["Sheet1!$B$4:$B$5"], &["pivotSource"]);
}

#[test]
fn only_caches_with_a_source_in_cells_go_to_another_workbook() {
    let mut source = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &[]);
    replace(
        &mut source,
        CACHE,
        r#"<cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="Data"/></cacheSource>"#,
        r#"<cacheSource type="external" connectionId="1"/>"#,
    );
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &plain_target(), "");
    let before = pair.source().save().to_bytes().expect("bytes");
    for method in ["Copy", "Move"] {
        let sheet = pair.source().worksheet("Sheet1");
        let result = pair.book.runtime.dispatch_invoke(sheet, method, &[]);
        assert_eq!(result.expect_err(method).code, OmErrorCode::Unsupported);
        assert_eq!(pair.source().save().to_bytes().expect("bytes"), before);
    }
    pair.source().copy_sheet("Sheet1", "Data");
    pair.source().delete_sheet("Sheet1");
    let parts = pivot_parts(&pair.source().save());
    assert_eq!(parts.len(), 3, "{parts:?}");
}

#[test]
fn sources_in_other_files_stay_where_they_are() {
    let mut source = pivot_package(r#"ref="A1:B2" sheet="Data" r:id="rId2""#, "", &[]);
    replace(
        &mut source,
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rId2" Type="{OFFICE}/externalLinkPath" Target="data/Raw.xlsx" TargetMode="External"/></Relationships>"#
        ),
    );
    let path = "/books/more/Sum.xlsx";
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &plain_target(), path);
    pair.source().rename("Data", "Numbers");
    pair.send("Copy", "Sheet1", "Data");
    let (range, link) = source_of(&pair.target().save(), CACHE);
    assert_eq!(range, r#"ref="A1:B2" sheet="Data" r:id="rId2""#);
    assert_contains(&link, &[r#"Target="/books/data/Raw.xlsx""#], &[]);
}

#[test]
fn worksheets_with_slicers_stay_where_they_are() {
    let slicers =
        r#"<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>"#;
    let caches = r#"<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="Slicer_Item" sourceName="Item"/>"#;
    let to_slicer = relationships("slicer", "../slicers/slicer1.xml").replace(
        &format!("{OFFICE}/slicer"),
        "http://schemas.microsoft.com/office/2007/relationships/slicer",
    );
    let more = [
        (
            "xl/slicers/slicer1.xml",
            "application/vnd.ms-excel.slicer+xml",
            slicers,
        ),
        (
            "xl/slicerCaches/slicerCache1.xml",
            "application/vnd.ms-excel.slicerCache+xml",
            caches,
        ),
        ("xl/worksheets/_rels/sheet2.xml.rels", "", &*to_slicer),
    ];
    let mut source = pivot_package(r#"ref="A1:B2" sheet="Data""#, "", &more);
    replace(
        &mut source,
        "xl/_rels/workbook.xml.rels",
        "</Relationships>",
        r#"<Relationship Id="rId31" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache1.xml"/></Relationships>"#,
    );
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &plain_target(), "");
    let application = pair.book.runtime.root_application();
    let quiet = OmValue::Bool(false);
    pair.book
        .runtime
        .dispatch_set(application, "DisplayAlerts", quiet, &[])
        .expect("DisplayAlerts");
    let before = pair.source().save().to_bytes().expect("bytes");
    // The slicer on one worksheet may be for the pivot table on the other.
    for (sheet, method) in [
        ("Data", "Copy"),
        ("Data", "Move"),
        ("Data", "Delete"),
        ("Sheet1", "Move"),
        ("Sheet1", "Delete"),
    ] {
        let handle = pair.source().worksheet(sheet);
        let result = pair.book.runtime.dispatch_invoke(handle, method, &[]);
        let error = result.expect_err(method);
        assert_eq!(error.code, OmErrorCode::Unsupported, "{sheet} {method}");
        assert_eq!(pair.source().save().to_bytes().expect("bytes"), before);
    }
}

#[test]
fn a_cache_that_the_workbook_does_not_list_is_listed_in_the_other_one() {
    let source = OpcPackage::from_bytes(&synthetic_workbook_with_pivot_graph_bytes());
    let source = source.expect("package");
    let mut pair = Pair::new(&source, "/books/Plan.xlsx", &plain_target(), "");
    pair.send("Copy", "Sheet1", "Data");
    let package = pair.target().save();
    assert_contains(
        &part_text(&package, "xl/workbook.xml"),
        &[r#"<pivotCaches><pivotCache cacheId="1""#],
        &[],
    );
    assert_eq!(pivot_parts(&package).len(), 3);
    pair.target().reopen();
}
