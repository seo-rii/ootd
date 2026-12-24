//! Inserting and deleting rows and columns around the features real worksheets have.

use super::*;

pub(super) const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

pub(super) struct Book {
    pub(super) runtime: ExcelRuntime,
    pub(super) workbook: WorkbookHandle,
    pub(super) sheet: ObjectHandle,
}

impl Book {
    /// Opens a workbook whose first worksheet has this content.
    pub(super) fn new(content: &str) -> Self {
        let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
        package
            .replace_part_bytes(
                "xl/worksheets/sheet1.xml",
                format!(r#"<worksheet xmlns="{MAIN}">{content}</worksheet>"#).into_bytes(),
            )
            .expect("replace worksheet");
        Self::open(package.to_bytes().expect("bytes"))
    }

    pub(super) fn open(bytes: Vec<u8>) -> Self {
        let mut runtime = ExcelRuntime::new();
        let workbook = runtime
            .open_workbook(OpenWorkbookSpec {
                bytes,
                format_hint: None,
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

    pub(super) fn edit(
        &mut self,
        axis: &str,
        index: f64,
        method: &str,
    ) -> office_common::OmResult<OmValue> {
        let range = expect_object_handle(
            self.runtime
                .dispatch_get(self.sheet, axis, &[OmValue::Number(index)])
                .expect("rows or columns"),
        );
        self.runtime.dispatch_invoke(range, method, &[])
    }

    pub(super) fn value(&mut self, address: &str) -> OmValue {
        let cell = expect_object_handle(
            self.runtime
                .dispatch_invoke(self.sheet, "Range", &[OmValue::Text(address.to_string())])
                .expect("Range"),
        );
        self.runtime
            .dispatch_get(cell, "Value2", &[])
            .expect("Value2")
    }

    /// The saved package, which must open again.
    pub(super) fn save(&self) -> OpcPackage {
        let bytes = self
            .runtime
            .save_workbook(
                self.workbook,
                SaveWorkbookSpec {
                    format: self
                        .runtime
                        .workbook_model(self.workbook)
                        .expect("model")
                        .format,
                    profile: ExcelProfile::Excel365,
                    lossless: true,
                },
            )
            .expect("save workbook");
        Self::open(bytes.clone());
        OpcPackage::from_bytes(&bytes).expect("saved package")
    }

    pub(super) fn saved_sheet(&self) -> String {
        part_text(&self.save(), "xl/worksheets/sheet1.xml")
    }
}

pub(super) fn part_text(package: &OpcPackage, part: &str) -> String {
    String::from_utf8(package.part(part).expect(part).bytes.to_vec()).expect("utf8")
}

pub(super) fn assert_contains(xml: &str, expected: &[&str], absent: &[&str]) {
    for text in expected {
        assert!(xml.contains(text), "{text} is not in {xml}");
    }
    for text in absent {
        assert!(!xml.contains(text), "{text} is still in {xml}");
    }
}

#[test]
fn fixed_size_arrays_move_with_their_cells() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>3</v></c></row><row r="4"><c r="C4"><f t="array" ref="C4:D4">A1:B1*2</f><v>4</v></c><c r="D4"><v>6</v></c></row></sheetData>"#;
    let mut book = Book::new(sheet);
    book.edit("Rows", 2.0, "Insert").expect("insert above");
    assert_contains(
        &book.saved_sheet(),
        &[r#"<c r="C5"><f t="array" ref="C5:D5">A1:B1*2</f>"#],
        &["C4"],
    );
    // The moved array still calculates as one.
    book.runtime
        .calculate_workbook_with_report(book.workbook)
        .expect("calculate");
    assert_eq!(book.value("D5"), OmValue::Number(6.0));
    // Part of an array cannot go, and all of it can.
    assert!(book.edit("Columns", 4.0, "Delete").is_err());
    assert!(book.edit("Columns", 4.0, "Insert").is_err());
    book.edit("Rows", 5.0, "Delete").expect("delete the array");
    assert_contains(&book.saved_sheet(), &[r#"r="A1""#], &["array"]);
}

#[test]
fn spilled_arrays_move_with_their_cells() {
    let mut book = Book::new(r#"<sheetData/>"#);
    let anchor = expect_object_handle(
        book.runtime
            .dispatch_invoke(book.sheet, "Range", &[OmValue::Text("C4".to_string())])
            .expect("Range"),
    );
    book.runtime
        .dispatch_set(
            anchor,
            "Formula2",
            OmValue::Text("=SEQUENCE(2,2)".to_string()),
            &[],
        )
        .expect("Formula2");
    book.runtime
        .calculate_workbook_with_report(book.workbook)
        .expect("calculate");
    book.edit("Columns", 1.0, "Insert").expect("insert column");
    assert_eq!(book.value("E5"), OmValue::Number(4.0));
    assert!(book.edit("Rows", 5.0, "Insert").is_err());
    let saved = book.saved_sheet();
    assert_contains(&saved, &[r#"ref="D4:E5""#], &["C4"]);
    book.edit("Columns", 1.0, "Delete").expect("delete column");
    assert_eq!(book.value("D5"), OmValue::Number(4.0));
}

#[test]
fn deleted_columns_take_their_rules_links_and_merges_along() {
    let sheet = r##"<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row></sheetData><mergeCells count="3"><mergeCell ref="A1:B1"/><mergeCell ref="A3:C3"/><mergeCell ref="B5:B6"/></mergeCells><dataValidations count="2"><dataValidation type="whole" sqref="B1:B9"><formula1>1</formula1></dataValidation><dataValidation type="whole" sqref="C1:C9"><formula1>$C$1</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B1" location="Sheet1!A1"/></hyperlinks>"##;
    let mut book = Book::new(sheet);
    book.edit("Columns", 2.0, "Delete").expect("delete column");
    assert_contains(
        &book.saved_sheet(),
        &[
            r#"<mergeCells count="1"><mergeCell ref="A3:B3"/></mergeCells>"#,
            r#"<dataValidations count="1"><dataValidation type="whole" sqref="B1:B9"><formula1>$B$1</formula1>"#,
        ],
        &["hyperlink"],
    );
    // The value goes with the first cell of a merge, and the rest stays merged.
    let mut book = Book::new(sheet);
    book.edit("Rows", 3.0, "Insert").expect("insert row");
    let title = OmValue::Text("Title".to_string());
    for address in ["A4", "B6"] {
        let cell = [OmValue::Text(address.to_string())];
        let cell = book.runtime.dispatch_invoke(book.sheet, "Range", &cell);
        let cell = expect_object_handle(cell.expect("Range"));
        let written = book
            .runtime
            .dispatch_set(cell, "Value2", title.clone(), &[]);
        written.expect("Value2");
    }
    book.edit("Columns", 1.0, "Delete").expect("delete column");
    book.edit("Rows", 6.0, "Delete").expect("delete row");
    assert_eq!(book.value("A4"), OmValue::Empty);
    assert_eq!(book.value("A6"), OmValue::Empty);
    assert_contains(
        &book.saved_sheet(),
        &[r#"<mergeCells count="1"><mergeCell ref="A4:B4"/></mergeCells>"#],
        &["Title"],
    );
}

#[test]
fn deleted_ranges_take_extension_rules_along() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list"><x14:formula1><xm:f>"a,b"</xm:f></x14:formula1><xm:sqref>B1:B4</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
    let mut book = Book::new(sheet);
    book.edit("Rows", 2.0, "Delete").expect("delete row");
    assert_contains(&book.saved_sheet(), &["<xm:sqref>B1:B3</xm:sqref>"], &[]);
    book.edit("Columns", 2.0, "Delete").expect("delete column");
    assert_contains(&book.saved_sheet(), &[], &["extLst", "sqref"]);
}

#[test]
fn rules_that_lose_their_first_cell_start_from_the_next_one() {
    let sheet = r#"<sheetData/><conditionalFormatting sqref="B2:D2"><cfRule type="expression" priority="1"><formula>B2&gt;1</formula></cfRule></conditionalFormatting>"#;
    let mut book = Book::new(sheet);
    for (column, range) in [(2.0, "B2:C2"), (3.0, "B2")] {
        book.edit("Columns", column, "Delete").expect("delete");
        assert_contains(
            &book.saved_sheet(),
            &[&format!(r#"sqref="{range}""#), "<formula>B2&gt;1</formula>"],
            &[],
        );
    }
}

#[test]
fn a_band_splits_the_conditional_formats_it_crosses() {
    let sheet = r#"<sheetData/><conditionalFormatting sqref="B2:C3"><cfRule type="expression" priority="1"><formula>$A2&gt;B$1</formula></cfRule><cfRule type="cellIs" operator="equal" priority="2"><formula>1</formula></cfRule></conditionalFormatting>"#;
    let mut book = Book::new(sheet);
    let band = expect_object_handle(
        book.runtime
            .dispatch_invoke(book.sheet, "Range", &[OmValue::Text("B2".to_string())])
            .expect("Range"),
    );
    book.runtime
        .dispatch_invoke(band, "Insert", &[OmValue::Number(-4161.0)])
        .expect("insert cells");
    let saved = book.saved_sheet();
    assert_contains(&saved, &["$A2&gt;B$1", "$A3&gt;B$1"], &["#REF!"]);
    assert_eq!(saved.matches("operator=\"equal\"").count(), 1, "{saved}");
}

#[test]
fn a_band_splits_the_validations_it_crosses() {
    let sheet = r#"<sheetData/><dataValidations count="1"><dataValidation type="whole" sqref="D4:E5"><formula1>1</formula1></dataValidation></dataValidations>"#;
    let mut book = Book::new(sheet);
    let band = expect_object_handle(
        book.runtime
            .dispatch_invoke(book.sheet, "Range", &[OmValue::Text("E1:F1".to_string())])
            .expect("Range"),
    );
    book.runtime
        .dispatch_invoke(band, "Insert", &[OmValue::Number(-4121.0)])
        .expect("insert cells");
    assert_contains(&book.saved_sheet(), &[r#"sqref="D4:D5 E5:E6""#], &[]);
}

#[test]
fn a_stray_row_before_the_cells_does_not_duplicate_them() {
    let mut book = Book::new(
        r#"<row r="15" ht="20" customHeight="1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
    );
    let cell = expect_object_handle(
        book.runtime
            .dispatch_invoke(book.sheet, "Range", &[OmValue::Text("A2".to_string())])
            .expect("Range"),
    );
    book.runtime
        .dispatch_set(cell, "Value2", OmValue::Number(2.0), &[])
        .expect("Value2");
    let saved = book.saved_sheet();
    assert_eq!(saved.matches("<sheetData").count(), 1, "{saved}");
    assert_eq!(saved.matches(r#"r="A2""#).count(), 1, "{saved}");
    book.edit("Rows", 1.0, "Insert").expect("insert row");
    let saved = book.saved_sheet();
    assert_eq!(saved.matches("<row ").count(), 3, "{saved}");
    assert_contains(&saved, &[r#"<row r="16" ht="20""#], &[r#"<row r="15""#]);
}

#[test]
fn a_selection_that_names_no_cell_does_not_stop_an_edit() {
    let mut book = Book::new(
        r##"<sheetViews><sheetView workbookViewId="0"><selection activeCell="B2" sqref="B2 #REF!"/></sheetView></sheetViews><sheetData/>"##,
    );
    book.edit("Rows", 1.0, "Insert").expect("insert row");
    assert_contains(
        &book.saved_sheet(),
        &[r#"activeCell="B2" sqref="B2 #REF!""#],
        &[],
    );
}

#[test]
fn a_missing_dimension_is_written_where_the_schema_has_it() {
    for (before, expected) in [
        (r#"<sheetPr/><dimension ref="A1"/>"#, "<sheetPr/><dimension"),
        ("", "<dimension"),
        ("<sheetPr/>", "<sheetPr/><dimension"),
        ("<sheetPr><tabColor/></sheetPr>", "</sheetPr><dimension"),
        ("<sheetFormatPr defaultRowHeight=\"15\"/>", "<dimension"),
    ] {
        let mut book = Book::new(&format!("{before}<sheetData/>"));
        book.edit("Rows", 1.0, "Insert").expect("insert row");
        let saved = book.saved_sheet();
        let content = saved.split_once("main\">").expect("worksheet content").1;
        assert!(content.contains(expected), "{saved}");
        assert!(
            content.find("<dimension") < content.find("<sheetData"),
            "{saved}"
        );
        assert_eq!(saved.matches("<dimension").count(), 1, "{saved}");
    }
}

/// Opens a package after changing its parts, given as name, content type, and bytes.
pub(super) fn book_with_parts(sheet: &str, parts: &[(&str, &str, String)]) -> Book {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    package
        .replace_part_bytes("xl/worksheets/sheet1.xml", sheet.as_bytes().to_vec())
        .expect("replace worksheet");
    let mut content_types = part_text(&package, "[Content_Types].xml");
    for (name, content_type, content) in parts {
        content_types = content_types.replace(
            "</Types>",
            &format!(r#"<Override PartName="/{name}" ContentType="{content_type}"/></Types>"#),
        );
        package
            .add_part(office_opc::OpcPart {
                name: (*name).to_string(),
                content_type: Some((*content_type).to_string()),
                compression: Default::default(),
                bytes: content.clone().into_bytes().into(),
            })
            .expect("add part");
    }
    package
        .replace_part_bytes("[Content_Types].xml", content_types.into_bytes())
        .expect("replace content types");
    Book::open(package.to_bytes().expect("bytes"))
}

#[test]
fn page_breaks_protection_sparklines_and_sorts_move_with_their_cells() {
    let sheet = r##"<sheetData/><protectedRanges><protectedRange sqref="B2:B4" name="mine"/><protectedRange sqref="C2" name="other"/></protectedRanges><sortState ref="A4:C9"><sortCondition ref="B4:B9"/></sortState><rowBreaks count="2" manualBreakCount="1"><brk id="4" max="16383" man="1"/><brk id="1" max="16383"/></rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="1" max="1048575" man="1"/></colBreaks><ignoredErrors><ignoredError sqref="B7" numberStoredAsText="1"/></ignoredErrors><extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:colorSeries rgb="FF376092"/><x14:sparklines><x14:sparkline><xm:f>Sheet1!C5:F5</xm:f><xm:sqref>B5</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"##;
    let mut book = Book::new(sheet);
    book.edit("Rows", 3.0, "Insert").expect("insert row");
    assert_contains(
        &book.saved_sheet(),
        &[
            r#"sqref="B2:B5" name="mine""#,
            r#"sqref="C2" name="other""#,
            r#"<sortState ref="A5:C10"><sortCondition ref="B5:B10"/>"#,
            r#"<brk id="5" max="16383" man="1"/><brk id="1" max="16383"/>"#,
            r#"<ignoredError sqref="B8""#,
            "<xm:f>Sheet1!C6:F6</xm:f><xm:sqref>B6</xm:sqref>",
        ],
        &[],
    );
    book.edit("Columns", 2.0, "Delete").expect("delete column");
    assert_contains(
        &book.saved_sheet(),
        &[
            r#"<protectedRanges><protectedRange sqref="B2" name="other"/></protectedRanges>"#,
            r#"<sortState ref="A5:B10"></sortState>"#,
            r#"<rowBreaks count="2" manualBreakCount="1">"#,
        ],
        &["colBreaks", "ignoredError", "sparkline", "extLst"],
    );
}

#[test]
fn formulas_beside_sparklines_move_once() {
    let sheet = r##"<sheetData><row r="1"><c r="A1"><f>Sheet1!C5</f></c></row></sheetData><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="1" id="{00000000-0001-0000-0000-000000000000}"><xm:f>Sheet1!$C$7&gt;1</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><xm:f>Sheet1!C4:F4</xm:f><x14:sparklines><x14:sparkline><xm:f>Sheet1!C5:F5</xm:f><xm:sqref>B5</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"##;
    let mut book = Book::new(sheet);
    book.edit("Rows", 3.0, "Insert").expect("insert row");
    assert_contains(
        &book.saved_sheet(),
        &[
            "<f>Sheet1!C6</f>",
            "<xm:f>Sheet1!$C$8&gt;1</xm:f>",
            "<xm:f>Sheet1!C5:F5</xm:f><x14:sparklines>",
            "<xm:f>Sheet1!C6:F6</xm:f><xm:sqref>B6</xm:sqref>",
        ],
        &[],
    );
}

#[test]
fn form_controls_move_with_their_cells_and_keep_their_linked_cell() {
    let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let anchor = |flags: &str| {
        format!(
            r#"<anchor {flags}><from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>4</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>"#
        )
    };
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}" xmlns:r="{relationships}" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><sheetData/><controls><control shapeId="1" r:id="rId1" name="Box 1"><controlPr linkedCell="A9">{}</controlPr></control><control shapeId="2" r:id="rId1" name="Box 2"><controlPr>{}</controlPr></control></controls></worksheet>"#,
        anchor(r#"moveWithCells="1""#),
        anchor(""),
    );
    let mut book = book_with_parts(
        &sheet,
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                "application/vnd.openxmlformats-package.relationships+xml",
                format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relationships}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>"#
                ),
            ),
            (
                "xl/ctrlProps/ctrlProp1.xml",
                "application/vnd.ms-excel.controlproperties+xml",
                r#"<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" fmlaLink="$A$9" fmlaRange="Sheet1!$C$1:$C$9"/>"#.to_string(),
            ),
        ],
    );
    // The last column of the moving control is inside, and its size stays.
    book.edit("Rows", 5.0, "Insert").expect("insert inside");
    book.edit("Rows", 2.0, "Insert").expect("insert above");
    let package = book.save();
    let saved = part_text(&package, "xl/worksheets/sheet1.xml");
    assert_eq!(
        saved.matches("<xdr:row>4</xdr:row>").count(),
        1,
        "the moving control starts one row lower: {saved}"
    );
    assert_eq!(
        saved.matches("<xdr:row>6</xdr:row>").count(),
        1,
        "and keeps its height: {saved}"
    );
    assert_eq!(saved.matches("<xdr:row>3</xdr:row>").count(), 1, "{saved}");
    assert_contains(&saved, &[r#"linkedCell="A11""#], &[]);
    assert_contains(
        &part_text(&package, "xl/ctrlProps/ctrlProp1.xml"),
        &[r#"fmlaLink="$A$11""#, r#"fmlaRange="Sheet1!$C$1:$C$11""#],
        &[],
    );
}

#[test]
fn a_chart_keeps_everything_but_its_moved_references() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_with_embedded_chart_bytes())
        .expect("chart package");
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:overlay val="0"/><c:spPr><a:noFill/></c:spPr></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f></c:strRef></c:tx><c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="cust"/><c:plus><c:numRef><c:f>Sheet1!$C$2:$C$5</c:f></c:numRef></c:plus></c:errBars><c:xVal><c:numRef><c:f>Sheet1!$A$2:$A$5</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f></c:numRef></c:yVal></c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#;
    package
        .replace_part_bytes("xl/charts/chart1.xml", chart.as_bytes().to_vec())
        .expect("replace chart");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.edit("Rows", 3.0, "Insert").expect("insert row");
    book.edit("Columns", 1.0, "Insert").expect("insert column");
    assert_eq!(
        part_text(&book.save(), "xl/charts/chart1.xml"),
        chart
            .replace("$C$2:$C$5", "$D$2:$D$6")
            .replace("$B$2:$B$5", "$C$2:$C$6")
            .replace("$A$2:$A$5", "$B$2:$B$6")
            .replace("$B$1", "$C$1")
    );
}

#[test]
fn a_pivot_table_moves_whole_and_its_source_grows() {
    let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let rels = |entries: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#
        )
    };
    let relationships_type = "application/vnd.openxmlformats-package.relationships+xml";
    let mut book = book_with_parts(
        &format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#),
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                relationships_type,
                rels(&format!(
                    r#"<Relationship Id="rId1" Type="{relationships}/pivotTable" Target="../pivotTables/pivotTable1.xml"/>"#
                )),
            ),
            (
                "xl/pivotTables/pivotTable1.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml",
                format!(
                    r#"<pivotTableDefinition xmlns="{MAIN}" name="P" cacheId="1" dataCaption="Values"><location ref="E5:G9" firstHeaderRow="1" firstDataRow="1" firstDataCol="1" rowPageCount="1" colPageCount="1"/></pivotTableDefinition>"#
                ),
            ),
            (
                "xl/pivotTables/_rels/pivotTable1.xml.rels",
                relationships_type,
                rels(&format!(
                    r#"<Relationship Id="rId1" Type="{relationships}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>"#
                )),
            ),
            (
                "xl/pivotCache/pivotCacheDefinition1.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml",
                format!(
                    r#"<pivotCacheDefinition xmlns="{MAIN}"><cacheSource type="worksheet"><worksheetSource ref="A1:C20" sheet="Sheet1"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>"#
                ),
            ),
        ],
    );
    // The page field is in row 3, two rows above the table.
    for (axis, index, method) in [
        ("Rows", 4.0, "Insert"),
        ("Rows", 9.0, "Delete"),
        ("Columns", 6.0, "Insert"),
        ("Columns", 7.0, "Delete"),
    ] {
        let error = book.edit(axis, index, method).expect_err("part of a pivot");
        assert!(error.message.contains("pivot table"), "{error:?}");
    }
    book.edit("Rows", 3.0, "Insert").expect("insert above");
    book.edit("Rows", 1.0, "Delete").expect("delete above");
    book.edit("Rows", 2.0, "Insert").expect("insert above");
    book.edit("Rows", 11.0, "Insert").expect("insert below");
    let package = book.save();
    assert_contains(
        &part_text(&package, "xl/pivotTables/pivotTable1.xml"),
        &[r#"<location ref="E6:G10""#],
        &[],
    );
    assert_contains(
        &part_text(&package, "xl/pivotCache/pivotCacheDefinition1.xml"),
        &[r#"<worksheetSource ref="A1:C22" sheet="Sheet1"/>"#],
        &[],
    );
}

#[test]
fn defined_names_keep_their_place_in_the_workbook_part() {
    let source = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    let workbook = part_text(&source, "xl/workbook.xml");
    let sheets_end = workbook.find("</sheets>").expect("sheets") + "</sheets>".len();
    let groups = r#"<functionGroups builtInGroupCount="19"/>"#;
    let names =
        "<definedNames><definedName name=\"Moved\">Sheet1!$A$5</definedName></definedNames>";
    let calculation = r#"<calcPr calcId="1"/>"#;
    let views = r#"<oleSize ref="A1"/>"#;
    for rest in [
        format!("{groups}{names}{calculation}{views}"),
        format!("{groups}{names}{views}"),
        format!("{groups}{names}"),
    ] {
        let mut package = source.clone();
        package
            .replace_part_bytes(
                "xl/workbook.xml",
                format!("{}{rest}</workbook>", &workbook[..sheets_end]).into_bytes(),
            )
            .expect("replace workbook");
        let mut book = Book::open(package.to_bytes().expect("bytes"));
        book.edit("Rows", 2.0, "Insert").expect("insert row");
        let saved = part_text(&book.save(), "xl/workbook.xml");
        let places = ["</sheets>", "<functionGroups", "Sheet1!$A$6", "<calcPr"]
            .iter()
            .chain(rest.contains("oleSize").then_some(&"<oleSize"))
            .map(|text| {
                saved
                    .find(text)
                    .unwrap_or_else(|| panic!("{text}: {saved}"))
            })
            .collect::<Vec<_>>();
        assert!(places.is_sorted(), "{saved}");
        assert_eq!(saved.matches("<definedNames").count(), 1, "{saved}");
    }
}

#[test]
fn text_an_array_puts_in_other_cells_is_saved_as_a_formula_result() {
    let sheet = r#"<sheetData><row r="1"><c r="C1"><f t="array" ref="C1:D1">{"x","y"}</f></c><c r="D1" t="str"><v>old</v></c></row></sheetData>"#;
    let mut book = Book::new(sheet);
    let anchor = expect_object_handle(
        book.runtime
            .dispatch_invoke(book.sheet, "Range", &[OmValue::Text("F1".to_string())])
            .expect("Range"),
    );
    book.runtime
        .dispatch_set(
            anchor,
            "Formula2",
            OmValue::Text("={\"a\";\"b\"}".to_string()),
            &[],
        )
        .expect("Formula2");
    book.runtime
        .calculate_workbook_with_report(book.workbook)
        .expect("calculate");
    assert_contains(
        &book.saved_sheet(),
        &[
            r#"<c r="D1" t="str"><v>y</v></c>"#,
            r#"<c r="F2" t="str"><v>b</v></c>"#,
        ],
        &["inlineStr"],
    );
}
