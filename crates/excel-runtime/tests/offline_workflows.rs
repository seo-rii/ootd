//! Synthetic, in-memory release checks using the same public API as an offline caller.
use excel_runtime::ExcelRuntime;
use office_common::{
    CellError, ExcelLimits, ExcelProfile, FileFormat, GetRangeValuesSpec, ObjectHandle, OmArray,
    OmErrorCode, OmValue, OpenWorkbookSpec, RangeRef, Rect, SaveWorkbookSpec, SetRangeValuesSpec,
    SheetId, StyleId, WorkbookHandle,
};
use office_opc::{CompressionMethod, OpcPackage, OpcPart};

const SALES: SheetId = SheetId(1);
const SUMMARY: SheetId = SheetId(2);

// Hand-authored XML keeps the source and its known cached values independent of the runtime writer.
fn ledger() -> Vec<u8> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PKG: &str = "http://schemas.openxmlformats.org/package/2006";
    const TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    let part = |name: &str, xml: String| OpcPart {
        name: name.into(),
        content_type: None,
        compression: CompressionMethod::Deflated,
        bytes: xml.into_bytes(),
    };
    OpcPackage::try_new(vec![
        part("[Content_Types].xml", format!(r#"<Types xmlns="{PKG}/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Override PartName="/xl/workbook.xml" ContentType="{TYPE}.sheet.main+xml"/>
            <Override PartName="/xl/styles.xml" ContentType="{TYPE}.styles+xml"/>
            <Override PartName="/xl/worksheets/sheet1.xml" ContentType="{TYPE}.worksheet+xml"/>
            <Override PartName="/xl/worksheets/sheet2.xml" ContentType="{TYPE}.worksheet+xml"/>
        </Types>"#)),
        part("_rels/.rels", format!(r#"<Relationships xmlns="{PKG}/relationships">
            <Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>"#)),
        part("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>
            <sheet name="Sales ledger" sheetId="1" r:id="rId1"/>
            <sheet name="Summary" sheetId="2" r:id="rId2"/>
        </sheets></workbook>"#)),
        part("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="{PKG}/relationships">
            <Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/>
            <Relationship Id="rId2" Type="{REL}/worksheet" Target="worksheets/sheet2.xml"/>
            <Relationship Id="rId3" Type="{REL}/styles" Target="styles.xml"/>
        </Relationships>"#)),
        part("xl/styles.xml", format!(r#"<styleSheet xmlns="{MAIN}">
            <fonts count="1"><font><name val="Calibri"/></font></fonts>
            <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
            <cellXfs count="2">
              <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
              <xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
            </cellXfs>
        </styleSheet>"#)),
        part("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c>
              <c r="B1" t="inlineStr"><is><t>Units</t></is></c>
              <c r="C1" t="inlineStr"><is><t>Price</t></is></c>
              <c r="D1" t="inlineStr"><is><t>Amount</t></is></c></row>
            <row r="2"><c r="A2" t="inlineStr"><is><t>펜 &amp; 노트</t></is></c>
              <c r="B2"><v>3</v></c><c r="C2" s="1"><v>1250</v></c>
              <c r="D2" s="1"><f>B2*C2</f><v>3750</v></c><c r="E2" s="1"/></row>
            <row r="4"><c r="A4" t="inlineStr"><is><t>Clip</t></is></c>
              <c r="B4"><v>2</v></c><c r="C4" s="1"><v>75</v></c>
              <c r="D4" s="1"><f>B4*C4</f><v>150</v></c></row>
        </sheetData></worksheet>"#)),
        part("xl/worksheets/sheet2.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>
            <row r="2"><c r="A2" t="inlineStr"><is><t>Total</t></is></c>
              <c r="B2" s="1"><f>SUM('Sales ledger'!D2:D4)</f><v>3900</v></c></row>
        </sheetData></worksheet>"#)),
    ]).unwrap().to_bytes().unwrap()
}

fn open(bytes: Vec<u8>) -> OpenWorkbookSpec {
    OpenWorkbookSpec {
        bytes,
        format_hint: Some(FileFormat::Xlsx),
        profile: ExcelProfile::Excel365,
        read_only: false,
    }
}

fn save() -> SaveWorkbookSpec {
    SaveWorkbookSpec {
        format: FileFormat::Xlsx,
        profile: ExcelProfile::Excel365,
        lossless: true,
    }
}

fn cell(rt: &ExcelRuntime, book: WorkbookHandle, sheet: SheetId, row: u32, col: u32) -> RangeRef {
    RangeRef::single_cell(rt.workbook_model(book).unwrap().id, sheet, row, col)
}

fn read(
    rt: &ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: SheetId,
    row: u32,
    col: u32,
) -> OmValue {
    rt.get_range_values(GetRangeValuesSpec {
        workbook,
        range: cell(rt, workbook, sheet, row, col),
    })
    .unwrap()
    .values
    .remove(0)
}

fn set(rt: &mut ExcelRuntime, workbook: WorkbookHandle, range: RangeRef, value: f64) {
    rt.set_range_values(SetRangeValuesSpec {
        workbook,
        range,
        values: OmArray::scalar(OmValue::Number(value)),
    })
    .unwrap();
}

fn check_ledger(rt: &ExcelRuntime, workbook: WorkbookHandle, units: i32) {
    assert_eq!(
        read(rt, workbook, SALES, 2, 1),
        OmValue::Text("펜 & 노트".into())
    );
    assert_eq!(
        read(rt, workbook, SALES, 2, 4),
        OmValue::Number(f64::from(units * 1250))
    );
    assert_eq!(read(rt, workbook, SALES, 3, 4), OmValue::Empty);
    assert_eq!(read(rt, workbook, SALES, 2, 5), OmValue::Empty);
    assert_eq!(
        read(rt, workbook, SUMMARY, 2, 2),
        OmValue::Number(f64::from(units * 1250 + 150))
    );
    let sales = rt
        .workbook_state(workbook)
        .unwrap()
        .worksheet_data_for_sheet(SALES)
        .unwrap();
    for col in [3, 4, 5] {
        assert_eq!(sales.cells[&(2, col)].style_id, Some(StyleId(1)));
    }
    assert!(!sales.cells.contains_key(&(3, 4)));
    let formula = rt
        .get_range_formulas(GetRangeValuesSpec {
            workbook,
            range: cell(rt, workbook, SALES, 2, 4),
        })
        .unwrap();
    assert_eq!(formula, OmArray::scalar(OmValue::Text("=B2*C2".into())));
}

#[test]
fn sales_amendments_survive_successive_saves_and_cold_cache_reads() {
    let mut rt = ExcelRuntime::new();
    let original = ledger();
    let package = OpcPackage::from_bytes(&original).unwrap();
    let mut book = rt.open_workbook(open(original)).unwrap();
    check_ledger(&rt, book, 3);
    let clean = rt.save_workbook(book, save()).unwrap();
    rt.close_workbook(book).unwrap();
    book = rt.open_workbook(open(clean)).unwrap();
    check_ledger(&rt, book, 3);
    for units in [0, 1, 12, 3, 250] {
        let quantity = cell(&rt, book, SALES, 2, 2);
        set(&mut rt, book, quantity, f64::from(units));
        let report = rt.calculate_workbook_with_report(book).unwrap();
        assert!(
            report.is_complete() && report.errors.is_empty(),
            "{report:?}"
        );
        assert_eq!(report.evaluated.len(), 3);
        check_ledger(&rt, book, units);
        let mut bytes = Vec::new();
        rt.save_workbook_to_writer(book, save(), &mut bytes)
            .unwrap();
        assert!(!rt.workbook_dirty_domains(book).unwrap().serialization_dirty);
        let saved = OpcPackage::from_bytes(&bytes).unwrap();
        assert_eq!(saved.part("xl/styles.xml"), package.part("xl/styles.xml"));
        rt.close_workbook(book).unwrap();
        book = rt.open_workbook(open(bytes)).unwrap();
        // Read persisted formula results before the next calculation can repair stale caches.
        check_ledger(&rt, book, units);
    }
    rt.close_workbook(book).unwrap();
}

fn object(value: OmValue) -> ObjectHandle {
    let OmValue::Object(handle) = value else {
        panic!("expected object, got {value:?}")
    };
    handle
}

#[test]
fn session_recovers_from_malformed_inputs_and_short_writes_without_reviving_handles() {
    let mut rt = ExcelRuntime::new();
    let app = rt.root_application();
    let books = object(rt.dispatch_get(app, "Workbooks", &[]).unwrap());
    let source = ledger();
    let survivor = rt.open_workbook(open(source.clone())).unwrap();
    let mut broken = OpcPackage::from_bytes(&source).unwrap();
    broken
        .replace_part_bytes("xl/worksheets/sheet1.xml", b"<worksheet>".to_vec())
        .unwrap();
    let malformed = broken.to_bytes().unwrap();
    let mut stale = Vec::new();
    for quantity in 4..=11 {
        let book = rt.open_workbook(open(source.clone())).unwrap();
        let sheet = object(rt.dispatch_get(book.0, "ActiveSheet", &[]).unwrap());
        let range = object(
            rt.dispatch_invoke(sheet, "Range", &[OmValue::Text("B2".into())])
                .unwrap(),
        );
        let failure = rt.open_workbook(open(malformed.clone())).unwrap_err();
        assert_eq!(failure.code, OmErrorCode::Parse);
        assert_eq!(
            rt.dispatch_get(books, "Count", &[]).unwrap(),
            OmValue::Number(2.0)
        );
        assert_eq!(
            rt.dispatch_get(app, "ActiveWorkbook", &[]).unwrap(),
            OmValue::Object(book.0)
        );
        rt.dispatch_set(range, "Value2", OmValue::Number(f64::from(quantity)), &[])
            .unwrap();
        let report = rt.calculate_workbook_with_report(book).unwrap();
        assert!(report.is_complete() && report.errors.is_empty());
        let dirty = rt.workbook_dirty_domains(book).unwrap();
        assert!(dirty.serialization_dirty);
        let mut prefix = [0_u8; 16];
        let failure = rt
            .save_workbook_to_writer(book, save(), &mut prefix.as_mut_slice())
            .unwrap_err();
        assert_eq!(failure.code, OmErrorCode::Io);
        assert_eq!(&prefix[..2], b"PK");
        assert_eq!(rt.workbook_dirty_domains(book).unwrap(), dirty);
        check_ledger(&rt, book, quantity);
        let mut saved = Vec::new();
        rt.save_workbook_to_writer(book, save(), &mut saved)
            .unwrap();
        rt.close_workbook(book).unwrap();
        stale.push((book, sheet, range));
        assert_eq!(
            rt.dispatch_get(app, "ActiveWorkbook", &[]).unwrap(),
            OmValue::Object(survivor.0)
        );
        let reopened = rt.open_workbook(open(saved)).unwrap();
        check_ledger(&rt, reopened, quantity);
        for &(old, tab, cell) in &stale {
            assert_eq!(
                rt.close_workbook(old).unwrap_err().code,
                OmErrorCode::InvalidState
            );
            for (handle, member) in [(tab, "Name"), (cell, "Value2")] {
                assert_eq!(
                    rt.dispatch_get(handle, member, &[]).unwrap_err().code,
                    OmErrorCode::InvalidState
                );
            }
        }
        rt.close_workbook(reopened).unwrap();
        assert_eq!(
            rt.dispatch_get(books, "Count", &[]).unwrap(),
            OmValue::Number(1.0)
        );
        check_ledger(&rt, survivor, 3);
    }
    rt.close_workbook(survivor).unwrap();
    assert_eq!(
        rt.dispatch_get(app, "ActiveWorkbook", &[]).unwrap(),
        OmValue::Empty
    );
    assert_eq!(
        rt.dispatch_get(books, "Count", &[]).unwrap(),
        OmValue::Number(0.0)
    );
}

#[test]
fn a_corrected_ratio_clears_the_cell_error_from_the_next_report_and_save() {
    let mut rt = ExcelRuntime::new();
    let book = rt.open_workbook(open(ledger())).unwrap();
    rt.set_range_formulas(SetRangeValuesSpec {
        workbook: book,
        range: cell(&rt, book, SUMMARY, 3, 2),
        values: OmArray::scalar(OmValue::Text("=B2/C3".into())),
    })
    .unwrap();
    let divisor = cell(&rt, book, SUMMARY, 3, 3);
    set(&mut rt, book, divisor.clone(), 0.0);
    let report = rt.calculate_workbook_with_report(book).unwrap();
    assert!(report.is_complete());
    assert_eq!(report.errors.len(), 1);
    let fault = &report.errors[0];
    assert_eq!(fault.error, CellError::Div0);
    assert_eq!(
        (fault.cell.sheet_id, fault.cell.row, fault.cell.column),
        (SUMMARY, 3, 2)
    );
    assert_eq!(
        read(&rt, book, SUMMARY, 3, 2),
        OmValue::Error(CellError::Div0)
    );
    set(&mut rt, book, divisor, 5.0);
    let corrected = rt.calculate_workbook_with_report(book).unwrap();
    assert!(corrected.is_complete() && corrected.errors.is_empty());
    let bytes = rt.save_workbook(book, save()).unwrap();
    rt.close_workbook(book).unwrap();
    let reopened = rt.open_workbook(open(bytes)).unwrap();
    assert_eq!(read(&rt, reopened, SUMMARY, 3, 2), OmValue::Number(780.0));
    rt.close_workbook(reopened).unwrap();
}

#[test]
fn sparse_grid_edges_round_trip_and_a_bad_second_area_cannot_partially_update() {
    let mut rt = ExcelRuntime::new();
    let book = rt.create_workbook().unwrap();
    let sheet = rt.worksheets(book).unwrap()[0].id;
    let rows = ExcelLimits::MAX_ROW_INDEX;
    let cols = ExcelLimits::MAX_COLUMN_INDEX;
    let mut expected = Vec::new();
    for row in [1, 2, 65_536, rows - 1, rows] {
        for col in [1, 26, 27, 256, cols - 1, cols] {
            let range = cell(&rt, book, sheet, row, col);
            let value = f64::from(row) * 100_000.0 + f64::from(col);
            set(&mut rt, book, range, value);
            expected.push((row, col, value));
        }
    }
    let mut saved = Vec::new();
    rt.save_workbook_to_writer(book, save(), &mut saved)
        .unwrap();
    rt.close_workbook(book).unwrap();
    let book = rt.open_workbook(open(saved)).unwrap();
    let clean = rt.workbook_dirty_domains(book).unwrap();
    for (row, col) in [(0, 1), (1, 0), (rows + 1, 1), (1, cols + 1)] {
        let mut range = cell(&rt, book, sheet, 1, 1);
        range.areas.push(Rect::single_cell(row, col));
        let error = rt
            .set_range_values(SetRangeValuesSpec {
                workbook: book,
                range,
                values: OmArray::scalar(OmValue::Number(-1.0)),
            })
            .unwrap_err();
        assert_eq!(error.code, OmErrorCode::InvalidArgument);
        assert_eq!(rt.workbook_dirty_domains(book).unwrap(), clean);
    }
    for (row, col, value) in expected {
        assert_eq!(
            read(&rt, book, sheet, row, col),
            OmValue::Number(value),
            "R{row}C{col}"
        );
    }
    rt.close_workbook(book).unwrap();
}
