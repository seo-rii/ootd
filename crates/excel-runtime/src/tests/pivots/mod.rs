//! Pivot tables: what they show, the objects for them, and what programs do with them.

mod changes;
mod charts;
mod creation;
mod layouts;
mod objects;
mod refresh;
mod slicers;
mod values;

use super::moved_references::{package_of, relationships};
use super::structural_edits::{Book, MAIN, assert_contains, part_text};
use super::*;
use excel_model::{PivotCache, PivotLine, PivotLineKind, PivotTable};
use office_common::OmResult;

const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SPREADSHEET: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const CACHE: &str = "xl/pivotCache/pivotCacheDefinition1.xml";
const RECORDS: &str = "xl/pivotCache/pivotCacheRecords1.xml";
const TABLE: &str = "xl/pivotTables/pivotTable1.xml";

/// The numbers of the fields of [`SALES`].
const REGION: i64 = 0;
const PRODUCT: i64 = 1;
const UNITS: usize = 2;
const PRICE: usize = 3;
/// The names of the data fields.
const VALUES: i64 = -2;

const SALES: &str = "Region,Product,Units,Price
North,Apple,3,2
North,Pear,5,4
South,Apple,7,2
South,Pear,11,4
North,Apple,13,2
South,Fig,17,6";

/// A pivot table over the cells of the worksheet Data, before it has any cells of its own.
#[derive(Clone)]
struct Shape {
    source: String,
    rows: Vec<i64>,
    columns: Vec<i64>,
    /// Page fields with the places of their items.
    pages: Vec<(usize, Option<usize>)>,
    /// Fields that have items although they are on no axis.
    listed: Vec<usize>,
    /// The attributes of the data fields after their names and fields.
    data: Vec<(&'static str, usize, &'static str)>,
    /// Attributes of the pivot table.
    options: &'static str,
    /// Attributes of fields, instead of those of a field without anything special.
    fields: Vec<(usize, &'static str)>,
    /// Attributes of items, by their fields and places.
    items: Vec<(usize, usize, &'static str)>,
    /// Elements after the data fields.
    filters: String,
    /// The cells, and the rows and columns of the header.
    location: (&'static str, u32, u32),
}

impl Shape {
    fn new(source: &str) -> Self {
        Self {
            source: source.to_string(),
            rows: Vec::new(),
            columns: Vec::new(),
            pages: Vec::new(),
            listed: Vec::new(),
            data: vec![("Sum of Units", UNITS, "")],
            options: "",
            fields: Vec::new(),
            items: Vec::new(),
            filters: String::new(),
            location: ("A3:B7", 1, 1),
        }
    }

    fn cells(&self) -> Vec<Vec<&str>> {
        let lines = self.source.lines();
        lines.map(|line| line.split(',').collect()).collect()
    }

    /// The different texts of a field in the order that they come in, and in alphabetical order.
    fn texts(&self, field: usize) -> (Vec<&str>, Vec<&str>) {
        let mut found = Vec::new();
        for record in self.cells().into_iter().skip(1) {
            if !found.contains(&record[field]) {
                found.push(record[field]);
            }
        }
        let mut sorted = found.clone();
        sorted.sort_unstable();
        (found, sorted)
    }

    fn is_number(&self, field: usize) -> bool {
        let (texts, _) = self.texts(field);
        texts
            .iter()
            .all(|text| text.is_empty() || text.parse::<f64>().is_ok())
    }

    fn is_shown(&self, field: usize) -> bool {
        let number = field as i64;
        let mut pages = self.pages.iter();
        self.rows.contains(&number)
            || self.columns.contains(&number)
            || pages.any(|page| page.0 == field)
            || self.listed.contains(&field)
    }

    fn sheet(&self) -> String {
        let mut rows = String::new();
        for (row, record) in self.cells().iter().enumerate() {
            let row = row + 1;
            rows += &format!(r#"<row r="{row}">"#);
            for (column, text) in record.iter().enumerate() {
                let place = format!("{}{row}", (b'A' + column as u8) as char);
                rows += &match text.parse::<f64>() {
                    _ if text.is_empty() => String::new(),
                    Ok(number) => format!(r#"<c r="{place}"><v>{number}</v></c>"#),
                    Err(_) => {
                        format!(r#"<c r="{place}" t="inlineStr"><is><t>{text}</t></is></c>"#)
                    }
                };
            }
            rows += "</row>";
        }
        format!("<sheetData>{rows}</sheetData>")
    }

    fn cache(&self) -> (String, String) {
        let cells = self.cells();
        let value = |text: &str| match text.parse::<f64>() {
            _ if text.is_empty() => "<m/>".to_string(),
            Ok(number) => format!(r#"<n v="{number}"/>"#),
            Err(_) => format!(r#"<s v="{text}"/>"#),
        };
        let mut fields = String::new();
        for (field, name) in cells[0].iter().enumerate() {
            let (texts, _) = self.texts(field);
            let kind = if self.is_number(field) {
                r#"containsSemiMixedTypes="0" containsString="0" containsNumber="1""#
            } else {
                ""
            };
            let own = if self.is_shown(field) {
                let items = texts.iter().map(|text| value(text)).collect::<String>();
                format!(
                    r#"<sharedItems {kind} count="{}">{items}</sharedItems>"#,
                    texts.len()
                )
            } else {
                format!("<sharedItems {kind}/>")
            };
            fields += &format!(r#"<cacheField name="{name}" numFmtId="0">{own}</cacheField>"#);
        }
        let mut records = String::new();
        for record in &cells[1..] {
            records += "<r>";
            for (field, text) in record.iter().enumerate() {
                let (texts, _) = self.texts(field);
                records += &if self.is_shown(field) {
                    let place = texts.iter().position(|own| own == text);
                    format!(r#"<x v="{}"/>"#, place.expect("item"))
                } else {
                    value(text)
                };
            }
            records += "</r>";
        }
        let count = cells.len() - 1;
        let last = (b'A' + cells[0].len() as u8 - 1) as char;
        let definition = format!(
            r#"<pivotCacheDefinition xmlns="{MAIN}" xmlns:r="{OFFICE}" r:id="rId1" refreshedBy="Someone" refreshedDate="45292.5" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{count}"><cacheSource type="worksheet"><worksheetSource ref="A1:{last}{}" sheet="Data"/></cacheSource><cacheFields count="{}">{fields}</cacheFields></pivotCacheDefinition>"#,
            count + 1,
            cells[0].len(),
        );
        let records = format!(
            r#"<pivotCacheRecords xmlns="{MAIN}" count="{count}">{records}</pivotCacheRecords>"#
        );
        (definition, records)
    }

    fn table(&self, lines: &str) -> String {
        let header = self.cells()[0].len();
        let mut fields = String::new();
        for field in 0..header {
            let number = field as i64;
            let axis = if self.rows.contains(&number) {
                r#"axis="axisRow""#
            } else if self.columns.contains(&number) {
                r#"axis="axisCol""#
            } else if self.is_shown(field) && !self.listed.contains(&field) {
                r#"axis="axisPage""#
            } else {
                ""
            };
            let is_data = self.data.iter().any(|data| data.1 == field);
            let data = if is_data { r#"dataField="1""# } else { "" };
            let mut own = self.fields.iter().filter(|own| own.0 == field);
            let own = own.next().map_or("", |own| own.1);
            fields += &format!(r#"<pivotField {axis} {data} showAll="0" {own}"#);
            if !self.is_shown(field) {
                fields += "/>";
                continue;
            }
            let (texts, sorted) = self.texts(field);
            let mut items = String::new();
            for (place, text) in sorted.iter().enumerate() {
                let number = texts.iter().position(|own| own == text).expect("item");
                let mut more = self
                    .items
                    .iter()
                    .filter(|own| (own.0, own.1) == (field, place));
                let more = more.next().map_or("", |own| own.2);
                items += &format!(r#"<item {more} x="{number}"/>"#);
            }
            let mut count = texts.len();
            if !own.contains("defaultSubtotal") {
                items += r#"<item t="default"/>"#;
                count += 1;
            }
            fields += &format!(r#"><items count="{count}">{items}</items></pivotField>"#);
        }
        let axis = |name: &str, fields: &[i64]| {
            let own = fields
                .iter()
                .map(|field| format!(r#"<field x="{field}"/>"#));
            let own = own.collect::<String>();
            let count = fields.len();
            match count {
                0 => String::new(),
                _ => format!(r#"<{name} count="{count}">{own}</{name}>"#),
            }
        };
        let (row_items, column_items) = lines.split_once('/').map_or(("", ""), |_| {
            let place = lines.find("<colItems").unwrap_or(lines.len());
            lines.split_at(place)
        });
        let pages = self.pages.iter().map(|(field, item)| {
            let item = item.map_or(String::new(), |item| format!(r#"item="{item}""#));
            format!(r#"<pageField fld="{field}" {item} hier="-1"/>"#)
        });
        let pages = pages.collect::<String>();
        let pages = match self.pages.len() {
            0 => String::new(),
            count => format!(r#"<pageFields count="{count}">{pages}</pageFields>"#),
        };
        let data = self.data.iter().map(|(name, field, more)| {
            format!(r#"<dataField name="{name}" fld="{field}" {more}/>"#)
        });
        let data = data.collect::<String>();
        let count = self.data.len();
        let (place, rows, columns) = self.location;
        let page_counts = match self.pages.len() {
            0 => String::new(),
            count => format!(r#"rowPageCount="{count}" colPageCount="1""#),
        };
        format!(
            r#"<pivotTableDefinition xmlns="{MAIN}" name="Sales" cacheId="7" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" {}><location ref="{place}" firstHeaderRow="1" firstDataRow="{rows}" firstDataCol="{columns}" {page_counts}/><pivotFields count="{header}">{fields}</pivotFields>{}{row_items}{}{column_items}{pages}<dataFields count="{count}">{data}</dataFields>{}</pivotTableDefinition>"#,
            self.options,
            axis("rowFields", &self.rows),
            axis("colFields", &self.columns),
            self.filters,
        )
    }

    /// A workbook with the pivot table on Sheet1, which has these cells.
    fn package(&self, shown: &str, lines: &str) -> OpcPackage {
        let (cache, records) = self.cache();
        let table = self.table(lines);
        let to_records = relationships("pivotCacheRecords", "pivotCacheRecords1.xml");
        let to_cache = relationships(
            "pivotCacheDefinition",
            "../pivotCache/pivotCacheDefinition1.xml",
        );
        let to_table = relationships("pivotTable", "../pivotTables/pivotTable1.xml");
        let types = |kind: &str| format!("{SPREADSHEET}.{kind}+xml");
        let (cache_type, records_type) =
            (types("pivotCacheDefinition"), types("pivotCacheRecords"));
        let table_type = types("pivotTable");
        let parts = [
            (CACHE, cache_type.as_str(), cache.as_str()),
            (
                "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
                "",
                to_records.as_str(),
            ),
            (RECORDS, records_type.as_str(), records.as_str()),
            (TABLE, table_type.as_str(), table.as_str()),
            (
                "xl/pivotTables/_rels/pivotTable1.xml.rels",
                "",
                to_cache.as_str(),
            ),
            ("xl/worksheets/_rels/sheet1.xml.rels", "", to_table.as_str()),
        ];
        let mut package = package_of(shown, &self.sheet(), "", &parts);
        let mut replace = |part: &str, old: &str, new: &str| {
            let xml = part_text(&package, part).replace(old, new);
            package
                .replace_part_bytes(part, xml.into_bytes())
                .expect("replace part");
        };
        replace(
            "xl/workbook.xml",
            "</workbook>",
            r#"<pivotCaches><pivotCache cacheId="7" r:id="rId30"/></pivotCaches></workbook>"#,
        );
        let entry = format!(
            r#"<Relationship Id="rId30" Type="{OFFICE}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>"#
        );
        replace("xl/_rels/workbook.xml.rels", "</Relationships>", &entry);
        package
    }

    /// The pivot table and what it shows, made from its cache.
    fn made(&self) -> OmResult<(PivotTable, PivotLayoutOf)> {
        let package = self.package("<sheetData/>", "");
        let book = Book::open(package.to_bytes().expect("bytes"));
        let mut found = book
            .runtime
            .stored_pivot_tables(book.workbook)
            .expect("tables");
        let (table, cache) = found.remove(0);
        let cache: PivotCache = cache.expect("cache").expect("read the cache");
        let layout = book.runtime.pivot_layout(book.workbook, &table, &cache)?;
        Ok((table, layout))
    }

    /// The cells of the table by lines, with bars between the columns.
    fn shows(&self) -> String {
        let (table, (_, grid, _)) = self.made().expect("a layout");
        let size = table.location.range;
        let (rows, columns) = (
            size.row_last - size.row_first,
            size.col_last - size.col_first,
        );
        assert_eq!(
            (grid.len() as u32, grid[0].len() as u32),
            (rows + 1, columns + 1),
            "the location is not that of {grid:?}"
        );
        let lines = grid.iter().map(|line| {
            let cells = line
                .iter()
                .map(|cell| cell.as_ref().map_or(String::new(), text_of));
            cells.collect::<Vec<_>>().join("|")
        });
        lines.collect::<Vec<_>>().join("\n")
    }

    /// A workbook whose pivot table has its lines and its cells.
    fn book(&self) -> Book {
        let (table, (layout, grid, pages)) = self.made().expect("a layout");
        let lines = |name: &str, lines: &[PivotLine]| {
            let count = lines.len();
            let lines = lines.iter().map(line_xml).collect::<String>();
            format!(r#"<{name} count="{count}">{lines}</{name}>"#)
        };
        let lines = lines("rowItems", &layout.rows) + &lines("colItems", &layout.columns);
        let start = table.location.range;
        let mut rows = String::new();
        let mut put = |row: u32, first: u32, cells: &[Option<CellValue>]| {
            rows += &format!(r#"<row r="{row}">"#);
            for (column, cell) in cells.iter().enumerate() {
                let place = format!("{}{row}", (b'A' + (first - 1) as u8 + column as u8) as char);
                rows += &match cell {
                    None | Some(CellValue::Blank) => String::new(),
                    Some(CellValue::Number(number)) => {
                        format!(r#"<c r="{place}"><v>{number}</v></c>"#)
                    }
                    Some(CellValue::Error(error)) => {
                        format!(
                            r#"<c r="{place}" t="e"><v>{}</v></c>"#,
                            error.as_lexical_str()
                        )
                    }
                    Some(other) => {
                        let text = text_of(other);
                        format!(r#"<c r="{place}" t="inlineStr"><is><t>{text}</t></is></c>"#)
                    }
                };
            }
            rows += "</row>";
        };
        for (place, page) in pages.iter().enumerate() {
            let first = start.row_first - pages.len() as u32 - 1;
            put(
                first + place as u32,
                start.col_first,
                &page.clone().map(Some),
            );
        }
        for (row, cells) in grid.iter().enumerate() {
            put(start.row_first + row as u32, start.col_first, cells);
        }
        let shown = format!("<sheetData>{rows}</sheetData>");
        let package = self.package(&shown, &lines);
        Book::open(package.to_bytes().expect("bytes"))
    }
}

type PivotLayoutOf = (
    crate::PivotLayout,
    Vec<Vec<Option<CellValue>>>,
    Vec<[CellValue; 2]>,
);

fn text_of(value: &CellValue) -> String {
    match value {
        CellValue::Blank => String::new(),
        CellValue::Number(number) => ((number * 1e6).round() / 1e6).to_string(),
        CellValue::Text(text) => text.clone(),
        CellValue::RichText(text) => text.as_str().to_string(),
        CellValue::Bool(flag) => flag.to_string().to_uppercase(),
        CellValue::Error(error) => error.as_lexical_str().to_string(),
        other => format!("{other:?}"),
    }
}

/// A line of an axis as files have it, without the items that the line before has too.
fn line_xml(line: &PivotLine) -> String {
    let kind = match line.kind {
        PivotLineKind::Data => "data",
        PivotLineKind::Grand => "grand",
        PivotLineKind::Blank => "blank",
        PivotLineKind::DefaultSubtotal => "default",
        PivotLineKind::Subtotal(_) => "sum",
    };
    let items = line.items.iter().map(|item| format!(r#"<x v="{item}"/>"#));
    let items = items.collect::<String>();
    format!(r#"<i t="{kind}" i="{}">{items}</i>"#, line.data_field)
}

impl Book {
    /// The pivot table of the first worksheet.
    fn pivot(&mut self) -> ObjectHandle {
        let table = self
            .runtime
            .dispatch_get(self.sheet, "PivotTables", &[OmValue::Number(1.0)]);
        expect_object_handle(table.expect("PivotTables(1)"))
    }

    fn object(&mut self, of: ObjectHandle, member: &str, args: &[OmValue]) -> ObjectHandle {
        let value = self.runtime.dispatch_get(of, member, args);
        expect_object_handle(value.unwrap_or_else(|error| panic!("{member}: {error}")))
    }

    fn get(&mut self, of: ObjectHandle, member: &str) -> OmValue {
        let value = self.runtime.dispatch_get(of, member, &[]);
        value.unwrap_or_else(|error| panic!("{member}: {error}"))
    }

    fn text(&mut self, of: ObjectHandle, member: &str) -> String {
        match self.get(of, member) {
            OmValue::Text(text) => text,
            OmValue::Number(number) => number.to_string(),
            OmValue::Bool(flag) => flag.to_string(),
            other => panic!("{member} is {other:?}"),
        }
    }

    /// The address of a range that an object has, or the message of the error.
    fn address(&mut self, of: ObjectHandle, member: &str) -> String {
        match self.runtime.dispatch_get(of, member, &[]) {
            Ok(range) => {
                let range = expect_object_handle(range);
                self.text(range, "Address").replace('$', "")
            }
            Err(error) => error.message,
        }
    }

    /// A field of a pivot table, by a collection and a name.
    fn field(&mut self, member: &str, name: &str) -> ObjectHandle {
        let table = self.pivot();
        self.object(table, member, &[OmValue::Text(name.to_string())])
    }

    /// The names of the things in a collection.
    fn names(&mut self, of: ObjectHandle, member: &str) -> Vec<String> {
        let list = self.object(of, member, &[]);
        let OmValue::Number(count) = self.get(list, "Count") else {
            panic!("Count is no number");
        };
        let places = 1..=count as u32;
        let names = places.map(|place| {
            let own = self.object(list, "Item", &[OmValue::Number(f64::from(place))]);
            self.text(own, "Name")
        });
        names.collect()
    }
}
