//! An empty workbook in which the cells of another one look the same.

use super::package_parts::PartRelationships;
use super::sheet_copies::copy_part;
use super::sheet_reading::workbook_relationships;
use super::{LoadedXlsxWorkbook, OoxmlDialect, discover_workbook_main_document};
use office_common::{OmError, OmResult};
use office_opc::{CompressionMethod, OpcPackage, OpcPart};

const WORKBOOK: &str = "xl/workbook.xml";

fn part(name: &str, content: String) -> OpcPart {
    OpcPart {
        name: name.to_string(),
        content_type: None,
        compression: CompressionMethod::Deflated,
        bytes: format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n{content}")
            .into_bytes()
            .into(),
    }
}

impl LoadedXlsxWorkbook {
    /// The file of a new workbook with the formats, the theme, and the date system of this one.
    /// Its one worksheet is empty and has a name that no sheet has here.
    pub fn empty_workbook(&self) -> OmResult<Vec<u8>> {
        const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
        const TYPES: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
        if self.support_parts.ooxml_dialect == OoxmlDialect::Strict {
            return Err(OmError::unsupported(
                "a new workbook like a Strict OOXML one is not implemented",
            ));
        }
        let is_taken = |name: &str| {
            let mut sheets = self.state.worksheets().iter();
            sheets.any(|sheet| sheet.name.eq_ignore_ascii_case(name))
        };
        let name = (1..)
            .map(|number| format!("New{number}"))
            .find(|name| !is_taken(name))
            .expect("the search for a sheet name is unbounded");
        let dates = if self.state.model().date1904 {
            "<workbookPr date1904=\"1\"/>"
        } else {
            ""
        };
        let mut package = OpcPackage::try_new(vec![
            part(
                "[Content_Types].xml",
                format!(
                    "<Types xmlns=\"{PACKAGE}/content-types\">\
                     <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
                     <Default Extension=\"xml\" ContentType=\"application/xml\"/>\
                     <Override PartName=\"/{WORKBOOK}\" ContentType=\"{TYPES}.sheet.main+xml\"/>\
                     <Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"{TYPES}.worksheet+xml\"/>\
                     </Types>"
                ),
            ),
            part(
                "_rels/.rels",
                format!(
                    "<Relationships xmlns=\"{PACKAGE}/relationships\">\
                     <Relationship Id=\"rId1\" Type=\"{OFFICE}/officeDocument\" Target=\"{WORKBOOK}\"/>\
                     </Relationships>"
                ),
            ),
            part(
                WORKBOOK,
                format!(
                    "<workbook xmlns=\"{MAIN}\" xmlns:r=\"{OFFICE}\">{dates}\
                     <sheets><sheet name=\"{name}\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
                ),
            ),
            part(
                "xl/_rels/workbook.xml.rels",
                format!(
                    "<Relationships xmlns=\"{PACKAGE}/relationships\">\
                     <Relationship Id=\"rId1\" Type=\"{OFFICE}/worksheet\" Target=\"worksheets/sheet1.xml\"/>\
                     </Relationships>"
                ),
            ),
            part(
                "xl/worksheets/sheet1.xml",
                format!("<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>"),
            ),
        ])?;
        let document = discover_workbook_main_document(&self.package)?;
        for entry in workbook_relationships(&self.package, &document)? {
            let kind = entry.relationship_type.rsplit('/').next();
            let Some(kind @ ("styles" | "theme")) = kind else {
                continue;
            };
            if !self.package.contains(&entry.target) {
                continue;
            }
            let name = copy_part(&self.package, &mut package, &entry.target, kind)?;
            let mut relationships = PartRelationships::of(&package, WORKBOOK)?;
            relationships.add_part(&entry.relationship_type, &name);
            relationships.save(&mut package)?;
        }
        package.to_bytes()
    }
}
