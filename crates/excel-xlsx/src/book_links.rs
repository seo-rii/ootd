//! The parts for other workbooks that formulas refer to, `[1]Data!A1` being a cell of the first
//! one: adding such a link, extending what it has cached, and taking the links of copied sheets
//! along into another workbook.

use super::package_parts::{PartRelationships, add_part, unused_part_uri};
use super::relationships::{relationship_target_is_location, relationships_part_uri_for_part};
use super::sheet_copies::copy_part;
use super::sheet_reading::workbook_relationships;
use super::worksheet::{cell_reference, encode_cell_text, worksheet_children};
use super::xml::root_element_prefix;
use super::xml_tree::{Node, appended, parse_node, replace_spans, with_attributes};
use super::{
    LoadedXlsxWorkbook, discover_workbook_main_document, relationship_target_mode_is_external,
};
use crate::reference_shift::{edit_xml, unchanged};
use excel_model::{
    ExternalBookCache, ExternalDefinedName, LeftBehind, SheetCopies, TravellingFormulas,
    WorksheetData,
};
use office_common::{
    CellError, CellValue, DefinedName, LinkedBook, NameScope, NameValidationMode, OmError,
    OmResult, decoded_link_target, remove_sheet_from_formula, renumber_books,
};
use quick_xml::escape::escape;
use std::borrow::Cow;
use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet};
use std::path::Path;

const LINK_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
const LINK_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";
pub(crate) const PATH_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

/// The elements and attributes whose text is a formula, in all parts that a sheet has.
const FORMULA_ELEMENTS: [&[u8]; 10] = [
    b"f",
    b"formula",
    b"formula1",
    b"formula2",
    b"calculatedColumnFormula",
    b"totalsRowFormula",
    b"FmlaLink",
    b"FmlaRange",
    b"FmlaTxbx",
    b"FmlaGroup",
];
const FORMULA_ATTRIBUTES: [&str; 7] = [
    "linkedCell",
    "listFillRange",
    "fmlaLink",
    "fmlaRange",
    "fmlaTxbx",
    "fmlaGroup",
    "textlink",
];

/// Where the file of a workbook is.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BookPlace {
    /// The folder with `/` between its parts. A workbook that was never saved has none.
    folder: Option<String>,
    file: String,
}

fn is_windows_path(path: &str) -> bool {
    let bytes = path.as_bytes();
    let has_drive = matches!(bytes, [drive, b':', ..] if drive.is_ascii_alphabetic());
    has_drive || path.starts_with("\\\\") || path.starts_with("//")
}

/// The characters that a path cannot have in a relationship as they are.
fn encoded(path: &str) -> String {
    let mut output = String::with_capacity(path.len());
    for ch in path.chars() {
        match ch {
            ' ' | '%' | '#' | '?' | '"' | '<' | '>' | '^' | '`' | '{' | '|' | '}' => {
                output.push_str(&format!("%{:02X}", u32::from(ch)));
            }
            _ => output.push(ch),
        }
    }
    output
}

impl BookPlace {
    /// The place of a file, whose path should be a complete one.
    pub fn of_file(path: &Path) -> Self {
        Self::of_path(&path.to_string_lossy())
    }

    fn of_path(path: &str) -> Self {
        let path = if is_windows_path(path) {
            path.replace('\\', "/")
        } else {
            path.to_string()
        };
        match path.rsplit_once('/') {
            Some((folder, file)) => Self {
                folder: Some(folder.to_string()),
                file: file.to_string(),
            },
            None => Self::unsaved(&path),
        }
    }

    pub fn unsaved(name: &str) -> Self {
        Self {
            folder: None,
            file: name.to_string(),
        }
    }

    fn is_in_folder_of(&self, other: &Self) -> bool {
        match (&self.folder, &other.folder) {
            (Some(own), Some(other)) => own.eq_ignore_ascii_case(other),
            (None, None) => true,
            _ => false,
        }
    }

    /// How a workbook at another place writes a relationship to this one.
    pub fn target_from(&self, from: &Self) -> String {
        let file = encoded(&self.file);
        let Some(folder) = self
            .folder
            .as_deref()
            .filter(|_| !self.is_in_folder_of(from))
        else {
            return file;
        };
        if folder.contains("://") {
            format!("{folder}/{file}")
        } else if is_windows_path(folder) {
            let folder = encoded(folder).replace('/', "\\");
            format!("file:///{folder}\\{file}")
        } else {
            format!("{}/{file}", encoded(folder))
        }
    }

    /// The place that a relationship of this workbook means.
    fn linked(&self, target: &str) -> Self {
        let text = decoded_link_target(target.strip_prefix("file:///").unwrap_or(target));
        let path = text.replace('\\', "/");
        let is_complete = path.starts_with('/') || is_windows_path(&path) || path.contains("://");
        let Some(folder) = self.folder.as_deref().filter(|_| !is_complete) else {
            return Self::of_path(&path);
        };
        let mut parts = folder.split('/').collect::<Vec<_>>();
        for part in path.split('/') {
            match part {
                "." => {}
                ".." if parts.len() > 1 => {
                    parts.pop();
                }
                _ => parts.push(part),
            }
        }
        Self::of_path(&parts.join("/"))
    }

    fn is_same_as(&self, other: &Self) -> bool {
        self.is_in_folder_of(other) && self.file.to_lowercase() == other.file.to_lowercase()
    }
}

/// The elements of a link part that say what is cached, in their order.
const CACHE_ELEMENTS: [&str; 3] = ["sheetNames", "definedNames", "sheetDataSet"];

/// The type and the content that a value has in the cache of a link.
fn cached_value(value: &CellValue) -> Option<(&'static str, Cow<'_, str>)> {
    Some(match value {
        CellValue::Blank => return None,
        CellValue::Number(number) => ("", CellValue::number_lexical(*number).into()),
        CellValue::Bool(value) => (" t=\"b\"", CellValue::boolean_lexical(*value).into()),
        CellValue::Error(error) => {
            let text = match error {
                CellError::Null
                | CellError::Div0
                | CellError::Value
                | CellError::Ref
                | CellError::Name
                | CellError::Num
                | CellError::NA
                | CellError::GettingData => error.as_lexical_str(),
                // Links know no errors that came later.
                _ => CellError::Value.as_lexical_str(),
            };
            (" t=\"e\"", text.into())
        }
        CellValue::Text(_) | CellValue::RichText(_) | CellValue::IsoDateTime(_) => {
            (" t=\"str\"", encode_cell_text(value.as_text()?))
        }
    })
}

/// The elements that say what is cached.
fn cache_xml(cache: &ExternalBookCache, prefix: &str) -> String {
    let mut xml = String::new();
    if !cache.sheet_names.is_empty() {
        xml.push_str(&format!("<{prefix}sheetNames>"));
        for name in &cache.sheet_names {
            let name = escape(name.as_str());
            xml.push_str(&format!("<{prefix}sheetName val=\"{name}\"/>"));
        }
        xml.push_str(&format!("</{prefix}sheetNames>"));
    }
    if !cache.defined_names.is_empty() {
        xml.push_str(&format!("<{prefix}definedNames>"));
        for name in &cache.defined_names {
            let mut attributes = format!(" name=\"{}\"", escape(name.name.as_str()));
            if let Some(refers_to) = &name.refers_to {
                attributes.push_str(&format!(" refersTo=\"{}\"", escape(refers_to.as_str())));
            }
            if let Some(sheet) = name.sheet {
                attributes.push_str(&format!(" sheetId=\"{sheet}\""));
            }
            xml.push_str(&format!("<{prefix}definedName{attributes}/>"));
        }
        xml.push_str(&format!("</{prefix}definedNames>"));
    }
    if !cache.sheets.is_empty() {
        xml.push_str(&format!("<{prefix}sheetDataSet>"));
        for (index, data) in cache.sheets.iter().enumerate() {
            let has_failed = cache.failed_sheets.contains(&index);
            push_sheet_data(&mut xml, prefix, (index, has_failed), data);
        }
        xml.push_str(&format!("</{prefix}sheetDataSet>"));
    }
    xml
}

fn push_sheet_data(
    xml: &mut String,
    prefix: &str,
    (index, has_failed): (usize, bool),
    data: &WorksheetData,
) {
    let mut row = None;
    let mut cells = String::new();
    for (&(cell_row, column), cell) in &data.cells {
        let Some((kind, text)) = cached_value(&cell.value) else {
            continue;
        };
        if row != Some(cell_row) {
            if row.is_some() {
                cells.push_str(&format!("</{prefix}row>"));
            }
            cells.push_str(&format!("<{prefix}row r=\"{cell_row}\">"));
            row = Some(cell_row);
        }
        let reference = cell_reference(cell_row, column);
        cells.push_str(&format!(
            "<{prefix}cell r=\"{reference}\"{kind}><{prefix}v>{text}</{prefix}v></{prefix}cell>"
        ));
    }
    let failed = if has_failed {
        " refreshError=\"1\""
    } else {
        ""
    };
    if row.is_none() {
        xml.push_str(&format!("<{prefix}sheetData sheetId=\"{index}\"{failed}/>"));
    } else {
        xml.push_str(&format!(
            "<{prefix}sheetData sheetId=\"{index}\"{failed}>{cells}</{prefix}row></{prefix}sheetData>"
        ));
    }
}

/// Takes over what another cache of the same workbook has, and returns whether that is anything
/// new. Of two values for a cell, the one of `newer` counts, if there is one.
fn merge(cache: &mut ExternalBookCache, other: &ExternalBookCache, is_newer: bool) -> bool {
    let before = cache.clone();
    let known_sheets = cache.sheet_names.len();
    let mut places = Vec::new();
    for name in &other.sheet_names {
        let mut names = cache.sheet_names.iter();
        let place = names.position(|own| own.to_lowercase() == name.to_lowercase());
        places.push(place.unwrap_or_else(|| {
            cache.sheet_names.push(name.clone());
            cache.sheet_names.len() - 1
        }));
    }
    let sheet_count = cache.sheet_names.len();
    cache
        .sheets
        .resize_with(sheet_count, WorksheetData::default);
    for (index, &place) in places.iter().enumerate() {
        if !is_newer && place < known_sheets {
            continue;
        }
        if other.failed_sheets.contains(&index) {
            cache.failed_sheets.insert(place);
        } else {
            cache.failed_sheets.remove(&place);
        }
    }
    for (data, &place) in other.sheets.iter().zip(&places) {
        let own = &mut cache.sheets[place].cells;
        for (key, cell) in &data.cells {
            if is_newer {
                own.insert(*key, cell.clone());
            } else {
                own.entry(*key).or_insert(cell.clone());
            }
        }
    }
    for name in &other.defined_names {
        let sheet = name.sheet.and_then(|sheet| places.get(sheet).copied());
        let is_name = |own: &ExternalDefinedName| {
            own.sheet == sheet && own.name.to_lowercase() == name.name.to_lowercase()
        };
        let name = ExternalDefinedName {
            sheet,
            ..name.clone()
        };
        match cache.defined_names.iter().position(is_name) {
            Some(place) if is_newer => cache.defined_names[place] = name,
            Some(_) => {}
            None => cache.defined_names.push(name),
        }
    }
    *cache != before
}

/// What the numbers of other workbooks become in the parts of copied sheets, and in formulas that
/// come without their sheet.
pub(crate) struct LinkNumbers<'a> {
    source: &'a LoadedXlsxWorkbook,
    /// The source as the copies see it.
    link: Option<&'a ExternalBookCache>,
    /// The sheets that come along.
    new_sheets: Vec<&'a str>,
    source_place: &'a BookPlace,
    own_place: &'a BookPlace,
    known: BTreeMap<u32, LinkedBook>,
}

impl<'a> LinkNumbers<'a> {
    pub(crate) fn new(
        source: &'a LoadedXlsxWorkbook,
        copies: &'a SheetCopies,
        source_place: &'a BookPlace,
        own_place: &'a BookPlace,
    ) -> Self {
        let new_sheets = copies.sheets.iter().map(|copy| copy.name.as_str());
        Self {
            source,
            link: copies.link.as_ref(),
            new_sheets: new_sheets.collect(),
            source_place,
            own_place,
            known: BTreeMap::new(),
        }
    }

    /// The number that the copies have for the workbook that they come from.
    fn number_of_source(&self) -> u32 {
        self.source.state.external_books.len() as u32 + 1
    }

    fn rewrite<'f>(&self, formula: &'f str) -> Cow<'f, str> {
        renumber_books(formula, |number| self.known.get(&number).copied())
    }
}

/// Whether there is something like `[1]` in a part.
fn has_book_number(xml: &[u8]) -> bool {
    let mut rest = xml;
    while let Some(place) = rest.iter().position(|byte| *byte == b'[') {
        rest = &rest[place + 1..];
        let digits = rest.iter().take_while(|byte| byte.is_ascii_digit()).count();
        if digits > 0 && rest.get(digits) == Some(&b']') {
            return true;
        }
    }
    false
}

/// Rewrites all formulas of a part and the macros that its shapes run.
fn edit_formulas(
    xml: &[u8],
    formula: &dyn Fn(&str) -> OmResult<Option<String>>,
    macro_name: &dyn Fn(&str) -> OmResult<Option<String>>,
) -> OmResult<Vec<u8>> {
    let edited = edit_xml(
        xml,
        &FORMULA_ELEMENTS,
        |_, _, key, value| {
            let key = key.rsplit(':').next().unwrap_or(key);
            if key == "macro" {
                macro_name(value)
            } else if FORMULA_ATTRIBUTES.contains(&key) {
                formula(value)
            } else {
                Ok(None)
            }
        },
        formula,
    )?;
    if !edited.windows(9).any(|window| window == b"FmlaMacro") {
        return Ok(edited);
    }
    edit_xml(&edited, &[b"FmlaMacro"], unchanged, macro_name)
}

impl LoadedXlsxWorkbook {
    fn has_macros(&self) -> bool {
        let mut parts = self.package.parts().iter();
        parts.any(|part| {
            let content_type = part.content_type.as_deref();
            content_type.is_some_and(|content_type| content_type.ends_with("vbaProject"))
        })
    }

    /// The number of the link to a workbook, if there is one.
    fn link_to(&self, book: &BookPlace, own_place: &BookPlace) -> Option<u32> {
        let mut links = self.state.external_books.iter();
        let place = links.position(|link| {
            let target = link.as_ref().and_then(|link| link.target.as_deref());
            target.is_some_and(|target| own_place.linked(target).is_same_as(book))
        })?;
        u32::try_from(place + 1).ok()
    }

    /// The number that formulas here have for a workbook, or will have as soon as it is linked.
    pub fn number_for_link(&self, book: &BookPlace, own_place: &BookPlace) -> OmResult<u32> {
        match self.link_to(book, own_place) {
            Some(number) => Ok(number),
            None => u32::try_from(self.state.external_books.len() + 1)
                .map_err(|_| OmError::unsupported("there is no number for another workbook")),
        }
    }

    /// Links a workbook that is open, or updates what its link has, and returns its number.
    pub fn link_book(
        &mut self,
        book: &BookPlace,
        own_place: &BookPlace,
        cache: &ExternalBookCache,
    ) -> OmResult<u32> {
        match self.link_to(book, own_place) {
            Some(number) => {
                self.extend_link(number, cache, true)?;
                Ok(number)
            }
            None => {
                let mut cache = cache.clone();
                let target = book.target_from(own_place);
                let xml = format!(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
                     <externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
                     <externalBook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" \
                     r:id=\"rId1\">{}</externalBook></externalLink>",
                    cache_xml(&cache, "")
                );
                let name = self.unused_link_part()?;
                add_part(
                    &mut self.package,
                    &name,
                    LINK_CONTENT_TYPE,
                    xml.into_bytes(),
                )?;
                let mut relationships = PartRelationships::of(&self.package, &name)?;
                relationships.add_external(PATH_RELATIONSHIP, &target);
                relationships.save(&mut self.package)?;
                cache.target = Some(target);
                self.list_link(&name, Some(cache))
            }
        }
    }

    fn unused_link_part(&self) -> OmResult<String> {
        let document = discover_workbook_main_document(&self.package)?;
        let directory = document.part_uri.rsplit_once('/');
        let directory = directory.map_or(String::new(), |(directory, _)| format!("{directory}/"));
        let stem = format!("{directory}externalLinks/externalLink");
        Ok(unused_part_uri(&self.package, &stem, "xml"))
    }

    /// Enters a link into the list of the workbook and returns its number.
    fn list_link(&mut self, part_uri: &str, cache: Option<ExternalBookCache>) -> OmResult<u32> {
        let document = discover_workbook_main_document(&self.package)?;
        let mut relationships = PartRelationships::of(&self.package, &document.part_uri)?;
        let id = relationships.add_part(LINK_RELATIONSHIP, part_uri);
        relationships.save(&mut self.package)?;
        let workbook = self
            .package
            .part(&document.part_uri)
            .ok_or_else(|| OmError::invalid_state("the package has no workbook"))?;
        let xml = with_link_record(&workbook.bytes, &id)?;
        self.package.replace_part_bytes(&document.part_uri, xml)?;
        self.state.external_books.push(cache);
        u32::try_from(self.state.external_books.len())
            .map_err(|_| OmError::unsupported("there is no number for another workbook"))
    }

    /// The part of a link.
    fn link_part(&self, number: u32) -> OmResult<Option<String>> {
        let document = discover_workbook_main_document(&self.package)?;
        let Some(workbook) = self.package.part(&document.part_uri) else {
            return Ok(None);
        };
        let children = worksheet_children(&workbook.bytes)?;
        let Some(list) = children
            .iter()
            .find(|child| child.local_name == b"externalReferences")
        else {
            return Ok(None);
        };
        let list = parse_node(&workbook.bytes[list.span.clone()], None)?;
        let mut records = list
            .children
            .iter()
            .filter(|record| record.is("externalReference"))
            .filter_map(Node::relationship);
        let Some((_, id)) = records.nth((number as usize).wrapping_sub(1)) else {
            return Ok(None);
        };
        let entries = workbook_relationships(&self.package, &document)?;
        let entry = entries.into_iter().find(|entry| entry.id == id);
        let part = entry.and_then(|entry| self.package.part(&entry.target));
        Ok(part.map(|part| part.name.clone()))
    }

    /// Puts more into what a link has cached.
    fn extend_link(
        &mut self,
        number: u32,
        other: &ExternalBookCache,
        is_newer: bool,
    ) -> OmResult<()> {
        let missing = || OmError::invalid_state(format!("there is no link number {number}"));
        let part_uri = self.link_part(number)?.ok_or_else(missing)?;
        let link = self.state.external_books.get_mut(number as usize - 1);
        let cache = link.and_then(Option::as_mut).ok_or_else(missing)?;
        if !merge(cache, other, is_newer) {
            return Ok(());
        }
        let part = self.package.part(&part_uri).ok_or_else(missing)?;
        let xml = &part.bytes;
        let root = parse_node(xml, None)?;
        let book = root.child("externalBook").ok_or_else(missing)?;
        let prefix = String::from_utf8_lossy(&root_element_prefix(xml)).into_owned();
        let content = cache_xml(cache, &prefix).into_bytes();
        let is_cache = |child: &&Node| CACHE_ELEMENTS.iter().any(|name| child.is(name));
        let mut old = book.children.iter().filter(is_cache);
        let edits = match old.next() {
            Some(first) => {
                let rest = old.map(|child| (child.span.clone(), Vec::new()));
                let mut edits = rest.collect::<Vec<_>>();
                edits.push((first.span.clone(), content));
                edits
            }
            None => vec![appended(xml, book, content)?],
        };
        let xml = replace_spans(xml, edits);
        self.package.replace_part_bytes(&part_uri, xml)
    }

    /// Gives the formulas of parts that came with a copied sheet the numbers that this workbook
    /// has for others.
    pub(crate) fn translate_links(
        &mut self,
        parts: &[String],
        numbers: &mut LinkNumbers<'_>,
    ) -> OmResult<()> {
        let has_macros = numbers.source.has_macros();
        let itself = numbers.number_of_source();
        let mut contents = Vec::new();
        let used = RefCell::new(BTreeSet::new());
        for part_uri in parts {
            let Some(part) = self.package.part(part_uri) else {
                continue;
            };
            let is_drawing = part.name.to_ascii_lowercase().ends_with(".vml");
            let content_type = part.content_type.as_deref().unwrap_or_default();
            let is_xml = is_drawing || content_type.ends_with("xml");
            // Pictures may have anything in them.
            if !is_xml || !has_book_number(&part.bytes) {
                continue;
            }
            let note = |formula: &str| {
                renumber_books(formula, |number| {
                    used.borrow_mut().insert(number);
                    None
                });
                Ok(None)
            };
            let note_macro = |name: &str| {
                if has_macros && name.starts_with("[0]!") {
                    used.borrow_mut().insert(itself);
                }
                note(name)
            };
            // Legacy drawings need not be well-formed XML. One that is not stays as it is.
            let result = edit_formulas(&part.bytes, &note, &note_macro);
            match result {
                Ok(_) => contents.push((part_uri, part.bytes.clone())),
                Err(_) if is_drawing => {}
                Err(error) => return Err(error),
            }
        }
        for number in used.into_inner() {
            self.know_link(number, numbers)?;
        }
        let numbers = &*numbers;
        let missing = self.missing_sheets(numbers);
        for (part_uri, xml) in contents {
            let formula = |formula: &str| Ok(Some(translated(formula, numbers, &missing)));
            let macro_name = |name: &str| {
                let itself = match name.strip_prefix("[0]!") {
                    Some(name) if has_macros => Some(format!("[{itself}]!{name}")),
                    _ => None,
                };
                let new = numbers.rewrite(itself.as_deref().unwrap_or(name));
                // A macro of the workbook itself has its number in front.
                let is_here = new != name && !new.starts_with('[');
                Ok(Some(if is_here {
                    format!("[0]!{new}")
                } else {
                    new.into_owned()
                }))
            };
            let xml = edit_formulas(&xml, &formula, &macro_name)?;
            self.package.replace_part_bytes(part_uri, xml)?;
        }
        Ok(())
    }

    /// Takes in formulas from another workbook, whose numbers for others they have, and the names
    /// that they use. `places` is where the files of `source` and of this workbook are.
    pub fn take_in_formulas(
        &mut self,
        source: &Self,
        formulas: &mut TravellingFormulas<'_>,
        left_behind: &LeftBehind,
        places: (&BookPlace, &BookPlace),
    ) -> OmResult<()> {
        let mut numbers = LinkNumbers {
            source,
            link: Some(&left_behind.link),
            new_sheets: Vec::new(),
            source_place: places.0,
            own_place: places.1,
            known: BTreeMap::new(),
        };
        for number in formulas.other_books() {
            self.know_link(number, &mut numbers)?;
        }
        let missing = self.missing_sheets(&numbers);
        formulas.rewrite(|formula| {
            let new = translated(formula, &numbers, &missing);
            (new != formula).then_some(new)
        });
        self.adopt_names(&left_behind.names, &mut numbers)
    }

    /// Adds names of another workbook to those of this one.
    pub(crate) fn adopt_names(
        &mut self,
        names: &[DefinedName],
        numbers: &mut LinkNumbers<'_>,
    ) -> OmResult<()> {
        // One that is there already goes for the copies as well.
        let own_names = &self.state.defined_names;
        let is_new = |name: &&DefinedName| {
            let own = own_names.lookup_in_scope(NameScope::Workbook, &name.display_name);
            own.is_none()
        };
        let names = names.iter().filter(is_new).cloned().collect::<Vec<_>>();
        for name in self.translated_names(&names, numbers)? {
            self.state.defined_names.add_with_metadata(
                NameScope::Workbook,
                name.display_name,
                name.refers_to,
                name.metadata,
                NameValidationMode::PreserveLoadedInvalid,
            )?;
        }
        Ok(())
    }

    /// The names that come with copied sheets, as they are in this workbook.
    pub(crate) fn translated_names(
        &mut self,
        names: &[DefinedName],
        numbers: &mut LinkNumbers<'_>,
    ) -> OmResult<Vec<DefinedName>> {
        let mut used = BTreeSet::new();
        for name in names {
            renumber_books(&name.refers_to.text, |number| {
                used.insert(number);
                None
            });
        }
        for number in used {
            self.know_link(number, numbers)?;
        }
        let missing = self.missing_sheets(numbers);
        let mut names = names.to_vec();
        for name in &mut names {
            name.refers_to.text = translated(&name.refers_to.text, numbers, &missing);
        }
        Ok(names)
    }

    /// The worksheets that links to this workbook know, but that it does not have.
    fn missing_sheets(&self, numbers: &LinkNumbers<'_>) -> Vec<String> {
        let own = self.state.worksheets().iter();
        let there = own
            .map(|sheet| sheet.name.as_str())
            .chain(numbers.new_sheets.iter().copied())
            .map(str::to_lowercase)
            .collect::<BTreeSet<_>>();
        let links = numbers.known.iter();
        let own_links = links.filter(|(_, book)| **book == LinkedBook::Itself);
        let books = &numbers.source.state.external_books;
        own_links
            .filter_map(|(number, _)| books.get(*number as usize - 1)?.as_ref())
            .flat_map(|link| &link.sheet_names)
            .filter(|name| !there.contains(&name.to_lowercase()))
            .cloned()
            .collect()
    }

    /// Finds out what a number in the parts of a copied sheet becomes here.
    fn know_link(&mut self, number: u32, numbers: &mut LinkNumbers<'_>) -> OmResult<()> {
        if number == 0 || numbers.known.contains_key(&number) {
            return Ok(());
        }
        let (source, own_place) = (numbers.source, numbers.own_place);
        let book = if number == numbers.number_of_source() {
            let cache = numbers.link;
            let cache = cache.ok_or_else(|| OmError::invalid_state("the copies have no link"))?;
            LinkedBook::Number(self.link_book(numbers.source_place, own_place, cache)?)
        } else {
            let link = source.state.external_books.get(number as usize - 1);
            let link = link.and_then(Option::as_ref);
            let place = link
                .and_then(|link| link.target.as_deref())
                .map(|target| numbers.source_place.linked(target));
            match (link, place) {
                (Some(_), Some(place)) if place.is_same_as(own_place) => LinkedBook::Itself,
                (Some(link), Some(place)) => match self.link_to(&place, own_place) {
                    Some(known) => {
                        self.extend_link(known, link, false)?;
                        LinkedBook::Number(known)
                    }
                    None => LinkedBook::Number(self.copy_link(number, Some(&place), numbers)?),
                },
                _ => LinkedBook::Number(self.copy_link(number, None, numbers)?),
            }
        };
        numbers.known.insert(number, book);
        Ok(())
    }

    /// Takes over the part of a link. What it has relative to its folder is relative to that of
    /// this workbook afterwards, or complete.
    fn copy_link(
        &mut self,
        number: u32,
        place: Option<&BookPlace>,
        numbers: &LinkNumbers<'_>,
    ) -> OmResult<u32> {
        let source = numbers.source;
        let part_uri = source.link_part(number)?.ok_or_else(|| {
            OmError::unsupported(format!(
                "a copied formula refers to the workbook [{number}], which has no link"
            ))
        })?;
        let name = copy_part(
            &source.package,
            &mut self.package,
            &part_uri,
            "externalLink",
        )?;
        let is_moved = !numbers.source_place.is_in_folder_of(numbers.own_place);
        self.rebase_external_targets(&name, numbers.source_place, numbers.own_place)?;
        let mut cache = source.state.external_books[number as usize - 1].clone();
        if let (Some(cache), Some(place)) = (&mut cache, place)
            && is_moved
        {
            cache.target = Some(place.target_from(numbers.own_place));
        }
        self.list_link(&name, cache)
    }

    /// Makes the relationships of a part that came from a workbook in another folder lead to the
    /// same files as there.
    pub(crate) fn rebase_external_targets(
        &mut self,
        part_uri: &str,
        source_place: &BookPlace,
        own_place: &BookPlace,
    ) -> OmResult<()> {
        if source_place.is_in_folder_of(own_place) {
            return Ok(());
        }
        let Some(relationships) = relationships_part_uri_for_part(part_uri) else {
            return Ok(());
        };
        let Some(part) = self.package.part(&relationships) else {
            return Ok(());
        };
        let xml = &part.bytes;
        let root = parse_node(xml, None)?;
        let mut edits = Vec::new();
        for node in &root.children {
            let target = node.attribute("Target").unwrap_or_default();
            let is_external = relationship_target_mode_is_external(node.attribute("TargetMode"));
            if !is_external || relationship_target_is_location(target) {
                continue;
            }
            let target = source_place.linked(target).target_from(own_place);
            let tag = with_attributes(&xml[node.open.clone()], &[("Target", Some(target))])?;
            edits.push((node.open.clone(), tag));
        }
        let xml = replace_spans(xml, edits);
        self.package.replace_part_bytes(&relationships, xml)
    }
}

/// A formula with the numbers of this workbook. What it said about a worksheet that this
/// workbook had, but has no more, is an error.
fn translated(formula: &str, numbers: &LinkNumbers<'_>, missing: &[String]) -> String {
    let mut formula = numbers.rewrite(formula).into_owned();
    for name in missing {
        if let Cow::Owned(changed) = remove_sheet_from_formula(&formula, name, missing) {
            formula = changed;
        }
    }
    formula
}

/// The workbook with a record for one more link.
fn with_link_record(xml: &[u8], relationship_id: &str) -> OmResult<Vec<u8>> {
    let children = worksheet_children(xml)?;
    let prefix = String::from_utf8_lossy(&root_element_prefix(xml)).into_owned();
    // The workbook need not know this namespace by the usual prefix.
    let record = format!(
        "<{prefix}externalReference r:id=\"{relationship_id}\" \
         xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/>"
    );
    let find = |name: &[u8]| children.iter().find(|child| child.local_name == name);
    if let Some(list) = find(b"externalReferences") {
        let fragment = &xml[list.span.clone()];
        let edit = appended(fragment, &parse_node(fragment, None)?, record.into_bytes())?;
        let list_xml = replace_spans(fragment, vec![edit]);
        return Ok(replace_spans(xml, vec![(list.span.clone(), list_xml)]));
    }
    let before = find(b"functionGroups").or_else(|| find(b"sheets"));
    let place = before
        .map(|child| child.span.end)
        .ok_or_else(|| OmError::invalid_state("the workbook has no list of sheets"))?;
    let list = format!("<{prefix}externalReferences>{record}</{prefix}externalReferences>");
    Ok(replace_spans(xml, vec![(place..place, list.into_bytes())]))
}

#[cfg(test)]
mod tests {
    use super::*;
    use excel_model::CellData;

    type Sheet<'a> = (&'a str, &'a [((u32, u32), f64)]);

    fn cache(target: &str, sheets: &[Sheet<'_>]) -> ExternalBookCache {
        let data = sheets.iter().map(|(_, cells)| {
            let mut data = WorksheetData::default();
            for &(place, value) in *cells {
                let cell = CellData {
                    value: CellValue::Number(value),
                    formula: None,
                    style_id: None,
                };
                data.cells.insert(place, cell);
            }
            data
        });
        ExternalBookCache {
            target: Some(target.to_string()),
            sheet_names: sheets.iter().map(|(name, _)| (*name).to_string()).collect(),
            sheets: data.collect(),
            ..ExternalBookCache::default()
        }
    }

    #[test]
    fn files_are_named_as_excel_names_them() {
        for (file, from, expected) in [
            ("/a/b/My Data.xlsx", "/a/b/Sum.xlsx", "My%20Data.xlsx"),
            ("/a/b/100%.xlsx", "/a/Sum.xlsx", "/a/b/100%25.xlsx"),
            ("C:\\Lists\\x.xlsx", "c:\\lists\\Sum.xlsx", "x.xlsx"),
            (
                "C:\\My Lists\\x.xlsx",
                "C:\\Sum.xlsx",
                "file:///C:\\My%20Lists\\x.xlsx",
            ),
            (
                "\\\\host\\share\\x.xlsx",
                "C:\\Sum.xlsx",
                "file:///\\\\host\\share\\x.xlsx",
            ),
            (
                "https://example.com/a/x.xlsx",
                "/Sum.xlsx",
                "https://example.com/a/x.xlsx",
            ),
        ] {
            let (file, from) = (BookPlace::of_path(file), BookPlace::of_path(from));
            let target = file.target_from(&from);
            assert_eq!(target, expected);
            assert!(from.linked(&target).is_same_as(&file), "{target}");
        }
        // Workbooks that were never saved know each other by their names alone.
        let book = BookPlace::unsaved("Book 2");
        assert_eq!(
            book.target_from(&BookPlace::of_path("/a/x.xlsx")),
            "Book%202"
        );
        assert!(
            BookPlace::unsaved("Sum")
                .linked("Book%202")
                .is_same_as(&book)
        );
        assert!(
            !BookPlace::of_path("/a/x.xlsx")
                .linked("Book%202")
                .is_same_as(&book)
        );
        let from = BookPlace::of_path("/a/b/Sum.xlsx");
        for target in ["../c/x.xlsx", "/a/c/x.xlsx", "../../a/./c/X.xlsx"] {
            let place = BookPlace::of_path("/a/c/x.xlsx");
            assert!(from.linked(target).is_same_as(&place), "{target}");
        }
    }

    #[test]
    fn a_link_learns_and_forgets_nothing() {
        let mut known = cache("x.xlsx", &[("One", &[((1, 1), 1.0)]), ("Two", &[])]);
        let more = cache(
            "x.xlsx",
            &[
                ("Three", &[((2, 1), 3.0)]),
                ("one", &[((1, 1), 9.0), ((1, 2), 2.0)]),
            ],
        );
        assert!(merge(&mut known, &more, false));
        assert_eq!(known.sheet_names, ["One", "Two", "Three"]);
        let numbers = |cache: &ExternalBookCache| {
            let sheets = cache.sheets.iter();
            let cells = sheets.flat_map(|sheet| sheet.cells.values());
            cells.map(|cell| cell.value.clone()).collect::<Vec<_>>()
        };
        assert_eq!(numbers(&known), [1.0, 2.0, 3.0].map(CellValue::Number));
        assert!(!merge(&mut known, &more, false));
        assert!(merge(&mut known, &more, true));
        assert_eq!(numbers(&known), [9.0, 2.0, 3.0].map(CellValue::Number));
        assert_eq!(
            cache_xml(&known, "x:"),
            "<x:sheetNames><x:sheetName val=\"One\"/><x:sheetName val=\"Two\"/><x:sheetName val=\"Three\"/></x:sheetNames>\
             <x:sheetDataSet><x:sheetData sheetId=\"0\"><x:row r=\"1\"><x:cell r=\"A1\"><x:v>9</x:v></x:cell><x:cell r=\"B1\"><x:v>2</x:v></x:cell></x:row></x:sheetData>\
             <x:sheetData sheetId=\"1\"/><x:sheetData sheetId=\"2\"><x:row r=\"2\"><x:cell r=\"A2\"><x:v>3</x:v></x:cell></x:row></x:sheetData></x:sheetDataSet>"
        );
    }

    #[test]
    fn a_link_keeps_which_sheets_are_lost() {
        let mut known = cache("x.xlsx", &[("One", &[]), ("Gone", &[])]);
        known.failed_sheets = [1].into();
        let mut more = cache("x.xlsx", &[("Lost", &[]), ("gone", &[]), ("one", &[])]);
        more.failed_sheets = [0, 2].into();
        assert!(merge(&mut known, &more, false));
        assert_eq!(known.failed_sheets, [1, 2].into());
        assert!(
            cache_xml(&known, "").contains(r#"<sheetData sheetId="2" refreshError="1"/>"#),
            "{}",
            cache_xml(&known, "")
        );
        assert!(merge(&mut known, &more, true));
        assert_eq!(known.failed_sheets, [0, 2].into());
    }

    #[test]
    fn a_link_is_listed_where_the_schema_wants_it() {
        const RECORD: &str = "externalReference r:id=\"rId7\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/>";
        for (xml, expected) in [
            (
                "<workbook><sheets/><definedNames/></workbook>",
                format!(
                    "<workbook><sheets/><externalReferences><{RECORD}</externalReferences><definedNames/></workbook>"
                ),
            ),
            (
                "<x:workbook><x:sheets></x:sheets><x:functionGroups/></x:workbook>",
                format!(
                    "<x:workbook><x:sheets></x:sheets><x:functionGroups/><x:externalReferences><x:{RECORD}</x:externalReferences></x:workbook>"
                ),
            ),
            (
                "<workbook><sheets/><externalReferences><a/></externalReferences></workbook>",
                format!(
                    "<workbook><sheets/><externalReferences><a/><{RECORD}</externalReferences></workbook>"
                ),
            ),
        ] {
            let result = with_link_record(xml.as_bytes(), "rId7").expect("workbook");
            assert_eq!(String::from_utf8(result).expect("text"), expected);
        }
    }

    #[test]
    fn only_numbers_in_brackets_are_books() {
        for (xml, expected) in [
            ("<f>[1]Data!A1</f>", true),
            ("<f>Sales[Total]+[a1]</f>", false),
            ("[[12]!Name", true),
            ("[1", false),
        ] {
            assert_eq!(has_book_number(xml.as_bytes()), expected, "{xml}");
        }
    }
}
