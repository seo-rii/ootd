//! Writing pivot tables and their caches into their parts. What the parts have beyond what is
//! read from them stays.

use super::LoadedXlsxWorkbook;
use super::package_parts::{PartRelationships, add_part, unused_part_uri};
use super::pivot_reading::{
    FUNCTIONS, NEXT_ITEM, NO_ITEM, PREVIOUS_ITEM, SUBTOTALS, VALUES_REFERENCE, listed,
};
use super::worksheet::cell_text::encode_control_characters;
use super::worksheet::rect_reference;
use super::xml::root_element_prefix;
use super::xml_tree::{
    Node, attribute_value, parse_node, parse_root, replace_spans, with_attributes,
};
use excel_model::{
    PivotAxis, PivotBaseItem, PivotCache, PivotCacheField, PivotChanges, PivotDataField,
    PivotField, PivotFieldGroup, PivotFunction, PivotGrouping, PivotItem, PivotItemKind, PivotLine,
    PivotLineKind, PivotPageField, PivotRecordValue, PivotSort, PivotSubtotal, PivotTable,
    PivotValue, end_of_values, range_with_page_fields,
};
use office_common::{CellValue, OmError, OmResult, SheetId};
use std::ops::Range;

const RECORDS_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords";
const RECORDS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";

/// The children of a pivot table in their order.
const TABLE_CHILDREN: [&str; 17] = [
    "location",
    "pivotFields",
    "rowFields",
    "rowItems",
    "colFields",
    "colItems",
    "pageFields",
    "dataFields",
    "formats",
    "conditionalFormats",
    "chartFormats",
    "pivotHierarchies",
    "pivotTableStyleInfo",
    "filters",
    "rowHierarchiesUsage",
    "colHierarchiesUsage",
    "extLst",
];

const LONG_TEXT: usize = 255;

type Attributes = Vec<(&'static str, Option<String>)>;

/// What differs between two lists with the same names.
fn differences(old: Attributes, new: Attributes) -> Attributes {
    let pairs = old.into_iter().zip(new);
    pairs
        .filter(|((_, old), (_, new))| old != new)
        .map(|(_, new)| new)
        .collect()
}

/// A flag that is only stated where it is not what programs take without it.
fn stated(value: bool, default: bool) -> Option<String> {
    (value != default).then(|| u8::from(value).to_string())
}

fn number(value: impl ToString) -> Option<String> {
    Some(value.to_string())
}

/// The start tag of an element that may be an empty one.
fn open_tag(tag: Vec<u8>) -> Vec<u8> {
    match tag.strip_suffix(b"/>") {
        Some(start) => {
            let mut tag = start.trim_ascii_end().to_vec();
            tag.push(b'>');
            tag
        }
        None => tag,
    }
}

/// Makes the elements of a part, which all have the prefix of its root.
struct Elements {
    prefix: String,
}

impl Elements {
    fn of(xml: &[u8]) -> Self {
        Self {
            prefix: String::from_utf8_lossy(&root_element_prefix(xml)).into_owned(),
        }
    }

    fn empty(&self, name: &str, attributes: &[(&str, Option<String>)]) -> Vec<u8> {
        let mut tag = format!("<{}{name}", self.prefix);
        for (name, value) in attributes {
            if let Some(value) = value {
                tag.push_str(&format!(" {name}=\"{}\"", attribute_value(value)));
            }
        }
        tag.push_str("/>");
        tag.into_bytes()
    }

    fn filled(&self, name: &str, attributes: &[(&str, Option<String>)], content: &[u8]) -> Vec<u8> {
        self.closed(open_tag(self.empty(name, attributes)), name, content)
    }

    /// The element with a start tag, or an empty one if there is nothing in it.
    fn closed(&self, tag: Vec<u8>, name: &str, content: &[u8]) -> Vec<u8> {
        let mut element = open_tag(tag);
        if content.is_empty() {
            element.pop();
            element.extend_from_slice(b"/>");
            return element;
        }
        element.extend_from_slice(content);
        element.extend(format!("</{}{name}>", self.prefix).bytes());
        element
    }

    /// A list with the number of its elements.
    fn list(&self, name: &str, elements: &[Vec<u8>]) -> Vec<u8> {
        let count = [("count", number(elements.len()))];
        self.filled(name, &count, &elements.concat())
    }

    fn value(&self, value: &PivotValue, is_unused: bool, is_1904: bool) -> Vec<u8> {
        let (name, text) = match value {
            PivotValue::Missing => ("m", None),
            PivotValue::Number(value) => ("n", Some(CellValue::number_lexical(*value))),
            PivotValue::Date(serial) => ("d", Some(date_lexical(*serial, is_1904))),
            PivotValue::Text(text) => ("s", Some(encode_control_characters(text).into_owned())),
            PivotValue::Bool(flag) => ("b", number(u8::from(*flag))),
            PivotValue::Error(error) => ("e", number(error.as_lexical_str())),
        };
        self.empty(name, &[("v", text), ("u", stated(is_unused, false))])
    }
}

/// A date as caches have it. Those before March 1900 are a day earlier there than cells show them.
fn date_lexical(serial: f64, is_1904: bool) -> String {
    let seconds = (serial * 86_400.0).round().clamp(0.0, 1e13) as i64;
    let (days, seconds) = (seconds.div_euclid(86_400), seconds.rem_euclid(86_400));
    let days = days + if is_1904 { 1_462 } else { 0 };
    // The civil calendar, counted from the first of March of the year 0.
    let days = days - 25_569 + 719_468;
    let era = days.div_euclid(146_097);
    let day_of_era = days.rem_euclid(146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let shifted_month = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * shifted_month + 2) / 5 + 1;
    let month = (shifted_month + 2) % 12 + 1;
    let year = year_of_era + era * 400 + i64::from(month <= 2);
    let (hour, minute, second) = (seconds / 3_600, seconds / 60 % 60, seconds % 60);
    format!("{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}")
}

/// What kinds of values a field has, which its list of items states.
#[derive(Default)]
struct Contents {
    has_blanks: bool,
    has_texts: bool,
    has_long_texts: bool,
    has_fractions: bool,
    numbers: Option<(f64, f64)>,
    dates: Option<(f64, f64)>,
}

fn widened(range: Option<(f64, f64)>, value: f64) -> Option<(f64, f64)> {
    Some(range.map_or((value, value), |(least, most)| {
        (least.min(value), most.max(value))
    }))
}

impl Contents {
    fn add(&mut self, value: &PivotValue) {
        match value {
            PivotValue::Missing => self.has_blanks = true,
            PivotValue::Number(value) => {
                self.numbers = widened(self.numbers, *value);
                self.has_fractions |= value.fract() != 0.0;
            }
            PivotValue::Date(value) => self.dates = widened(self.dates, *value),
            PivotValue::Text(text) => {
                self.has_texts = true;
                self.has_long_texts |= text.encode_utf16().count() > LONG_TEXT;
            }
            PivotValue::Bool(_) | PivotValue::Error(_) => self.has_texts = true,
        }
    }

    fn attributes(&self, count: Option<usize>, is_1904: bool) -> Attributes {
        let (numbers, dates) = (self.numbers, self.dates);
        let kinds = [numbers.is_some(), dates.is_some(), self.has_texts];
        let kinds = kinds.into_iter().filter(|has| *has).count();
        let is_empty = kinds == 0;
        let has_other_than_dates = numbers.is_some() || self.has_texts;
        let numbers = numbers.filter(|_| dates.is_none());
        let is_mixed = self.has_texts || self.has_blanks || is_empty;
        let date = |value| Some(date_lexical(value, is_1904));
        vec![
            ("containsSemiMixedTypes", stated(is_mixed, true)),
            (
                "containsNonDate",
                stated(
                    has_other_than_dates || !(dates.is_some() || self.has_blanks),
                    true,
                ),
            ),
            ("containsDate", stated(dates.is_some(), false)),
            (
                "containsString",
                stated(self.has_texts || (is_empty && !self.has_blanks), true),
            ),
            ("containsBlank", stated(self.has_blanks, false)),
            ("containsMixedTypes", stated(kinds > 1, false)),
            ("containsNumber", stated(numbers.is_some(), false)),
            (
                "containsInteger",
                stated(numbers.is_some() && !self.has_fractions, false),
            ),
            (
                "minValue",
                numbers.map(|(least, _)| CellValue::number_lexical(least)),
            ),
            (
                "maxValue",
                numbers.map(|(_, most)| CellValue::number_lexical(most)),
            ),
            ("minDate", dates.and_then(|(least, _)| date(least))),
            (
                "maxDate",
                dates.and_then(|(_, most)| date(end_of_values(most, true))),
            ),
            ("count", count.map(|count| count.to_string())),
            ("longText", stated(self.has_long_texts, false)),
        ]
    }
}

/// A cache definition while it is written.
struct CacheWriter<'c> {
    elements: Elements,
    cache: &'c PivotCache,
    is_1904: bool,
}

impl CacheWriter<'_> {
    /// The values of a field: those that it lists, or those of the records.
    fn shared_items(&self, field: &PivotCacheField, place: Option<usize>) -> Vec<u8> {
        let mut contents = Contents::default();
        if field.shared_items.is_empty() {
            let records = self.cache.records.iter().flatten();
            for record in records {
                if let Some(PivotRecordValue::Own(value)) = place.and_then(|at| record.get(at)) {
                    contents.add(value);
                }
            }
            let attributes = contents.attributes(None, self.is_1904);
            return self.elements.empty("sharedItems", &attributes);
        }
        let mut items = Vec::new();
        for (number, value) in field.shared_items.iter().enumerate() {
            let is_unused = field.unused_items.contains(&number);
            if !is_unused {
                contents.add(value);
            }
            items.extend(self.elements.value(value, is_unused, self.is_1904));
        }
        let attributes = contents.attributes(Some(field.shared_items.len()), self.is_1904);
        self.elements.filled("sharedItems", &attributes, &items)
    }

    /// The groups of a field, whose other statements come from the element that it had.
    fn group(&self, group: &PivotFieldGroup, xml: &[u8], old: &Node) -> OmResult<Vec<u8>> {
        let ends = [("par", group.parent), ("base", group.base)];
        let ends = ends.map(|(name, field)| (name, field.map(|field| field.to_string())));
        let tag = with_attributes(&xml[old.open.clone()], &ends)?;
        let mut content = Vec::new();
        match &group.grouping {
            Some(PivotGrouping::Steps {
                start,
                end,
                is_date,
                ..
            }) => {
                let steps = old
                    .child("rangePr")
                    .ok_or_else(|| OmError::invalid_state("the groups of a field have no steps"))?;
                let names = if *is_date {
                    ["startDate", "endDate"]
                } else {
                    ["startNum", "endNum"]
                };
                let text = |value: f64| {
                    Some(if *is_date {
                        date_lexical(value, self.is_1904)
                    } else {
                        CellValue::number_lexical(value)
                    })
                };
                let changes = [(names[0], text(*start)), (names[1], text(*end))];
                let tag = with_attributes(&xml[steps.open.clone()], &changes)?;
                content.extend(self.elements.closed(tag, "rangePr", b""));
            }
            Some(PivotGrouping::ByHand(groups)) => {
                let groups = groups.iter();
                let places = groups.map(|group| self.elements.empty("x", &[("v", number(group))]));
                let places = places.collect::<Vec<_>>();
                content.extend(self.elements.list("discretePr", &places));
            }
            None => {}
        }
        if !group.items.is_empty() {
            let items = group.items.iter();
            let items = items.map(|item| self.elements.value(item, false, self.is_1904));
            let items = items.collect::<Vec<_>>();
            content.extend(self.elements.list("groupItems", &items));
        }
        Ok(self.elements.closed(tag, "fieldGroup", &content))
    }

    fn field(
        &self,
        field: &PivotCacheField,
        place: Option<usize>,
        old: Option<(&[u8], &Node)>,
    ) -> OmResult<Vec<u8>> {
        let name = encode_control_characters(&field.name).into_owned();
        let names = [
            ("name", Some(name)),
            ("numFmtId", field.number_format_id.and_then(number)),
        ];
        let mut content = Vec::new();
        if place.is_some() {
            content.extend(self.shared_items(field, place));
        }
        let Some((xml, old)) = old else {
            return Ok(self.elements.filled("cacheField", &names, &content));
        };
        for child in &old.children {
            if child.is("sharedItems") && place.is_some() {
                continue;
            }
            if child.is("fieldGroup") {
                if let Some(group) = &field.group {
                    content.extend(self.group(group, xml, child)?);
                }
                continue;
            }
            content.extend_from_slice(&xml[child.span.clone()]);
        }
        let tag = &xml[old.open.clone()];
        let tag = if place.is_some() {
            with_attributes(tag, &names)?
        } else {
            tag.to_vec()
        };
        Ok(self.elements.closed(tag, "cacheField", &content))
    }

    fn records(&self, old: Option<&[u8]>) -> OmResult<Vec<u8>> {
        let records = self.cache.records.as_deref().unwrap_or_default();
        // The part of the records can have another prefix than that of the fields.
        let elements = &Elements::of(old.unwrap_or_default());
        let mut content = Vec::with_capacity(records.len() * 32);
        for record in records {
            let mut values = Vec::with_capacity(record.len() * 16);
            for value in record {
                values.extend(match value {
                    PivotRecordValue::Shared(item) => elements.empty("x", &[("v", number(item))]),
                    PivotRecordValue::Own(value) => elements.value(value, false, self.is_1904),
                });
            }
            content.extend(elements.filled("r", &[], &values));
        }
        let count = [("count", number(records.len()))];
        let root = match old {
            Some(xml) => parse_root(xml, |name| name == b"extLst")?.map(|root| (xml, root)),
            None => None,
        };
        let Some((xml, root)) = root else {
            return Ok(content_of_new_records(elements, &count, &content));
        };
        if let Some(extensions) = root.child(b"extLst") {
            content.extend_from_slice(&xml[extensions.span.clone()]);
        }
        let mut part = xml[..root.span.start].to_vec();
        let tag = with_attributes(&xml[root.open.clone()], &count)?;
        part.extend(elements.closed(tag, "pivotCacheRecords", &content));
        Ok(part)
    }
}

fn content_of_new_records(
    elements: &Elements,
    count: &[(&str, Option<String>)],
    content: &[u8],
) -> Vec<u8> {
    let namespace = match elements.prefix.trim_end_matches(':') {
        "" => "xmlns".to_string(),
        prefix => format!("xmlns:{prefix}"),
    };
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main".to_string();
    let mut attributes = vec![(namespace.as_str(), Some(main))];
    attributes.extend(count.iter().cloned());
    let mut part = b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n".to_vec();
    part.extend(elements.filled("pivotCacheRecords", &attributes, content));
    part
}

/// Moves what the areas of formats, sorts, and charts say about fields and items to the places
/// that those have now.
struct AreaWriter<'a> {
    xml: &'a [u8],
    changes: &'a PivotChanges,
    edits: Vec<(Range<usize>, Vec<u8>)>,
}

impl AreaWriter<'_> {
    fn set(&mut self, node: &Node, name: &str, value: String) -> OmResult<()> {
        if node.attribute(name) != Some(value.as_str()) {
            let tag = with_attributes(&self.xml[node.open.clone()], &[(name, Some(value))])?;
            self.edits.push((node.open.clone(), tag));
        }
        Ok(())
    }

    /// Whether what an area is about is still there.
    fn area(&mut self, area: &Node) -> OmResult<bool> {
        let is_field = |field: &usize| field.to_string() != VALUES_REFERENCE;
        if let Some(field) = area.number::<usize>("field").filter(is_field) {
            let Some(field) = self.changes.field(field) else {
                return Ok(false);
            };
            self.set(area, "field", field.to_string())?;
        }
        for reference in listed(area, "references", "reference") {
            let of_values = reference.attribute("field") == Some(VALUES_REFERENCE);
            let known = reference.number::<usize>("field");
            let mut tag_changes = Vec::new();
            if let Some(known) = known.filter(|_| !of_values) {
                let Some(field) = self.changes.field(known) else {
                    return Ok(false);
                };
                tag_changes.push(("field", number(field)));
            }
            let (mut places, mut kept) = (0, 0);
            for place in reference.children.iter().filter(|child| child.is("x")) {
                places += 1;
                let Some(old) = place.number::<usize>("v") else {
                    kept += 1;
                    continue;
                };
                let new = if of_values {
                    self.changes.data_fields.get(old).copied().flatten()
                } else {
                    known.and_then(|field| self.changes.item(field, old))
                };
                match new {
                    Some(new) => {
                        kept += 1;
                        self.set(place, "v", new.to_string())?;
                    }
                    None => self.edits.push((place.span.clone(), Vec::new())),
                }
            }
            if places > 0 && kept == 0 {
                return Ok(false);
            }
            if kept != places {
                tag_changes.push(("count", number(kept)));
            }
            let tag = &self.xml[reference.open.clone()];
            let new = with_attributes(tag, &tag_changes)?;
            if !tag_changes.is_empty() && new != tag {
                self.edits.push((reference.open.clone(), new));
            }
        }
        Ok(true)
    }

    /// Whether the areas that belong to a format are still there. The edits of one that is gone
    /// are taken back, as it goes as a whole.
    fn owner(&mut self, node: &Node) -> OmResult<bool> {
        let before = self.edits.len();
        let mut areas = Vec::new();
        for child in &node.children {
            if child.is("pivotArea") {
                areas.push(child);
            } else if child.is("pivotAreas") {
                areas.extend(child.children.iter().filter(|area| area.is("pivotArea")));
            }
        }
        for area in areas {
            if !self.area(area)? {
                self.edits.truncate(before);
                self.edits.push((node.span.clone(), Vec::new()));
                return Ok(false);
            }
        }
        Ok(true)
    }

    /// The formats of a list that are still there.
    fn list(&mut self, list: &Node) -> OmResult<()> {
        let before = self.edits.len();
        let mut kept = 0;
        for format in &list.children {
            kept += usize::from(self.owner(format)?);
        }
        if kept == list.children.len() {
            return Ok(());
        }
        if kept == 0 {
            self.edits.truncate(before);
            self.edits.push((list.span.clone(), Vec::new()));
            return Ok(());
        }
        self.set(list, "count", kept.to_string())
    }
}

fn field_attributes(field: &PivotField) -> Attributes {
    let function = |wanted: PivotFunction| {
        let is_wanted = |own: &PivotSubtotal| *own == PivotSubtotal::Function(wanted);
        stated(field.subtotals.iter().any(is_wanted), false)
    };
    let axis = field.axis.map(|axis| match axis {
        PivotAxis::Row => "axisRow",
        PivotAxis::Column => "axisCol",
        PivotAxis::Page => "axisPage",
        PivotAxis::Values => "axisValues",
    });
    let sort = match field.sort {
        PivotSort::Manual => None,
        PivotSort::Ascending => Some("ascending"),
        PivotSort::Descending => Some("descending"),
    };
    let text = |text: &Option<String>| {
        let text = text.as_deref().map(encode_control_characters);
        text.map(|text| text.into_owned())
    };
    let mut attributes = vec![
        ("name", text(&field.name)),
        ("axis", axis.map(str::to_string)),
        ("dataField", stated(field.is_data_field, false)),
        ("subtotalCaption", text(&field.subtotal_caption)),
        ("compact", stated(field.is_compact, true)),
        ("outline", stated(field.is_outline, true)),
        ("subtotalTop", stated(field.subtotal_on_top, true)),
        ("showAll", stated(field.show_all, true)),
        ("insertBlankRow", stated(field.insert_blank_row, false)),
        ("insertPageBreak", stated(field.insert_page_break, false)),
        (
            "multipleItemSelectionAllowed",
            stated(field.multiple_items_selected, false),
        ),
        (
            "includeNewItemsInFilter",
            stated(field.includes_new_items, false),
        ),
        ("hideNewItems", stated(field.hides_new_items, false)),
        ("numFmtId", field.number_format_id.and_then(number)),
        ("sortType", sort.map(str::to_string)),
        ("defaultSubtotal", stated(!field.subtotals.is_empty(), true)),
    ];
    let functions = SUBTOTALS.iter();
    attributes.extend(functions.map(|(name, _, wanted)| (*name, function(*wanted))));
    attributes
}

fn item_attributes(item: &PivotItem) -> Attributes {
    let (kind, number) = match item.kind {
        PivotItemKind::Data(number) => (None, Some(number.to_string())),
        PivotItemKind::DefaultSubtotal => (Some("default"), None),
        PivotItemKind::Subtotal(function) => (Some(subtotal_name(function)), None),
        PivotItemKind::Other => (None, None),
    };
    let caption = item.caption.as_deref().map(encode_control_characters);
    vec![
        ("n", caption.map(|caption| caption.into_owned())),
        ("t", kind.map(str::to_string)),
        ("h", stated(item.is_hidden, false)),
        ("sd", stated(item.is_expanded, true)),
        ("f", stated(item.is_calculated, false)),
        ("m", stated(item.is_missing, false)),
        ("x", number),
    ]
}

fn subtotal_name(function: PivotFunction) -> &'static str {
    let found = SUBTOTALS.iter().find(|(_, _, own)| *own == function);
    found.map_or("default", |(_, name, _)| name)
}

fn page_attributes(page: &PivotPageField) -> Attributes {
    vec![
        ("fld", number(page.field)),
        ("item", page.item.and_then(number)),
    ]
}

fn data_field_attributes(data: &PivotDataField) -> Attributes {
    let function = FUNCTIONS.iter().find(|(_, own)| *own == data.function);
    let base_item = match data.base_item {
        PivotBaseItem::None => Some(NO_ITEM).filter(|_| data.base_field.is_none()),
        PivotBaseItem::Previous => Some(PREVIOUS_ITEM),
        PivotBaseItem::Next => Some(NEXT_ITEM),
        PivotBaseItem::Item(item) => u32::try_from(item).ok(),
    };
    let name = data.name.as_deref().map(encode_control_characters);
    vec![
        ("name", name.map(|name| name.into_owned())),
        ("fld", number(data.field)),
        (
            "subtotal",
            function
                .filter(|(_, function)| *function != PivotFunction::Sum)
                .map(|(name, _)| (*name).to_string()),
        ),
        ("baseField", data.base_field.and_then(number)),
        ("baseItem", base_item.and_then(number)),
        ("numFmtId", data.number_format_id.and_then(number)),
    ]
}

/// A pivot table while it is written, for changes of a table that was read from the part.
struct TableWriter<'t> {
    elements: Elements,
    xml: &'t [u8],
    root: &'t Node,
    old: &'t PivotTable,
    new: &'t PivotTable,
    changes: &'t PivotChanges,
}

impl<'t> TableWriter<'t> {
    /// The element that something had, with the attributes that changed, or a new one.
    fn patched(
        &self,
        name: &str,
        known: Option<(&Node, Attributes)>,
        new: Attributes,
    ) -> OmResult<Vec<u8>> {
        let Some((node, old)) = known else {
            return Ok(self.elements.empty(name, &new));
        };
        let changes = differences(old, new);
        with_attributes(&self.xml[node.open.clone()], &changes)
    }

    /// The elements of a list that there were.
    fn known(&self, list: &'t str, name: &'t str) -> Vec<&'t Node> {
        listed(self.root, list, name).collect()
    }

    fn items(&self, old_field: Option<(usize, &Node)>, field: &PivotField) -> OmResult<Vec<u8>> {
        let known = old_field.map(|(number, node)| {
            let nodes = listed(node, "items", "item").collect::<Vec<_>>();
            let old = &self.old.fields[number].items;
            let mut places = vec![None; field.items.len()];
            for (place, (node, item)) in nodes.into_iter().zip(old).enumerate() {
                if let Some(new) = self.changes.item(number, place)
                    && let Some(known) = places.get_mut(new)
                {
                    *known = Some((node, item_attributes(item)));
                }
            }
            places
        });
        let mut known = known.unwrap_or_default().into_iter();
        let items = field.items.iter().map(|item| {
            let known = known.next().flatten();
            self.patched("item", known, item_attributes(item))
        });
        let items = items.collect::<OmResult<Vec<_>>>()?;
        Ok(self.elements.list("items", &items))
    }

    fn field(&self, old: Option<(usize, &Node)>, field: &PivotField) -> OmResult<Vec<u8>> {
        let mut content = Vec::new();
        if !field.items.is_empty() {
            content.extend(self.items(old, field)?);
        }
        let known = old.map(|(number, node)| (node, field_attributes(&self.old.fields[number])));
        for child in old.iter().flat_map(|(_, node)| &node.children) {
            let is_gone = child.is("autoSortScope") && field.sort_by.is_none();
            if !child.is("items") && !is_gone {
                content.extend_from_slice(&self.xml[child.span.clone()]);
            }
        }
        let tag = self.patched("pivotField", known, field_attributes(field))?;
        Ok(self.elements.closed(tag, "pivotField", &content))
    }

    fn fields(&self) -> OmResult<Vec<u8>> {
        let nodes = self.known("pivotFields", "pivotField");
        let fields = self.new.fields.iter().zip(&self.changes.fields);
        let fields = fields.map(|(field, number)| {
            let old = number.and_then(|number| Some((number, *nodes.get(number)?)));
            self.field(old, field)
        });
        let fields = fields.collect::<OmResult<Vec<_>>>()?;
        Ok(self.elements.list("pivotFields", &fields))
    }

    fn axis(&self, name: &str, fields: &[i64]) -> Option<Vec<u8>> {
        let fields = fields.iter();
        let fields = fields.map(|field| self.elements.empty("field", &[("x", number(field))]));
        let fields = fields.collect::<Vec<_>>();
        (!fields.is_empty()).then(|| self.elements.list(name, &fields))
    }

    /// The rows or columns. Each states what is not as in the one before.
    fn lines(&self, name: &str, lines: &[PivotLine]) -> Vec<u8> {
        let elements = &self.elements;
        let mut before = &[][..];
        let lines = lines.iter().map(|line| {
            let kind = match line.kind {
                PivotLineKind::Data => None,
                PivotLineKind::Grand => Some("grand"),
                PivotLineKind::Blank => Some("blank"),
                PivotLineKind::DefaultSubtotal => Some("default"),
                PivotLineKind::Subtotal(function) => Some(subtotal_name(function)),
            };
            let same = before.iter().zip(&line.items);
            let same = same.take_while(|(left, right)| left == right).count();
            // A line has at least one item of its own.
            let same = match line.kind {
                PivotLineKind::Grand => 0,
                _ => same.min(line.items.len().saturating_sub(1)),
            };
            before = &line.items;
            let places = line.items[same..].iter().flat_map(|item| {
                let place = Some(item.to_string()).filter(|_| *item > 0);
                elements.empty("x", &[("v", place)])
            });
            let attributes = [
                ("t", kind.map(str::to_string)),
                ("r", Some(same.to_string()).filter(|_| same > 0)),
                (
                    "i",
                    Some(line.data_field.to_string()).filter(|_| line.data_field > 0),
                ),
            ];
            elements.filled("i", &attributes, &places.collect::<Vec<_>>())
        });
        elements.list(name, &lines.collect::<Vec<_>>())
    }

    /// The fields that filter the whole table, those that there were first.
    fn pages(&self) -> OmResult<Option<Vec<u8>>> {
        let nodes = self.known("pageFields", "pageField");
        let pages = self.new.page_fields.iter().map(|page| {
            let number = self.changes.fields.get(page.field).copied().flatten();
            let mut known = nodes.iter().zip(&self.old.page_fields);
            let known = known.find(|(_, old)| Some(old.field) == number);
            let known = known.map(|(node, old)| (*node, page_attributes(old)));
            let mut attributes = page_attributes(page);
            if known.is_none() {
                attributes.push(("hier", Some("-1".to_string())));
            }
            let children = known.iter().flat_map(|(node, _)| &node.children);
            let content = children.flat_map(|child| self.xml[child.span.clone()].to_vec());
            let content = content.collect::<Vec<_>>();
            let tag = self.patched("pageField", known, attributes)?;
            Ok(self.elements.closed(tag, "pageField", &content))
        });
        let pages = pages.collect::<OmResult<Vec<_>>>()?;
        Ok((!pages.is_empty()).then(|| self.elements.list("pageFields", &pages)))
    }

    fn data_fields(&self) -> OmResult<Option<Vec<u8>>> {
        let nodes = self.known("dataFields", "dataField");
        let fields = self.new.data_fields.iter().enumerate();
        let fields = fields.map(|(place, data)| {
            let mut places = self.changes.data_fields.iter();
            let old = places.position(|new| *new == Some(place));
            let known = old.and_then(|old| {
                let attributes = data_field_attributes(self.old.data_fields.get(old)?);
                Some((*nodes.get(old)?, attributes))
            });
            let children = known.iter().flat_map(|(node, _)| &node.children);
            let content = children.flat_map(|child| self.xml[child.span.clone()].to_vec());
            let content = content.collect::<Vec<_>>();
            let tag = self.patched("dataField", known, data_field_attributes(data))?;
            Ok(self.elements.closed(tag, "dataField", &content))
        });
        let fields = fields.collect::<OmResult<Vec<_>>>()?;
        Ok((!fields.is_empty()).then(|| self.elements.list("dataFields", &fields)))
    }

    /// The filters whose fields are still there.
    fn filters(&self) -> OmResult<Option<Vec<u8>>> {
        let nodes = self.known("filters", "filter");
        let mut filters = Vec::new();
        for node in nodes {
            let field = node
                .number("fld")
                .and_then(|field| self.changes.field(field));
            let data_field = node.number::<usize>("iMeasureFld");
            let data_field = data_field.map(|place| self.changes.data_fields.get(place).copied());
            let (Some(field), None | Some(Some(Some(_)))) = (field, data_field) else {
                continue;
            };
            let mut changes = vec![("fld", number(field))];
            if let Some(Some(Some(place))) = data_field {
                changes.push(("iMeasureFld", number(place)));
            }
            let member = node.number("mpFld");
            if let Some(member) = member.and_then(|member| self.changes.field(member)) {
                changes.push(("mpFld", number(member)));
            }
            let tag = with_attributes(&self.xml[node.open.clone()], &changes)?;
            let inside = node.open.end..node.span.end;
            filters.push([tag, self.xml[inside].to_vec()].concat());
        }
        Ok((!filters.is_empty()).then(|| self.elements.list("filters", &filters)))
    }

    fn location(&self) -> OmResult<Vec<u8>> {
        let attributes = |table: &PivotTable| {
            let place = &table.location;
            let count = |count: u32| Some(count.to_string()).filter(|_| count > 0);
            vec![
                ("ref", Some(rect_reference(&place.range))),
                ("firstHeaderRow", number(place.first_header_row)),
                ("firstDataRow", number(place.first_data_row)),
                ("firstDataCol", number(place.first_data_column)),
                ("rowPageCount", count(place.page_rows)),
                ("colPageCount", count(place.page_columns)),
            ]
        };
        let known = self.root.child("location");
        let known = known.map(|node| (node, attributes(self.old)));
        let tag = self.patched("location", known, attributes(self.new))?;
        Ok(self.elements.closed(tag, "location", b""))
    }

    fn written(&self) -> OmResult<Vec<u8>> {
        let new = self.new;
        let is_empty =
            new.row_fields.is_empty() && new.column_fields.is_empty() && new.data_fields.is_empty();
        let lines = |name, lines| (!is_empty).then(|| self.lines(name, lines));
        let children = [
            ("location", Some(self.location()?)),
            ("pivotFields", Some(self.fields()?)),
            ("rowFields", self.axis("rowFields", &new.row_fields)),
            ("rowItems", lines("rowItems", &new.row_lines)),
            ("colFields", self.axis("colFields", &new.column_fields)),
            ("colItems", lines("colItems", &new.column_lines)),
            ("pageFields", self.pages()?),
            ("dataFields", self.data_fields()?),
            ("filters", self.filters()?),
        ];
        let rank = |name: &str| TABLE_CHILDREN.iter().position(|child| *child == name);
        let mut edits = Vec::new();
        for (name, content) in children {
            if let Some(child) = self.root.child(name) {
                edits.push((child.span.clone(), content.unwrap_or_default()));
                continue;
            }
            let Some(content) = content else {
                continue;
            };
            let mut later = self.root.children.iter().filter(|child| {
                let own = std::str::from_utf8(&child.local_name).ok().and_then(rank);
                own > rank(name)
            });
            let place = match later.next() {
                Some(child) => child.span.start,
                None => match self.root.children.last() {
                    Some(last) => last.span.end,
                    None => return Err(OmError::invalid_state("a pivot table has no content")),
                },
            };
            edits.push((place..place, content));
        }
        Ok(replace_spans(self.xml, edits))
    }
}

impl LoadedXlsxWorkbook {
    fn part_bytes(&self, part_uri: &str) -> OmResult<Vec<u8>> {
        let part = self.package.part(part_uri);
        part.map(|part| part.bytes.clone()).ok_or_else(|| {
            OmError::invalid_state(format!("the part {part_uri} of a pivot table is missing"))
        })
    }

    /// Whether a slicer or a timeline belongs to a pivot table with a name.
    pub fn has_slicers_of(&self, name: &str) -> OmResult<bool> {
        let folders = ["/xl/slicercaches/", "/xl/timelinecaches/"];
        for part in self.package.parts() {
            let place = part.name.to_lowercase();
            if !place.ends_with(".xml") || !folders.iter().any(|folder| place.starts_with(folder)) {
                continue;
            }
            let root = parse_node(&part.bytes, None)?;
            let mut tables = listed(&root, "pivotTables", "pivotTable");
            let is_named = |table: &Node| {
                let own = table.attribute("name").unwrap_or_default();
                own.to_lowercase() == name.to_lowercase()
            };
            if tables.any(is_named) {
                return Ok(true);
            }
        }
        Ok(false)
    }

    /// Whether the workbook takes data from elsewhere.
    pub fn has_connections(&self) -> bool {
        self.package.contains("/xl/connections.xml")
    }

    /// Notes where the pivot tables of a worksheet are now, page fields included.
    pub fn know_pivot_table_ranges(&mut self, sheet_id: SheetId) -> OmResult<()> {
        let mut sheets = self.state.worksheets().iter();
        let sheet = sheets.find(|sheet| sheet.id == sheet_id);
        let Some(part_uri) = sheet.and_then(|sheet| sheet.part_uri.clone()) else {
            return Ok(());
        };
        let mut ranges = Vec::new();
        for part in self.pivot_table_parts(&part_uri)? {
            let table = self.read_pivot_table(&part, sheet_id)?;
            let range = self.current_pivot_range(&table);
            let (rows, columns) = (table.location.page_rows, table.location.page_columns);
            ranges.push(range_with_page_fields(range, rows, columns));
        }
        let worksheet = self.state.worksheet_data_for_sheet_mut(sheet_id)?;
        worksheet.structural_owners.pivot_table_ranges = ranges;
        Ok(())
    }

    /// Writes the fields and records of a pivot cache, and who made them when. `fields` has the
    /// number that each field had. Where the cache takes its data from stays as it is.
    pub fn write_pivot_cache(
        &mut self,
        cache: &PivotCache,
        fields: &[Option<usize>],
    ) -> OmResult<()> {
        let xml = self.part_bytes(&cache.part_uri)?;
        let root = parse_node(&xml, None)?;
        let writer = CacheWriter {
            elements: Elements::of(&xml),
            cache,
            is_1904: self.state.model().date1904,
        };
        let nodes = listed(&root, "cacheFields", "cacheField").collect::<Vec<_>>();
        let mut place = 0;
        let written = cache.fields.iter().zip(fields).map(|(field, number)| {
            let old = number.and_then(|number| nodes.get(number));
            let own = field.is_in_records.then_some(place);
            place += usize::from(field.is_in_records);
            writer.field(field, own, old.map(|node| (xml.as_slice(), *node)))
        });
        let written = written.collect::<OmResult<Vec<_>>>()?;
        let list = root
            .child("cacheFields")
            .ok_or_else(|| OmError::invalid_state("a pivot cache has no fields"))?;
        let mut edits = vec![(
            list.span.clone(),
            writer.elements.list("cacheFields", &written),
        )];
        let user = cache.refreshed_by.as_deref().map(encode_control_characters);
        let date = cache.refreshed_date.map(CellValue::number_lexical);
        let mut attributes = vec![
            ("invalid", None),
            ("refreshedDateIso", None),
            ("refreshedBy", user.map(|user| user.into_owned())),
            ("refreshedDate", date),
            ("recordCount", cache.record_count.and_then(number)),
        ];
        let mut tag = xml[root.open.clone()].to_vec();
        if let Some(part_uri) = &cache.records_part_uri {
            let records = writer.records(Some(&self.part_bytes(part_uri)?))?;
            self.package.replace_part_bytes(part_uri, records)?;
        } else if cache.save_data {
            let records = writer.records(None)?;
            let stem = "/xl/pivotCache/pivotCacheRecords";
            let part_uri = unused_part_uri(&self.package, stem, "xml");
            add_part(&mut self.package, &part_uri, RECORDS_CONTENT_TYPE, records)?;
            let mut relationships = PartRelationships::of(&self.package, &cache.part_uri)?;
            let id = relationships.add_part(RECORDS_RELATIONSHIP, &part_uri);
            relationships.save(&mut self.package)?;
            tag = with_relationship(&tag, &id)?;
        } else {
            // Without their records the values cannot be stated.
            attributes.retain(|(name, _)| *name != "recordCount");
        }
        edits.push((root.open.clone(), with_attributes(&tag, &attributes)?));
        let xml = replace_spans(&xml, edits);
        self.package.replace_part_bytes(&cache.part_uri, xml)?;
        self.know_pivot_parts()
    }

    /// Writes a pivot table that changed since it was read from its part. Its place is the one
    /// that it has now.
    pub fn write_pivot_table(
        &mut self,
        table: &PivotTable,
        changes: &PivotChanges,
    ) -> OmResult<()> {
        let part_uri = table.part_uri.as_str();
        let old = self.read_pivot_table(part_uri, table.sheet_id)?;
        let xml = self.part_bytes(part_uri)?;
        let root = parse_node(&xml, None)?;
        let mut areas = AreaWriter {
            xml: &xml,
            changes,
            edits: Vec::new(),
        };
        for list in ["formats", "conditionalFormats", "chartFormats"] {
            if let Some(list) = root.child(list) {
                areas.list(list)?;
            }
        }
        for field in listed(&root, "pivotFields", "pivotField") {
            if let Some(scope) = field.child("autoSortScope") {
                areas.owner(scope)?;
            }
        }
        let xml = replace_spans(&xml, areas.edits);
        let root = parse_node(&xml, None)?;
        let writer = TableWriter {
            elements: Elements::of(&xml),
            xml: &xml,
            root: &root,
            old: &old,
            new: table,
            changes,
        };
        let xml = writer.written()?;
        self.package.replace_part_bytes(part_uri, xml)?;
        // What the part says now is not to follow the changes that were made before.
        let changes = self.state.reference_changes.len();
        self.state.later_parts.insert(part_uri.to_string(), changes);
        self.know_pivot_parts()
    }
}

/// A root element that names a relationship.
fn with_relationship(tag: &[u8], id: &str) -> OmResult<Vec<u8>> {
    let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let text = String::from_utf8_lossy(tag);
    let declared = text.split_ascii_whitespace().find_map(|attribute| {
        let (name, value) = attribute.split_once('=')?;
        let value = value.trim_end_matches(['/', '>']).trim_matches(['"', '\'']);
        name.strip_prefix("xmlns:")
            .filter(|_| value == relationships)
    });
    match declared {
        Some(prefix) => with_attributes(
            tag,
            &[(format!("{prefix}:id").as_str(), Some(id.to_string()))],
        ),
        None => with_attributes(
            tag,
            &[
                ("xmlns:r", Some(relationships.to_string())),
                ("r:id", Some(id.to_string())),
            ],
        ),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_are_those_of_caches() {
        let texts = [
            (0.6875, "1899-12-30T16:30:00"),
            (1.0, "1899-12-31T00:00:00"),
            (61.0, "1900-03-01T00:00:00"),
            (44_189.0, "2020-12-24T00:00:00"),
        ];
        for (serial, text) in texts {
            assert_eq!(date_lexical(serial, false), text);
        }
        assert_eq!(date_lexical(0.0, true), "1904-01-01T00:00:00");
    }

    fn stated_attributes(values: &[PivotValue]) -> String {
        let mut contents = Contents::default();
        for value in values {
            contents.add(value);
        }
        let attributes = contents.attributes(None, false).into_iter();
        let attributes = attributes.filter_map(|(name, value)| Some((name, value?)));
        let attributes = attributes.map(|(name, value)| format!("{name}={value}"));
        attributes.collect::<Vec<_>>().join(" ")
    }

    #[test]
    fn items_state_what_kinds_of_values_there_are() {
        use PivotValue::{Date, Missing, Number, Text};
        let text = Text("a".to_string());
        let cases = [
            (vec![text.clone()], ""),
            (vec![text.clone(), Missing], "containsBlank=1"),
            (
                vec![Number(1.0), Number(2.0)],
                "containsSemiMixedTypes=0 containsString=0 containsNumber=1 containsInteger=1 \
                 minValue=1 maxValue=2",
            ),
            (
                vec![Number(1.5), text.clone()],
                "containsMixedTypes=1 containsNumber=1 minValue=1.5 maxValue=1.5",
            ),
            (
                vec![Missing],
                "containsNonDate=0 containsString=0 containsBlank=1",
            ),
            (
                vec![Date(44_189.0), Missing],
                "containsNonDate=0 containsDate=1 containsString=0 containsBlank=1 \
                 minDate=2020-12-24T00:00:00 maxDate=2020-12-25T00:00:00",
            ),
            (
                vec![Date(44_189.5)],
                "containsSemiMixedTypes=0 containsNonDate=0 containsDate=1 containsString=0 \
                 minDate=2020-12-24T12:00:00 maxDate=2020-12-24T12:00:00",
            ),
        ];
        for (values, expected) in cases {
            assert_eq!(stated_attributes(&values), expected, "{values:?}");
        }
    }
}
