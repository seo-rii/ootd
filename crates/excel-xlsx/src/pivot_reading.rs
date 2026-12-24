//! Reading pivot tables and their caches from their parts.

use super::package_parts::PartRelationships;
use super::pivot_caches::{caches_of, is_cache, is_pivot_table};
use super::reference_shift::Changes;
use super::xml_tree::{Node, parse_node};
use super::{
    LoadedXlsxWorkbook, discover_workbook_main_document, parse_bounded_a1_rect, xml_error,
    xml_local_name,
};
use excel_model::{
    PivotAxis, PivotBaseItem, PivotCache, PivotCacheField, PivotDataField, PivotField,
    PivotFieldGroup, PivotFilter, PivotFunction, PivotGroupUnit, PivotGrouping, PivotItem,
    PivotItemKind, PivotLine, PivotLineKind, PivotLocation, PivotOptions, PivotPageField,
    PivotRecordValue, PivotShowAs, PivotSort, PivotSource, PivotStyle, PivotSubtotal, PivotTable,
    PivotTop, PivotTopKind, PivotValue,
};
use office_common::{
    CellError, CellValue, ExcelDateSystem, IsoDateTime, IsoDateTimeOffsetPolicy, OmError, OmResult,
    Rect, SheetId,
};
use office_opc::OpcPackage;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

/// The number of a field that stands for the values.
pub(super) const VALUES_REFERENCE: &str = "4294967294";
pub(super) const PREVIOUS_ITEM: u32 = 1_048_828;
pub(super) const NEXT_ITEM: u32 = 1_048_829;
/// The number that stands for no item.
pub(super) const NO_ITEM: u32 = 1_048_832;

pub(super) const SUBTOTALS: [(&str, &str, PivotFunction); 11] = [
    ("sumSubtotal", "sum", PivotFunction::Sum),
    ("countASubtotal", "countA", PivotFunction::Count),
    ("avgSubtotal", "avg", PivotFunction::Average),
    ("maxSubtotal", "max", PivotFunction::Max),
    ("minSubtotal", "min", PivotFunction::Min),
    ("productSubtotal", "product", PivotFunction::Product),
    ("countSubtotal", "count", PivotFunction::CountNumbers),
    ("stdDevSubtotal", "stdDev", PivotFunction::StdDev),
    ("stdDevPSubtotal", "stdDevP", PivotFunction::StdDevP),
    ("varSubtotal", "var", PivotFunction::Var),
    ("varPSubtotal", "varP", PivotFunction::VarP),
];

/// The names of the functions of values, which differ from those of subtotals for counts.
pub(super) const FUNCTIONS: [(&str, PivotFunction); 11] = [
    ("sum", PivotFunction::Sum),
    ("count", PivotFunction::Count),
    ("average", PivotFunction::Average),
    ("max", PivotFunction::Max),
    ("min", PivotFunction::Min),
    ("product", PivotFunction::Product),
    ("countNums", PivotFunction::CountNumbers),
    ("stdDev", PivotFunction::StdDev),
    ("stdDevp", PivotFunction::StdDevP),
    ("var", PivotFunction::Var),
    ("varp", PivotFunction::VarP),
];

pub(super) const SHOWN_AS: [(&str, PivotShowAs); 15] = [
    ("normal", PivotShowAs::Normal),
    ("difference", PivotShowAs::Difference),
    ("percent", PivotShowAs::Percent),
    ("percentDiff", PivotShowAs::PercentDifference),
    ("runTotal", PivotShowAs::RunningTotal),
    ("percentOfRow", PivotShowAs::PercentOfRow),
    ("percentOfCol", PivotShowAs::PercentOfColumn),
    ("percentOfTotal", PivotShowAs::PercentOfTotal),
    ("index", PivotShowAs::Index),
    ("percentOfParentRow", PivotShowAs::PercentOfParentRow),
    ("percentOfParentCol", PivotShowAs::PercentOfParentColumn),
    ("percentOfParent", PivotShowAs::PercentOfParent),
    ("percentOfRunningTotal", PivotShowAs::PercentOfRunningTotal),
    ("rankAscending", PivotShowAs::RankAscending),
    ("rankDescending", PivotShowAs::RankDescending),
];

pub(super) const UNITS: [(&str, PivotGroupUnit); 8] = [
    ("range", PivotGroupUnit::Number),
    ("seconds", PivotGroupUnit::Seconds),
    ("minutes", PivotGroupUnit::Minutes),
    ("hours", PivotGroupUnit::Hours),
    ("days", PivotGroupUnit::Days),
    ("months", PivotGroupUnit::Months),
    ("quarters", PivotGroupUnit::Quarters),
    ("years", PivotGroupUnit::Years),
];

fn named<T: Copy>(names: &[(&str, T)], name: &str) -> Option<T> {
    let found = names.iter().find(|(found, _)| *found == name);
    found.map(|(_, value)| *value)
}

fn owned(node: &Node, name: &str) -> Option<String> {
    let text = node.attribute(name)?;
    Some(office_common::decode_spreadsheet_text(text).into_owned())
}

/// The elements with this name in a list element.
pub(super) fn listed<'n>(
    node: &'n Node,
    list: &str,
    name: &'n str,
) -> impl Iterator<Item = &'n Node> {
    let children = node.child(list).map(|list| list.children.as_slice());
    let children = children.unwrap_or_default().iter();
    children.filter(move |child| child.is(name))
}

/// The attribute of an element, if it has it, decoded.
fn attribute(element: &BytesStart<'_>, name: &str) -> OmResult<Option<String>> {
    let found = element.try_get_attribute(name).map_err(xml_error)?;
    let value = found.map(|found| found.unescape_value());
    let value = value.transpose().map_err(xml_error)?;
    Ok(value.map(|value| value.into_owned()))
}

/// The day that Excel has after the 28th of February 1900, which the calendar does not have.
const NO_LEAP_DAY: f64 = 60.0;

/// The number of a date in a cache. Those before March 1900 are a day earlier there than cells
/// show them.
fn date(lexical: &str, dates: ExcelDateSystem) -> Option<f64> {
    let date = IsoDateTime::parse(lexical).ok()?;
    let policy = IsoDateTimeOffsetPolicy::PreserveWallClock;
    let serial = date.to_excel_serial(dates, policy);
    let is_early = dates == ExcelDateSystem::Date1900 && serial < NO_LEAP_DAY;
    Some(if is_early { serial + 1.0 } else { serial })
}

/// The value that an element of a cache has.
fn value(name: &[u8], lexical: Option<&str>, dates: ExcelDateSystem) -> Option<PivotValue> {
    let lexical = lexical.unwrap_or_default();
    Some(match name {
        b"m" => PivotValue::Missing,
        b"n" => PivotValue::Number(CellValue::parse_number_lexical(lexical).ok()?),
        b"s" => PivotValue::Text(office_common::decode_spreadsheet_text(lexical).into_owned()),
        b"b" => PivotValue::Bool(CellValue::parse_boolean_lexical(lexical)?),
        b"e" => PivotValue::Error(CellError::from_lexical(lexical)),
        b"d" => match date(lexical, dates) {
            Some(serial) => PivotValue::Date(serial),
            None => PivotValue::Text(lexical.to_string()),
        },
        _ => return None,
    })
}

fn values(list: &Node, dates: ExcelDateSystem) -> Vec<PivotValue> {
    let values = list.children.iter();
    values
        .filter_map(|item| value(&item.local_name, item.attribute("v"), dates))
        .collect()
}

fn group(node: &Node, dates: ExcelDateSystem) -> PivotFieldGroup {
    let steps = node.child("rangePr").map(|steps| {
        let of_date = |name: &str| date(steps.attribute(name)?, dates);
        let unit = steps.attribute("groupBy").unwrap_or("range");
        let is_date = steps.attribute("startDate").is_some() || unit != "range";
        let end = |number: &str, day: &str| of_date(day).or_else(|| steps.number(number));
        PivotGrouping::Steps {
            unit: named(&UNITS, unit).unwrap_or(PivotGroupUnit::Number),
            automatic_start: steps.flag("autoStart", true),
            automatic_end: steps.flag("autoEnd", true),
            start: end("startNum", "startDate").unwrap_or(0.0),
            end: end("endNum", "endDate").unwrap_or(0.0),
            interval: steps.number("groupInterval").unwrap_or(1.0),
            is_date,
        }
    });
    let by_hand = node.child("discretePr").map(|list| {
        let places = list.children.iter();
        PivotGrouping::ByHand(places.filter_map(|place| place.number("v")).collect())
    });
    let items = node.child("groupItems");
    PivotFieldGroup {
        parent: node.number("par"),
        base: node.number("base"),
        grouping: steps.or(by_hand),
        items: items.map(|items| values(items, dates)).unwrap_or_default(),
    }
}

fn cache_field(node: &Node, dates: ExcelDateSystem) -> PivotCacheField {
    let shared = node.child("sharedItems");
    let items = shared.map(|list| list.children.as_slice());
    let items = items.unwrap_or_default().iter().enumerate();
    let unused_items = items.filter(|(_, item)| item.flag("u", false));
    PivotCacheField {
        name: owned(node, "name").unwrap_or_default(),
        caption: owned(node, "caption"),
        number_format_id: node.number("numFmtId"),
        shared_items: shared.map(|list| values(list, dates)).unwrap_or_default(),
        unused_items: unused_items.map(|(number, _)| number).collect(),
        is_in_records: node.flag("databaseField", true),
        formula: owned(node, "formula"),
        group: node.child("fieldGroup").map(|node| group(node, dates)),
    }
}

/// Where a `cacheSource` element takes the data from.
pub(crate) fn source(node: &Node) -> PivotSource {
    match node.attribute("type").unwrap_or_default() {
        "worksheet" => {
            let Some(place) = node.child("worksheetSource") else {
                return PivotSource::Unknown;
            };
            if place.relationship().is_some() {
                return PivotSource::OtherWorkbook;
            }
            let sheet = owned(place, "sheet");
            match (owned(place, "name"), sheet, owned(place, "ref")) {
                (Some(name), sheet, _) => PivotSource::Name { name, sheet },
                (None, Some(sheet), Some(reference)) => PivotSource::Cells { sheet, reference },
                _ => PivotSource::Unknown,
            }
        }
        "external" => PivotSource::External,
        "consolidation" => PivotSource::Consolidation,
        "scenario" => PivotSource::Scenario,
        _ => PivotSource::Unknown,
    }
}

fn records(xml: &[u8], dates: ExcelDateSystem) -> OmResult<Vec<Vec<PivotRecordValue>>> {
    let mut reader = Reader::from_reader(xml);
    let mut records = Vec::new();
    let mut record = None::<Vec<PivotRecordValue>>;
    // How deep the reader is in a value, whose own content does not matter.
    let mut inside = 0_usize;
    loop {
        let event = reader.read_event().map_err(xml_error)?;
        let is_start = matches!(event, Event::Start(_));
        match event {
            Event::Start(element) | Event::Empty(element) => {
                let name = element.name();
                let name = xml_local_name(name.as_ref());
                match &mut record {
                    None if name == b"r" => {
                        if is_start {
                            record = Some(Vec::new());
                        } else {
                            records.push(Vec::new());
                        }
                    }
                    None => {}
                    Some(record) if inside == 0 => {
                        let lexical = attribute(&element, "v")?;
                        if name == b"x" {
                            let number = lexical.and_then(|number| number.trim().parse().ok());
                            record.push(PivotRecordValue::Shared(number.ok_or_else(|| {
                                OmError::parse("a pivot record names no shared item")
                            })?));
                        } else if let Some(value) = value(name, lexical.as_deref(), dates) {
                            record.push(PivotRecordValue::Own(value));
                        }
                        inside += usize::from(is_start);
                    }
                    Some(_) => inside += usize::from(is_start),
                }
            }
            Event::End(_) if inside > 0 => inside -= 1,
            Event::End(_) => records.extend(record.take()),
            Event::Eof => return Ok(records),
            _ => {}
        }
    }
}

fn axis(name: &str) -> Option<PivotAxis> {
    Some(match name {
        "axisRow" => PivotAxis::Row,
        "axisCol" => PivotAxis::Column,
        "axisPage" => PivotAxis::Page,
        "axisValues" => PivotAxis::Values,
        _ => return None,
    })
}

fn item(node: &Node) -> PivotItem {
    let kind = match node.attribute("t").unwrap_or("data") {
        "data" => node.number("x").map(PivotItemKind::Data),
        "default" => Some(PivotItemKind::DefaultSubtotal),
        name => {
            let function = SUBTOTALS.iter().find(|(_, found, _)| *found == name);
            function.map(|(_, _, function)| PivotItemKind::Subtotal(*function))
        }
    };
    PivotItem {
        kind: kind.unwrap_or(PivotItemKind::Other),
        is_hidden: node.flag("h", false),
        is_expanded: node.flag("sd", true),
        is_missing: node.flag("m", false),
        is_calculated: node.flag("f", false),
        caption: owned(node, "n"),
    }
}

/// Whether an extension of the element has the attribute set.
fn extension_flag(node: &Node, name: &str) -> bool {
    let extensions = node.child("extLst").map(|list| list.children.as_slice());
    let extensions = extensions.unwrap_or_default().iter();
    extensions
        .flat_map(|extension| &extension.children)
        .any(|content| content.flag(name, false))
}

/// The data field that a field is sorted by, and the fields and items that its values are taken at.
pub(super) fn sort_scope(field: &Node) -> (Option<usize>, Vec<(i64, usize)>) {
    let area = field
        .child("autoSortScope")
        .and_then(|scope| scope.child("pivotArea"));
    let Some(area) = area else {
        return (None, Vec::new());
    };
    let references = listed(area, "references", "reference").collect::<Vec<_>>();
    let of_values = |reference: &&&Node| reference.attribute("field") == Some(VALUES_REFERENCE);
    let sort_by = references.iter().find(of_values).and_then(|reference| {
        let mut items = reference.children.iter().filter(|child| child.is("x"));
        items.next()?.number("v")
    });
    let others = references.iter().filter(|found| !of_values(found));
    let sort_at = others.flat_map(|found| {
        let field = found.number("field");
        let items = found.children.iter().filter(|child| child.is("x"));
        items.filter_map(move |item| Some((field?, item.number("v")?)))
    });
    (Some(sort_by.unwrap_or(0)), sort_at.collect())
}

fn field(node: &Node) -> PivotField {
    let mut subtotals = Vec::new();
    if node.flag("defaultSubtotal", true) {
        subtotals.push(PivotSubtotal::Default);
    }
    // Functions take the place of the automatic subtotal, whose attribute stays as it is.
    let functions = SUBTOTALS.iter().filter(|(name, ..)| node.flag(name, false));
    let functions = functions.map(|(.., function)| PivotSubtotal::Function(*function));
    let functions = functions.collect::<Vec<_>>();
    if !functions.is_empty() {
        subtotals = functions;
    }
    let (sort_by, sort_at) = sort_scope(node);
    PivotField {
        name: owned(node, "name"),
        axis: node.attribute("axis").and_then(axis),
        is_data_field: node.flag("dataField", false),
        items: listed(node, "items", "item").map(item).collect(),
        sort: match node.attribute("sortType") {
            Some("ascending") => PivotSort::Ascending,
            Some("descending") => PivotSort::Descending,
            _ => PivotSort::Manual,
        },
        sort_by,
        sort_at,
        subtotals,
        subtotal_caption: owned(node, "subtotalCaption"),
        is_compact: node.flag("compact", true),
        is_outline: node.flag("outline", true),
        subtotal_on_top: node.flag("subtotalTop", true),
        show_all: node.flag("showAll", true),
        insert_blank_row: node.flag("insertBlankRow", false),
        insert_page_break: node.flag("insertPageBreak", false),
        multiple_items_selected: node.flag("multipleItemSelectionAllowed", false),
        includes_new_items: node.flag("includeNewItemsInFilter", false),
        hides_new_items: node.flag("hideNewItems", false),
        number_format_id: node.number("numFmtId"),
        repeats_items: extension_flag(node, "fillDownLabels"),
        automatic_show: node.flag("autoShow", false).then(|| PivotTop {
            kind: PivotTopKind::Items,
            amount: node.number("itemPageCount").unwrap_or(10.0),
            is_highest: node.flag("topAutoShow", true),
            data_field: node.number("rankBy").unwrap_or(0),
        }),
    }
}

fn data_field(node: &Node) -> PivotDataField {
    let extensions = node.child("extLst").map(|list| list.children.as_slice());
    let shown = extensions.unwrap_or_default().iter().find_map(|extension| {
        let mut content = extension.children.iter();
        content.find_map(|content| content.attribute("pivotShowAs"))
    });
    let shown = shown.or_else(|| node.attribute("showDataAs"));
    PivotDataField {
        field: node.number("fld").unwrap_or(0),
        name: owned(node, "name"),
        function: node
            .attribute("subtotal")
            .and_then(|name| named(&FUNCTIONS, name))
            .unwrap_or_default(),
        show_as: shown
            .and_then(|name| named(&SHOWN_AS, name))
            .unwrap_or_default(),
        base_field: node.number("baseField"),
        base_item: match node.number("baseItem") {
            None | Some(NO_ITEM) => PivotBaseItem::None,
            Some(PREVIOUS_ITEM) => PivotBaseItem::Previous,
            Some(NEXT_ITEM) => PivotBaseItem::Next,
            Some(item) => PivotBaseItem::Item(usize::try_from(item).unwrap_or(usize::MAX)),
        },
        number_format_id: node.number("numFmtId"),
    }
}

/// The rows or columns of a pivot table. Each states what is not as in the one before.
fn lines(node: &Node, list: &str) -> Vec<PivotLine> {
    let mut lines = Vec::<PivotLine>::new();
    for line in listed(node, list, "i") {
        let kind = match line.attribute("t").unwrap_or("data") {
            "data" => PivotLineKind::Data,
            "grand" => PivotLineKind::Grand,
            "blank" => PivotLineKind::Blank,
            "default" => PivotLineKind::DefaultSubtotal,
            name => {
                let function = SUBTOTALS.iter().find(|(_, found, _)| *found == name);
                function.map_or(PivotLineKind::Data, |(_, _, function)| {
                    PivotLineKind::Subtotal(*function)
                })
            }
        };
        let repeated = line.number::<usize>("r").unwrap_or(0);
        let before = lines.last().map(|line| line.items.as_slice());
        let before = before.unwrap_or_default();
        let mut items = before[..repeated.min(before.len())].to_vec();
        let own = line.children.iter().filter(|child| child.is("x"));
        items.extend(own.map(|item| item.number::<usize>("v").unwrap_or(0)));
        // Some files do not number the totals of several data fields, which follow each other.
        let next = || {
            let is_total = !matches!(kind, PivotLineKind::Data | PivotLineKind::Blank);
            let before = lines
                .last()
                .filter(|before| is_total && before.kind == kind);
            let before = before.filter(|before| before.items == items);
            before.map_or(0, |before| before.data_field + 1)
        };
        let data_field = line.number("i").unwrap_or_else(next);
        lines.push(PivotLine {
            kind,
            data_field,
            items,
        });
    }
    lines
}

fn filter(node: &Node) -> PivotFilter {
    let columns = node.child("autoFilter").map(|filter| &filter.children);
    let columns = columns.into_iter().flatten().collect::<Vec<_>>();
    let data_field = node.number("iMeasureFld");
    let name = node.attribute("type").unwrap_or_default();
    let kind = match name {
        "count" => Some(PivotTopKind::Items),
        "percent" => Some(PivotTopKind::Percent),
        "sum" => Some(PivotTopKind::Sum),
        _ => None,
    };
    let top = kind.and_then(|kind| {
        let top = columns.iter().find_map(|column| column.child("top10"))?;
        Some(PivotTop {
            kind,
            amount: top.number("val")?,
            is_highest: top.flag("top", true),
            data_field: data_field.unwrap_or(0),
        })
    });
    let comparisons = columns
        .iter()
        .flat_map(|column| listed(column, "customFilters", "customFilter"));
    let values = columns
        .iter()
        .flat_map(|column| listed(column, "filters", "filter"));
    let conditions = comparisons.chain(values).map(|condition| {
        let operator = condition.attribute("operator").unwrap_or("equal");
        let value = condition.attribute("val").unwrap_or_default();
        (operator.to_string(), value.to_string())
    });
    PivotFilter {
        id: node.number("id").unwrap_or(0),
        name: owned(node, "name"),
        description: owned(node, "description"),
        field: node.number("fld").unwrap_or(0),
        kind: name.to_string(),
        data_field,
        top,
        conditions: conditions.collect(),
        texts: [owned(node, "stringValue1"), owned(node, "stringValue2")],
        has_whole_days: listed(node, "extLst", "ext")
            .filter_map(|ext| ext.child("pivotFilter"))
            .any(|filter| filter.flag("useWholeDay", false)),
    }
}

fn options(root: &Node) -> PivotOptions {
    PivotOptions {
        data_on_rows: root.flag("dataOnRows", false),
        data_caption: owned(root, "dataCaption"),
        row_header_caption: owned(root, "rowHeaderCaption"),
        column_header_caption: owned(root, "colHeaderCaption"),
        grand_total_caption: owned(root, "grandTotalCaption"),
        error_caption: owned(root, "errorCaption"),
        missing_caption: owned(root, "missingCaption"),
        show_error: root.flag("showError", false),
        show_missing: root.flag("showMissing", true),
        show_headers: root.flag("showHeaders", true),
        has_total_row: root.flag("rowGrandTotals", true),
        has_total_column: root.flag("colGrandTotals", true),
        merge_items: root.flag("mergeItem", false),
        page_over_then_down: root.flag("pageOverThenDown", false),
        page_wrap: root.number("pageWrap").unwrap_or(0),
        subtotal_hidden_items: root.flag("subtotalHiddenItems", false),
        show_empty_rows: root.flag("showEmptyRow", false),
        show_empty_columns: root.flag("showEmptyCol", false),
        compact: root.flag("compact", true),
        outline: root.flag("outline", false),
        compact_data: root.flag("compactData", true),
        outline_data: root.flag("outlineData", false),
        grid_drop_zones: root.flag("gridDropZones", false),
        hides_values_row: extension_flag(root, "hideValuesRow"),
        preserve_formatting: root.flag("preserveFormatting", true),
        adjusts_columns: root.flag("useAutoFormatting", false),
        indent: root.number("indent").unwrap_or(1),
        multiple_field_filters: root.flag("multipleFieldFilters", true),
        custom_list_sort: root.flag("customListSort", true),
        field_list_ascending: root.flag("fieldListSortAscending", false),
        enable_drill: root.flag("enableDrill", true),
        created_version: root.number("createdVersion").unwrap_or(0),
        updated_version: root.number("updatedVersion").unwrap_or(0),
    }
}

fn location(root: &Node, part_uri: &str) -> OmResult<PivotLocation> {
    let place = root.child("location");
    let reference = place.and_then(|place| place.attribute("ref"));
    let (Some(place), Some(reference)) = (place, reference) else {
        return Err(OmError::parse(format!(
            "the pivot table {part_uri} has no location"
        )));
    };
    Ok(PivotLocation {
        range: parse_bounded_a1_rect(reference, part_uri, "location")?,
        first_header_row: place.number("firstHeaderRow").unwrap_or(0),
        first_data_row: place.number("firstDataRow").unwrap_or(0),
        first_data_column: place.number("firstDataCol").unwrap_or(0),
        page_rows: place.number("rowPageCount").unwrap_or(0),
        page_columns: place.number("colPageCount").unwrap_or(0),
    })
}

fn read_pivot_table(
    package: &OpcPackage,
    part_uri: &str,
    sheet_id: SheetId,
) -> OmResult<PivotTable> {
    let part = package.part(part_uri).ok_or_else(|| {
        OmError::invalid_state(format!("the part {part_uri} of a pivot table is missing"))
    })?;
    let root = parse_node(&part.bytes, None)?;
    if !root.is("pivotTableDefinition") {
        return Err(OmError::parse(format!("{part_uri} has no pivot table")));
    }
    let axis_fields = |list: &str| {
        let fields = listed(&root, list, "field");
        fields.filter_map(|field| field.number("x")).collect()
    };
    let page_field = |node: &Node| PivotPageField {
        field: node.number("fld").unwrap_or(0),
        item: node.number("item"),
        name: owned(node, "name"),
        caption: owned(node, "cap"),
    };
    let style = root.child("pivotTableStyleInfo");
    let shows = |name: &str| style.is_some_and(|style| style.flag(name, false));
    Ok(PivotTable {
        part_uri: part.name.clone(),
        sheet_id,
        name: owned(&root, "name").unwrap_or_default(),
        cache_id: root.number("cacheId"),
        cache_part_uri: caches_of(package, part_uri)?.into_iter().next(),
        location: location(&root, part_uri)?,
        options: options(&root),
        fields: listed(&root, "pivotFields", "pivotField")
            .map(field)
            .collect(),
        row_fields: axis_fields("rowFields"),
        column_fields: axis_fields("colFields"),
        page_fields: listed(&root, "pageFields", "pageField")
            .map(page_field)
            .collect(),
        data_fields: listed(&root, "dataFields", "dataField")
            .map(data_field)
            .collect(),
        row_lines: lines(&root, "rowItems"),
        column_lines: lines(&root, "colItems"),
        filters: listed(&root, "filters", "filter").map(filter).collect(),
        style: PivotStyle {
            name: style.and_then(|style| owned(style, "name")),
            shows_row_headers: shows("showRowHeaders"),
            shows_column_headers: shows("showColHeaders"),
            shows_row_stripes: shows("showRowStripes"),
            shows_column_stripes: shows("showColStripes"),
            shows_last_column: shows("showLastColumn"),
        },
        slicers: Vec::new(),
        timelines: Vec::new(),
    })
}

fn read_pivot_cache(
    package: &OpcPackage,
    part_uri: &str,
    dates: ExcelDateSystem,
    with_records: bool,
) -> OmResult<PivotCache> {
    let part = package.part(part_uri).ok_or_else(|| {
        OmError::invalid_state(format!("the part {part_uri} of a pivot cache is missing"))
    })?;
    let root = parse_node(&part.bytes, None)?;
    if !root.is("pivotCacheDefinition") {
        return Err(OmError::parse(format!("{part_uri} has no pivot cache")));
    }
    let entries = PartRelationships::of(package, part_uri)?.entries()?;
    let mut entries = entries.iter();
    let of_records = entries.find(|entry| entry.relationship_type.ends_with("/pivotCacheRecords"));
    let records_part = of_records.and_then(|entry| package.part(&entry.target));
    let refreshed_date = root.number("refreshedDate");
    let record_count = root.number::<u32>("recordCount");
    let records = records_part
        .filter(|_| with_records)
        .map(|part| records(&part.bytes, dates))
        .transpose()?;
    Ok(PivotCache {
        part_uri: part.name.clone(),
        records_part_uri: records_part.map(|part| part.name.clone()),
        cache_id: None,
        source: root
            .child("cacheSource")
            .map_or(PivotSource::Unknown, source),
        fields: listed(&root, "cacheFields", "cacheField")
            .map(|field| cache_field(field, dates))
            .collect(),
        // Some programs write a part without the records that the cache had.
        records: records.filter(|records| !records.is_empty() || record_count.unwrap_or(0) == 0),
        refreshed_by: owned(&root, "refreshedBy"),
        refreshed_date: refreshed_date.or_else(|| date(root.attribute("refreshedDateIso")?, dates)),
        refresh_on_load: root.flag("refreshOnLoad", false),
        enable_refresh: root.flag("enableRefresh", true),
        save_data: root.flag("saveData", true),
        record_count,
        missing_items_limit: root.number("missingItemsLimit"),
        created_version: root.number("createdVersion").unwrap_or(0),
        has_calculated_items: root
            .child("calculatedItems")
            .is_some_and(|list| !list.children.is_empty()),
    })
}

impl LoadedXlsxWorkbook {
    /// The parts of the pivot tables on a worksheet, by the numbers of its relationships, which
    /// Excel gives in the order that it has the tables in.
    pub fn pivot_table_parts(&self, sheet_part_uri: &str) -> OmResult<Vec<String>> {
        let mut entries = PartRelationships::of(&self.package, sheet_part_uri)?.entries()?;
        entries.sort_by_key(|entry| {
            let number = entry.id.trim_start_matches(|ch: char| !ch.is_ascii_digit());
            number.parse::<u32>().unwrap_or(u32::MAX)
        });
        let parts = entries
            .iter()
            .filter_map(|entry| self.package.part(&entry.target));
        let tables = parts.filter(|part| is_pivot_table(&self.package, &part.name));
        Ok(tables.map(|part| part.name.clone()).collect())
    }

    /// Reads a pivot table. Its place is the one that the part has, without later changes of the
    /// worksheet.
    pub fn read_pivot_table(&self, part_uri: &str, sheet_id: SheetId) -> OmResult<PivotTable> {
        let mut table = read_pivot_table(&self.package, part_uri, sheet_id)?;
        (table.slicers, table.timelines) = self.filter_controls_of(sheet_id, &table.name)?;
        Ok(table)
    }

    /// The parts of the pivot caches, with the numbers that the workbook gives them.
    pub fn pivot_cache_parts(&self) -> OmResult<Vec<(u32, String)>> {
        let document = discover_workbook_main_document(&self.package)?;
        let Some(workbook) = self.package.part(&document.part_uri) else {
            return Ok(Vec::new());
        };
        let entries = PartRelationships::of(&self.package, &document.part_uri)?.entries()?;
        let root = parse_node(&workbook.bytes, None)?;
        let part_of = |cache: &Node| {
            let (_, id) = cache.relationship()?;
            let entry = entries.iter().find(|entry| entry.id == id)?;
            let part = self.package.part(&entry.target)?;
            let is_cache = is_cache(&self.package, &part.name);
            is_cache.then(|| Some((cache.number("cacheId")?, part.name.clone())))?
        };
        Ok(listed(&root, "pivotCaches", "pivotCache")
            .filter_map(part_of)
            .collect())
    }

    /// Reads a pivot cache with its records. Its source is the one that the part has, without
    /// later changes of the workbook.
    pub fn read_pivot_cache(&self, part_uri: &str) -> OmResult<PivotCache> {
        self.pivot_cache(part_uri, true)
    }

    /// Reads a pivot cache without its records.
    pub fn read_pivot_cache_definition(&self, part_uri: &str) -> OmResult<PivotCache> {
        self.pivot_cache(part_uri, false)
    }

    fn pivot_cache(&self, part_uri: &str, with_records: bool) -> OmResult<PivotCache> {
        let dates = if self.state.model().date1904 {
            ExcelDateSystem::Date1904
        } else {
            ExcelDateSystem::Date1900
        };
        let mut cache = read_pivot_cache(&self.package, part_uri, dates, with_records)?;
        let mut numbers = self.pivot_cache_parts()?.into_iter();
        cache.cache_id = numbers
            .find(|(_, part)| *part == cache.part_uri)
            .map(|(number, _)| number);
        Ok(cache)
    }

    /// Where the pivot table of a part is now, if rows or columns moved since the part was read.
    pub fn current_pivot_range(&self, table: &PivotTable) -> Rect {
        let state = &self.state;
        let changes = Changes::of_part(state, &table.part_uri, None);
        changes.shifted(table.sheet_id, table.location.range)
    }
}
