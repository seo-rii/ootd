//! Pivot tables that are refreshed or changed, and worksheets with them, or with what they are made
//! from, that leave their workbook.

use std::collections::{BTreeMap, BTreeSet};

use excel_runtime::ExcelRuntime;
use office_common::{
    ObjectHandle, OmError, OmErrorCode, OmResult, OmValue, Rect, SheetId, SheetKind,
    SheetVisibility, WorkbookHandle,
};
use office_opc::{OpcPackage, OpcPart};

use super::departed_sheets::{active_workbook, saved};
use super::moved_references::side_of;
use super::sheet_copies::{sheet_object, took_place};
use super::tables::object;
use super::{Cells, Failure, Probe, cells, failed, first_difference, open, reopen, save};

const MOST_MOVED: usize = 3;
const MOST_CHANGED: usize = 3;
/// The name of the data field that is added to pivot tables.
const COUNT_NAME: &str = "How many records";
const CHANGED_STYLE: &str = "PivotStyleMedium9";

const XL_HIDDEN: f64 = 0.0;
const XL_TABULAR_ROW: f64 = 1.0;
const XL_DESCENDING: f64 = 2.0;
const XL_COUNT: f64 = -4112.0;

/// The start tags of the elements with this name: their attributes, without the prefixes of those.
fn elements(xml: &str, name: &str) -> Vec<BTreeMap<String, String>> {
    let tags = xml.split('<').skip(1).filter_map(|tag| {
        let tag = tag.split_once('>')?.0.trim_end_matches('/');
        let (tag_name, attributes) = tag.split_once(char::is_whitespace).unwrap_or((tag, ""));
        let local_name = tag_name.rsplit(':').next()?;
        (local_name == name).then_some(attributes)
    });
    tags.map(|attributes| {
        let mut rest = attributes;
        let mut found = BTreeMap::new();
        while let Some((name, value)) = rest.split_once('=') {
            let value = value.trim_start();
            let Some(quote) = value.chars().next() else {
                break;
            };
            let Some((value, after)) = value[quote.len_utf8()..].split_once(quote) else {
                break;
            };
            let name = name.trim().rsplit(':').next().unwrap_or_default();
            let value = value.replace("&lt;", "<").replace("&gt;", ">");
            let value = value.replace("&quot;", "\"").replace("&apos;", "'");
            let value = value.replace("&#39;", "'").replace("&amp;", "&");
            found.insert(name.to_string(), value);
            rest = after;
        }
        found
    })
    .collect()
}

fn text(part: &OpcPart) -> String {
    String::from_utf8_lossy(&part.bytes).into_owned()
}

fn has_type(part: &OpcPart, kind: &str) -> bool {
    let content_type = part.content_type.as_deref().unwrap_or_default();
    content_type.ends_with(&format!(".{kind}+xml"))
}

/// The relationships of a part: their targets and whether those are in other files, by their ids.
fn relationships(package: &OpcPackage, part_uri: &str) -> BTreeMap<String, (String, bool)> {
    let (folder, name) = part_uri.rsplit_once('/').unwrap_or(("", part_uri));
    let Some(part) = package.part(&format!("{folder}/_rels/{name}.rels")) else {
        return BTreeMap::new();
    };
    let entries = elements(&text(part), "Relationship").into_iter();
    let entries = entries.map(|entry| {
        let get = |name: &str| entry.get(name).cloned().unwrap_or_default();
        let is_external = get("TargetMode").eq_ignore_ascii_case("External");
        let target = get("Target");
        let mut path = match target.strip_prefix('/') {
            Some(_) => Vec::new(),
            None => folder.split('/').filter(|step| !step.is_empty()).collect(),
        };
        for step in target.split('/') {
            match step {
                "" | "." => {}
                ".." => drop(path.pop()),
                step => path.push(step),
            }
        }
        (
            get("Id"),
            (path.join("/").to_ascii_lowercase(), is_external),
        )
    });
    entries.collect()
}

/// The cells of a reference that may name a worksheet.
fn cells_named(reference: &str) -> Option<Rect> {
    let cells = reference.rsplit('!').next()?;
    let (first, last) = cells.split_once(':').unwrap_or((cells, cells));
    let (first, last) = (side_of(first)?, side_of(last)?);
    Some(Rect {
        row_last: last.row_last,
        col_last: last.col_last,
        ..first
    })
}

/// Whether each series of a chart shows a column of one of the pivot tables with these cells.
fn shows_columns(chart: &str, tables: &[Rect]) -> bool {
    let values = chart.split("val>").skip(1).step_by(2);
    let mut values = values.filter_map(|values| {
        let mut tags = values.split('<').filter_map(|tag| tag.split_once('>'));
        let formula = tags.find(|(name, _)| name.rsplit(':').next() == Some("f"))?;
        Some(cells_named(formula.1))
    });
    values.all(|cells| {
        cells.is_some_and(|cells| {
            let mut tables = tables.iter();
            cells.col_first == cells.col_last
                && tables.any(|table| {
                    table.contains(cells.row_first, cells.col_first)
                        && table.contains(cells.row_last, cells.col_last)
                })
        })
    })
}

/// What does not fit together among the pivot tables, their caches, and the sources of those.
pub(super) fn problems(package: &OpcPackage) -> BTreeSet<String> {
    let mut problems = BTreeSet::new();
    let named = |kind: &str, attributes: &[&str]| {
        let parts = package.parts().iter().filter(|part| has_type(part, kind));
        let tables = parts.flat_map(|part| elements(&text(part), kind));
        let names = tables.flat_map(|table| {
            let names = attributes.iter().filter_map(|name| table.get(*name));
            names.map(|name| name.to_lowercase()).collect::<Vec<_>>()
        });
        names.collect::<BTreeSet<_>>()
    };
    let mut names = named("table", &["name", "displayName"]);
    let mut sheets = BTreeSet::new();
    let mut listed = BTreeMap::new();
    let workbooks = package.parts().iter().filter(|part| {
        let content_type = part.content_type.as_deref().unwrap_or_default();
        content_type.ends_with(".main+xml")
    });
    for part in workbooks {
        let xml = text(part);
        let lower = |element: &str| {
            let elements = elements(&xml, element).into_iter();
            elements.filter_map(|element| Some(element.get("name")?.to_lowercase()))
        };
        names.extend(lower("definedName"));
        sheets.extend(lower("sheet"));
        let relationships = relationships(package, &part.name);
        for cache in elements(&xml, "pivotCache") {
            let id = cache.get("id").and_then(|id| relationships.get(id));
            let (Some((target, _)), Some(number)) = (id, cache.get("cacheId")) else {
                problems.insert("a listed cache is not there".to_string());
                continue;
            };
            if package.part(target).is_none() {
                problems.insert("a listed cache is not there".to_string());
            }
            if listed.insert(number.clone(), target.clone()).is_some() {
                problems.insert(format!("two caches have the number {number}"));
            }
        }
    }
    for part in package.parts() {
        if has_type(part, "pivotTable") {
            let xml = text(part);
            let number = elements(&xml, "pivotTableDefinition");
            let number = number.first().and_then(|table| table.get("cacheId"));
            let cache = number.and_then(|number| listed.get(number));
            let own = relationships(package, &part.name).into_values();
            if !own
                .map(|(target, _)| target)
                .any(|target| Some(&target) == cache)
            {
                problems.insert("a pivot table has not the number of its cache".to_string());
            }
        } else if has_type(part, "pivotCacheDefinition") {
            if !listed.values().any(|target| {
                package
                    .part(target)
                    .is_some_and(|other| other.name == part.name)
            }) {
                problems.insert("a cache is not listed".to_string());
            }
            let relationships = relationships(package, &part.name);
            for source in elements(&text(part), "worksheetSource") {
                let place = source.get("id").map(|id| relationships.get(id));
                let is_known = |names: &BTreeSet<String>, name: &str| {
                    source
                        .get(name)
                        .is_none_or(|name| names.contains(&name.to_lowercase()))
                };
                match place {
                    Some(Some((_, true))) => {}
                    Some(_) => {
                        problems.insert("the file of a source is not there".to_string());
                    }
                    None if !is_known(&sheets, "sheet") => {
                        problems.insert(format!("no source {:?}", source.get("sheet")));
                    }
                    None if !is_known(&names, "name") => {
                        problems.insert(format!("no source {:?}", source.get("name")));
                    }
                    None => {}
                }
            }
        } else if has_type(part, "chart") {
            let xml = text(part);
            let mut sources = xml.split("pivotSource>").skip(1).step_by(2);
            let name = sources
                .next()
                .and_then(|source| source.split("name>").nth(1));
            let name = name
                .and_then(|name| name.split_once('<'))
                .map(|name| name.0);
            let Some((sheet, table)) = name.and_then(|name| name.rsplit_once('!')) else {
                continue;
            };
            let sheet = sheet.rsplit(']').next().unwrap_or(sheet).trim_matches('\'');
            let sheet = sheet.replace("&amp;", "&").replace("''", "'");
            if !sheets.contains(&sheet.to_lowercase()) {
                problems.insert(format!("a chart shows a pivot table of {sheet:?}"));
            }
            let table = table.replace("&amp;", "&").to_lowercase();
            let tables = package.parts().iter();
            let tables = tables.filter(|part| has_type(part, "pivotTable")).map(text);
            let tables = tables.filter(|xml| {
                let definition = elements(xml, "pivotTableDefinition");
                let name = definition.first().and_then(|table| table.get("name"));
                name.is_some_and(|name| name.to_lowercase() == table)
            });
            let cells = tables.flat_map(|xml| elements(&xml, "location"));
            let cells = cells.filter_map(|place| cells_named(place.get("ref")?));
            if !shows_columns(&xml, &cells.collect::<Vec<_>>()) {
                problems.insert(format!("{} shows other cells", part.name));
            }
        }
    }
    problems
}

/// The worksheets with pivot tables, and those that they are made from.
fn sheets_of(
    package: &OpcPackage,
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
) -> OmResult<BTreeSet<usize>> {
    let caches = package.parts().iter();
    let caches = caches.filter(|part| has_type(part, "pivotCacheDefinition"));
    let sources = caches.flat_map(|part| elements(&text(part), "worksheetSource"));
    let sources = sources.filter_map(|source| source.get("sheet").cloned());
    let sources = sources.collect::<BTreeSet<_>>();
    let state = runtime.workbook_state(workbook)?;
    let (mut with_tables, mut with_sources) = (Vec::new(), Vec::new());
    for (index, sheet) in runtime.worksheets(workbook)?.iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let owners = &state.worksheet_data_for_sheet(sheet.id)?.structural_owners;
        if !owners.pivot_table_ranges.is_empty() {
            with_tables.push(index);
        } else if sources.contains(&sheet.name) || !owners.tables.is_empty() {
            with_sources.push(index);
        }
    }
    let with_tables = with_tables.into_iter().take(MOST_MOVED);
    let with_sources = with_sources.into_iter().take(MOST_MOVED);
    Ok(with_tables.chain(with_sources).collect())
}

/// Copies, moves, and deletes the worksheets that have to do with pivot tables. These must have
/// their caches, and the caches their sources, in each of the workbooks after that.
pub(super) fn move_pivot_tables(bytes: &[u8]) -> Result<Probe, Failure> {
    let mut probe = Probe::default();
    let (runtime, workbook) = open(bytes)?;
    let state = runtime.workbook_state(workbook)?;
    let mut pivot_tables = state
        .worksheet_data()
        .values()
        .map(|data| data.structural_owners.pivot_table_ranges.len());
    if pivot_tables.all(|count| count == 0) {
        return Ok(probe);
    }
    // Saved, since a binary workbook has other parts, and read again, since the content types of a
    // package are known after that.
    let original = OpcPackage::from_bytes(&saved(&runtime, workbook)?)?;
    let before = problems(&original);
    let sheets = runtime.worksheets(workbook)?.to_vec();
    for index in sheets_of(&original, &runtime, workbook)? {
        let mut others = sheets.iter().enumerate();
        let is_last = !others
            .any(|(other, sheet)| other != index && sheet.visibility == SheetVisibility::Visible);
        for method in ["Copy", "Move", "Delete"] {
            if is_last && method != "Copy" {
                continue;
            }
            let (mut runtime, workbook) = open(bytes)?;
            let application = runtime.root_application();
            runtime.dispatch_set(application, "DisplayAlerts", OmValue::Bool(false), &[])?;
            let sheet = sheet_object(&mut runtime, workbook, index, SheetKind::Worksheet)?;
            if !took_place(runtime.dispatch_invoke(sheet, method, &[]), &mut probe)? {
                continue;
            }
            let mut outputs = vec![saved(&runtime, workbook)?];
            if method != "Delete" {
                let new = active_workbook(&mut runtime)?;
                outputs.push(saved(&runtime, new)?);
            }
            for output in &outputs {
                let new = problems(&OpcPackage::from_bytes(output)?);
                let is_new = |problem: &&String| {
                    // Nothing says where a deleted source is.
                    let is_expected = method == "Delete" && problem.starts_with("no source");
                    !before.contains(*problem) && !is_expected
                };
                if let Some(problem) = new.iter().find(is_new) {
                    return Err(failed(format!(
                        "{method} of sheet {}: {problem}",
                        index + 1
                    )));
                }
            }
            if probe.output.is_none() && method == "Move" {
                probe.output = outputs.pop();
            }
        }
    }
    Ok(probe)
}

/// Where the pivot tables of each worksheet are, by the places of the worksheets.
pub(super) fn pivot_ranges(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
) -> OmResult<BTreeMap<usize, Vec<Rect>>> {
    let state = runtime.workbook_state(workbook)?;
    let ranges = |sheet: SheetId| {
        let data = state.worksheet_data_for_sheet(sheet)?;
        Ok::<_, office_common::OmError>(data.structural_owners.pivot_table_ranges.clone())
    };
    let mut found = BTreeMap::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind == SheetKind::Worksheet {
            let ranges = ranges(sheet.id)?;
            if !ranges.is_empty() {
                found.insert(index, ranges);
            }
        }
    }
    Ok(found)
}

/// The first pivot tables of each worksheet, by the places of the worksheets.
fn table_objects(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
) -> Result<Vec<(usize, ObjectHandle)>, Failure> {
    let mut found = Vec::new();
    for index in pivot_ranges(runtime, workbook)?.into_keys() {
        let sheet = sheet_object(runtime, workbook, index, SheetKind::Worksheet)?;
        let tables = object(runtime.dispatch_get(sheet, "PivotTables", &[])?)?;
        let OmValue::Number(count) = runtime.dispatch_get(tables, "Count", &[])? else {
            return Err(failed("PivotTables.Count is no number"));
        };
        let mut position = 1.0;
        while position <= count {
            let number = [OmValue::Number(position)];
            position += 1.0;
            let table = runtime.dispatch_invoke(tables, "Item", &number)?;
            found.push((index, object(table)?));
        }
    }
    Ok(found)
}

/// A workbook whose pivot tables are changed step by step.
pub(super) struct Steps<'s> {
    pub(super) runtime: ExcelRuntime,
    workbook: WorkbookHandle,
    /// Its cells after the last step.
    pub(super) cells: Cells,
    probe: &'s mut Probe,
}

impl<'s> Steps<'s> {
    pub(super) fn of(
        runtime: ExcelRuntime,
        workbook: WorkbookHandle,
        probe: &'s mut Probe,
    ) -> Result<Self, Failure> {
        let cells = cells(&runtime, workbook)?;
        Ok(Self {
            runtime,
            workbook,
            cells,
            probe,
        })
    }

    /// Changes a pivot table, which changes no cells but those of pivot tables. One that cannot be
    /// changed stays as it is.
    pub(super) fn step<T>(
        &mut self,
        what: &str,
        change: impl FnOnce(&mut ExcelRuntime) -> OmResult<T>,
    ) -> Result<Option<T>, Failure> {
        let mut places = pivot_ranges(&self.runtime, self.workbook)?;
        let changed = match change(&mut self.runtime) {
            Ok(value) => Some(value),
            // The first is for a table without a source or without room.
            Err(error)
                if matches!(
                    error.code,
                    OmErrorCode::InvalidState | OmErrorCode::Unsupported
                ) =>
            {
                self.probe.refusals.push(error.message);
                None
            }
            Err(error) => return Err(error.into()),
        };
        let after = cells(&self.runtime, self.workbook)?;
        for (index, ranges) in pivot_ranges(&self.runtime, self.workbook)? {
            places.entry(index).or_default().extend(ranges);
        }
        let is_elsewhere = |(index, row, column): &(usize, u32, u32)| {
            let ranges = places.get(index).filter(|_| changed.is_some());
            !ranges.is_some_and(|ranges| ranges.iter().any(|r| r.contains(*row, *column)))
        };
        let elsewhere = |cells: &Cells| {
            let cells = cells.iter().filter(|(place, _)| is_elsewhere(place));
            cells
                .map(|(place, cell)| (*place, cell.clone()))
                .collect::<Cells>()
        };
        if let Some(difference) = first_difference(&elsewhere(&self.cells), &elsewhere(&after)) {
            return Err(failed(format!("{what} changed {difference}")));
        }
        self.cells = after;
        Ok(changed)
    }

    /// Refreshes all pivot tables.
    fn refresh(&mut self) -> Result<(), Failure> {
        for (index, table) in table_objects(&mut self.runtime, self.workbook)? {
            let what = format!("a refresh of a table of sheet {}", index + 1);
            self.step(&what, |runtime| {
                runtime.dispatch_invoke(table, "RefreshTable", &[])
            })?;
        }
        Ok(())
    }
}

/// Refreshes every pivot table. The tables fit to their caches after that, read back alike, and
/// show the same when they are refreshed again.
pub(super) fn refresh_pivot_tables(bytes: &[u8]) -> Result<Probe, Failure> {
    let mut probe = Probe::default();
    let (runtime, workbook) = open(bytes)?;
    if pivot_ranges(&runtime, workbook)?.is_empty() {
        return Ok(probe);
    }
    let earlier = problems(&OpcPackage::from_bytes(&saved(&runtime, workbook)?)?);
    let mut steps = Steps::of(runtime, workbook, &mut probe)?;
    steps.refresh()?;
    let output = save(&steps.runtime, workbook)?;
    ensure_fitting(&output, &earlier)?;
    let (reopened, new) = reopen(&output, &steps.runtime, workbook)?;
    let mut others = Probe::default();
    let mut again = Steps::of(reopened, new, &mut others)?;
    if let Some(difference) = first_difference(&steps.cells, &again.cells) {
        return Err(failed(format!("cells changed in the file: {difference}")));
    }
    again.refresh()?;
    if let Some(difference) = first_difference(&steps.cells, &again.cells) {
        return Err(failed(format!("a second refresh changed {difference}")));
    }
    probe.output = Some(output);
    Ok(probe)
}

/// Refuses a file whose pivot tables do not fit to their caches if they did before.
pub(super) fn ensure_fitting(output: &[u8], earlier: &BTreeSet<String>) -> Result<(), Failure> {
    let new = problems(&OpcPackage::from_bytes(output)?);
    match new.difference(earlier).next() {
        Some(problem) => Err(failed(problem.clone())),
        None => Ok(()),
    }
}

/// An object that a member of another has.
pub(super) fn member(
    runtime: &mut ExcelRuntime,
    of: ObjectHandle,
    name: &str,
    args: &[OmValue],
) -> OmResult<ObjectHandle> {
    match runtime.dispatch_invoke(of, name, args)? {
        OmValue::Object(object) => Ok(object),
        _ => Err(OmError::type_mismatch(format!("{name} is no object"))),
    }
}

/// The number of things in a collection of a pivot table or a field of it.
fn count_of(runtime: &mut ExcelRuntime, of: ObjectHandle, name: &str) -> OmResult<u32> {
    let list = member(runtime, of, name, &[])?;
    match runtime.dispatch_get(list, "Count", &[])? {
        OmValue::Number(count) => Ok(count as u32),
        _ => Err(OmError::type_mismatch(format!("{name}.Count is no number"))),
    }
}

/// Lays a pivot table out anew, by changing an option and changing it back.
fn lay_out(runtime: &mut ExcelRuntime, table: ObjectHandle) -> OmResult<()> {
    let old = runtime.dispatch_get(table, "RowGrand", &[])?;
    let other = OmValue::Bool(old != OmValue::Bool(true));
    runtime.dispatch_set(table, "RowGrand", other, &[])?;
    runtime.dispatch_set(table, "RowGrand", old, &[])
}

/// The first row field of a pivot table that is not for the names of its data fields.
fn first_row_field(
    runtime: &mut ExcelRuntime,
    table: ObjectHandle,
) -> OmResult<Option<ObjectHandle>> {
    let values = member(runtime, table, "DataPivotField", &[])?;
    let values = runtime.dispatch_get(values, "Name", &[])?;
    for place in 1..=count_of(runtime, table, "RowFields")? {
        let place = [OmValue::Number(f64::from(place))];
        let field = member(runtime, table, "RowFields", &place)?;
        if runtime.dispatch_get(field, "Name", &[])? != values {
            return Ok(Some(field));
        }
    }
    Ok(None)
}

/// Adds a data field that counts, and gives it.
pub(super) fn count_records(
    runtime: &mut ExcelRuntime,
    table: ObjectHandle,
) -> OmResult<ObjectHandle> {
    let first = member(runtime, table, "PivotFields", &[OmValue::Number(1.0)])?;
    let name = OmValue::Text(COUNT_NAME.to_string());
    let args = [OmValue::Object(first), name, OmValue::Number(XL_COUNT)];
    member(runtime, table, "AddDataField", &args)
}

impl Steps<'_> {
    /// Adds a data field and hides an item, and undoes both. Tells whether that was possible.
    fn change_and_restore(&mut self, what: &str, table: ObjectHandle) -> Result<bool, Failure> {
        let count = self.step(what, |runtime| count_records(runtime, table))?;
        let Some(count) = count else {
            return Ok(false);
        };
        let item = self.step(what, |runtime| {
            let Some(field) = first_row_field(runtime, table)? else {
                return Ok(None);
            };
            // Hiding an item can take the place of other filters, and one of several items with the
            // same value comes back after the others.
            let has_filters = count_of(runtime, field, "PivotFilters")? > 0;
            let sorted_by = runtime.dispatch_get(field, "AutoSortField", &[])?;
            let is_by_value = sorted_by != runtime.dispatch_get(field, "Name", &[])?;
            if has_filters || is_by_value || count_of(runtime, field, "VisibleItems")? < 2 {
                return Ok(None);
            }
            member(runtime, field, "VisibleItems", &[OmValue::Number(1.0)]).map(Some)
        })?;
        let is_restored = self.step(what, |runtime| {
            runtime.dispatch_set(count, "Orientation", OmValue::Number(XL_HIDDEN), &[])
        })?;
        let mut is_restored = is_restored.is_some();
        if let Some(item) = item.flatten() {
            for is_shown in [false, true] {
                let is_set = self.step(what, |runtime| {
                    runtime.dispatch_set(item, "Visible", OmValue::Bool(is_shown), &[])
                })?;
                is_restored &= is_set.is_some();
            }
        }
        Ok(is_restored)
    }

    /// Counts the records, orders the first row field by that, and gives the table other options.
    fn change(&mut self, what: &str, table: ObjectHandle) -> Result<(), Failure> {
        let text = |text: &str| OmValue::Text(text.to_string());
        let count = self.step(what, |runtime| count_records(runtime, table))?;
        self.step(what, |runtime| {
            let field = first_row_field(runtime, table)?;
            if let Some(field) = field.filter(|_| count.is_some()) {
                let order = [OmValue::Number(XL_DESCENDING), text(COUNT_NAME)];
                runtime.dispatch_invoke(field, "AutoSort", &order)?;
            }
            Ok(())
        })?;
        self.step(what, |runtime| {
            let form = [OmValue::Number(XL_TABULAR_ROW)];
            runtime.dispatch_invoke(table, "RowAxisLayout", &form)
        })?;
        for (option, value) in [("NullString", "-"), ("TableStyle2", CHANGED_STYLE)] {
            self.step(what, |runtime| {
                runtime.dispatch_set(table, option, text(value), &[])
            })?;
        }
        Ok(())
    }
}

/// Changes the first pivot tables. What is changed back shows the same as before, and what stays
/// changed fits to its cache, reads back alike, and is laid out alike from the file.
pub(super) fn change_pivot_tables(bytes: &[u8]) -> Result<Probe, Failure> {
    let mut probe = Probe::default();
    let (runtime, workbook) = open(bytes)?;
    if pivot_ranges(&runtime, workbook)?.is_empty() {
        return Ok(probe);
    }
    let earlier = problems(&OpcPackage::from_bytes(&saved(&runtime, workbook)?)?);
    let mut steps = Steps::of(runtime, workbook, &mut probe)?;
    // Without alerts a pivot table that gets larger takes the cells beside it.
    let application = steps.runtime.root_application();
    let set_alerts = |runtime: &mut ExcelRuntime, value| {
        runtime.dispatch_set(application, "DisplayAlerts", OmValue::Bool(value), &[])
    };
    set_alerts(&mut steps.runtime, true)?;
    let mut changed = Vec::new();
    for (place, (index, table)) in table_objects(&mut steps.runtime, workbook)?
        .into_iter()
        .enumerate()
    {
        if changed.len() == MOST_CHANGED {
            break;
        }
        let what = format!("a change of a table of sheet {}", index + 1);
        // The cells can be older than the cache, and some tables cannot be laid out.
        if steps
            .step(&what, |runtime| lay_out(runtime, table))?
            .is_none()
        {
            continue;
        }
        let before = steps.cells.clone();
        if steps.change_and_restore(&what, table)?
            && let Some(difference) = first_difference(&before, &steps.cells)
        {
            return Err(failed(format!("{what} was not undone: {difference}")));
        }
        steps.change(&what, table)?;
        changed.push(place);
    }
    set_alerts(&mut steps.runtime, false)?;
    if changed.is_empty() {
        return Ok(probe);
    }
    let output = save(&steps.runtime, workbook)?;
    ensure_fitting(&output, &earlier)?;
    let (reopened, new) = reopen(&output, &steps.runtime, workbook)?;
    let mut others = Probe::default();
    let mut again = Steps::of(reopened, new, &mut others)?;
    let tables = table_objects(&mut again.runtime, new)?;
    for table in changed.iter().filter_map(|place| tables.get(*place)) {
        let what = "a layout after opening";
        again.step(what, |runtime| lay_out(runtime, table.1))?;
    }
    if let Some(difference) = first_difference(&steps.cells, &again.cells) {
        return Err(failed(format!(
            "a pivot table is another in the file: {difference}"
        )));
    }
    probe.output = Some(output);
    Ok(probe)
}

#[cfg(test)]
mod tests {
    use super::{cells_named, shows_columns};

    #[test]
    fn charts_show_columns_of_tables() {
        let series = |cells: &str| {
            format!(
                "<c:ser><c:tx><c:f>A1</c:f></c:tx><c:val><c:numRef><c:f>'My !'!{cells}</c:f></c:numRef></c:val></c:ser>"
            )
        };
        let tables = [cells_named("A3:C8").expect("cells")];
        let chart = series("$B$4:$B$8") + &series("$C$4:$C$8");
        assert!(shows_columns(&chart, &tables));
        assert!(shows_columns("<c:barChart/>", &tables));
        for other in ["$B$4:$B$9", "$B$4:$C$8", "$D$4:$D$8", "#REF!"] {
            assert!(!shows_columns(&(chart.clone() + &series(other)), &tables));
        }
    }
}
