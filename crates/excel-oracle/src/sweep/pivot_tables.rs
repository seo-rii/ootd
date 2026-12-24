//! Pivot tables that are refreshed, and worksheets with them, or with what they are made from, that
//! leave their workbook.

use std::collections::{BTreeMap, BTreeSet};

use excel_runtime::ExcelRuntime;
use office_common::{
    OmErrorCode, OmResult, OmValue, Rect, SheetId, SheetKind, SheetVisibility, WorkbookHandle,
};
use office_opc::{OpcPackage, OpcPart};

use super::departed_sheets::{active_workbook, saved};
use super::sheet_copies::{sheet_object, took_place};
use super::tables::object;
use super::{Cells, Failure, Probe, cells, failed, first_difference, open, reopen, save};

const MOST_MOVED: usize = 3;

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
            None => folder.split('/').collect::<Vec<_>>(),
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

/// What does not fit together among the pivot tables, their caches, and the sources of those.
fn problems(package: &OpcPackage) -> BTreeSet<String> {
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
            let Some((sheet, _)) = name.and_then(|name| name.rsplit_once('!')) else {
                continue;
            };
            let sheet = sheet.rsplit(']').next().unwrap_or(sheet).trim_matches('\'');
            let sheet = sheet.replace("&amp;", "&").replace("''", "'");
            if !sheets.contains(&sheet.to_lowercase()) {
                problems.insert(format!("a chart shows a pivot table of {sheet:?}"));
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
fn pivot_ranges(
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

/// Refreshes the pivot tables of a workbook, which changes no cells but theirs. One that cannot
/// be refreshed stays as it is.
fn refresh(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    probe: &mut Probe,
) -> Result<Cells, Failure> {
    let mut before = cells(runtime, workbook)?;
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
            let table = object(runtime.dispatch_invoke(tables, "Item", &number)?)?;
            let mut places = pivot_ranges(runtime, workbook)?;
            let refreshed = match runtime.dispatch_invoke(table, "RefreshTable", &[]) {
                // The source of the table is not there, or there is no room for the table.
                Err(error) if error.code == OmErrorCode::InvalidState => {
                    probe.refusals.push(error.message);
                    false
                }
                result => took_place(result, probe)?,
            };
            let after = cells(runtime, workbook)?;
            for (index, ranges) in pivot_ranges(runtime, workbook)? {
                places.entry(index).or_default().extend(ranges);
            }
            let is_elsewhere = |(index, row, column): &(usize, u32, u32)| {
                let ranges = places.get(index).filter(|_| refreshed);
                !ranges.is_some_and(|ranges| ranges.iter().any(|r| r.contains(*row, *column)))
            };
            let elsewhere = |cells: &Cells| {
                let cells = cells.iter().filter(|(place, _)| is_elsewhere(place));
                cells
                    .map(|(place, cell)| (*place, cell.clone()))
                    .collect::<Cells>()
            };
            if let Some(difference) = first_difference(&elsewhere(&before), &elsewhere(&after)) {
                return Err(failed(format!(
                    "a refresh of a table of sheet {} changed {difference}",
                    index + 1
                )));
            }
            before = after;
        }
    }
    Ok(before)
}

/// Refreshes every pivot table. The tables fit to their caches after that, read back alike, and
/// show the same when they are refreshed again.
pub(super) fn refresh_pivot_tables(bytes: &[u8]) -> Result<Probe, Failure> {
    let mut probe = Probe::default();
    let (mut runtime, workbook) = open(bytes)?;
    if pivot_ranges(&runtime, workbook)?.is_empty() {
        return Ok(probe);
    }
    let earlier = problems(&OpcPackage::from_bytes(&saved(&runtime, workbook)?)?);
    let refreshed = refresh(&mut runtime, workbook, &mut probe)?;
    let output = save(&runtime, workbook)?;
    let new = problems(&OpcPackage::from_bytes(&output)?);
    if let Some(problem) = new.difference(&earlier).next() {
        return Err(failed(problem.clone()));
    }
    let (mut reopened, workbook) = reopen(&output, &runtime, workbook)?;
    if let Some(difference) = first_difference(&refreshed, &cells(&reopened, workbook)?) {
        return Err(failed(format!("cells changed in the file: {difference}")));
    }
    let again = refresh(&mut reopened, workbook, &mut Probe::default())?;
    if let Some(difference) = first_difference(&refreshed, &again) {
        return Err(failed(format!("a second refresh changed {difference}")));
    }
    probe.output = Some(output);
    Ok(probe)
}
