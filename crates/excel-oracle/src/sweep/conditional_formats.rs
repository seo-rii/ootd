//! Reading, restating, recoloring, copying, and deleting the conditional formats that a workbook
//! has, and adding one of each kind.

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmResult, OmValue, SheetKind, WorkbookHandle};

use super::formats::worksheet_object;
use super::tables::{count, is_refusal, object, paste, text};
use super::{Failure, Probe, a1, cells, failed, first_difference, open, save};

/// Members that every rule has.
const READ: [&str; 6] = [
    "Type",
    "Priority",
    "StopIfTrue",
    "PTCondition",
    "AppliesTo",
    "Parent",
];
/// Members that rules of some types have.
const READ_BY_TYPE: [(f64, &[&str]); 8] = [
    (1.0, &["Operator", "Formula1", "NumberFormat"]),
    (2.0, &["Formula1", "NumberFormat"]),
    (3.0, &["ColorScaleCriteria"]),
    (
        4.0,
        &[
            "BarColor",
            "MinPoint",
            "MaxPoint",
            "ShowValue",
            "Direction",
            "AxisPosition",
            "BarFillType",
            "BarBorder",
            "NegativeBarFormat",
            "PercentMax",
        ],
    ),
    (5.0, &["Rank", "Percent", "TopBottom"]),
    (
        6.0,
        &["IconSet", "IconCriteria", "ReverseOrder", "ShowIconOnly"],
    ),
    (8.0, &["DupeUnique"]),
    (12.0, &["AboveBelow", "NumStdDev"]),
];
const DISPLAYED: [(&str, &str); 6] = [
    ("Interior", "Color"),
    ("Interior", "Pattern"),
    ("Font", "Color"),
    ("Font", "Bold"),
    ("Borders", "LineStyle"),
    ("", "NumberFormat"),
];
/// The argument that is left out.
const NONE: OmValue = OmValue::Missing;
const GREEN: OmValue = OmValue::Number(65_280.0);
/// `xlPasteFormats`.
const FORMATS: OmValue = OmValue::Number(-4122.0);

/// The most rules of a worksheet that are tried one by one.
const MOST_TRIED: usize = 40;

/// The conditional formats of all worksheets by priority.
fn rules(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Vec<String>> {
    let state = runtime.workbook_state(workbook)?;
    let mut found = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let worksheet = state.worksheet_data_for_sheet(sheet.id)?;
        let mut rules = worksheet.conditional_formats().to_vec();
        rules.sort_by_key(|rule| rule.priority);
        found.push(format!("sheet {} has {}", index + 1, rules.len()));
        for mut rule in rules {
            // These belong to the open workbook or to the text of the file.
            rule.key = 0;
            rule.source = None;
            rule.linked_source = None;
            rule.link = None;
            found.push(format!("sheet {}: {rule:?}", index + 1));
        }
    }
    Ok(found)
}

/// A place where the workbook has or gets rules.
struct Place {
    sheet: usize,
    address: String,
    /// Whether it has rules, rather than getting them.
    is_ruled: bool,
}

fn range(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    place: &Place,
) -> Result<ObjectHandle, Failure> {
    let sheet = worksheet_object(runtime, workbook, place.sheet)?;
    object(runtime.dispatch_invoke(sheet, "Range", &[text(&place.address)])?)
}

fn conditions(runtime: &mut ExcelRuntime, range: ObjectHandle) -> Result<ObjectHandle, Failure> {
    object(runtime.dispatch_get(range, "FormatConditions", &[])?)
}

/// Notes a refusal, and passes on any other failure.
fn note<T>(result: OmResult<T>, refusals: &mut Vec<String>) -> Result<Option<T>, Failure> {
    match result {
        Ok(value) => Ok(Some(value)),
        Err(error) => {
            let failure = Failure::from(error);
            if !is_refusal(&failure) {
                return Err(failure);
            }
            refusals.push(failure.message);
            Ok(None)
        }
    }
}

/// What a cell looks like with its rules.
fn look(
    runtime: &mut ExcelRuntime,
    cell: ObjectHandle,
    refusals: &mut Vec<String>,
) -> Result<Vec<Option<OmValue>>, Failure> {
    let display = object(runtime.dispatch_get(cell, "DisplayFormat", &[])?)?;
    let mut values = Vec::new();
    for (part, member) in DISPLAYED {
        let part = match part {
            "" => display,
            part => object(runtime.dispatch_get(display, part, &[])?)?,
        };
        values.push(note(runtime.dispatch_get(part, member, &[]), refusals)?);
    }
    Ok(values)
}

/// Reads the first rule of a cell, states it again, and recolors and moves it.
fn try_rule(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    cell: ObjectHandle,
    color: OmValue,
    refusals: &mut Vec<String>,
) -> Result<(), Failure> {
    let rules_of_cell = conditions(runtime, cell)?;
    let rule = object(runtime.dispatch_invoke(rules_of_cell, "Item", &[OmValue::Number(1.0)])?)?;
    for member in READ {
        runtime.dispatch_get(rule, member, &[])?;
    }
    note(runtime.dispatch_get(rule, "ScopeType", &[]), refusals)?;
    let OmValue::Number(kind) = runtime.dispatch_get(rule, "Type", &[])? else {
        return Err(failed("Type is not a number"));
    };
    let members = READ_BY_TYPE.iter().find(|(of, _)| *of == kind);
    for member in members.map_or(&[][..], |(_, members)| members) {
        note(runtime.dispatch_get(rule, member, &[]), refusals)?;
    }

    // What is said already changes nothing, except that formulas go which have no use.
    let before = rules(runtime, workbook)?;
    let mut stated = Vec::new();
    let has_more_formulas = before.iter().any(|rule| {
        let formulas = rule.split_once("formulas: [").map_or("", |(_, rest)| rest);
        formulas
            .split_once("], format")
            .is_some_and(|(formulas, _)| formulas.matches("\", \"").count() > 1)
    });
    if matches!(kind as i32, 1 | 2) {
        stated.push(OmValue::Number(kind));
        for member in ["Operator", "Formula1", "Formula2"] {
            stated.push(runtime.dispatch_get(rule, member, &[]).unwrap_or(NONE));
        }
        note(runtime.dispatch_invoke(rule, "Modify", &stated), refusals)?;
    }
    let mut after = rules(runtime, workbook)?;
    if has_more_formulas {
        after.clone_from(&before);
    }
    if let Some((before, after)) = before.iter().zip(&after).find(|(old, new)| old != new) {
        return Err(failed(format!(
            "{before} became {after} when it was stated again as {stated:?}"
        )));
    }

    if !matches!(kind as i32, 3 | 4 | 6) {
        let interior = object(runtime.dispatch_get(rule, "Interior", &[])?)?;
        runtime.dispatch_set(interior, "Color", color.clone(), &[])?;
        let font = object(runtime.dispatch_get(rule, "Font", &[])?)?;
        runtime.dispatch_set(font, "Bold", OmValue::Bool(true), &[])?;
        if runtime.dispatch_get(interior, "Color", &[])? != color {
            return Err(failed("the rule did not take its color"));
        }
    }
    runtime.dispatch_invoke(rule, "SetLastPriority", &[])?;
    Ok(())
}

/// Adds a rule of each kind to a cell.
fn add_rules(runtime: &mut ExcelRuntime, cell: ObjectHandle) -> Result<(), Failure> {
    let number = OmValue::Number;
    let rules = conditions(runtime, cell)?;
    let before = count(runtime, rules)?;
    let added: [(&str, Vec<OmValue>); 12] = [
        ("Add", vec![number(1.0), number(5.0), text("=$B1*10")]),
        (
            "Add",
            vec![number(1.0), number(1.0), text("1"), text("b & <")],
        ),
        ("Add", vec![number(2.0), NONE, text("=LEN(A1)>LEN($A1)")]),
        (
            "Add",
            vec![
                number(9.0),
                NONE,
                NONE,
                NONE,
                text("\"x\" & <y>"),
                number(0.0),
            ],
        ),
        (
            "Add",
            vec![number(11.0), NONE, NONE, NONE, NONE, NONE, number(0.0)],
        ),
        ("Add", vec![number(10.0)]),
        ("AddTop10", vec![]),
        ("AddAboveAverage", vec![]),
        ("AddUniqueValues", vec![]),
        ("AddColorScale", vec![number(3.0)]),
        ("AddDatabar", vec![]),
        ("AddIconSetCondition", vec![]),
    ];
    let expected = before + added.len() as f64;
    for (member, arguments) in added {
        let rule = object(runtime.dispatch_invoke(rules, member, &arguments)?)?;
        if !matches!(
            member,
            "AddColorScale" | "AddDatabar" | "AddIconSetCondition"
        ) {
            let interior = object(runtime.dispatch_get(rule, "Interior", &[])?)?;
            runtime.dispatch_set(interior, "Color", GREEN, &[])?;
            runtime.dispatch_set(rule, "StopIfTrue", OmValue::Bool(false), &[])?;
        }
    }
    let after = count(runtime, rules)?;
    if after != expected {
        return Err(failed(format!("{after} rules instead of {expected}")));
    }
    Ok(())
}

/// Tries the rules of all worksheets and adds new ones. The saved file must read back alike and
/// show the cells alike.
pub(super) fn format_conditionally(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut refusals = Vec::new();
    let mut places = Vec::new();
    let state = runtime.workbook_state(workbook)?;
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let worksheet = state.worksheet_data_for_sheet(sheet.id)?;
        for rule in worksheet.conditional_formats().iter().take(MOST_TRIED) {
            let first = rule.ranges[0];
            places.push(Place {
                sheet: index,
                address: a1(first.row_first, first.col_first),
                is_ruled: true,
            });
        }
        if places.iter().all(|place| place.is_ruled)
            && let Some((row, col)) = worksheet.cells.keys().next()
        {
            places.push(Place {
                sheet: index,
                address: a1(*row, *col),
                is_ruled: false,
            });
        }
    }
    // The cells are looked at before any rule changes.
    for place in &places {
        let cell = range(&mut runtime, workbook, place)?;
        look(&mut runtime, cell, &mut refusals)?;
    }
    for (number, place) in places.iter().enumerate() {
        let cell = range(&mut runtime, workbook, place)?;
        let color = OmValue::Number(65_281.0 + number as f64);
        let tried = if place.is_ruled {
            try_rule(&mut runtime, workbook, cell, color, &mut refusals)
        } else {
            add_rules(&mut runtime, cell)
        };
        let sheet = place.sheet + 1;
        tried.map_err(|failure| {
            failed(format!(
                "{} of sheet {sheet}: {}",
                place.address, failure.message
            ))
        })?;
        // A cell far from the others gets the rules of this one.
        let target = Place {
            sheet: place.sheet,
            address: "XFA1048570".to_string(),
            is_ruled: true,
        };
        let target = range(&mut runtime, workbook, &target)?;
        if !paste(&mut runtime, cell, target, FORMATS, &mut refusals)? {
            continue;
        }
        let (source, copied) = (
            conditions(&mut runtime, cell)?,
            conditions(&mut runtime, target)?,
        );
        let (expected, found) = (count(&mut runtime, source)?, count(&mut runtime, copied)?);
        // Rules that say the same become one.
        if found > expected || found == 0.0 {
            return Err(failed(format!(
                "{} of sheet {sheet} has {expected} rules, and its copy {found}",
                place.address
            )));
        }
    }
    // The last worksheet with rules loses those of its first cell.
    if let Some(place) = places.iter().rfind(|place| place.is_ruled) {
        let cell = range(&mut runtime, workbook, place)?;
        let rules = conditions(&mut runtime, cell)?;
        runtime.dispatch_invoke(rules, "Delete", &[])?;
        if count(&mut runtime, rules)? != 0.0 {
            return Err(failed("rules are left after Delete"));
        }
    }

    let output = save(&runtime, workbook)?;
    let (mut reopened, reopened_workbook) =
        open(&output).map_err(|error| failed(format!("reopen: {}", error.message)))?;
    let (expected, found) = (
        rules(&runtime, workbook)?,
        rules(&reopened, reopened_workbook)?,
    );
    if let Some((expected, found)) = expected
        .iter()
        .zip(&found)
        .find(|(expected, found)| expected != found)
    {
        return Err(failed(format!("expected {expected}, found {found}")));
    }
    if let Some(difference) = first_difference(
        &cells(&runtime, workbook)?,
        &cells(&reopened, reopened_workbook)?,
    ) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    let mut ignored = Vec::new();
    for place in &places {
        let cell = range(&mut runtime, workbook, place)?;
        let expected = look(&mut runtime, cell, &mut ignored)?;
        let cell = range(&mut reopened, reopened_workbook, place)?;
        let found = look(&mut reopened, cell, &mut ignored)?;
        if expected != found {
            return Err(failed(format!(
                "{} of sheet {} looks like {found:?} instead of {expected:?}",
                place.address,
                place.sheet + 1
            )));
        }
    }
    Ok(Probe {
        output: Some(output),
        refusals,
        ..Probe::default()
    })
}
