//! Reading, changing, moving, copying, and deleting the links, notes, and threaded comments that a
//! workbook has, and giving cells of every workbook new ones. Sparklines go with their cells, too.

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmErrorCode, OmResult, OmValue, SheetKind, WorkbookHandle};

use super::formats::worksheet_object;
use super::tables::{is_refusal, object, paste, text};
use super::{Failure, Probe, a1, cells, failed, first_difference, open, reopen, save};

const LINK_MEMBERS: [&str; 7] = [
    "Address",
    "SubAddress",
    "ScreenTip",
    "TextToDisplay",
    "EmailSubject",
    "Type",
    "Range",
];
const NOTE_MEMBERS: [&str; 6] = ["Author", "Visible", "Text", "Parent", "Next", "Previous"];
const THREAD_MEMBERS: [&str; 8] = [
    "Author", "Date", "Next", "Parent", "Previous", "Replies", "Resolved", "Text",
];

/// The most links, notes, threads, and sparklines of a worksheet that are tried one by one.
const MOST_TRIED: usize = 40;

/// A cell that is far from all others.
const FAR_CELL: &str = "XFA1048570";

/// The links, notes, threads, and sparklines of all worksheets, as far as saving keeps them.
fn annotations(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Vec<String>> {
    let state = runtime.workbook_state(workbook)?;
    let mut found = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let worksheet = state.worksheet_data_for_sheet(sheet.id)?;
        let (links, notes) = (worksheet.hyperlinks(), worksheet.notes());
        found.push(format!(
            "sheet {} has {} links and {} notes",
            index + 1,
            links.len(),
            notes.len()
        ));
        for link in links {
            let (address, place) = (&link.address, &link.sub_address);
            let (range, tip) = (link.range, &link.screen_tip);
            found.push(format!(
                "sheet {}: {range:?} leads to {address:?} at {place:?} with {tip:?}",
                index + 1
            ));
        }
        for group in worksheet.sparkline_groups() {
            found.push(format!(
                "sheet {}: {:?} with dates {:?} for {:?}",
                index + 1,
                group.sparklines,
                group.dates,
                group.look
            ));
        }
        for note in notes {
            // A note without a box gets one when it has to show.
            let has_box = note.shape.is_some() || note.position.is_none() || note.is_visible;
            found.push(format!(
                "sheet {}: {:?} by {:?} says {:?}, visible {}, threaded {}, box {has_box}",
                index + 1,
                note.cell,
                note.author,
                note.runs,
                note.is_visible,
                note.is_threaded
            ));
            let Some(thread) = &note.thread else {
                continue;
            };
            for comment in thread.comments() {
                // An author has the id under which the workbook knows him or her.
                let person = &comment.person;
                found.push(format!(
                    "sheet {}: {:?} has {:?} of {:?} by {:?} ({:?}, {:?}) says {:?}, done {}",
                    index + 1,
                    note.cell,
                    comment.id,
                    comment.date,
                    person.name,
                    person.user_id,
                    person.provider_id,
                    comment.text,
                    thread.is_done
                ));
            }
        }
    }
    Ok(found)
}

fn range(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    address: &str,
) -> Result<ObjectHandle, Failure> {
    object(runtime.dispatch_invoke(sheet, "Range", &[text(address)])?)
}

fn count(runtime: &mut ExcelRuntime, objects: ObjectHandle) -> Result<usize, Failure> {
    match runtime.dispatch_get(objects, "Count", &[])? {
        OmValue::Number(count) => Ok(count as usize),
        other => Err(failed(format!("Count is {other:?}"))),
    }
}

/// Gives the first link of a cell another tip and copies the cell.
fn try_link(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    index: usize,
    refusals: &mut Vec<String>,
) -> Result<(), Failure> {
    let links = object(runtime.dispatch_get(sheet, "Hyperlinks", &[])?)?;
    let number = OmValue::Number((index + 1) as f64);
    let link = object(runtime.dispatch_invoke(links, "Item", &[number])?)?;
    let mut read = Vec::new();
    for member in LINK_MEMBERS {
        read.push(runtime.dispatch_get(link, member, &[])?);
    }
    runtime.dispatch_set(link, "ScreenTip", text("Tip & \"more\""), &[])?;
    let leads_somewhere = read[..2].iter().any(|target| *target != text(""));
    if index % 2 == 1 && leads_somewhere {
        // The address is another one, and then the same again.
        for address in [text("https://example.com/other"), read[0].clone()] {
            match runtime.dispatch_set(link, "Address", address, &[]) {
                // A link to a place in the workbook has no address to go back to.
                Err(error) if read[0] != text("") => return Err(error.into()),
                _ => {}
            }
        }
    }
    let source = object(runtime.dispatch_get(link, "Range", &[])?)?;
    let one = OmValue::Number(1.0);
    let first = object(runtime.dispatch_get(source, "Cells", &[one.clone(), one])?)?;
    let target = range(runtime, sheet, FAR_CELL)?;
    let all = OmValue::Number(-4104.0);
    if paste(runtime, first, target, all, refusals)? {
        let copied = object(runtime.dispatch_get(target, "Hyperlinks", &[])?)?;
        let number = OmValue::Number(1.0);
        let copied = object(runtime.dispatch_invoke(copied, "Item", &[number])?)?;
        for (member, expected) in LINK_MEMBERS[..2].iter().zip(&read) {
            let found = runtime.dispatch_get(copied, member, &[])?;
            if found != *expected {
                return Err(failed(format!("{member} {expected:?} became {found:?}")));
            }
        }
    }
    Ok(())
}

/// Adds to the text of a note, shows it, and copies it to a cell of its own. Every third note is
/// deleted, and every other one is cut.
fn try_note(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    address: &str,
    index: usize,
    refusals: &mut Vec<String>,
) -> Result<(), Failure> {
    let cell = range(runtime, sheet, address)?;
    let note = object(runtime.dispatch_get(cell, "Comment", &[])?)?;
    for member in NOTE_MEMBERS {
        runtime.dispatch_get(note, member, &[])?;
    }
    let old = runtime.dispatch_invoke(note, "Text", &[])?;
    let OmValue::Text(old) = old else {
        return Err(failed(format!("Text is {old:?}")));
    };
    let arguments = [text("<&> "), OmValue::Number(1.0), OmValue::Bool(false)];
    let new = runtime.dispatch_invoke(note, "Text", &arguments)?;
    if new != text(&format!("<&> {old}")) {
        return Err(failed(format!("{old:?} became {new:?}")));
    }
    runtime.dispatch_set(note, "Visible", OmValue::Bool(index.is_multiple_of(2)), &[])?;
    let target = range(runtime, sheet, FAR_CELL)?;
    let notes = OmValue::Number(-4144.0);
    if paste(runtime, cell, target, notes, refusals)? {
        let copied = object(runtime.dispatch_get(target, "Comment", &[])?)?;
        if runtime.dispatch_invoke(copied, "Text", &[])? != new {
            return Err(failed(format!("the note of {address} was not copied")));
        }
    }
    match index % 3 {
        0 => {
            runtime.dispatch_invoke(note, "Delete", &[])?;
        }
        1 => {
            let place = format!("XEZ{}", 1_048_000 + index);
            let target = range(runtime, sheet, &place)?;
            match runtime.dispatch_invoke(cell, "Cut", &[OmValue::Object(target)]) {
                Ok(_) => {
                    let parent = object(runtime.dispatch_get(note, "Parent", &[])?)?;
                    let row = runtime.dispatch_get(parent, "Row", &[])?;
                    if row != OmValue::Number((1_048_000 + index) as f64) {
                        return Err(failed(format!("the note went to row {row:?}")));
                    }
                }
                Err(error) => {
                    let failure = Failure::from(error);
                    if !is_refusal(&failure) {
                        return Err(failure);
                    }
                    refusals.push(failure.message);
                }
            }
        }
        _ => {}
    }
    Ok(())
}

/// The text of a threaded comment and those of its replies.
fn thread_texts(
    runtime: &mut ExcelRuntime,
    comment: ObjectHandle,
) -> Result<Vec<OmValue>, Failure> {
    let mut texts = vec![runtime.dispatch_invoke(comment, "Text", &[])?];
    let replies = object(runtime.dispatch_get(comment, "Replies", &[])?)?;
    for index in 1..=count(runtime, replies)? {
        let number = OmValue::Number(index as f64);
        let reply = object(runtime.dispatch_invoke(replies, "Item", &[number])?)?;
        texts.push(runtime.dispatch_invoke(reply, "Text", &[])?);
    }
    Ok(texts)
}

/// Adds to the text of a threaded comment, replies to it, resolves it, and copies it to a cell of
/// its own. Every third one is deleted.
fn try_thread(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    address: &str,
    index: usize,
    refusals: &mut Vec<String>,
) -> Result<(), Failure> {
    let cell = range(runtime, sheet, address)?;
    let comment = object(runtime.dispatch_get(cell, "CommentThreaded", &[])?)?;
    for member in THREAD_MEMBERS {
        runtime.dispatch_get(comment, member, &[])?;
    }
    let mut expected = thread_texts(runtime, comment)?;
    let OmValue::Text(old) = &expected[0] else {
        return Err(failed(format!("Text is {:?}", expected[0])));
    };
    let new = text(&format!("<&> {old}"));
    let arguments = [text("<&> "), OmValue::Number(1.0), OmValue::Bool(false)];
    runtime.dispatch_invoke(comment, "Text", &arguments)?;
    expected[0] = new;
    runtime.dispatch_set(comment, "Resolved", OmValue::Bool(false), &[])?;
    runtime.dispatch_invoke(comment, "AddReply", &[text("Seen & \"kept\"")])?;
    expected.push(text("Seen & \"kept\""));
    runtime.dispatch_set(comment, "Resolved", OmValue::Bool(true), &[])?;
    let target = range(runtime, sheet, FAR_CELL)?;
    let notes = OmValue::Number(-4144.0);
    if paste(runtime, cell, target, notes, refusals)? {
        let copied = object(runtime.dispatch_get(target, "CommentThreaded", &[])?)?;
        if thread_texts(runtime, copied)? != expected {
            return Err(failed(format!("the thread of {address} was not copied")));
        }
    }
    if index.is_multiple_of(3) {
        runtime.dispatch_invoke(comment, "Delete", &[])?;
    }
    Ok(())
}

/// Copies the cell of a sparkline beside it and to another place. Every third one is cut then.
fn try_sparkline(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
    place: (usize, (u32, u32)),
    refusals: &mut Vec<String>,
) -> Result<(), Failure> {
    let (index, (row, column)) = place;
    let count = |runtime: &ExcelRuntime| -> OmResult<usize> {
        let state = runtime.workbook_state(workbook)?;
        let worksheets = state.worksheets().iter();
        let worksheets =
            worksheets.filter_map(|sheet| state.worksheet_data_for_sheet(sheet.id).ok());
        let groups = worksheets.flat_map(|worksheet| worksheet.sparkline_groups());
        Ok(groups.map(|group| group.sparklines.len()).sum())
    };
    let cell = range(runtime, sheet, &a1(row, column))?;
    let before = count(runtime)?;
    let far = 1_047_000 + index as u32;
    let mut copies = 0;
    for target in [a1(far, column), format!("XEV{far}:XEW{far}")] {
        let target = range(runtime, sheet, &target)?;
        let size = runtime.dispatch_get(target, "Count", &[])?;
        if paste(runtime, cell, target, OmValue::Number(-4104.0), refusals)? {
            copies += if size == OmValue::Number(1.0) { 1 } else { 2 };
        }
    }
    if index.is_multiple_of(3) {
        let target = range(runtime, sheet, &format!("XEU{far}"))?;
        if let Err(error) = runtime.dispatch_invoke(cell, "Cut", &[OmValue::Object(target)]) {
            let failure = Failure::from(error);
            if !is_refusal(&failure) {
                return Err(failure);
            }
            refusals.push(failure.message);
        }
    }
    let after = count(runtime)?;
    if after != before + copies {
        return Err(failed(format!(
            "{copies} copies made {after} sparklines of {before}"
        )));
    }
    Ok(())
}

/// Gives a cell without them a link and a note, and the cell beside it a threaded comment.
fn annotate(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    address: &str,
    beside: &str,
) -> Result<(), Failure> {
    let cell = range(runtime, sheet, address)?;
    let links = object(runtime.dispatch_get(sheet, "Hyperlinks", &[])?)?;
    let before = count(runtime, links)?;
    let arguments = [
        OmValue::Object(cell),
        text("https://example.com/a?b=1&c=2"),
        text("place"),
    ];
    runtime.dispatch_invoke(links, "Add", &arguments)?;
    if count(runtime, links)? != before + 1 {
        return Err(failed("Hyperlinks.Add did not add a link"));
    }
    runtime.dispatch_invoke(cell, "AddComment", &[text("One\ntwo & <three>")])?;
    let cell = range(runtime, sheet, beside)?;
    let comment = runtime.dispatch_invoke(cell, "AddCommentThreaded", &[text("One\ntwo & <3>")])?;
    runtime.dispatch_invoke(object(comment)?, "AddReply", &[text(" yes ")])?;
    Ok(())
}

/// Tries the links, notes, threads, and sparklines of all worksheets, and new ones, with a row
/// inserted in between. The saved file must read back alike.
pub(super) fn annotate_cells(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut refusals = Vec::new();
    let state = runtime.workbook_state(workbook)?;
    let mut places = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let worksheet = state.worksheet_data_for_sheet(sheet.id)?;
        let links = worksheet.hyperlinks().len();
        let notes = worksheet.notes().iter();
        let notes = notes
            .filter(|note| !note.is_threaded)
            .map(|note| a1(note.cell.0, note.cell.1))
            .collect::<Vec<_>>();
        let threads = worksheet
            .threads()
            .map(|(note, _)| a1(note.cell.0, note.cell.1))
            .collect::<Vec<_>>();
        let groups = worksheet.sparkline_groups().iter();
        let sparklines = groups.flat_map(|group| &group.sparklines);
        let sparklines = sparklines
            .map(|sparkline| sparkline.cell)
            .collect::<Vec<_>>();
        let has_any = links + worksheet.notes().len() + sparklines.len() > 0;
        if places.is_empty() || has_any {
            places.push((index, links, notes, threads, sparklines));
        }
    }
    let application = runtime.root_application();
    runtime.dispatch_set(application, "UserName", text("Ann & Bob"), &[])?;
    for (index, links, notes, threads, sparklines) in places {
        let on_sheet = |failure: Failure| Failure {
            message: format!("sheet {}: {}", index + 1, failure.message),
            ..failure
        };
        let sheet = worksheet_object(&mut runtime, workbook, index)?;
        for link in 0..links.min(MOST_TRIED) {
            try_link(&mut runtime, sheet, link, &mut refusals).map_err(on_sheet)?;
        }
        for (position, address) in notes.iter().take(MOST_TRIED).enumerate() {
            try_note(&mut runtime, sheet, address, position, &mut refusals)
                .map_err(|failure| failed(format!("{address}: {}", failure.message)))
                .map_err(on_sheet)?;
        }
        for (position, address) in threads.iter().take(MOST_TRIED).enumerate() {
            try_thread(&mut runtime, sheet, address, position, &mut refusals)
                .map_err(|failure| failed(format!("{address}: {}", failure.message)))
                .map_err(on_sheet)?;
        }
        for (position, cell) in sparklines.into_iter().take(MOST_TRIED).enumerate() {
            let place = (position, cell);
            try_sparkline(&mut runtime, workbook, sheet, place, &mut refusals)
                .map_err(|failure| failed(format!("{cell:?}: {}", failure.message)))
                .map_err(on_sheet)?;
        }
        annotate(&mut runtime, sheet, "XEX1048001", "XEY1048001").map_err(on_sheet)?;
        // What was changed must also follow the edits after it.
        let before = annotations(&runtime, workbook)?;
        let row = object(runtime.dispatch_get(sheet, "Rows", &[OmValue::Number(2.0)])?)?;
        match runtime.dispatch_invoke(row, "Insert", &[]) {
            Ok(_) => {}
            Err(error) => {
                // Arrays and data tables go apart no more than pivot tables do.
                let is_whole = error.code == OmErrorCode::InvalidState;
                let failure = Failure::from(error);
                if !is_whole && !is_refusal(&failure) {
                    return Err(on_sheet(failure));
                }
                if before != annotations(&runtime, workbook)? {
                    return Err(on_sheet(failed("Insert was refused half-way")));
                }
                refusals.push(failure.message);
            }
        }
        annotate(&mut runtime, sheet, "XEX1048003", "XEY1048003").map_err(on_sheet)?;
    }

    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    let (expected, found) = (
        annotations(&runtime, workbook)?,
        annotations(&reopened, reopened_workbook)?,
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
    Ok(Probe {
        output: Some(output),
        refusals,
        ..Probe::default()
    })
}
