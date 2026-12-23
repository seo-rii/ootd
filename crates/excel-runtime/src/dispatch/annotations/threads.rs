//! `CommentsThreaded`, `CommentThreaded`, and `Author`: comments that people can reply to.

use super::super::super::ExcelRuntime;
use super::super::arguments::{Place, at_most, bool_arg, no_arguments, number, position, refused};
use super::notes::{LONGEST_TEXT, text_edit};
use super::{AnnotationPart, ensure_length, not_implemented, optional_text};
use crate::calc::{civil_from_days, days_from_civil};
use excel_model::{Note, Person, Thread, ThreadComment, derived_guid, text_length, text_part};
use office_common::{OmError, OmResult, OmValue, Rect, WorkbookHandle};
use std::collections::HashSet;
use std::sync::atomic::Ordering;

/// What the author of a comment is called where the application does not know its user.
const UNKNOWN_USER: &str = "Author";

/// A threaded comment: the note beside its thread, and its id.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ThreadPlace {
    note: u32,
    id: String,
}

/// A time in UTC as threaded comments have it, from seconds since 1970.
fn date_text(seconds: f64) -> String {
    let hundredths = (seconds * 100.0).floor() as i64;
    let (days, rest) = (
        hundredths.div_euclid(8_640_000),
        hundredths.rem_euclid(8_640_000),
    );
    let (year, month, day) = civil_from_days(days);
    let (minutes, rest) = (rest / 6_000, rest % 6_000);
    format!(
        "{year:04}-{month:02}-{day:02}T{:02}:{:02}:{:02}.{:02}",
        minutes / 60,
        minutes % 60,
        rest / 100,
        rest % 100
    )
}

/// The number of a date such as `2021-07-20T11:13:47.32`, which counts days since the end of 1899.
/// A time without a zone is in UTC, and the result is `offset` minutes later than that.
fn date_number(text: &str, offset: i32) -> Option<f64> {
    let (date, time) = text.trim().split_once('T')?;
    let mut parts = date.split('-');
    let mut part = || parts.next()?.parse::<u32>().ok();
    let (year, month, day) = (part()?, part()?, part()?);
    if !(1..=12).contains(&month) || !(1..=31).contains(&day) || year > 9_999 {
        return None;
    }
    let (time, zone) = match time.find(['Z', '+', '-']) {
        Some(at) => time.split_at(at),
        None => (time, "Z"),
    };
    let minutes = |text: &str| {
        let (hours, minutes) = text.split_once(':')?;
        let (hours, minutes) = (hours.parse::<u32>().ok()?, minutes.parse::<u32>().ok()?);
        (hours <= 24 && minutes < 60).then(|| f64::from(hours * 60 + minutes))
    };
    let zone = match zone.split_at(1) {
        ("Z", _) => 0.0,
        ("+", zone) => minutes(zone)?,
        (_, zone) => -minutes(zone)?,
    };
    let (time, seconds) = time.rsplit_once(':')?;
    let seconds = seconds.parse::<f64>().ok()?;
    if !(0.0..61.0).contains(&seconds) {
        return None;
    }
    let days = days_from_civil(i64::from(year), month, day) - days_from_civil(1899, 12, 30);
    let minutes = minutes(time)? - zone + f64::from(offset) + seconds / 60.0;
    Some(days as f64 + minutes / 1_440.0)
}

impl ExcelRuntime {
    /// The note beside a thread, the thread, and the comment in it.
    fn thread_comment(
        &self,
        place: Place,
        comment: &ThreadPlace,
    ) -> OmResult<(&Note, &Thread, &ThreadComment)> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        let found = worksheet.note(comment.note).and_then(|note| {
            let thread = note.thread.as_ref()?;
            Some((note, thread, thread.comment(&comment.id)?))
        });
        found.ok_or_else(|| Self::gone("comment"))
    }

    /// The comments of the worksheet, or the replies to one. A reply has none.
    fn thread_places(
        &self,
        place: Place,
        replies_to: Option<&ThreadPlace>,
    ) -> OmResult<Vec<ThreadPlace>> {
        let Some(comment) = replies_to else {
            let worksheet = self
                .runtime_workbook(place.workbook)?
                .worksheet(place.sheet_id)?;
            let threads = worksheet.threads();
            let first = threads.map(|(note, thread)| ThreadPlace {
                note: note.key,
                id: thread.first.id.clone(),
            });
            return Ok(first.collect());
        };
        let (_, thread, found) = self.thread_comment(place, comment)?;
        let replies = thread.replies.iter();
        let replies = replies.filter(|_| found.id == thread.first.id);
        let replies = replies.map(|reply| ThreadPlace {
            note: comment.note,
            id: reply.id.clone(),
        });
        Ok(replies.collect())
    }

    /// Makes ids for comments that no thread of the workbook has.
    pub(crate) fn comment_ids(
        &self,
        workbook: WorkbookHandle,
    ) -> OmResult<impl FnMut() -> String + '_> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let mut known = HashSet::new();
        for sheet in state.worksheets() {
            if let Ok(worksheet) = state.worksheet_data_for_sheet(sheet.id) {
                let comments = worksheet
                    .threads()
                    .flat_map(|(_, thread)| thread.comments());
                known.extend(comments.map(|comment| comment.id.to_ascii_uppercase()));
            }
        }
        let seed = self.environment.initial_random_state().to_le_bytes();
        let time = self.environment.unix_seconds().unwrap_or_default();
        let time = time.to_le_bytes();
        Ok(move || {
            loop {
                let count = self.comment_count.fetch_add(1, Ordering::Relaxed);
                let id = derived_guid([&count.to_le_bytes()[..], &time, &seed]);
                if known.insert(id.clone()) {
                    return id;
                }
            }
        })
    }

    /// A comment that the user of the application writes now.
    fn written_comment(&self, place: Place, text: &str) -> OmResult<ThreadComment> {
        let name = match self.user_name.trim() {
            "" => UNKNOWN_USER,
            name => name,
        };
        Ok(ThreadComment {
            id: self.comment_ids(place.workbook)?(),
            person: Person {
                id: derived_guid([b"person".as_slice(), name.as_bytes()]),
                name: name.to_string(),
                user_id: Some(name.to_string()),
                provider_id: Some("None".to_string()),
            },
            date: self.environment.unix_seconds().map(date_text),
            text: text.to_string(),
            position: None,
        })
    }

    fn store_thread(&mut self, place: Place, key: u32, thread: Thread) -> OmResult<()> {
        let worksheet = self
            .editable_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?;
        let mut note = worksheet
            .note(key)
            .ok_or_else(|| Self::gone("comment"))?
            .clone();
        note.set_thread(thread);
        let changed = worksheet.replace_note(note);
        self.finish_edit(place.workbook, changed)
    }

    /// `Range.CommentThreaded`, that of the first cell.
    pub(super) fn thread_at(&mut self, place: Place, first: Rect) -> OmResult<OmValue> {
        let note = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?
            .note_at((first.row_first, first.col_first));
        let found = note.and_then(|note| Some((note.key, note.thread.as_ref()?.first.id.clone())));
        Ok(found.map_or(OmValue::Empty, |(note, id)| {
            self.annotation(
                place,
                AnnotationPart::CommentThreaded(ThreadPlace { note, id }),
            )
        }))
    }

    /// `Range.AddCommentThreaded` with `Text`, on one cell without a comment or a note.
    pub(super) fn add_thread(
        &mut self,
        place: Place,
        areas: &[Rect],
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "Range.AddCommentThreaded";
        at_most(LABEL, args, 1)?;
        let text = optional_text(args, 0, &format!("{LABEL} Text"))?
            .ok_or_else(|| OmError::invalid_argument(format!("{LABEL} needs a Text")))?;
        ensure_length(&text, LONGEST_TEXT, &format!("{LABEL} Text"))?;
        let cell = self.cell_without_note(place, areas, LABEL)?;
        let first = self.written_comment(place, &text)?;
        let id = first.id.clone();
        let thread = Thread {
            first,
            ..Thread::default()
        };
        let note = self
            .editable_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?
            .add_note(Note::of_thread(cell, thread));
        self.finish_edit(place.workbook, true)?;
        let part = AnnotationPart::CommentThreaded(ThreadPlace { note, id });
        Ok(self.annotation(place, part))
    }

    pub(super) fn thread_item(
        &mut self,
        place: Place,
        replies_to: Option<&ThreadPlace>,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "CommentsThreaded.Item takes one Index argument",
            ));
        };
        let mut places = self.thread_places(place, replies_to)?;
        let index = position(index, "CommentsThreaded.Item Index", places.len())?;
        let part = AnnotationPart::CommentThreaded(places.swap_remove(index));
        Ok(self.annotation(place, part))
    }

    pub(super) fn get_threads(
        &mut self,
        place: Place,
        replies_to: Option<&ThreadPlace>,
        member: &str,
        label: &str,
    ) -> OmResult<OmValue> {
        match (member, replies_to) {
            ("Count", _) => Ok(number(self.thread_places(place, replies_to)?.len() as u32)),
            ("Parent", Some(comment)) => {
                let part = AnnotationPart::CommentThreaded(comment.clone());
                Ok(self.annotation(place, part))
            }
            ("Parent", None) => Ok(OmValue::Object(
                self.register_worksheet_handle(place.workbook, place.sheet_id)
                    .0,
            )),
            _ => Err(not_implemented(label)),
        }
    }

    pub(super) fn get_thread_comment(
        &mut self,
        place: Place,
        comment: &ThreadPlace,
        member: &str,
        label: &str,
    ) -> OmResult<OmValue> {
        let offset = self.environment.utc_offset_minutes;
        let (note, thread, found) = self.thread_comment(place, comment)?;
        let is_first = found.id == thread.first.id;
        match member {
            "Author" => Ok(self.annotation(place, AnnotationPart::Author(comment.clone()))),
            "Date" => {
                let date = found.date.as_deref();
                let date = date.and_then(|date| date_number(date, offset));
                Ok(date.map_or(OmValue::Empty, OmValue::Number))
            }
            "Resolved" => Ok(OmValue::Bool(thread.is_done)),
            "Text" => Ok(OmValue::Text(found.text.clone())),
            "Replies" => {
                let part = AnnotationPart::CommentsThreaded(Some(comment.clone()));
                Ok(self.annotation(place, part))
            }
            "Parent" if is_first => {
                let (row, col) = note.cell;
                self.range_of_rect(place, Rect::single_cell(row, col))
            }
            "Parent" => {
                let part = AnnotationPart::CommentThreaded(ThreadPlace {
                    note: note.key,
                    id: thread.first.id.clone(),
                });
                Ok(self.annotation(place, part))
            }
            "Next" | "Previous" => {
                let first = ThreadPlace {
                    note: note.key,
                    id: thread.first.id.clone(),
                };
                let mut places = self.thread_places(place, (!is_first).then_some(&first))?;
                let index = places.iter().position(|found| found == comment);
                let other = index.and_then(|index| {
                    if member == "Next" {
                        index.checked_add(1).filter(|index| *index < places.len())
                    } else {
                        index.checked_sub(1)
                    }
                });
                Ok(other.map_or(OmValue::Empty, |index| {
                    let part = AnnotationPart::CommentThreaded(places.swap_remove(index));
                    self.annotation(place, part)
                }))
            }
            _ => Err(not_implemented(label)),
        }
    }

    pub(super) fn set_thread_comment(
        &mut self,
        place: Place,
        comment: &ThreadPlace,
        member: &str,
        value: &OmValue,
        label: &str,
    ) -> OmResult<()> {
        let (note, thread, found) = self.thread_comment(place, comment)?;
        if member != "Resolved" {
            return Err(OmError::unsupported(format!("{label} is not writable")));
        }
        if found.id != thread.first.id {
            return Err(refused(label, "belongs to the first comment of a thread"));
        }
        let thread = Thread {
            is_done: bool_arg(value, label)?,
            ..thread.clone()
        };
        let key = note.key;
        self.store_thread(place, key, thread)
    }

    pub(super) fn invoke_thread_comment(
        &mut self,
        place: Place,
        comment: &ThreadPlace,
        member: &str,
        args: &[OmValue],
        label: &str,
    ) -> OmResult<OmValue> {
        match member {
            "AddReply" => self.add_reply(place, comment, args, label),
            "Delete" => {
                no_arguments(label, args)?;
                let (_, thread, found) = self.thread_comment(place, comment)?;
                if found.id != thread.first.id {
                    let mut thread = thread.clone();
                    thread.replies.retain(|reply| reply.id != comment.id);
                    self.store_thread(place, comment.note, thread)?;
                    return Ok(OmValue::Empty);
                }
                self.editable_workbook(place.workbook)?
                    .loaded
                    .state
                    .worksheet_data_for_sheet_mut(place.sheet_id)?
                    .remove_note(comment.note);
                self.finish_edit(place.workbook, true)?;
                Ok(OmValue::Empty)
            }
            "Text" => {
                let (_, thread, found) = self.thread_comment(place, comment)?;
                let old = &found.text;
                let Some(edit) = text_edit(old, args, label)? else {
                    return Ok(OmValue::Text(old.clone()));
                };
                let end = edit.start.saturating_add(edit.length);
                let text = [
                    text_part(old, 0, edit.start),
                    &edit.text,
                    text_part(old, end, text_length(old)),
                ]
                .concat();
                ensure_length(&text, LONGEST_TEXT, label)?;
                let mut thread = thread.clone();
                for found in thread.comments_mut() {
                    if found.id == comment.id {
                        found.text.clone_from(&text);
                    }
                }
                self.store_thread(place, comment.note, thread)?;
                Ok(OmValue::Text(text))
            }
            _ => {
                let part = AnnotationPart::CommentThreaded(comment.clone());
                self.dispatch_get_annotation(place.workbook, place.sheet_id, &part, member, args)
            }
        }
    }

    /// `CommentThreaded.AddReply` with `Text`. A reply to a reply goes to the same thread.
    fn add_reply(
        &mut self,
        place: Place,
        comment: &ThreadPlace,
        args: &[OmValue],
        label: &str,
    ) -> OmResult<OmValue> {
        at_most(label, args, 1)?;
        let text = optional_text(args, 0, &format!("{label} Text"))?.unwrap_or_default();
        ensure_length(&text, LONGEST_TEXT, &format!("{label} Text"))?;
        let (_, thread, _) = self.thread_comment(place, comment)?;
        if thread.is_done {
            return Err(OmError::invalid_state(format!(
                "{label} needs a thread that is not resolved"
            )));
        }
        let mut thread = thread.clone();
        let reply = self.written_comment(place, &text)?;
        let part = AnnotationPart::CommentThreaded(ThreadPlace {
            note: comment.note,
            id: reply.id.clone(),
        });
        thread.replies.push(reply);
        self.store_thread(place, comment.note, thread)?;
        Ok(self.annotation(place, part))
    }

    pub(super) fn get_author(
        &mut self,
        place: Place,
        comment: &ThreadPlace,
        member: &str,
        label: &str,
    ) -> OmResult<OmValue> {
        let (_, _, found) = self.thread_comment(place, comment)?;
        let person = &found.person;
        let text = |text: &Option<String>| OmValue::Text(text.clone().unwrap_or_default());
        match member {
            "Name" | "_Default" => Ok(OmValue::Text(person.name.clone())),
            "ProviderID" => Ok(text(&person.provider_id)),
            "UserID" => Ok(text(&person.user_id)),
            "Parent" => {
                let part = AnnotationPart::CommentThreaded(comment.clone());
                Ok(self.annotation(place, part))
            }
            _ => Err(not_implemented(label)),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_are_written_and_read_in_utc() {
        assert_eq!(date_text(0.0), "1970-01-01T00:00:00.00");
        assert_eq!(date_text(1_626_779_627.329), "2021-07-20T11:13:47.32");
        let number = date_number("2021-07-20T11:13:47.32", 0).expect("date");
        let time = f64::from(11 * 3_600 + 13 * 60) + 47.32;
        assert!((number - (44_397.0 + time / 86_400.0)).abs() < 1e-9);
        for (text, offset) in [
            ("2021-07-20T11:13:47.32Z", 0),
            ("2021-07-20T20:13:47.32+09:00", 0),
            ("2021-07-20T06:43:47.32-04:30", 0),
            ("2021-07-20T02:13:47.32", 540),
        ] {
            let same = date_number(text, offset).expect(text);
            assert!((number - same).abs() < 1e-9, "{text}: {same}");
        }
        for text in [
            "",
            "2021-07-20",
            "2021-13-20T00:00:00",
            "2021-07-20T00:00",
            "2021-07-20T00:00:99",
            "T::",
        ] {
            assert_eq!(date_number(text, 0), None, "{text}");
        }
    }
}
