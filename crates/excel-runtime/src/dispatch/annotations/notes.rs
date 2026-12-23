//! `Comments` and `Comment`, which are notes. Those that only tell what a threaded comment says are
//! left out, for that is a `CommentThreaded`.

use super::super::super::ExcelRuntime;
use super::super::arguments::{
    Place, argument, at_most, bool_arg, integer_arg, no_arguments, number, position, refused,
};
use super::{AnnotationPart, ensure_length, not_implemented, optional_text};
use excel_model::{Note, WorksheetData, text_length, text_part};
use office_common::{OmError, OmResult, OmValue, Rect};

/// The most characters that a cell, and so a note, can have.
pub(super) const LONGEST_TEXT: usize = 32_767;

/// The most characters that `NoteText` takes or gives at once.
const LONGEST_PART: usize = 255;

/// The place in a text, counted from 0, that an argument counts from 1.
fn start_arg(args: &[OmValue], index: usize, label: &str) -> OmResult<Option<usize>> {
    let label = format!("{label} Start");
    argument(args, index)
        .map(|value| {
            usize::try_from(integer_arg(value, &label)?)
                .ok()
                .and_then(|start| start.checked_sub(1))
                .ok_or_else(|| refused(&label, "must be at least 1"))
        })
        .transpose()
}

/// Text that comes in the place of `length` characters from `start`, which counts from 0.
pub(super) struct TextEdit {
    pub(super) start: usize,
    pub(super) length: usize,
    pub(super) text: String,
}

/// What `Text` with its arguments `Text`, `Start`, and `Overwrite` does to the text of a comment.
/// Nothing where `Text` is left out.
pub(super) fn text_edit(old: &str, args: &[OmValue], label: &str) -> OmResult<Option<TextEdit>> {
    at_most(label, args, 3)?;
    let Some(text) = optional_text(args, 0, &format!("{label} Text"))? else {
        return Ok(None);
    };
    let start = start_arg(args, 1, label)?;
    let overwrites = argument(args, 2)
        .map(|value| bool_arg(value, &format!("{label} Overwrite")))
        .transpose()?
        .unwrap_or(true);
    let total = text_length(old);
    let (start, length) = match start {
        None => (0, total),
        Some(start) if !overwrites => (start, 0),
        // The documentation does not tell whether the text after the new one stays.
        Some(start) if start.saturating_add(text_length(&text)) < total => {
            return Err(OmError::unsupported(format!(
                "{label} overwrites text only where the new text reaches the end of the old one"
            )));
        }
        Some(start) => (start, total),
    };
    Ok(Some(TextEdit {
        start,
        length,
        text,
    }))
}

/// The notes that are not threaded comments.
fn plain_notes(worksheet: &WorksheetData) -> impl Iterator<Item = &Note> {
    worksheet.notes().iter().filter(|note| !note.is_threaded)
}

impl ExcelRuntime {
    fn note(&self, place: Place, key: u32) -> OmResult<&Note> {
        self.runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?
            .note(key)
            .ok_or_else(|| Self::gone("comment"))
    }

    fn note_keys(&self, place: Place) -> OmResult<Vec<u32>> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        Ok(plain_notes(worksheet).map(|note| note.key).collect())
    }

    fn store_note(&mut self, place: Place, note: Note) -> OmResult<()> {
        ensure_length(&note.text(), LONGEST_TEXT, "Comment.Text")?;
        let worksheet = self
            .editable_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?;
        let changed = worksheet.replace_note(note);
        self.finish_edit(place.workbook, changed)
    }

    fn new_note(&mut self, place: Place, cell: (u32, u32), text: &str) -> OmResult<u32> {
        ensure_length(text, LONGEST_TEXT, "Range.AddComment Text")?;
        let note = Note::new(cell, &self.user_name, text);
        let key = self
            .editable_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?
            .add_note(note);
        self.finish_edit(place.workbook, true)?;
        Ok(key)
    }

    /// The one cell of a range that a comment can go to, for it has none yet.
    pub(super) fn cell_without_note(
        &mut self,
        place: Place,
        areas: &[Rect],
        label: &str,
    ) -> OmResult<(u32, u32)> {
        let worksheet = self
            .editable_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        let merges = &worksheet.structural_owners.merged_ranges;
        let cell = match areas {
            [rect] if merges.contains(rect) => (rect.row_first, rect.col_first),
            [rect] if rect.width() == 1 && rect.height() == 1 => {
                let cell = (rect.row_first, rect.col_first);
                let is_hidden = merges.iter().any(|merge| {
                    merge.contains(cell.0, cell.1) && (merge.row_first, merge.col_first) != cell
                });
                if is_hidden {
                    return Err(refused(label, "needs the first cell of merged cells"));
                }
                cell
            }
            _ => return Err(refused(label, "needs a single cell")),
        };
        if worksheet.note_at(cell).is_some() {
            return Err(OmError::invalid_state(format!(
                "{label} needs a cell without a comment"
            )));
        }
        Ok(cell)
    }

    /// `Range.AddComment` with `Text`, on one cell without a note.
    pub(super) fn add_comment(
        &mut self,
        place: Place,
        areas: &[Rect],
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "Range.AddComment";
        at_most(LABEL, args, 1)?;
        let text = optional_text(args, 0, &format!("{LABEL} Text"))?.unwrap_or_default();
        let cell = self.cell_without_note(place, areas, LABEL)?;
        let key = self.new_note(place, cell, &text)?;
        Ok(self.annotation(place, AnnotationPart::Comment(key)))
    }

    /// `Range.NoteText` with `Text`, `Start`, and `Length`, for the first cell. It gives the text
    /// where `Text` is left out.
    pub(super) fn note_text(
        &mut self,
        place: Place,
        first: Rect,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "Range.NoteText";
        at_most(LABEL, args, 3)?;
        let cell = (first.row_first, first.col_first);
        let new = optional_text(args, 0, &format!("{LABEL} Text"))?;
        let start = start_arg(args, 1, LABEL)?.unwrap_or(0);
        let length = argument(args, 2)
            .map(|value| {
                let label = format!("{LABEL} Length");
                usize::try_from(integer_arg(value, &label)?)
                    .map_err(|_| refused(&label, "must not be negative"))
            })
            .transpose()?;
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        let note = worksheet.note_at(cell).cloned();
        if note.as_ref().is_some_and(|note| note.is_threaded) {
            return Err(OmError::unsupported(
                "Range.NoteText is not supported for threaded comments",
            ));
        }
        let Some(new) = new else {
            let text = note.map(|note| note.text()).unwrap_or_default();
            let length = length.map_or(LONGEST_PART, |length| length.min(LONGEST_PART));
            return Ok(OmValue::Text(text_part(&text, start, length).to_string()));
        };
        ensure_length(&new, LONGEST_PART, &format!("{LABEL} Text"))?;
        match note {
            Some(mut note) => {
                note.replace_text(start, length.unwrap_or(LONGEST_TEXT), &new);
                self.store_note(place, note)?;
            }
            None if new.is_empty() => {}
            None => {
                self.new_note(place, cell, &new)?;
            }
        }
        Ok(OmValue::Text(new))
    }

    pub(super) fn comment_item(&mut self, place: Place, args: &[OmValue]) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "Comments.Item takes one Index argument",
            ));
        };
        let keys = self.note_keys(place)?;
        let index = position(index, "Comments.Item Index", keys.len())?;
        Ok(self.annotation(place, AnnotationPart::Comment(keys[index])))
    }

    pub(super) fn get_comments(
        &mut self,
        place: Place,
        member: &str,
        label: &str,
    ) -> OmResult<OmValue> {
        match member {
            "Count" => Ok(number(self.note_keys(place)?.len() as u32)),
            "Parent" => Ok(OmValue::Object(
                self.register_worksheet_handle(place.workbook, place.sheet_id)
                    .0,
            )),
            _ => Err(not_implemented(label)),
        }
    }

    pub(super) fn get_comment(
        &mut self,
        place: Place,
        key: u32,
        member: &str,
        label: &str,
    ) -> OmResult<OmValue> {
        let note = self.note(place, key)?;
        match member {
            "Author" => Ok(OmValue::Text(note.author.clone())),
            "Visible" => Ok(OmValue::Bool(note.is_visible)),
            "Text" => Ok(OmValue::Text(note.text())),
            "Parent" => {
                let (row, col) = note.cell;
                self.range_of_rect(place, Rect::single_cell(row, col))
            }
            "Next" | "Previous" => {
                let keys = self.note_keys(place)?;
                let index = keys.iter().position(|found| *found == key);
                let other = index.and_then(|index| {
                    let index = if member == "Next" {
                        index.checked_add(1)
                    } else {
                        index.checked_sub(1)
                    };
                    keys.get(index?).copied()
                });
                Ok(other.map_or(OmValue::Empty, |key| {
                    self.annotation(place, AnnotationPart::Comment(key))
                }))
            }
            _ => Err(not_implemented(label)),
        }
    }

    pub(super) fn set_comment(
        &mut self,
        place: Place,
        key: u32,
        member: &str,
        value: &OmValue,
        label: &str,
    ) -> OmResult<()> {
        let mut note = self.note(place, key)?.clone();
        if member != "Visible" {
            return Err(OmError::unsupported(format!("{label} is not writable")));
        }
        note.is_visible = bool_arg(value, label)?;
        self.store_note(place, note)
    }

    pub(super) fn invoke_comment(
        &mut self,
        place: Place,
        key: u32,
        member: &str,
        args: &[OmValue],
        label: &str,
    ) -> OmResult<OmValue> {
        match member {
            "Delete" => {
                no_arguments(label, args)?;
                self.note(place, key)?;
                self.editable_workbook(place.workbook)?
                    .loaded
                    .state
                    .worksheet_data_for_sheet_mut(place.sheet_id)?
                    .remove_note(key);
                self.finish_edit(place.workbook, true)?;
                Ok(OmValue::Empty)
            }
            "Text" => self.comment_text(place, key, args, label),
            _ => {
                let part = AnnotationPart::Comment(key);
                self.dispatch_get_annotation(place.workbook, place.sheet_id, &part, member, args)
            }
        }
    }

    /// `Comment.Text` with `Text`, `Start`, and `Overwrite`. It gives the text that the note has
    /// after that.
    fn comment_text(
        &mut self,
        place: Place,
        key: u32,
        args: &[OmValue],
        label: &str,
    ) -> OmResult<OmValue> {
        let mut note = self.note(place, key)?.clone();
        let old = note.text();
        let Some(edit) = text_edit(&old, args, label)? else {
            return Ok(OmValue::Text(old));
        };
        note.replace_text(edit.start, edit.length, &edit.text);
        let text = note.text();
        self.store_note(place, note)?;
        Ok(OmValue::Text(text))
    }
}
