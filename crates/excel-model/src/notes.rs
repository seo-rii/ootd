//! Notes, which `Comment` stands for: text in a box that belongs to one cell.

use crate::{CopyPath, Thread, WorksheetData};
use office_common::Rect;

/// One property of a run's font, such as `sz` with a `val`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NoteRunProperty {
    pub name: String,
    pub attributes: Vec<(String, String)>,
}

impl NoteRunProperty {
    fn new(name: &str, attribute: (&str, &str)) -> Self {
        Self {
            name: name.to_string(),
            attributes: vec![(attribute.0.to_string(), attribute.1.to_string())],
        }
    }
}

/// Text of a note in one font.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct NoteRun {
    pub text: String,
    /// The font, or nothing for text without one.
    pub properties: Option<Vec<NoteRunProperty>>,
}

impl NoteRun {
    /// Text in the font that Excel gives notes.
    pub fn new(text: &str) -> Self {
        Self {
            text: text.to_string(),
            properties: Some(vec![
                NoteRunProperty::new("sz", ("val", "9")),
                NoteRunProperty::new("color", ("indexed", "81")),
                NoteRunProperty::new("rFont", ("val", "Tahoma")),
                NoteRunProperty::new("family", ("val", "2")),
            ]),
        }
    }

    fn of_text(text: &str) -> Vec<Self> {
        if text.is_empty() {
            Vec::new()
        } else {
            vec![Self::new(text)]
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Note {
    /// See [`Hyperlink::key`](crate::Hyperlink::key).
    pub key: u32,
    pub cell: (u32, u32),
    pub author: String,
    pub runs: Vec<NoteRun>,
    /// Whether the box shows all the time.
    pub is_visible: bool,
    /// Whether it only tells programs without threaded comments what one says.
    pub is_threaded: bool,
    /// What the threaded comment says, where it could be read.
    pub thread: Option<Thread>,
    /// The drawing of its box.
    pub shape: Option<String>,
    /// Which note of the worksheet's source it is.
    pub position: Option<usize>,
}

/// How many characters a text has, counted like Visual Basic does.
pub fn text_length(text: &str) -> usize {
    text.encode_utf16().count()
}

/// The place in a text after so many characters, or its end.
fn text_place(text: &str, characters: usize) -> usize {
    let mut count = 0;
    text.char_indices()
        .find(|(_, ch)| {
            let is_reached = count >= characters;
            count += ch.len_utf16();
            is_reached
        })
        .map_or(text.len(), |(index, _)| index)
}

/// `length` characters of a text from `start`, which counts from 0.
pub fn text_part(text: &str, start: usize, length: usize) -> &str {
    let rest = &text[text_place(text, start)..];
    &rest[..text_place(rest, length)]
}

impl Note {
    pub fn new(cell: (u32, u32), author: &str, text: &str) -> Self {
        Self {
            cell,
            author: author.to_string(),
            runs: NoteRun::of_text(text),
            ..Self::default()
        }
    }

    fn is_in(&self, areas: &[Rect]) -> bool {
        let (row, col) = self.cell;
        areas.iter().any(|area| area.contains(row, col))
    }

    pub fn text(&self) -> String {
        self.runs.iter().map(|run| run.text.as_str()).collect()
    }

    /// Puts text in the place of `length` characters from `start`, which counts from 0. It takes
    /// the font of the text before it. With nothing left of the old text, it takes the usual one.
    pub fn replace_text(&mut self, start: usize, length: usize, text: &str) {
        let total = text_length(&self.text());
        let start = start.min(total);
        let end = start.saturating_add(length).min(total);
        if start == 0 && end == total {
            self.runs = NoteRun::of_text(text);
            return;
        }
        let mut runs = Vec::with_capacity(self.runs.len() + 1);
        let mut position = 0;
        let mut new = Some(text);
        for run in std::mem::take(&mut self.runs) {
            let (first, last) = (position, position + text_length(&run.text));
            position = last;
            // How much of the run comes before and after what goes.
            let before = start.saturating_sub(first).min(last - first);
            let after = last.saturating_sub(end.max(first));
            let mut kept = text_part(&run.text, 0, before).to_string();
            if last >= start && (before > 0 || start == 0) {
                kept.push_str(new.take().unwrap_or_default());
            }
            kept.push_str(text_part(&run.text, last - first - after, after));
            if !kept.is_empty() {
                runs.push(NoteRun { text: kept, ..run });
            }
        }
        self.runs = runs;
    }
}

impl WorksheetData {
    /// The notes by row and column, the shadows of threaded comments among them.
    pub fn notes(&self) -> &[Note] {
        &self.structural_owners.notes
    }

    pub fn note(&self, key: u32) -> Option<&Note> {
        self.notes().iter().find(|note| note.key == key)
    }

    pub fn note_at(&self, cell: (u32, u32)) -> Option<&Note> {
        let place = self.notes().binary_search_by_key(&cell, |note| note.cell);
        place.ok().map(|index| &self.notes()[index])
    }

    /// Gives a cell a note in place of the one that it has, and returns its key.
    pub fn add_note(&mut self, mut note: Note) -> u32 {
        let owners = &mut self.structural_owners;
        note.key = owners.next_annotation_key();
        let key = note.key;
        let place = owners
            .notes
            .binary_search_by_key(&note.cell, |note| note.cell);
        match place {
            Ok(index) => owners.notes[index] = note,
            Err(index) => owners.notes.insert(index, note),
        }
        self.notes_changed(true);
        key
    }

    /// Puts a note in the place of the one that has its key. False where nothing changed.
    pub fn replace_note(&mut self, note: Note) -> bool {
        let notes = &mut self.structural_owners.notes;
        let old = notes.iter_mut().find(|old| old.key == note.key);
        let changed = old.is_some_and(|old| {
            let changed = *old != note;
            *old = note;
            changed
        });
        self.notes_changed(changed)
    }

    /// Takes the notes off the cells of the areas, threaded comments included.
    pub fn clear_notes(&mut self, areas: &[Rect]) -> bool {
        self.retain_notes(|note| !note.is_in(areas))
    }

    /// Takes the notes off the cells of the areas that are not threaded comments.
    pub fn clear_plain_notes(&mut self, areas: &[Rect]) -> bool {
        self.retain_notes(|note| note.is_threaded || !note.is_in(areas))
    }

    pub fn remove_note(&mut self, key: u32) -> bool {
        self.retain_notes(|note| note.key != key)
    }

    fn retain_notes(&mut self, is_kept: impl Fn(&Note) -> bool) -> bool {
        let notes = &mut self.structural_owners.notes;
        let count = notes.len();
        notes.retain(is_kept);
        let changed = notes.len() != count;
        self.notes_changed(changed)
    }

    /// The notes of the cells that are copied as they are for the cells that get them. Notes for
    /// threaded comments that could not be read are not among them. The others have the ids of the
    /// source still, see [`Note::renew_thread`].
    pub fn copied_notes(&self, path: &CopyPath) -> Vec<Note> {
        let notes = self.notes().iter().filter(|note| !note.lacks_thread());
        let copied = |note: &Note| {
            let cells = path.target_keys(note.cell).into_iter();
            cells.map(|cell| note.copied_to(cell)).collect::<Vec<_>>()
        };
        notes.flat_map(copied).collect()
    }

    /// Puts the notes of copied cells in the place of those that the cells of the areas have.
    pub fn put_notes(&mut self, areas: &[Rect], notes: Vec<Note>) -> bool {
        let mut changed = self.clear_notes(areas);
        for note in notes {
            if note.is_in(areas) {
                self.add_note(note);
                changed = true;
            }
        }
        changed
    }

    /// Moves the notes of cells that are cut to where these go on the same worksheet, threaded
    /// comments included. They come in the place of the notes that the cells there have.
    pub fn cut_notes(&mut self, source: Rect, target: Rect) -> bool {
        let changed = self.retain_notes(|note| note.is_in(&[source]) || !note.is_in(&[target]));
        let moved = self.move_notes(|(row, col)| {
            source.contains(row, col).then(|| {
                (
                    row - source.row_first + target.row_first,
                    col - source.col_first + target.col_first,
                )
            })
        });
        changed | moved
    }

    /// Whether a cell of the area has a note for a threaded comment that could not be read.
    pub fn has_unread_threads_in(&self, area: Rect) -> bool {
        let mut notes = self.notes().iter();
        notes.any(|note| note.lacks_thread() && note.is_in(&[area]))
    }

    /// Moves notes to where their cells go. `moved` tells the new cell of one, or nothing where it
    /// stays.
    pub fn move_notes(&mut self, moved: impl Fn((u32, u32)) -> Option<(u32, u32)>) -> bool {
        let mut changed = false;
        let notes = &mut self.structural_owners.notes;
        for note in notes.iter_mut() {
            if let Some(cell) = moved(note.cell) {
                changed |= cell != note.cell;
                note.cell = cell;
            }
        }
        notes.sort_by_key(|note| note.cell);
        self.notes_changed(changed)
    }

    pub(crate) fn notes_changed(&mut self, changed: bool) -> bool {
        if changed {
            self.layout_changes.notes = true;
            self.dirty = true;
        }
        changed
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn run(text: &str, name: &str) -> NoteRun {
        NoteRun {
            text: text.to_string(),
            properties: Some(vec![NoteRunProperty::new(name, ("val", "1"))]),
        }
    }

    fn note(cell: (u32, u32)) -> Note {
        Note {
            cell,
            author: "Ann".to_string(),
            runs: vec![run("Ann:", "b"), run("\nfirst", "sz")],
            position: Some(0),
            ..Note::default()
        }
    }

    fn replaced(start: usize, length: usize, text: &str) -> Vec<NoteRun> {
        let mut note = note((1, 1));
        note.replace_text(start, length, text);
        note.runs
    }

    #[test]
    fn text_that_changes_keeps_the_fonts_around_it() {
        assert_eq!(
            replaced(10, 0, " and last"),
            [run("Ann:", "b"), run("\nfirst and last", "sz")]
        );
        assert_eq!(
            replaced(99, 5, "!"),
            [run("Ann:", "b"), run("\nfirst!", "sz")]
        );
        assert_eq!(replaced(4, 1, " "), [run("Ann: ", "b"), run("first", "sz")]);
        assert_eq!(
            replaced(2, 4, "y: "),
            [run("Any: ", "b"), run("irst", "sz")]
        );
        assert_eq!(
            replaced(0, 0, "To "),
            [run("To Ann:", "b"), run("\nfirst", "sz")]
        );
        assert_eq!(
            replaced(0, 4, "Bob"),
            [run("Bob", "b"), run("\nfirst", "sz")]
        );
        assert_eq!(replaced(0, 6, ""), [run("irst", "sz")]);
        assert_eq!(replaced(0, 10, "new"), [NoteRun::new("new")]);
        assert_eq!(replaced(0, 99, ""), []);
    }

    #[test]
    fn characters_are_counted_like_visual_basic_counts_them() {
        let text = "a\u{1f600}bc";
        assert_eq!(text_length(text), 5);
        assert_eq!(text_part(text, 3, 1), "b");
        assert_eq!(text_part(text, 0, 3), "a\u{1f600}");
        assert_eq!(text_part(text, 9, 1), "");
    }

    #[test]
    fn notes_stay_in_order_and_one_to_a_cell() {
        let mut worksheet = WorksheetData::default();
        for cell in [(2, 1), (1, 3), (1, 2)] {
            worksheet.add_note(note(cell));
        }
        let cells = |worksheet: &WorksheetData| {
            let notes = worksheet.notes().iter();
            notes.map(|note| (note.key, note.cell)).collect::<Vec<_>>()
        };
        assert_eq!(cells(&worksheet), [(3, (1, 2)), (2, (1, 3)), (1, (2, 1))]);
        assert_eq!(worksheet.add_note(note((1, 3))), 4);
        assert_eq!(cells(&worksheet), [(3, (1, 2)), (4, (1, 3)), (1, (2, 1))]);
        // The rows change places.
        assert!(worksheet.move_notes(|(row, col)| Some((3 - row, col))));
        assert_eq!(cells(&worksheet), [(1, (1, 1)), (3, (2, 2)), (4, (2, 3))]);
        assert_eq!(worksheet.note_at((2, 2)).map(|note| note.key), Some(3));

        let rect = |row_first, col_first, row_last, col_last| Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        };
        let copied =
            worksheet.copied_notes(&CopyPath::between(rect(2, 2, 2, 3), rect(1, 1, 2, 1), true));
        assert_eq!(
            copied.iter().map(|note| note.cell).collect::<Vec<_>>(),
            [(1, 1), (2, 1)]
        );
        assert!(copied.iter().all(|note| note.position.is_none()));
        assert!(worksheet.put_notes(&[rect(1, 1, 2, 1)], copied));
        assert_eq!(
            cells(&worksheet),
            [(5, (1, 1)), (6, (2, 1)), (3, (2, 2)), (4, (2, 3))]
        );
        assert!(worksheet.clear_notes(&[rect(1, 1, 9, 2)]));
        assert_eq!(cells(&worksheet), [(4, (2, 3))]);
        assert!(!worksheet.clear_notes(&[rect(1, 1, 9, 2)]));
    }

    #[test]
    fn a_note_without_its_thread_is_cut_but_not_copied() {
        let mut worksheet = WorksheetData::default();
        worksheet.add_note(Note {
            is_threaded: true,
            ..note((1, 1))
        });
        worksheet.add_note(note((2, 1)));
        worksheet.add_note(note((3, 1)));
        let cell = Rect::single_cell(1, 1);
        assert_eq!(
            worksheet.copied_notes(&CopyPath::between(cell, cell, false)),
            []
        );
        assert!(worksheet.has_unread_threads_in(cell));
        let cells = Rect {
            row_last: 2,
            ..cell
        };
        let below = Rect {
            row_first: 2,
            row_last: 3,
            ..cell
        };
        assert!(worksheet.cut_notes(cells, below));
        let notes = worksheet.notes().iter();
        assert_eq!(
            notes.map(|note| (note.key, note.cell)).collect::<Vec<_>>(),
            [(1, (2, 1)), (2, (3, 1))]
        );
        assert!(!worksheet.has_unread_threads_in(cell) && worksheet.has_unread_threads_in(below));
        assert!(!worksheet.clear_plain_notes(&[Rect::single_cell(2, 1)]));
        assert!(worksheet.clear_plain_notes(&[below]));
        assert_eq!(worksheet.notes().len(), 1);
    }
}
