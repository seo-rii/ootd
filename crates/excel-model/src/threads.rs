//! Threaded comments, which `CommentThreaded` stands for: a comment on a cell and the replies to it.

use crate::notes::text_part;
use crate::{Note, NoteRun, WorksheetData};

/// The most characters that a note can have.
const LONGEST_NOTE: usize = 32_767;

/// What the note beside a threaded comment says before its text, for programs that do not know
/// threaded comments.
const NOTICE: &str = "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n";

/// Someone who wrote a threaded comment.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Person {
    /// What comments name the person by, a GUID in braces.
    pub id: String,
    pub name: String,
    pub user_id: Option<String>,
    /// Who gave the user id, such as `AD`, or `None` for someone without an account.
    pub provider_id: Option<String>,
}

/// A comment on a cell, or a reply to one.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ThreadComment {
    /// A GUID in braces.
    pub id: String,
    pub person: Person,
    /// When it was written, in UTC, as in `2021-07-20T11:13:47.32`.
    pub date: Option<String>,
    pub text: String,
    /// Which threaded comment of the worksheet's source it is.
    pub position: Option<usize>,
}

/// A comment and the replies to it, in the order of their dates.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Thread {
    pub first: ThreadComment,
    pub replies: Vec<ThreadComment>,
    /// Whether the thread is resolved.
    pub is_done: bool,
}

impl Thread {
    /// The comment and then its replies.
    pub fn comments(&self) -> impl Iterator<Item = &ThreadComment> {
        std::iter::once(&self.first).chain(&self.replies)
    }

    pub fn comments_mut(&mut self) -> impl Iterator<Item = &mut ThreadComment> {
        std::iter::once(&mut self.first).chain(&mut self.replies)
    }

    pub fn comment(&self, id: &str) -> Option<&ThreadComment> {
        self.comments().find(|comment| comment.id == id)
    }

    fn author(&self) -> String {
        format!("tc={}", self.first.id)
    }

    /// What the note beside the thread says.
    fn told(&self) -> String {
        let mut told = format!("{NOTICE}Comment:\n    {}", self.first.text);
        for reply in &self.replies {
            told.push_str("\nReply:\n    ");
            told.push_str(&reply.text);
        }
        text_part(&told, 0, LONGEST_NOTE).to_string()
    }
}

impl Note {
    /// The note beside a threaded comment.
    pub fn of_thread(cell: (u32, u32), thread: Thread) -> Self {
        let mut note = Self {
            cell,
            is_threaded: true,
            ..Self::default()
        };
        note.set_thread(thread);
        note
    }

    /// Changes the thread, and what the note says about it.
    pub fn set_thread(&mut self, thread: Thread) {
        self.author = thread.author();
        self.runs = vec![NoteRun {
            text: thread.told(),
            properties: None,
        }];
        self.thread = Some(thread);
    }

    /// Makes the thread one of its own, with other ids than the one that it is a copy of.
    pub fn renew_thread(&mut self, mut new_id: impl FnMut() -> String) {
        if let Some(thread) = &mut self.thread {
            for comment in thread.comments_mut() {
                comment.id = new_id();
            }
            self.author = thread.author();
        }
    }

    /// The note for the cell of a copy, which has nothing of the source any more.
    pub(crate) fn copied_to(&self, cell: (u32, u32)) -> Self {
        let mut copy = Self {
            key: 0,
            cell,
            position: None,
            ..self.clone()
        };
        if let Some(thread) = &mut copy.thread {
            for comment in thread.comments_mut() {
                comment.position = None;
            }
        }
        copy
    }

    /// Whether the note tells about a threaded comment that the file does not have, or not in a
    /// way that can be read.
    pub(crate) fn lacks_thread(&self) -> bool {
        self.is_threaded && self.thread.is_none()
    }
}

impl WorksheetData {
    /// The threaded comments with the notes beside them, by row and column.
    pub fn threads(&self) -> impl Iterator<Item = (&Note, &Thread)> {
        let notes = self.notes().iter();
        notes.filter_map(|note| Some((note, note.thread.as_ref()?)))
    }
}

/// Something like `{0F1D3A52-…}` that is different for different parts.
pub fn derived_guid<'p>(parts: impl IntoIterator<Item = &'p [u8]>) -> String {
    const BASIS: u128 = 0x6c62_272e_07bb_0142_62b8_2175_6295_c58d;
    const PRIME: u128 = 0x0000_0000_0100_0000_0000_0000_0000_013b;
    let mut hash = BASIS;
    let mut add = |byte: u8| hash = (hash ^ u128::from(byte)).wrapping_mul(PRIME);
    for (index, part) in parts.into_iter().enumerate() {
        if index > 0 {
            add(0);
        }
        part.iter().copied().for_each(&mut add);
    }
    let digits = format!("{hash:032X}");
    // The 4 and the 8 say that this is a random one.
    format!(
        "{{{}-{}-4{}-8{}-{}}}",
        &digits[..8],
        &digits[8..12],
        &digits[13..16],
        &digits[17..20],
        &digits[20..]
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::CopyPath;
    use office_common::Rect;

    fn comment(id: &str, text: &str) -> ThreadComment {
        ThreadComment {
            id: id.to_string(),
            text: text.to_string(),
            position: Some(0),
            ..ThreadComment::default()
        }
    }

    fn thread() -> Thread {
        Thread {
            first: comment("{1}", "First"),
            replies: vec![comment("{2}", "Second\nline"), comment("{3}", "Third")],
            is_done: true,
        }
    }

    #[test]
    fn the_note_beside_a_thread_tells_all_of_it() {
        let note = Note::of_thread((2, 3), thread());
        assert!(note.is_threaded && !note.lacks_thread());
        assert_eq!(note.author, "tc={1}");
        let text = note.text();
        assert_eq!(
            text.strip_prefix(NOTICE),
            Some("Comment:\n    First\nReply:\n    Second\nline\nReply:\n    Third")
        );
        let long = Thread {
            first: comment("{1}", &"x".repeat(40_000)),
            ..Thread::default()
        };
        assert_eq!(Note::of_thread((1, 1), long).text().len(), LONGEST_NOTE);
    }

    #[test]
    fn a_copied_thread_gets_ids_of_its_own() {
        let mut worksheet = WorksheetData::default();
        worksheet.add_note(Note::of_thread((1, 1), thread()));
        worksheet.add_note(Note {
            cell: (2, 1),
            is_threaded: true,
            ..Note::default()
        });
        let cells = Rect {
            row_last: 2,
            ..Rect::single_cell(1, 1)
        };
        let right = Rect {
            col_first: 2,
            col_last: 2,
            ..cells
        };
        assert!(worksheet.has_unread_threads_in(cells));
        assert!(!worksheet.has_unread_threads_in(Rect::single_cell(1, 1)));
        let mut copied = worksheet.copied_notes(&CopyPath::between(cells, right, false));
        let [copy] = &mut copied[..] else {
            panic!("a note that lacks its thread is not copied: {copied:?}");
        };
        let mut ids = 6..9;
        copy.renew_thread(|| format!("{{{}}}", ids.next().expect("id")));
        assert_eq!((copy.cell, copy.author.as_str()), ((1, 2), "tc={6}"));
        let copy = copy.thread.as_ref().expect("thread");
        let ids = copy.comments().map(|comment| comment.id.as_str());
        assert_eq!(ids.collect::<Vec<_>>(), ["{6}", "{7}", "{8}"]);
        assert!(copy.comments().all(|comment| comment.position.is_none()));
        assert_eq!(
            copy.comment("{7}").map(|reply| reply.text.as_str()),
            Some("Second\nline")
        );
        assert!(copy.is_done && copy.comment("{2}").is_none());
        assert_eq!(worksheet.threads().count(), 1);
    }

    #[test]
    fn guids_differ_by_every_part() {
        let of = |parts: &[&str]| derived_guid(parts.iter().map(|part| part.as_bytes()));
        let guid = of(&["a", "b"]);
        assert_eq!(guid.len(), 38);
        assert_eq!((&guid[14..16], &guid[19..21]), ("-4", "-8"));
        assert_eq!(guid, of(&["a", "b"]));
        assert_ne!(guid, of(&["ab"]));
        assert_ne!(guid, of(&["a", "c"]));
    }
}
