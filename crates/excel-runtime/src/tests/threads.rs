use super::annotations::{
    COMMENTS, DRAWING, SHEET_RELS, THREADS, part_names, tags, threaded_workbook,
};
use super::real_file_shapes::{add, edit, save, text};
use super::tables::{Book, n, t};
use super::*;
use crate::{RuntimeClock, RuntimeEnvironment};
use std::collections::BTreeSet;
use std::time::{Duration, UNIX_EPOCH};

const PERSONS: &str = "xl/persons/person.xml";
const ANN: &str =
    r#"<person displayName="Ann" id="{A}" userId="S::ann@example.com::1" providerId="AD"/>"#;

fn environment() -> RuntimeEnvironment {
    RuntimeEnvironment {
        // 2021-07-20T11:13:47.32 in UTC.
        clock: RuntimeClock::Fixed(UNIX_EPOCH + Duration::from_millis(1_626_779_627_320)),
        utc_offset_minutes: 540,
        random_seed: Some(7),
        ..RuntimeEnvironment::default()
    }
}

/// A list of people with Ann in it.
fn add_people(package: &mut OpcPackage) {
    add(
        package,
        PERSONS,
        Some("application/vnd.ms-excel.person+xml"),
        &format!(
            r#"<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">{ANN}</personList>"#
        ),
    );
    edit(package, "xl/_rels/workbook.xml.rels", |rels| {
        rels.replace(
            "</Relationships>",
            r#"<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>"#,
        )
    });
}

/// A workbook with a thread on B2 by Ann and by someone whom it does not know.
fn discussed() -> OpcPackage {
    let mut package = OpcPackage::from_bytes(&threaded_workbook()).expect("package");
    add_people(&mut package);
    edit(&mut package, THREADS, |_| {
        r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B2" dT="2020-01-02T03:04:05.60" personId="{A}" id="{1}"><text>See @Bob</text><mentions><mention mentionpersonId="{B}" mentionId="{M}" startIndex="4" length="4"/></mentions></threadedComment><threadedComment ref="B2" dT="2020-01-04T00:00:00.00" personId="{a}" id="{3}" parentId="{1}"><text>Later</text></threadedComment><threadedComment ref="B2" dT="2020-01-03T00:00:00.00" personId="{B}" id="{2}" parentId="{1}"><text>Sooner &amp; &lt;so&gt;</text></threadedComment></ThreadedComments>"#.to_string()
    });
    package
}

impl Book {
    fn discussion(package: &OpcPackage) -> Self {
        let mut book = Self::of(package.to_bytes().expect("bytes"));
        book.prepare();
        book
    }

    fn prepare(&mut self) {
        self.runtime.set_environment(environment());
        let application = self.runtime.root_application();
        self.set(application, "UserName", t("Cem & Co"));
    }

    fn discuss(&mut self, address: &str, text: &str) -> ObjectHandle {
        let range = self.range(address);
        expect_object_handle(self.call(range, "AddCommentThreaded", &[t(text)]))
    }

    fn thread(&mut self, address: &str) -> ObjectHandle {
        let range = self.range(address);
        self.object(range, "CommentThreaded")
    }

    fn reply(&mut self, comment: ObjectHandle, text: &str) -> ObjectHandle {
        expect_object_handle(self.call(comment, "AddReply", &[t(text)]))
    }

    fn author(&mut self, comment: ObjectHandle) -> String {
        let author = self.object(comment, "Author");
        expect_text(self.get(author, "Name"))
    }

    fn comments_in(&mut self, list: ObjectHandle) -> Vec<ObjectHandle> {
        let count = expect_number(self.get(list, "Count")) as u32;
        (1..=count)
            .map(|index| self.item(list, "Item", n(f64::from(index))))
            .collect()
    }

    fn show_sheet(&mut self, name: &str) {
        let sheets = self.object(self.workbook.0, "Worksheets");
        self.sheet = self.item(sheets, "Item", t(name));
    }

    /// The threads of the worksheet as `cell author: text / author: reply`.
    fn threads(&mut self) -> String {
        let list = self.object(self.sheet, "CommentsThreaded");
        let mut told = Vec::new();
        for comment in self.comments_in(list) {
            let cell = self.address(comment, "Parent");
            let replies = self.object(comment, "Replies");
            let mut thread = Vec::new();
            for comment in [vec![comment], self.comments_in(replies)].concat() {
                let author = self.author(comment);
                let text = expect_text(self.call(comment, "Text", &[]));
                thread.push(format!("{author}: {text}"));
            }
            told.push(format!("{cell} {}", thread.join(" / ")));
        }
        told.join(", ")
    }
}

#[test]
fn new_threads_are_saved_with_the_people_and_the_notes_beside_them() {
    let mut book = Book::new(&["1|2"]);
    book.prepare();
    let first = book.discuss("B2", "Is <this> right?");
    let reply = book.reply(first, "Yes\nit is ");
    // A reply to a reply goes to the same thread.
    book.reply(reply, "Good");
    book.discuss("A3", "Other");
    let told = "B2 Cem & Co: Is <this> right? / Cem & Co: Yes\nit is  / Cem & Co: Good, A3 Cem & Co: Other";
    assert_eq!(book.threads(), told);
    let time = 44_397.0 + f64::from((20 * 60 + 13) * 60 + 47) / 86_400.0;
    let date = expect_number(book.get(first, "Date"));
    assert!((date - time).abs() < 1e-5, "{date}");
    assert_eq!(book.notes(), "");

    let (package, mut again) = book.reopened();
    assert_eq!(again.threads(), told);
    assert_eq!(again.notes(), "");
    let threads = text(&package, THREADS);
    let ids = tags(&threads, "threadedComment")
        .iter()
        .map(|tag| tag[tag.find(" id=\"").expect("id") + 5..][..38].to_string())
        .collect::<Vec<_>>();
    assert_eq!(ids.iter().collect::<BTreeSet<_>>().len(), 4, "{threads}");
    let people = text(&package, PERSONS);
    let person = &people[people.find(" id=\"").expect("id") + 5..][..38];
    let comment = |cell: &str, id: &str, parent: &str, text: &str| {
        format!(
            r#"<threadedComment ref="{cell}" dT="2021-07-20T11:13:47.32" personId="{person}" id="{id}"{parent}><text>{text}</text></threadedComment>"#
        )
    };
    let parent = format!(r#" parentId="{}""#, ids[0]);
    let expected = [
        comment("B2", &ids[0], "", "Is &lt;this&gt; right?"),
        comment("B2", &ids[1], &parent, "Yes\nit is "),
        comment("B2", &ids[2], &parent, "Good"),
        comment("A3", &ids[3], "", "Other"),
    ];
    let expected = format!(
        "xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{}</ThreadedComments>",
        expected.concat()
    );
    assert!(threads.ends_with(&expected), "{threads}");
    let expected = format!(
        r#"<person displayName="Cem &amp; Co" id="{person}" userId="Cem &amp; Co" providerId="None"/></personList>"#
    );
    assert!(people.ends_with(&expected), "{people}");
    let types = text(&package, "[Content_Types].xml");
    for expected in [
        r#"PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml""#,
        r#"PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml""#,
    ] {
        assert!(types.contains(expected), "{types}");
    }
    let relationships = [
        text(&package, SHEET_RELS),
        text(&package, "xl/_rels/workbook.xml.rels"),
    ]
    .concat();
    for expected in [
        r#"relationships/threadedComment" Target="../threadedComments/threadedComment1.xml""#,
        r#"relationships/person" Target="persons/person.xml""#,
    ] {
        assert!(relationships.contains(expected), "{relationships}");
    }

    // The note tells programs that do not know threads what they say.
    let comments = text(&package, COMMENTS);
    for expected in [
        r#"xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision""#,
        r#"mc:Ignorable="xr""#,
        &format!("<author>tc={}</author>", ids[0]),
        &format!(
            r#"<comment ref="B2" authorId="0" shapeId="0" xr:uid="{}">"#,
            ids[0]
        ),
        &format!(
            r#"<comment ref="A3" authorId="1" shapeId="0" xr:uid="{}">"#,
            ids[3]
        ),
        "\n\nComment:\n    Is &lt;this&gt; right?\nReply:\n    Yes\nit is \nReply:\n    Good</t>",
    ] {
        assert!(comments.contains(expected), "{expected}: {comments}");
    }
    let drawing = text(&package, DRAWING);
    assert_eq!(tags(&drawing, "v:shape").len(), 2, "{drawing}");
    assert!(!drawing.contains("<x:Visible/>"), "{drawing}");
}

#[test]
fn threads_of_a_file_change_in_their_place() {
    let mut book = Book::discussion(&discussed());
    // The replies come in the order of their dates.
    assert_eq!(
        book.threads(),
        "B2 Ann: See @Bob / : Sooner & <so> / Ann: Later"
    );
    let first = book.thread("B2:C9");
    let author = book.object(first, "Author");
    assert_eq!(book.get(author, "ProviderID"), t("AD"));
    assert_eq!(book.get(author, "UserID"), t("S::ann@example.com::1"));
    let replies = book.object(first, "Replies");
    let [second, third] = book.comments_in(replies)[..] else {
        panic!("two replies");
    };
    let date = expect_number(book.get(third, "Date"));
    assert_eq!(date, 43_834.375);

    // Nothing but what changes is written anew.
    let before = save(&book.runtime, book.workbook);
    let refused = book.failure(second, "Text", &[t("Soon"), n(1.0)]);
    assert_eq!(refused, OmErrorCode::Unsupported, "text in the middle");
    assert_eq!(book.call(second, "Text", &[t("Soon")]), t("Soon"));
    book.reply(second, "Last");
    book.set(first, "Resolved", OmValue::Bool(true));
    let (package, mut again) = book.reopened();
    let threads = text(&package, THREADS);
    let old = text(&before, THREADS);
    let start = old
        .replace(r#"id="{1}""#, r#"id="{1}" done="1""#)
        .replace("Sooner &amp; &lt;so&gt;", "Soon")
        .replace("</ThreadedComments>", "");
    assert!(threads.starts_with(&start), "{threads}");
    assert_eq!(tags(&threads, "threadedComment").len(), 4);
    assert!(
        threads
            .ends_with(r#" parentId="{1}"><text>Last</text></threadedComment></ThreadedComments>"#)
    );
    let people = text(&package, PERSONS);
    assert!(people.contains(ANN), "{people}");
    assert_eq!(tags(&people, "person").len(), 2, "{people}");
    assert_eq!(
        again.threads(),
        "B2 Ann: See @Bob / : Soon / Ann: Later / Cem & Co: Last"
    );
    let comments = text(&package, COMMENTS);
    assert!(
        comments
            .contains("    See @Bob\nReply:\n    Soon\nReply:\n    Later\nReply:\n    Last</t>"),
        "{comments}"
    );
    let cell = again.thread("B2");
    assert_eq!(again.get(cell, "Resolved"), OmValue::Bool(true));

    // The names that a text mentions go with it, and a thread that is open again says nothing.
    again.set(cell, "Resolved", OmValue::Bool(false));
    again.call(cell, "Text", &[t("New"), n(1.0), OmValue::Bool(false)]);
    again.call(cell, "Text", &[t("!"), n(12.0)]);
    let (package, mut again) = again.reopened();
    let threads = text(&package, THREADS);
    assert!(
        threads.contains(r#"id="{1}"><text>NewSee @Bob!</text></threadedComment>"#),
        "{threads}"
    );

    // Replies go one by one, and the first comment takes the rest along.
    let list = again.thread("B2");
    let replies = again.object(list, "Replies");
    let middle = again.comments_in(replies)[1];
    again.call(middle, "Delete", &[]);
    assert_eq!(
        again.failure(middle, "Text", &[]),
        OmErrorCode::NotFound,
        "a comment that is gone"
    );
    let (package, mut again) = again.reopened();
    assert!(!text(&package, THREADS).contains("Later"));
    assert_eq!(
        again.threads(),
        "B2 Ann: NewSee @Bob! / : Soon / Cem & Co: Last"
    );
    let first = again.thread("B2");
    again.call(first, "Delete", &[]);
    let (package, mut again) = again.reopened();
    assert_eq!(again.threads(), "");
    assert_eq!(again.notes(), "A1 Ann: look");
    assert!(!part_names(&package).contains(&THREADS));
    assert!(!text(&package, SHEET_RELS).contains("threadedComment"));
    assert_eq!(tags(&text(&package, DRAWING), "v:shape").len(), 1);
}

#[test]
fn threads_are_walked_like_notes() {
    let mut book = Book::discussion(&discussed());
    let last = book.discuss("A5", "Last");
    let first = book.discuss("C1", "First");
    let list = book.object(book.sheet, "CommentsThreaded");
    assert_eq!(book.get(list, "Count"), n(3.0));
    let middle = book.thread("B2");
    let text_of = |book: &mut Book, comment: ObjectHandle, member: &str| {
        let other = book.get(comment, member);
        match other {
            OmValue::Empty => String::new(),
            other => expect_text(book.call(expect_object_handle(other), "Text", &[])),
        }
    };
    assert_eq!(text_of(&mut book, middle, "Next"), "Last");
    assert_eq!(text_of(&mut book, middle, "Previous"), "First");
    assert_eq!(text_of(&mut book, last, "Next"), "");
    assert_eq!(text_of(&mut book, first, "Previous"), "");
    let replies = book.object(middle, "Replies");
    let reply = book.item(replies, "Item", n(1.0));
    assert_eq!(text_of(&mut book, reply, "Next"), "Later");
    assert_eq!(text_of(&mut book, reply, "Previous"), "");
    assert_eq!(text_of(&mut book, reply, "Parent"), "See @Bob");
    assert_eq!(text_of(&mut book, replies, "Parent"), "See @Bob");
    let author = book.object(reply, "Author");
    assert_eq!(text_of(&mut book, author, "Parent"), "Sooner & <so>");
    let none = book.object(reply, "Replies");
    assert_eq!(book.get(none, "Count"), n(0.0));
    let sheet = book.object(list, "Parent");
    assert_eq!(book.get(sheet, "Name"), t("Sheet1"));
    let empty = book.range("A1");
    assert_eq!(book.get(empty, "CommentThreaded"), OmValue::Empty);

    // What has a note or a thread takes no other.
    for (address, args) in [
        ("A1", vec![t("on a note")]),
        ("B2", vec![t("on a thread")]),
        ("D1:D2", vec![t("on two cells")]),
        ("D1", vec![]),
        ("D1", vec![n(1.0)]),
        ("D1", vec![t(&"x".repeat(32_768))]),
    ] {
        let range = book.range(address);
        book.failure(range, "AddCommentThreaded", &args);
    }
    book.failure(list, "Item", &[n(4.0)]);
    let set = |book: &mut Book, object, member: &str, value| {
        book.runtime
            .dispatch_set(object, member, value, &[])
            .expect_err(member)
            .code
    };
    set(&mut book, reply, "Resolved", OmValue::Bool(true));
    set(&mut book, middle, "Author", t("Ann"));
    book.set(middle, "Resolved", OmValue::Bool(true));
    assert_eq!(book.get(reply, "Resolved"), OmValue::Bool(true));
    assert_eq!(
        book.failure(reply, "AddReply", &[t("closed")]),
        OmErrorCode::InvalidState
    );
    book.set(middle, "Resolved", OmValue::Bool(false));
    book.reply(reply, "open");
}

#[test]
fn copied_threads_are_threads_of_their_own() {
    let mut book = Book::discussion(&discussed());
    let first = book.thread("B2");
    book.copy("Copy", "B2", "D4:E4");
    book.copy("Cut", "B2", "C3");
    assert_eq!(book.address(first, "Parent"), "C3");
    let thread = "Ann: See @Bob / : Sooner & <so> / Ann: Later";
    let told = format!("C3 {thread}, D4 {thread}, E4 {thread}");
    assert_eq!(book.threads(), told);
    let copy = book.thread("D4");
    book.call(copy, "Text", &[t("Copy")]);
    let told = told.replace("D4 Ann: See @Bob", "D4 Ann: Copy");
    assert_eq!(book.threads(), told);

    // On another worksheet, by a copy and by a cut.
    let sheets = book.object(book.workbook.0, "Worksheets");
    let other = expect_object_handle(book.call(sheets, "Add", &[]));
    let first_sheet = book.sheet;
    for (member, source, target) in [("Copy", "C3", "A1"), ("Cut", "D4:E4", "B2")] {
        book.sheet = other;
        let target = book.range(target);
        book.sheet = first_sheet;
        book.act(source, member, &[OmValue::Object(target)]);
    }
    let here = format!("C3 {thread}");
    let there = format!("A1 {thread}, B2 Ann: Copy / : Sooner & <so> / Ann: Later, C2 {thread}");
    assert_eq!(book.threads(), here);
    book.sheet = other;
    assert_eq!(book.threads(), there);
    book.sheet = first_sheet;
    let (package, mut again) = book.reopened();
    again.show_sheet("Sheet1");
    assert_eq!(again.threads(), here);
    let mut ids = Vec::new();
    for name in part_names(&package) {
        if name.contains("threadedComment") && !name.contains("rels") {
            let threads = text(&package, name);
            ids.extend(tags(&threads, "threadedComment").iter().map(|tag| {
                tag[tag.find(" id=\"").expect("id") + 5..]
                    .split('"')
                    .next()
                    .map(str::to_string)
            }));
        }
    }
    assert_eq!(ids.len(), 12);
    assert_eq!(ids.iter().collect::<BTreeSet<_>>().len(), 12, "{ids:?}");
    // The thread that stayed has the mention, for its text is the one of the file.
    assert!(text(&package, THREADS).contains("<mentions>"));
    // Nobody new wrote anything, and the person whom the file does not know is named now.
    assert_eq!(tags(&text(&package, PERSONS), "person").len(), 2);
}

#[test]
fn threads_take_their_people_to_other_workbooks() {
    // The other workbook knows Ann already, or by another id, or nobody.
    let known = r#"displayName="Ann" id="{A}""#;
    for (id, people) in [(Some("{A}"), 2), (Some("{C}"), 2), (None, 2)] {
        let mut book = Book::discussion(&discussed());
        let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
        if let Some(id) = id {
            add_people(&mut package);
            edit(&mut package, PERSONS, |xml| {
                xml.replace(known, &format!(r#"displayName="Ann" id="{id}""#))
            });
        }
        let other = book
            .runtime
            .open_workbook(OpenWorkbookSpec {
                bytes: package.to_bytes().expect("bytes"),
                format_hint: Some(FileFormat::Xlsx),
                profile: ExcelProfile::Excel365,
                read_only: false,
            })
            .expect("second workbook");
        let application = book.runtime.root_application();
        let sheet = book.object(application, "ActiveSheet");
        let first = std::mem::replace(&mut book.sheet, sheet);
        let target = book.range("B2");
        book.sheet = first;
        book.act("B2", "Copy", &[OmValue::Object(target)]);
        let package = save(&book.runtime, other);
        let xml = text(&package, PERSONS);
        assert_eq!(tags(&xml, "person").len(), people, "{id:?}: {xml}");
        assert_eq!(xml.matches(r#"displayName="Ann""#).count(), 1, "{xml}");
        let threads = text(&package, THREADS);
        let person = format!(r#"personId="{}""#, id.unwrap_or("{A}"));
        assert_eq!(
            threads
                .to_uppercase()
                .matches(&person.to_uppercase())
                .count(),
            2,
            "{threads}"
        );
        let mut again = Book::discussion(&package);
        assert_eq!(
            again.threads(),
            "B2 Ann: See @Bob / : Sooner & <so> / Ann: Later"
        );
    }
}

#[test]
fn threads_without_a_note_and_notes_without_a_thread() {
    // A program may write only the thread.
    let mut package = discussed();
    edit(&mut package, SHEET_RELS, |rels| {
        rels.replace("../comments1.xml", "../gone.xml")
    });
    package.remove_part(COMMENTS);
    edit(&mut package, "[Content_Types].xml", |types| {
        types.replace("/xl/comments1.xml", "/xl/gone.xml")
    });
    edit(&mut package, SHEET_RELS, |rels| {
        let start = rels.find("../gone.xml").expect("relationship");
        let (start, end) = (
            rels[..start].rfind("<Relationship ").expect("start"),
            start + rels[start..].find('>').expect("end") + 1,
        );
        [&rels[..start], &rels[end..]].concat()
    });
    let mut book = Book::discussion(&package);
    let first = book.thread("B2");
    book.reply(first, "Last");
    let (package, mut again) = book.reopened();
    let told = "B2 Ann: See @Bob / : Sooner & <so> / Ann: Later / Cem & Co: Last";
    assert_eq!(again.threads(), told);
    let comments = text(&package, COMMENTS);
    assert!(
        comments.contains(r#"<comment ref="B2" authorId="0" shapeId="0" xr:uid="{1}">"#),
        "{comments}"
    );

    // Or only the note, which stays what it is.
    let mut package = discussed();
    package.remove_part(THREADS);
    edit(&mut package, SHEET_RELS, |rels| {
        rels.replace(
            r#"<Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>"#,
            "",
        )
    });
    let mut book = Book::discussion(&package);
    assert_eq!(book.threads(), "");
    let cell = book.range("B2");
    assert_eq!(book.get(cell, "CommentThreaded"), OmValue::Empty);
    let sheets = book.object(book.workbook.0, "Worksheets");
    let other = expect_object_handle(book.call(sheets, "Add", &[]));
    let first = std::mem::replace(&mut book.sheet, other);
    let target = OmValue::Object(book.range("A1"));
    book.sheet = first;
    let refused = book.failure(cell, "Cut", std::slice::from_ref(&target));
    assert_eq!(refused, OmErrorCode::Unsupported);
    book.act("B2", "Copy", &[target]);
    book.discuss("C3", "New");
    let (package, mut again) = book.reopened();
    again.show_sheet("Sheet1");
    assert_eq!(again.threads(), "C3 Cem & Co: New");
    let comments = text(&package, COMMENTS);
    // The prefix that is wanted stands for something else in this file.
    assert!(
        comments.contains(r#"mc:Ignorable="xr1""#) && comments.contains(r#" xr1:uid="{"#),
        "{comments}"
    );
    assert_eq!(tags(&comments, "comment").len(), 3, "{comments}");
}

#[test]
fn threads_that_cannot_be_read_stay() {
    // A reply to nobody, a second thread on one cell, and one without an id.
    let mut package = discussed();
    let stray = r#"<threadedComment ref="B2" personId="{A}" id="{7}" parentId="{0}"><text>Lost</text></threadedComment><threadedComment ref="B2" personId="{A}" id="{8}"><text>Second</text></threadedComment><threadedComment ref="C9" personId="{A}" id=""><text>Nameless</text></threadedComment>"#;
    edit(&mut package, THREADS, |xml| {
        xml.replace(
            "</ThreadedComments>",
            &format!("{stray}</ThreadedComments>"),
        )
    });
    let mut book = Book::discussion(&package);
    let told = "B2 Ann: See @Bob / : Sooner & <so> / Ann: Later";
    assert_eq!(book.threads(), told);
    let rows = book.range("1:1");
    book.call(rows, "Insert", &[]);
    book.copy("Cut", "B3", "D5");
    let (package, mut again) = book.reopened();
    assert_eq!(again.threads(), told.replace("B2", "D5"));
    let threads = text(&package, THREADS);
    let expected = stray.replace("B2", "D5").replace("C9", "C10");
    assert!(threads.contains(&expected), "{threads}");
    again.act("D5", "ClearComments", &[]);
    let threads = text(&save(&again.runtime, again.workbook), THREADS);
    assert_eq!(tags(&threads, "threadedComment").len(), 1, "{threads}");
    assert!(threads.contains("Nameless"), "{threads}");
}
