//! Links and notes from the object model to the saved file and back.

use super::real_file_shapes::{add, edit, open, save, text};
use super::tables::{Book, MAIN, n, t};
use super::validations::book_of;
use super::*;
use std::collections::BTreeSet;

const SHEET: &str = "xl/worksheets/sheet1.xml";
pub(super) const SHEET_RELS: &str = "xl/worksheets/_rels/sheet1.xml.rels";
pub(super) const COMMENTS: &str = "xl/comments1.xml";
pub(super) const DRAWING: &str = "xl/drawings/vmlDrawing1.vml";
pub(super) const THREADS: &str = "xl/threadedComments/threadedComment1.xml";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MISSING: OmValue = OmValue::Missing;

impl Book {
    pub(super) fn of(bytes: Vec<u8>) -> Self {
        let (runtime, workbook, sheet) = open(bytes);
        Self {
            runtime,
            workbook,
            sheet,
        }
    }

    fn link(&mut self, address: &str, args: &[OmValue]) -> ObjectHandle {
        let links = self.object(self.sheet, "Hyperlinks");
        let anchor = self.range(address);
        let args = [&[OmValue::Object(anchor)], args].concat();
        expect_object_handle(self.call(links, "Add", &args))
    }

    /// The links of cells as `range address#place`.
    fn links(&mut self, address: &str) -> String {
        let range = self.range(address);
        let links = self.object(range, "Hyperlinks");
        self.told_links(links)
    }

    fn told_links(&mut self, links: ObjectHandle) -> String {
        let count = expect_number(self.get(links, "Count")) as u32;
        let told = (1..=count).map(|index| {
            let link = self.item(links, "Item", n(f64::from(index)));
            let range = self.address(link, "Range");
            let address = expect_text(self.get(link, "Address"));
            let place = expect_text(self.get(link, "SubAddress"));
            format!("{range} {address}#{place}")
        });
        told.collect::<Vec<_>>().join(", ")
    }

    pub(super) fn note(&mut self, address: &str, text: &str) -> ObjectHandle {
        let range = self.range(address);
        expect_object_handle(self.call(range, "AddComment", &[t(text)]))
    }

    /// The notes of the worksheet as `cell text`.
    pub(super) fn notes(&mut self) -> String {
        let notes = self.object(self.sheet, "Comments");
        let count = expect_number(self.get(notes, "Count")) as u32;
        let told = (1..=count).map(|index| {
            let note = self.item(notes, "Item", n(f64::from(index)));
            let cell = self.address(note, "Parent");
            format!("{cell} {}", expect_text(self.call(note, "Text", &[])))
        });
        told.collect::<Vec<_>>().join(", ")
    }

    pub(super) fn act(&mut self, address: &str, member: &str, args: &[OmValue]) {
        let range = self.range(address);
        self.call(range, member, args);
    }

    pub(super) fn copy(&mut self, member: &str, source: &str, target: &str) {
        let target = self.range(target);
        self.act(source, member, &[OmValue::Object(target)]);
    }

    pub(super) fn failure(
        &mut self,
        object: ObjectHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmErrorCode {
        self.runtime
            .dispatch_invoke(object, member, args)
            .expect_err(member)
            .code
    }
}

pub(super) fn part_names(package: &OpcPackage) -> Vec<&str> {
    package
        .parts()
        .iter()
        .map(|part| part.name.as_str())
        .collect()
}

/// The elements of a name, from their `<` to the end of their first tag.
pub(super) fn tags<'x>(xml: &'x str, name: &str) -> Vec<&'x str> {
    let open = format!("<{name} ");
    xml.match_indices(&open)
        .map(|(start, _)| &xml[start..start + xml[start..].find('>').expect("end") + 1])
        .collect()
}

/// A workbook with a link, a note, and what the threaded comment on another cell leaves for
/// programs without them.
pub(super) fn threaded_workbook() -> Vec<u8> {
    let mut package =
        OpcPackage::from_bytes(&synthetic_comment_workbook_bytes()).expect("comment package");
    edit(&mut package, COMMENTS, |_| {
        format!(
            r#"<comments xmlns="{MAIN}" xmlns:xr="urn:made-up"><authors><author>Ann</author><author>tc={{1}}</author></authors><commentList><comment ref="A1" authorId="0" xr:uid="{{9}}"><text><r><rPr><b/><sz val="9"/></rPr><t>Ann:</t></r><r><rPr><sz val="9"/></rPr><t xml:space="preserve"> look</t></r></text></comment><comment ref="B2" authorId="1"><text><t>[Threaded comment]</t></text></comment></commentList></comments>"#
        )
    });
    let shape = |id: u32, row: u32, column: u32| {
        format!(
            r##"<v:shape id="_x0000_s{id}" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="yellow"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, {row}, 2, 3, 15, {}, 16</x:Anchor><x:Row>{row}</x:Row><x:Column>{column}</x:Column></x:ClientData></v:shape>"##,
            row + 4
        )
    };
    edit(&mut package, DRAWING, |_| {
        format!(
            r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">{}{}</xml>"#,
            shape(1025, 0, 0),
            shape(1026, 1, 1)
        )
    });
    add(
        &mut package,
        THREADS,
        Some("application/vnd.ms-excel.threadedcomments+xml"),
        r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B2" personId="{2}" id="{1}"><text>First</text></threadedComment><threadedComment ref="B2" personId="{2}" id="{3}" parentId="{1}"><text>Reply</text></threadedComment></ThreadedComments>"#,
    );
    edit(&mut package, SHEET_RELS, |rels| {
        rels.replace(
            "</Relationships>",
            r#"<Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>"#,
        )
    });
    package.to_bytes().expect("bytes")
}

#[test]
fn new_links_are_saved_and_read_back() {
    let mut book = Book::new(&["|text"]);
    let page = book.link("A1", &[t("https://example.com/a b?x=1&y=2#part")]);
    assert_eq!(book.value("A1"), t("https://example.com/a b?x=1&y=2"));
    let file = book.link("B1:C1", &[t("other.xlsx"), t("Sheet1!A1"), t("Tip \"1\"")]);
    assert_eq!(book.value("B1"), t("text"));
    book.link("A2", &[t(""), t("Sheet1!B1"), MISSING, t("Up & right")]);
    assert_eq!(book.value("A2"), t("Up & right"));
    let mail = book.link(
        "A3",
        &[t("mailto:ann@example.com"), MISSING, MISSING, t("Ann")],
    );
    book.set(mail, "EmailSubject", t("Two words"));
    let expected = "A1 https://example.com/a b?x=1&y=2#part, B1:C1 other.xlsx#Sheet1!A1, A2 #Sheet1!B1, A3 mailto:ann@example.com?subject=Two%20words#";
    let all = book.object(book.sheet, "Hyperlinks");
    assert_eq!(book.told_links(all), expected);
    for (link, member, value) in [
        (page, "Type", n(0.0)),
        (page, "ScreenTip", t("")),
        (page, "TextToDisplay", t("https://example.com/a b?x=1&y=2")),
        (page, "EmailSubject", t("")),
        (file, "ScreenTip", t("Tip \"1\"")),
        (file, "TextToDisplay", t("text")),
        (mail, "EmailSubject", t("Two words")),
    ] {
        assert_eq!(book.get(link, member), value, "{member}");
    }
    let font = {
        let cell = book.range("C1");
        book.object(cell, "Font")
    };
    assert_eq!(book.get(font, "Underline"), n(2.0));
    assert_eq!(book.get(font, "ThemeColor"), n(11.0));

    let (package, mut again) = book.reopened();
    let declaration = format!(r#" xmlns:r="{RELATIONSHIPS}""#);
    let xml = text(&package, SHEET).replace(&declaration, "");
    assert_eq!(
        tags(&xml, "hyperlink"),
        [
            r#"<hyperlink ref="A1" r:id="rId1" location="part"/>"#,
            r#"<hyperlink ref="B1:C1" r:id="rId2" location="Sheet1!A1" tooltip="Tip &quot;1&quot;"/>"#,
            r#"<hyperlink ref="A2" location="Sheet1!B1" display="Up &amp; right"/>"#,
            r#"<hyperlink ref="A3" r:id="rId3" display="Ann"/>"#,
        ],
        "{xml}"
    );
    let rels = text(&package, SHEET_RELS);
    let targets = tags(&rels, "Relationship");
    assert_eq!(targets.len(), 3, "{rels}");
    for (tag, target) in targets.iter().zip([
        "https://example.com/a%20b?x=1&amp;y=2",
        "other.xlsx",
        "mailto:ann@example.com?subject=Two%20words",
    ]) {
        assert!(tag.contains(&format!(r#"Type="{RELATIONSHIPS}/hyperlink""#)));
        assert!(tag.contains(&format!(r#"Target="{target}""#)), "{tag}");
        assert!(tag.contains(r#"TargetMode="External""#), "{tag}");
    }
    // Files have addresses of pages without spaces.
    let all = again.object(again.sheet, "Hyperlinks");
    let expected = expected.replace("a b?", "a%20b?");
    assert_eq!(again.told_links(all), expected);
}

#[test]
fn a_link_that_changes_keeps_what_else_the_file_says() {
    let mut book = book_of(&format!(
        r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Go</t></is></c></row></sheetData><hyperlinks xmlns:o="urn:other"><hyperlink ref="A1" location="Sheet1!B2" display="Go" o:uid="{{7}}"/><hyperlink ref="A5:B6" location="Sheet1!C3"/></hyperlinks><pageMargins left="1" right="1" top="1" bottom="1" header="1" footer="1"/><!-- {RELATIONSHIPS} -->"#
    ));
    let unchanged = book.sheet_xml();
    let range = book.range("A1");
    let links = book.object(range, "Hyperlinks");
    let link = book.item(links, "Item", n(1.0));
    book.set(link, "SubAddress", t("Sheet1!B2"));
    assert_eq!(book.sheet_xml(), unchanged);
    book.set(link, "ScreenTip", t("tip"));
    book.set(link, "TextToDisplay", t("Went"));
    assert_eq!(book.value("A1"), t("Went"));
    let xml = book.sheet_xml();
    assert_eq!(
        tags(&xml, "hyperlink"),
        [
            r#"<hyperlink ref="A1" location="Sheet1!B2" display="Went" o:uid="{7}" tooltip="tip"/>"#,
            r#"<hyperlink ref="A5:B6" location="Sheet1!C3"/>"#,
        ],
        "{xml}"
    );
    // Nothing is left that the link could lead to.
    let error = book
        .runtime
        .dispatch_set(link, "SubAddress", t(""), &[])
        .expect_err("no target");
    assert_eq!(error.code, OmErrorCode::InvalidArgument);

    // One cell loses the link of four, and formats go only with `Delete`.
    book.act("A5:B5", "ClearHyperlinks", &[]);
    assert_eq!(book.links("A1:Z99"), "A1 #Sheet1!B2, A6:B6 #Sheet1!C3");
    book.act("B6", "ClearContents", &[]);
    assert_eq!(book.links("A6:B6"), "A6 #Sheet1!C3");
    book.set(range, "NumberFormat", t("0.00"));
    book.call(link, "Delete", &[]);
    assert_eq!(book.get(range, "NumberFormat"), t("General"));
    assert_eq!(book.value("A1"), t("Went"));
    let error = book
        .runtime
        .dispatch_get(link, "Address", &[])
        .expect_err("gone");
    assert_eq!(error.code, OmErrorCode::NotFound);
    let all = book.object(book.sheet, "Hyperlinks");
    book.call(all, "Delete", &[]);
    assert_eq!(book.get(all, "Count"), n(0.0));
    let xml = book.sheet_xml();
    assert!(!xml.contains("hyperlink"), "{xml}");
    assert!(xml.contains("<pageMargins "), "{xml}");
}

#[test]
fn links_that_excel_would_not_make_are_refused() {
    let mut book = Book::new(&["1"]);
    let links = book.object(book.sheet, "Hyperlinks");
    let cell = book.range("A1");
    let anchor = OmValue::Object(cell);
    let long = "x".repeat(256);
    for args in [
        vec![],
        vec![t("A1"), t("a")],
        vec![anchor.clone()],
        vec![anchor.clone(), t(""), t("")],
        vec![anchor.clone(), t("a"), MISSING, t(&long)],
        vec![anchor.clone(), t("a"), MISSING, MISSING, n(1.0)],
        vec![anchor.clone(), n(1.0)],
        vec![anchor.clone(), t("a"), MISSING, MISSING, t("b"), t("c")],
    ] {
        book.failure(links, "Add", &args);
    }
    book.failure(links, "Item", &[n(1.0)]);
    assert_eq!(book.links("A1:Z99"), "");
    assert_eq!(book.value("A1"), n(1.0));
    let link = book.link("A1", &[t("a")]);
    book.failure(link, "Follow", &[]);
    let error = book.runtime.dispatch_set(link, "EmailSubject", t("a"), &[]);
    assert!(error.is_err());
}

#[test]
fn new_notes_are_saved_and_read_back() {
    let mut book = Book::new(&["1"]);
    let user = book.runtime.root_application();
    book.set(user, "UserName", t("Ann & Bob"));
    let late = book.note("C3", "Two\nlines <&>");
    let early = book.note("B2", "");
    assert_eq!(book.get(late, "Author"), t("Ann & Bob"));
    assert_eq!(book.get(late, "Visible"), OmValue::Bool(false));
    book.set(late, "Visible", OmValue::Bool(true));
    let next = book.object(early, "Next");
    assert_eq!(book.address(next, "Parent"), "C3");
    assert_eq!(book.get(next, "Next"), OmValue::Empty);
    let previous = book.object(next, "Previous");
    assert_eq!(book.address(previous, "Parent"), "B2");
    let cell = book.range("C3");
    assert_eq!(
        book.failure(cell, "AddComment", &[t("again")]),
        OmErrorCode::InvalidState
    );
    let cells = book.range("D1:E2");
    book.failure(cells, "AddComment", &[t("two cells")]);
    book.act("D1:E2", "Merge", &[]);
    book.call(cells, "AddComment", &[t("merged")]);
    let inside = book.range("E2");
    book.failure(inside, "AddComment", &[t("covered")]);
    assert_eq!(book.notes(), "D1 merged, B2 , C3 Two\nlines <&>");

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.ends_with(&format!(
            r#"<legacyDrawing xmlns:r="{RELATIONSHIPS}" r:id="rId2"/></worksheet>"#
        )),
        "{xml}"
    );
    let comments = text(&package, COMMENTS);
    assert!(
        comments.contains("<authors><author>Ann &amp; Bob</author></authors>"),
        "{comments}"
    );
    assert_eq!(
        tags(&comments, "comment"),
        [
            r#"<comment ref="D1" authorId="0" shapeId="0">"#,
            r#"<comment ref="B2" authorId="0" shapeId="0">"#,
            r#"<comment ref="C3" authorId="0" shapeId="0">"#,
        ]
    );
    let drawing = text(&package, DRAWING);
    assert_eq!(tags(&drawing, "v:shape").len(), 3, "{drawing}");
    assert_eq!(drawing.matches("<x:Visible").count(), 1, "{drawing}");
    assert!(
        drawing.contains("<x:Row>2</x:Row><x:Column>2</x:Column>")
            || drawing.contains("<x:Row>2</x:Row>\n"),
        "{drawing}"
    );
    let types = text(&package, "[Content_Types].xml");
    assert!(types.contains(r#"PartName="/xl/comments1.xml""#), "{types}");
    assert!(types.contains(r#"Extension="vml""#), "{types}");
    assert_eq!(again.notes(), "D1 merged, B2 , C3 Two\nlines <&>");
    let cell = again.range("C3");
    let note = again.object(cell, "Comment");
    assert_eq!(again.get(note, "Author"), t("Ann & Bob"));
    assert_eq!(again.get(note, "Visible"), OmValue::Bool(true));

    // The parts go with the last note.
    again.act("A1:Z99", "ClearComments", &[]);
    let (package, mut again) = again.reopened();
    let names = part_names(&package);
    assert!(
        !names.contains(&COMMENTS) && !names.contains(&DRAWING),
        "{names:?}"
    );
    assert!(!text(&package, SHEET).contains("legacyDrawing"));
    assert!(!text(&package, "[Content_Types].xml").contains("comments1"));
    assert_eq!(again.notes(), "");
}

#[test]
fn notes_of_other_programs_keep_their_shape() {
    let mut package = OpcPackage::from_bytes(&threaded_workbook()).expect("package");
    edit(&mut package, COMMENTS, |_| {
        format!(
            r#"<x:comments xmlns:x="{MAIN}"><x:authors><x:author>Ann</x:author></x:authors><x:commentList><x:comment ref="A1" authorId="0"><x:text><x:t>one</x:t></x:text></x:comment></x:commentList></x:comments>"#
        )
    });
    edit(&mut package, DRAWING, |drawing| {
        drawing
            .replace("<x:", "<xvml:")
            .replace("</x:", "</xvml:")
            .replace("xmlns:x=", "xmlns:xvml=")
            .replace(
                "</xvml:ClientData>",
                "<xvml:Visible>True</xvml:Visible></xvml:ClientData>",
            )
    });
    edit(&mut package, SHEET_RELS, |rels| {
        rels.replace("threadedComments/threadedComment1.xml", "none.xml")
    });
    let mut book = Book::of(package.to_bytes().expect("bytes"));
    let cell = book.range("A1");
    let note = book.object(cell, "Comment");
    assert_eq!(book.get(note, "Visible"), OmValue::Bool(true));
    book.set(note, "Visible", OmValue::Bool(false));
    book.copy("Cut", "A1", "A4");
    book.note("B1", "two");
    let (package, mut again) = book.reopened();
    let comments = text(&package, COMMENTS);
    assert!(
        comments.contains(
            r#"<x:comment ref="A4" authorId="0"><x:text><x:t>one</x:t></x:text></x:comment>"#
        ),
        "{comments}"
    );
    assert_eq!(comments.matches("<x:comment ").count(), 2, "{comments}");
    assert_eq!(again.notes(), "B1 two, A4 one");
    let cell = again.range("A4");
    let note = again.object(cell, "Comment");
    assert_eq!(again.get(note, "Visible"), OmValue::Bool(false));
}

#[test]
fn the_drawing_of_new_notes_is_in_its_place() {
    let mut book = Book::new(&["1"]);
    let mut package = save(&book.runtime, book.workbook);
    edit(&mut package, SHEET, |sheet| {
        sheet.replace(
            "</worksheet>",
            r#"<customProperties/><legacyDrawingHF/><extLst/></worksheet>"#,
        )
    });
    book = Book::of(package.to_bytes().expect("bytes"));
    book.note("A1", "one");
    let sheet = text(&save(&book.runtime, book.workbook), SHEET);
    let after = &sheet[sheet.find("<customProperties/>").expect("properties")..];
    assert!(
        after.starts_with("<customProperties/><legacyDrawing ")
            && after.contains("/><legacyDrawingHF/>"),
        "{sheet}"
    );
}

#[test]
fn notes_beside_a_drawing_move_when_their_parts_are_named_from_the_root() {
    let mut book = Book::of(synthetic_workbook_bytes());
    book.note("A1", "Here");
    let mut package = save(&book.runtime, book.workbook);
    let drawing = concat!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">"#,
        "<xdr:oneCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>",
        "<xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
        r#"<xdr:ext cx="9525" cy="9525"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="A box"/>"#,
        "<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>",
        "</xdr:wsDr>",
    );
    let kind = "application/vnd.openxmlformats-officedocument.drawing+xml";
    add(
        &mut package,
        "xl/drawings/drawing1.xml",
        Some(kind),
        drawing,
    );
    edit(&mut package, SHEET, |sheet| {
        sheet.replace(
            "<legacyDrawing ",
            r#"<drawing r:id="rId9"/><legacyDrawing "#,
        )
    });
    edit(&mut package, SHEET_RELS, |parts| {
        assert!(parts.contains("../comments1.xml"));
        let shapes = format!(
            r#"<Relationship Id="rId9" Type="{RELATIONSHIPS}/drawing" Target="/xl/drawings/drawing1.xml"/></Relationships>"#
        );
        let parts = parts.replace(r#""../"#, r#""/xl/"#);
        parts.replace("</Relationships>", &shapes)
    });
    let parts = text(&package, SHEET_RELS);
    let mut book = Book::of(package.to_bytes().expect("bytes"));
    // The place of the note is empty then.
    book.act("1:1", "Insert", &[]);
    assert_eq!(book.notes(), "A2 Here");
    let saved = save(&book.runtime, book.workbook);
    assert_eq!(text(&saved, SHEET_RELS), parts);
    assert!(text(&saved, COMMENTS).contains(r#"ref="A2""#));
}

#[test]
fn notes_have_boxes_of_other_kinds() {
    // Excel for Mac has made boxes with round corners.
    let mut package = OpcPackage::from_bytes(&threaded_workbook()).expect("package");
    edit(&mut package, DRAWING, |drawing| {
        drawing
            .replace("<v:shape ", "<v:roundrect ")
            .replace("</v:shape>", "</v:roundrect>")
    });
    let mut book = Book::of(package.to_bytes().expect("bytes"));
    let cell = book.range("A1");
    let note = book.object(cell, "Comment");
    assert_eq!(book.get(note, "Visible"), OmValue::Bool(false));
    book.set(note, "Visible", OmValue::Bool(true));
    book.copy("Copy", "A1", "D4");
    book.copy("Cut", "A1", "A3");
    let (package, mut again) = book.reopened();
    assert_eq!(again.notes(), "A3 Ann: look, D4 Ann: look");
    let drawing = text(&package, DRAWING);
    let boxes = tags(&drawing, "v:roundrect");
    assert_eq!(boxes.len(), 3, "{drawing}");
    assert!(tags(&drawing, "v:shape").is_empty(), "{drawing}");
    let ids = boxes.iter().map(|tag| tag.split('"').nth(1).expect("id"));
    assert_eq!(
        ids.collect::<std::collections::BTreeSet<_>>().len(),
        3,
        "{drawing}"
    );
    assert_eq!(drawing.matches("<x:Row>2</x:Row>").count(), 1, "{drawing}");
    assert_eq!(drawing.matches("<x:Row>3</x:Row>").count(), 1, "{drawing}");
    again.act("A1:Z99", "ClearNotes", &[]);
    let package = save(&again.runtime, again.workbook);
    assert_eq!(tags(&text(&package, DRAWING), "v:roundrect").len(), 1);
}

#[test]
fn the_text_of_a_note_changes_in_place() {
    let mut book = Book::of(threaded_workbook());
    let cell = book.range("A1");
    let note = book.object(cell, "Comment");
    assert_eq!(book.call(note, "Text", &[]), t("Ann: look"));
    // Inserted text takes the font before it, and the end can be written over.
    let text_of = |book: &mut Book, args: &[OmValue]| expect_text(book.call(note, "Text", args));
    assert_eq!(
        text_of(&mut book, &[t(" here,"), n(5.0), OmValue::Bool(false)]),
        "Ann: here, look"
    );
    assert_eq!(text_of(&mut book, &[t("seen"), n(12.0)]), "Ann: here, seen");
    let refused = book.failure(note, "Text", &[t("x"), n(1.0), OmValue::Bool(true)]);
    assert_eq!(refused, OmErrorCode::Unsupported);
    book.failure(note, "Text", &[t("x"), n(0.0)]);
    let (package, _) = book.reopened();
    let comments = text(&package, COMMENTS);
    assert!(
        comments.contains(concat!(
            r#"<comment ref="A1" authorId="0" xr:uid="{9}"><text><r><rPr><b/><sz val="9"/></rPr><t>Ann: here,</t></r>"#,
            r#"<r><rPr><sz val="9"/></rPr><t xml:space="preserve"> seen</t></r></text></comment>"#,
            r#"<comment ref="B2" authorId="1"><text><t>[Threaded comment]</t></text></comment>"#
        )),
        "{comments}"
    );
    assert!(text(&package, DRAWING).contains(r#"fillcolor="yellow""#));

    let part = |book: &mut Book, args: &[OmValue]| expect_text(book.call(cell, "NoteText", args));
    assert_eq!(part(&mut book, &[]), "Ann: here, seen");
    assert_eq!(part(&mut book, &[MISSING, n(6.0), n(4.0)]), "here");
    assert_eq!(part(&mut book, &[MISSING, n(99.0)]), "");
    part(&mut book, &[t("there"), n(6.0), n(4.0)]);
    part(&mut book, &[t("!"), n(99.0)]);
    assert_eq!(part(&mut book, &[]), "Ann: there, seen!");
    book.failure(cell, "NoteText", &[t(&"x".repeat(256))]);
    let empty = book.range("C9");
    assert_eq!(book.call(empty, "NoteText", &[]), t(""));
    book.call(empty, "NoteText", &[t("new")]);
    assert_eq!(book.notes(), "A1 Ann: there, seen!, C9 new");
    assert_eq!(text_of(&mut book, &[t("all new")]), "all new");
}

#[test]
fn threaded_comments_stay_with_their_cells() {
    let mut book = Book::of(threaded_workbook());
    assert_eq!(book.notes(), "A1 Ann: look");
    let threaded = book.range("B2");
    assert_eq!(book.get(threaded, "Comment"), OmValue::Empty);
    assert_eq!(
        book.failure(threaded, "NoteText", &[]),
        OmErrorCode::Unsupported
    );
    book.failure(threaded, "AddComment", &[t("on top")]);
    book.act("B2", "ClearNotes", &[]);

    // Rows move once, whether the notes are written anew or not.
    let row = |book: &mut Book, index: f64, member: &str| {
        let row = expect_object_handle(
            book.runtime
                .dispatch_get(book.sheet, "Rows", &[n(index)])
                .expect("Rows"),
        );
        book.call(row, member, &[]);
    };
    row(&mut book, 1.0, "Insert");
    book.note("D1", "above");
    let (package, _) = book.reopened();
    let refs = |package: &OpcPackage| {
        let threads = text(package, THREADS);
        let cells = tags(&threads, "threadedComment")
            .iter()
            .map(|tag| tag.split('"').nth(1).expect("ref").to_string())
            .collect::<Vec<_>>();
        let notes = text(package, COMMENTS);
        let notes = tags(&notes, "comment")
            .iter()
            .map(|tag| tag.split('"').nth(1).expect("ref").to_string())
            .collect::<Vec<_>>();
        let drawing = text(package, DRAWING);
        let rows = drawing
            .match_indices("<x:Row>")
            .map(|(at, tag)| {
                let rest = &drawing[at + tag.len()..];
                rest[..rest.find('<').expect("end")].to_string()
            })
            .collect::<Vec<_>>();
        [cells.join(" "), notes.join(" "), rows.join(" ")].join("; ")
    };
    assert_eq!(refs(&package), "B3 B3; D1 A2 B3; 1 2 0");

    // A cut takes the thread along, also when something else moves it before the save.
    book.copy("Cut", "A2:B3", "A5");
    row(&mut book, 1.0, "Delete");
    let (package, mut again) = book.reopened();
    assert_eq!(refs(&package), "B5 B5; A4 B5; 3 4");
    assert_eq!(again.notes(), "A4 Ann: look");
    book.runtime
        .dispatch_invoke(book.runtime.root_application(), "Calculate", &[])
        .expect("Calculate");
    // A copy is a thread of its own, and goes with its row like the other one.
    book.copy("Copy", "A4:B5", "A7");
    assert_eq!(book.notes(), "A4 Ann: look, A7 Ann: look");
    let (package, _) = book.reopened();
    assert_eq!(refs(&package), "B5 B5 B8 B8; A4 B5 A7 B8; 3 4 6 7");

    row(&mut book, 8.0, "Delete");
    row(&mut book, 5.0, "Delete");
    let package = save(&book.runtime, book.workbook);
    assert!(!part_names(&package).contains(&THREADS));
    assert!(!text(&package, SHEET_RELS).contains("threadedComment"));
    assert!(!text(&package, COMMENTS).contains("Threaded"));
    assert_eq!(tags(&text(&package, DRAWING), "v:shape").len(), 2);
}

#[test]
fn sorted_rows_take_threaded_comments_along() {
    let mut book = Book::of(threaded_workbook());
    for (address, value) in [("D1", 3.0), ("D2", 2.0), ("D3", 1.0)] {
        let cell = book.range(address);
        book.set(cell, "Value", n(value));
    }
    let key = book.range("D1");
    book.act("A1:D3", "Sort", &[OmValue::Object(key)]);
    // The first row went last, and the thread is in the row between.
    assert_eq!(book.value("D1"), n(1.0));
    let key = book.range("D1");
    let columns = [OmValue::Object(key), n(2.0)];
    book.act("A2:D3", "Sort", &columns);
    assert_eq!(book.value("D2"), n(3.0));
    let (package, mut again) = book.reopened();
    assert_eq!(again.notes(), "A2 Ann: look");
    let threads = text(&package, THREADS);
    assert_eq!(threads.matches(r#"ref="B3""#).count(), 2, "{threads}");
}

#[test]
fn copied_and_cut_cells_take_links_and_notes_along() {
    let new_book = || {
        let mut book = Book::new(&["a|b", "c|d"]);
        book.link("A1:B1", &[t("one")]);
        book.link("D5", &[t("old")]);
        book.note("B2", "first");
        book.note("D6", "old");
        book
    };
    let mut book = new_book();
    book.copy("Copy", "A1:B2", "D5");
    assert_eq!(book.links("A1:Z99"), "A1:B1 one#, D5:E5 one#");
    assert_eq!(book.notes(), "B2 first, E6 first");
    // Both notes have a box of their own.
    let (package, _) = book.reopened();
    let drawing = text(&package, DRAWING);
    let ids = tags(&drawing, "v:shape")
        .iter()
        .map(|tag| tag.split('"').nth(1).expect("id").to_string())
        .collect::<BTreeSet<_>>();
    assert_eq!(ids.len(), 2, "{drawing}");

    for (paste, links, notes) in [
        (-4104.0, "A1:B1 one#, D5:E5 one#", "B2 first, E6 first"),
        (7.0, "A1:B1 one#, D5:E5 one#", "B2 first, E6 first"),
        (-4144.0, "A1:B1 one#, D5 old#", "B2 first, E6 first"),
        (-4163.0, "A1:B1 one#, D5 old#", "B2 first, D6 old"),
        (-4122.0, "A1:B1 one#, D5 old#", "B2 first, D6 old"),
        (6.0, "A1:B1 one#, D5 old#", "B2 first, D6 old"),
    ] {
        let mut book = new_book();
        let old = book.value("D5");
        book.act("A1:B2", "Copy", &[]);
        book.act("D5", "PasteSpecial", &[n(paste)]);
        assert_eq!(book.links("A1:Z99"), links, "{paste}");
        assert_eq!(book.notes(), notes, "{paste}");
        if paste == -4144.0 {
            assert_eq!(book.value("D5"), old);
        }
    }
    // Turned over, and with cells left out that have no note.
    let mut book = new_book();
    book.act("A1:B2", "Copy", &[]);
    let turned = [n(-4104.0), MISSING, MISSING, OmValue::Bool(true)];
    book.act("D5", "PasteSpecial", &turned);
    assert_eq!(book.links("D1:Z99"), "D5:D6 one#");
    let mut book = new_book();
    book.act("A1:B2", "Copy", &[]);
    let skipping = [n(-4144.0), MISSING, OmValue::Bool(true)];
    book.act("D5", "PasteSpecial", &skipping);
    assert_eq!(book.notes(), "B2 first, D6 old, E6 first");

    // What was cut is the same link and the same note as before.
    let mut book = new_book();
    let cell = book.range("B2");
    let note = book.object(cell, "Comment");
    let cells = book.range("A1");
    let links = book.object(cells, "Hyperlinks");
    let link = book.item(links, "Item", n(1.0));
    book.copy("Cut", "A1:B2", "C5");
    assert_eq!(book.links("A1:Z99"), "C5:D5 one#");
    assert_eq!(book.notes(), "D6 first");
    assert_eq!(book.address(note, "Parent"), "D6");
    assert_eq!(book.address(link, "Range"), "C5:D5");
    let (_, mut again) = book.reopened();
    assert_eq!(again.links("A1:Z99"), "C5:D5 one#");
    assert_eq!(again.notes(), "D6 first");
}

#[test]
fn links_and_notes_go_to_other_worksheets_and_workbooks() {
    for member in ["Copy", "Cut"] {
        let mut book = Book::of(threaded_workbook());
        let sheets = book.object(book.workbook.0, "Worksheets");
        let other = expect_object_handle(book.call(sheets, "Add", &[]));
        let first = book.sheet;
        let target = expect_object_handle(
            book.runtime
                .dispatch_invoke(other, "Range", &[t("B2")])
                .expect("Range"),
        );
        book.act("A1:C1", member, &[OmValue::Object(target)]);
        let kept = [book.links("A1:Z99"), book.notes()];
        book.sheet = other;
        assert_eq!(book.links("A1:Z99"), "D2 https://example.com#", "{member}");
        assert_eq!(book.notes(), "B2 Ann: look", "{member}");
        book.sheet = first;
        let expected = if member == "Copy" {
            ["C1 https://example.com#", "A1 Ann: look"]
        } else {
            ["", ""]
        };
        assert_eq!(kept, expected, "{member}");
        let (package, _) = book.reopened();
        let comments = part_names(&package)
            .iter()
            .filter(|name| name.contains("comments") && !name.contains("threaded"))
            .count();
        assert_eq!(comments, 2, "{member}");
    }

    let mut book = Book::of(threaded_workbook());
    book.runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_bytes(),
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
    book.act("A1:C1", "Copy", &[OmValue::Object(target)]);
    book.sheet = sheet;
    assert_eq!(book.links("A1:Z99"), "D2 https://example.com#");
    assert_eq!(book.notes(), "B2 Ann: look");
}

#[test]
fn sorted_rows_take_links_and_notes_along() {
    let mut book = Book::new(&["3|c", "1|a", "2|b"]);
    book.link("B1", &[t("three")]);
    book.link("B2", &[t("one")]);
    book.note("A1", "third");
    book.note("A3", "second");
    book.note("D1", "beside");
    let key = book.range("A1");
    book.act("A1:B3", "Sort", &[OmValue::Object(key)]);
    assert_eq!(book.value("B3"), t("c"));
    assert_eq!(book.links("A1:Z99"), "B3 three#, B1 one#");
    assert_eq!(book.notes(), "D1 beside, A2 second, A3 third");
    let (_, mut again) = book.reopened();
    assert_eq!(again.links("A1:Z99"), "B3 three#, B1 one#");
    assert_eq!(again.notes(), "D1 beside, A2 second, A3 third");

    // A link over cells that would part, or that are not all sorted, stops it.
    for address in ["B1:B2", "B2:C2"] {
        let mut book = Book::new(&["3|c", "1|a", "2|b"]);
        book.link(address, &[t("wide")]);
        let (cells, key) = (book.range("A1:B3"), book.range("A1"));
        let refused = book.failure(cells, "Sort", &[OmValue::Object(key)]);
        assert_eq!(refused, OmErrorCode::Unsupported, "{address}");
        assert_eq!(book.value("A1"), n(3.0));
    }
}

#[test]
fn cleared_cells_lose_their_links_and_notes() {
    for (member, links, notes) in [
        ("Clear", "A2 two#", "B2 below"),
        ("ClearContents", "A2 two#", "B1 above, B2 below"),
        ("ClearFormats", "A1 one#, A2 two#", "B1 above, B2 below"),
        ("ClearHyperlinks", "A2 two#", "B1 above, B2 below"),
        ("ClearNotes", "A1 one#, A2 two#", "B2 below"),
        ("ClearComments", "A1 one#, A2 two#", "B2 below"),
    ] {
        let mut book = Book::new(&["1"]);
        book.link("A1", &[t("one")]);
        book.link("A2", &[t("two")]);
        book.note("B1", "above");
        book.note("B2", "below");
        book.act("A1:B1", member, &[]);
        assert_eq!(book.links("A1:Z99"), links, "{member}");
        assert_eq!(book.notes(), notes, "{member}");
        let (_, mut again) = book.reopened();
        assert_eq!(again.links("A1:Z99"), links, "{member}");
        assert_eq!(again.notes(), notes, "{member}");
    }
}

#[test]
fn handles_live_on_after_a_save() {
    let mut book = Book::new(&["1"]);
    let link = book.link("A1", &[t("one")]);
    let note = book.note("B2", "kept");
    save(&book.runtime, book.workbook);
    let row = expect_object_handle(
        book.runtime
            .dispatch_get(book.sheet, "Rows", &[n(1.0)])
            .expect("Rows"),
    );
    book.call(row, "Insert", &[]);
    assert_eq!(book.address(link, "Range"), "A2");
    assert_eq!(book.address(note, "Parent"), "B3");
    book.call(note, "Delete", &[]);
    assert_eq!(book.notes(), "");
    assert_eq!(book.failure(note, "Text", &[]), OmErrorCode::NotFound);
}
