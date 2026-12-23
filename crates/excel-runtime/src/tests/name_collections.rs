//! The `Names` of workbooks and worksheets, and how programs write the names in them.

use super::tables::{Book, n, t};
use super::*;

/// A workbook with the worksheets `Sheet1`, which is active, and `My Data`.
fn two_sheets() -> (Book, ObjectHandle, ObjectHandle) {
    let mut book = Book::new(&["1|2", "3|4"]);
    let sheets = book.object(book.workbook.0, "Worksheets");
    let other = expect_object_handle(book.call(sheets, "Add", &[]));
    book.set(other, "Name", t("My Data"));
    book.call(book.sheet, "Activate", &[]);
    let names = book.object(book.workbook.0, "Names");
    (book, names, other)
}

impl Book {
    fn listed(&mut self, names: ObjectHandle) -> Vec<String> {
        let OmValue::Number(count) = self.get(names, "Count") else {
            panic!("Count is no number");
        };
        let mut listed = Vec::new();
        for index in 1..=count as u32 {
            let name = self.item(names, "Item", n(index.into()));
            listed.push(expect_text(self.get(name, "Name")));
        }
        listed.sort();
        listed
    }

    fn call_refusal(
        &mut self,
        object: ObjectHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmErrorCode {
        let result = self.runtime.dispatch_invoke(object, member, args);
        result.expect_err(member).code
    }

    fn refers_to(&mut self, names: ObjectHandle, name: &str) -> OmValue {
        let name = self.item(names, "Item", t(name));
        self.get(name, "RefersTo")
    }
}

#[test]
fn a_workbook_lists_the_names_of_its_worksheets() {
    let (mut book, names, other) = two_sheets();
    let sheet_names = book.object(book.sheet, "Names");
    let other_names = book.object(other, "Names");
    book.call(names, "Add", &[t("Rate"), t("=Sheet1!$A$1")]);
    book.call(sheet_names, "Add", &[t("Total"), t("=Sheet1!$A$2")]);
    // A name with a worksheet belongs to that.
    book.call(names, "Add", &[t("'My Data'!Total"), t("='My Data'!$A$3")]);
    book.call(names, "Add", &[t("sheet1!Local"), t("=Sheet1!$A$4")]);
    book.call(
        other_names,
        "Add",
        &[t("'my data'!Own"), t("='My Data'!$A$5")],
    );

    let expected = [
        "'My Data'!Own",
        "'My Data'!Total",
        "Rate",
        "Sheet1!Local",
        "Sheet1!Total",
    ];
    assert_eq!(book.listed(names), expected);
    assert_eq!(book.listed(sheet_names), expected[3..]);
    assert_eq!(book.listed(other_names), expected[..2]);

    assert_eq!(
        book.refers_to(names, "'my data'!total"),
        t("='My Data'!$A$3")
    );
    assert_eq!(
        book.refers_to(other_names, "'My Data'!Total"),
        t("='My Data'!$A$3")
    );
    assert_eq!(book.refers_to(other_names, "Total"), t("='My Data'!$A$3"));
    let name = book.item(names, "Item", t("'My Data'!Total"));
    let parent = book.object(name, "Parent");
    assert_eq!(book.get(parent, "Name"), t("My Data"));

    // The name of a worksheet follows it.
    book.set(other, "Name", t("Data"));
    assert_eq!(book.get(name, "Name"), t("Data!Total"));
}

#[test]
fn a_name_without_a_worksheet_is_that_of_the_active_one_first() {
    let (mut book, names, other) = two_sheets();
    book.call(names, "Add", &[t("Total"), t("=Sheet1!$A$1")]);
    book.call(names, "Add", &[t("'My Data'!Total"), t("='My Data'!$A$2")]);
    book.call(names, "Add", &[t("'My Data'!Own"), t("='My Data'!$A$3")]);
    assert_eq!(book.refers_to(names, "Total"), t("=Sheet1!$A$1"));
    assert_eq!(
        book.call_refusal(names, "Item", &[t("Own")]),
        OmErrorCode::NotFound
    );

    book.call(other, "Activate", &[]);
    assert_eq!(book.refers_to(names, "Total"), t("='My Data'!$A$2"));
    assert_eq!(book.refers_to(names, "Own"), t("='My Data'!$A$3"));
    let OmValue::Text(workbook) = book.get(book.workbook.0, "Name") else {
        panic!("Name is no text");
    };
    let qualified = format!("{workbook}!Total");
    assert_eq!(book.refers_to(names, &qualified), t("=Sheet1!$A$1"));
}

#[test]
fn names_can_be_found_by_what_they_refer_to() {
    let (mut book, names, other) = two_sheets();
    book.call(names, "Add", &[t("Rate"), t("=Sheet1!$A$1")]);
    let own = book.call(names, "Add", &[t("'My Data'!Own"), t("='My Data'!$A$3")]);
    let own = expect_object_handle(own);
    let none = OmValue::Missing;
    let by_reference = [none.clone(), none.clone(), t("='My Data'!$A$3")];
    let found = expect_object_handle(book.call(names, "Item", &by_reference));
    assert_eq!(book.get(found, "Name"), t("'My Data'!Own"));
    let found = expect_object_handle(book.call(names, "Item", &[none, t("Rate")]));
    assert_eq!(book.get(found, "Name"), t("Rate"));

    // A name can change, but not to another worksheet.
    book.set(own, "Name", t("'My Data'!Mine"));
    assert_eq!(book.get(own, "Name"), t("'My Data'!Mine"));
    book.set(own, "Name", t("Ours"));
    assert_eq!(book.get(own, "Name"), t("'My Data'!Ours"));
    let moved = book
        .runtime
        .dispatch_set(own, "Name", t("Sheet1!Ours"), &[]);
    assert_eq!(moved.expect_err("Name").code, OmErrorCode::InvalidArgument);

    let other_names = book.object(other, "Names");
    for (object, name) in [
        (names, "Nowhere!Total"),
        (other_names, "Sheet1!Total"),
        (names, "Sheet1!No name"),
    ] {
        let args = [t(name), t("=Sheet1!$A$1")];
        assert_eq!(
            book.call_refusal(object, "Add", &args),
            OmErrorCode::InvalidArgument,
            "{name}"
        );
    }
    assert_eq!(
        book.call_refusal(names, "Item", &[]),
        OmErrorCode::InvalidArgument
    );
    assert_eq!(
        book.call_refusal(names, "Item", &[n(0.0)]),
        OmErrorCode::InvalidArgument
    );
    assert_eq!(
        book.call_refusal(names, "Item", &[n(3.0)]),
        OmErrorCode::InvalidArgument
    );
}
