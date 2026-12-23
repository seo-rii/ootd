//! How sheets are printed, from the object model to the saved file and back.

use super::real_file_shapes::{edit, save, text};
use super::tables::{Book, n, t};
use super::validations::book_of;
use super::*;

const SHEET: &str = "xl/worksheets/sheet1.xml";
const WORKBOOK: &str = "xl/workbook.xml";
const OFF: OmValue = OmValue::Bool(false);
const ON: OmValue = OmValue::Bool(true);

impl Book {
    fn setup(&mut self) -> ObjectHandle {
        self.object(self.sheet, "PageSetup")
    }

    fn print(&mut self, member: &str, value: OmValue) {
        let setup = self.setup();
        self.set(setup, member, value);
    }

    fn printed(&mut self, member: &str) -> OmValue {
        let setup = self.setup();
        self.get(setup, member)
    }

    pub(super) fn refusal(
        &mut self,
        object: ObjectHandle,
        member: &str,
        value: OmValue,
    ) -> OmErrorCode {
        self.runtime
            .dispatch_set(object, member, value, &[])
            .expect_err(member)
            .code
    }

    fn part(&self, name: &str) -> String {
        text(&save(&self.runtime, self.workbook), name)
    }
}

#[test]
fn settings_are_saved_and_read_back() {
    let mut book = Book::new(&["1"]);
    let settings = [
        ("Orientation", n(1.0), n(2.0)),
        ("PaperSize", n(1.0), n(9.0)),
        ("LeftMargin", n(50.4), n(36.0)),
        ("RightMargin", n(50.4), n(18.0)),
        ("TopMargin", n(54.0), n(0.0)),
        ("BottomMargin", n(54.0), n(100.0)),
        ("HeaderMargin", n(21.6), n(9.0)),
        ("FooterMargin", n(21.6), n(10.8)),
        ("CenterHorizontally", OFF, ON),
        ("CenterVertically", OFF, ON),
        ("PrintGridlines", OFF, ON),
        ("PrintHeadings", OFF, ON),
        ("BlackAndWhite", OFF, ON),
        ("Draft", OFF, ON),
        ("Order", n(1.0), n(2.0)),
        ("PrintComments", n(-4142.0), n(16.0)),
        ("PrintErrors", n(0.0), n(3.0)),
        ("FirstPageNumber", n(-4105.0), n(5.0)),
        ("Zoom", n(100.0), n(85.0)),
        ("LeftHeader", t(""), t("&\"Arial,Bold\"&12A & B")),
        ("CenterHeader", t(""), t("&A")),
        ("RightFooter", t(""), t("Page &P of &N")),
        ("OddAndEvenPagesHeaderFooter", OFF, ON),
        ("DifferentFirstPageHeaderFooter", OFF, ON),
        ("ScaleWithDocHeaderFooter", ON, OFF),
        ("AlignMarginsHeaderFooter", ON, OFF),
    ];
    for (member, old, new) in &settings {
        assert_eq!(book.printed(member), *old, "{member}");
        book.print(member, new.clone());
        assert_eq!(book.printed(member), *new, "{member}");
    }
    let (package, mut again) = book.reopened();
    for (member, _, new) in &settings {
        assert_eq!(again.printed(member), *new, "{member} after saving");
    }
    let sheet = text(&package, SHEET);
    let printing = &sheet[sheet.find("<printOptions").expect("print options")..];
    assert_eq!(
        printing,
        "<printOptions horizontalCentered=\"1\" verticalCentered=\"1\" headings=\"1\" gridLines=\"1\"/>\
         <pageMargins left=\"0.5\" right=\"0.25\" top=\"0\" bottom=\"1.38888888888889\" header=\"0.125\" footer=\"0.15\"/>\
         <pageSetup paperSize=\"9\" scale=\"85\" firstPageNumber=\"5\" useFirstPageNumber=\"1\" pageOrder=\"overThenDown\" orientation=\"landscape\" blackAndWhite=\"1\" draft=\"1\" cellComments=\"asDisplayed\" errors=\"NA\"/>\
         <headerFooter differentOddEven=\"1\" differentFirst=\"1\" scaleWithDoc=\"0\" alignWithMargins=\"0\">\
         <oddHeader>&amp;L&amp;\"Arial,Bold\"&amp;12A &amp; B&amp;C&amp;A</oddHeader>\
         <oddFooter>&amp;RPage &amp;P of &amp;N</oddFooter></headerFooter></worksheet>"
    );
    // The opposite of each is the default again.
    for (member, old, _) in settings {
        again.print(member, old.clone());
        assert_eq!(again.printed(member), old, "{member} again");
    }
}

#[test]
fn a_page_setup_changes_no_other_part_and_no_cell() {
    let mut book = book_of(
        "<sheetData><row r=\"1\" spans=\"1:1\"><c r=\"A1\"><v>1.50</v></c></row></sheetData><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>",
    );
    let before = save(&book.runtime, book.workbook);
    let saved = |book: &mut Book| expect_bool(book.get(book.workbook.0, "Saved"));
    book.print("Orientation", n(1.0));
    assert!(saved(&mut book), "a setting that it had is no change");
    book.print("Orientation", n(2.0));
    assert!(!saved(&mut book));
    let after = save(&book.runtime, book.workbook);
    for part in before.parts() {
        let expected = if part.name == SHEET {
            text(&before, SHEET).replace(
                "footer=\"0.3\"/>",
                "footer=\"0.3\"/><pageSetup orientation=\"landscape\"/>",
            )
        } else {
            text(&before, &part.name)
        };
        assert_eq!(text(&after, &part.name), expected, "{}", part.name);
    }
}

#[test]
fn a_sheet_fits_pages_once_its_zoom_is_off() {
    let mut book = Book::new(&["1"]);
    book.print("FitToPagesWide", n(1.0));
    book.print("FitToPagesTall", OFF);
    assert_eq!(book.printed("Zoom"), n(100.0));
    book.print("Zoom", OFF);
    assert_eq!(book.printed("Zoom"), OFF);
    let sheet = book.part(SHEET);
    assert!(
        sheet.contains("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>")
            && sheet.contains("<pageSetup fitToHeight=\"0\"/>"),
        "{sheet}"
    );
    let (_, mut again) = book.reopened();
    assert_eq!(again.printed("FitToPagesTall"), OFF);
    assert_eq!(again.printed("FitToPagesWide"), n(1.0));
    again.print("Zoom", n(50.0));
    assert_eq!(again.printed("Zoom"), n(50.0));
    assert!(!again.part(SHEET).contains("fitToPage"));
}

#[test]
fn the_first_and_the_even_pages_have_texts_of_their_own() {
    let mut book = Book::new(&["1"]);
    for (page, member, value) in [
        ("FirstPage", "CenterHeader", "Cover"),
        ("EvenPage", "LeftFooter", "&P"),
    ] {
        let setup = book.setup();
        let page = book.object(setup, page);
        let part = book.object(page, member);
        assert_eq!(book.get(part, "Text"), t(""));
        book.set(part, "Text", t(value));
        assert_eq!(book.get(part, "Text"), t(value));
    }
    assert_eq!(book.printed("CenterHeader"), t(""));
    let sheet = book.part(SHEET);
    assert!(
        sheet.contains("<headerFooter><evenFooter>&amp;L&amp;P</evenFooter><firstHeader>&amp;CCover</firstHeader></headerFooter>"),
        "{sheet}"
    );
}

#[test]
fn what_excel_refuses_is_refused_and_changes_nothing() {
    let mut book = Book::new(&["1"]);
    book.print("LeftHeader", t(&"x".repeat(200)));
    let before = book.part(SHEET);
    let setup = book.setup();
    for (member, value) in [
        ("Orientation", n(3.0)),
        ("PaperSize", n(0.0)),
        ("PaperSize", n(119.0)),
        ("Zoom", n(9.0)),
        ("Zoom", n(401.0)),
        ("Zoom", ON),
        ("FitToPagesWide", n(0.0)),
        ("FitToPagesTall", ON),
        ("FitToPagesTall", n(32768.0)),
        ("LeftMargin", n(-1.0)),
        ("TopMargin", n(49.0 * 72.0)),
        ("FirstPageNumber", n(40000.0)),
        ("PrintErrors", n(4.0)),
        ("PrintComments", n(0.0)),
        ("RightHeader", t(&"x".repeat(60))),
        ("PrintArea", t("no range")),
        ("PrintArea", t("OFFSET(A1,0,0,2,2)")),
        ("PrintTitleRows", t("$1:$2,$4:$4")),
    ] {
        let shown = format!("{member} {value:?}");
        let code = book.refusal(setup, member, value);
        assert_eq!(code, OmErrorCode::InvalidArgument, "{shown}");
    }
    assert_eq!(
        book.refusal(setup, "Pages", n(1.0)),
        OmErrorCode::Unsupported
    );
    assert_eq!(book.part(SHEET), before);
}

#[test]
fn a_print_area_and_titles_are_names_of_the_sheet() {
    let mut book = Book::new(&["1|2", "3|4"]);
    for (member, value, reported) in [
        ("PrintArea", "a1:c5", "$A$1:$C$5"),
        ("PrintArea", "$A$1:$B$2,D4", "$A$1:$B$2,$D$4"),
        ("PrintTitleRows", "$1:$2", "$1:$2"),
        ("PrintTitleRows", "B1:C1", "$1:$1"),
        ("PrintTitleColumns", "A:B", "$A:$B"),
    ] {
        book.print(member, t(value));
        assert_eq!(book.printed(member), t(reported), "{member} {value}");
    }
    let (package, mut again) = book.reopened();
    let workbook = text(&package, WORKBOOK);
    for name in [
        "<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Sheet1!$A$1:$B$2,Sheet1!$D$4</definedName>",
        "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">Sheet1!$A:$B,Sheet1!$1:$1</definedName>",
    ] {
        assert!(workbook.contains(name), "{workbook}");
    }
    assert_eq!(again.printed("PrintTitleColumns"), t("$A:$B"));

    // They follow the cells and the name of the sheet.
    again.act_on_rows("2:2", "Insert");
    again.set(again.sheet, "Name", t("My sheet"));
    assert_eq!(again.printed("PrintArea"), t("$A$1:$B$3,$D$5"));
    assert_eq!(again.printed("PrintTitleRows"), t("$1:$1"));

    again.print("PrintArea", t(""));
    again.print("PrintTitleRows", OFF);
    assert_eq!(again.printed("PrintArea"), t(""));
    let workbook = again.part(WORKBOOK);
    assert!(!workbook.contains("Print_Area"), "{workbook}");
    assert!(
        workbook.contains(">'My sheet'!$A:$B</definedName>"),
        "{workbook}"
    );
}

impl Book {
    fn act_on_rows(&mut self, address: &str, member: &str) {
        let rows = self.range(address);
        self.call(rows, member, &[]);
    }
}

#[test]
fn names_make_and_show_print_areas_without_their_prefix() {
    let mut book = Book::new(&["1|2"]);
    let names = book.object(book.workbook.0, "Names");
    let name = book.call(names, "Add", &[t("print_area"), t("=Sheet1!$A$1:$B$1")]);
    let name = expect_object_handle(name);
    assert_eq!(book.get(name, "Name"), t("Sheet1!Print_Area"));
    assert_eq!(book.printed("PrintArea"), t("$A$1:$B$1"));
    let sheet_names = book.object(book.sheet, "Names");
    // Adding it again gives it another place.
    book.call(sheet_names, "Add", &[t("Print_Area"), t("=Sheet1!$B$1")]);
    assert_eq!(book.printed("PrintArea"), t("$B$1"));
    let name = book.item(sheet_names, "Item", t("Print_Area"));
    book.call(name, "Delete", &[]);
    assert_eq!(book.printed("PrintArea"), t(""));
}

#[test]
fn a_print_area_can_be_a_formula() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, WORKBOOK, |xml| {
        let names = "</sheets><definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">OFFSET(Sheet1!$A$1,0,0,3,2)</definedName></definedNames>";
        xml.replace("</sheets>", names)
    });
    let mut book = Book::of(package.to_bytes().expect("bytes"));
    assert_eq!(book.printed("PrintArea"), t("$A$1:$B$3"));
    // An area whose cells are gone is none.
    let names = book.object(book.sheet, "Names");
    let name = book.item(names, "Item", n(1.0));
    book.set(name, "RefersTo", t("=Sheet1!#REF!"));
    assert_eq!(book.printed("PrintArea"), t(""));
}

#[test]
fn a_copied_sheet_prints_like_its_source() {
    let mut book = Book::new(&["1|2"]);
    book.print("Orientation", n(2.0));
    book.print("CenterFooter", t("&F"));
    book.call(
        book.sheet,
        "Copy",
        &[OmValue::Missing, OmValue::Object(book.sheet)],
    );
    let sheets = book.object(book.workbook.0, "Worksheets");
    let copy = book.item(sheets, "Item", n(2.0));
    let setup = book.object(copy, "PageSetup");
    for (member, value) in [("Orientation", n(2.0)), ("CenterFooter", t("&F"))] {
        assert_eq!(book.get(setup, member), value, "{member}");
    }
    book.set(setup, "Orientation", n(1.0));
    assert_eq!(book.printed("Orientation"), n(2.0));
}

#[test]
fn a_print_quality_has_two_directions() {
    let mut book = Book::new(&["1"]);
    let setup = book.setup();
    book.runtime
        .dispatch_set(setup, "PrintQuality", n(300.0), &[n(1.0)])
        .expect("horizontal quality");
    let sheet = book.part(SHEET);
    assert!(
        sheet.contains("<pageSetup horizontalDpi=\"300\"/>"),
        "{sheet}"
    );
    book.print("PrintQuality", n(1200.0));
    assert_eq!(
        book.printed("PrintQuality"),
        OmValue::Array(OmArray::new(1, 2, vec![n(1200.0), n(1200.0)]).expect("array"))
    );
}

#[test]
fn the_application_measures_paper() {
    let mut book = Book::new(&["1"]);
    let application = book.runtime.root_application();
    assert_eq!(book.call(application, "InchesToPoints", &[n(0.5)]), n(36.0));
    assert_eq!(
        book.call(application, "CentimetersToPoints", &[n(2.0)]),
        n(56.7)
    );
    book.set(application, "PrintCommunication", OFF);
    book.print("Draft", ON);
    assert_eq!(book.get(application, "PrintCommunication"), OFF);
    assert_eq!(book.printed("Draft"), ON);
}

#[test]
fn titles_that_are_no_whole_rows_or_columns_are_none() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, WORKBOOK, |xml| {
        let names = "</sheets><definedNames><definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">Sheet1!$A$1</definedName></definedNames>";
        xml.replace("</sheets>", names)
    });
    let mut book = Book::of(package.to_bytes().expect("bytes"));
    assert_eq!(book.printed("PrintTitleRows"), t(""));
    assert_eq!(book.printed("PrintTitleColumns"), t(""));
    book.print("PrintTitleRows", t("2:3"));
    assert!(book.part(WORKBOOK).contains(">Sheet1!$2:$3</definedName>"));
}

#[test]
fn new_elements_come_in_the_order_of_the_schema() {
    // Neither the properties of the sheet nor its views are in the file, nor what comes after them.
    let mut book = book_of("<sheetFormatPr defaultRowHeight=\"15\"/><sheetData/>");
    book.print("Zoom", OFF);
    book.select("B2");
    let window = book.object(book.runtime.root_application(), "ActiveWindow");
    book.set(window, "FreezePanes", ON);
    let sheet = book.part(SHEET);
    let places = [
        "<sheetPr>",
        "<sheetViews>",
        "<sheetFormatPr",
        "<sheetData/>",
    ]
    .map(|element| sheet.find(element).expect(element));
    assert!(places.is_sorted(), "{sheet}");
}
