//! How a sheet is printed, as `printOptions`, `pageMargins`, `pageSetup`, `headerFooter`, and the
//! `pageSetUpPr` of its properties have it.

use super::super::xml_tree::{Node, parse_node, with_attributes};
use super::cell_text::{decode_cell_text, encode_cell_text, text_needs_space_preserved};
use super::layout_changes::{Child, Edits};
use excel_model::{HeadersFooters, PageKind, PageMargins, PageSetup, PrintedErrors, PrintedNotes};
use office_common::OmResult;

/// The elements of a sheet up to those about printing. Chart sheets have some of them, in the same
/// order.
const ORDER: [&[u8]; 24] = [
    b"sheetPr",
    b"dimension",
    b"sheetViews",
    b"sheetFormatPr",
    b"cols",
    b"sheetData",
    b"sheetCalcPr",
    b"sheetProtection",
    b"protectedRanges",
    b"scenarios",
    b"autoFilter",
    b"sortState",
    b"dataConsolidate",
    b"customSheetViews",
    b"mergeCells",
    b"phoneticPr",
    b"conditionalFormatting",
    b"dataValidations",
    b"hyperlinks",
    b"printOptions",
    b"pageMargins",
    b"pageSetup",
    b"headerFooter",
    b"rowBreaks",
];

const NOTES: [(PrintedNotes, &str); 3] = [
    (PrintedNotes::None, "none"),
    (PrintedNotes::AsDisplayed, "asDisplayed"),
    (PrintedNotes::AtEnd, "atEnd"),
];

const ERRORS: [(PrintedErrors, &str); 4] = [
    (PrintedErrors::Displayed, "displayed"),
    (PrintedErrors::Blank, "blank"),
    (PrintedErrors::Dash, "dash"),
    (PrintedErrors::NotAvailable, "NA"),
];

const TEXTS: [(PageKind, &str); 3] = [
    (PageKind::Odd, "odd"),
    (PageKind::Even, "even"),
    (PageKind::First, "first"),
];

fn choice<T: Copy + Default>(names: &[(T, &str)], node: &Node, attribute: &str) -> T {
    let name = node.attribute(attribute).unwrap_or_default();
    names
        .iter()
        .find(|(_, found)| *found == name)
        .map_or_else(T::default, |(value, _)| *value)
}

fn choice_name<T: Copy + PartialEq>(names: &[(T, &str)], value: T) -> Option<String> {
    names
        .iter()
        .find(|(found, _)| *found == value)
        .map(|(_, name)| (*name).to_string())
}

/// A number that files write without a sign: the largest ones stand for negative numbers.
fn signed(node: &Node, attribute: &str) -> Option<i32> {
    let number = node.number::<i64>(attribute)?;
    i32::try_from(number)
        .ok()
        .or_else(|| u32::try_from(number).ok().map(|number| number as i32))
}

fn child_node(xml: &[u8], children: &[Child], name: &[u8]) -> Option<Node> {
    let child = children.iter().find(|child| child.local_name == name)?;
    parse_node(&xml[child.span.clone()], None).ok()
}

/// Reads how a sheet is printed. What the file does not say, or says in a way that cannot be read,
/// has its default.
pub(super) fn read_page_setup(xml: &[u8], children: &[Child]) -> PageSetup {
    let mut setup = PageSetup::default();
    let node = |name: &[u8]| child_node(xml, children, name);
    if let Some(node) = node(b"sheetPr") {
        setup.fits_pages = node
            .child("pageSetUpPr")
            .is_some_and(|node| node.flag("fitToPage", false));
    }
    if let Some(node) = node(b"printOptions") {
        setup.is_centered_horizontally = node.flag("horizontalCentered", false);
        setup.is_centered_vertically = node.flag("verticalCentered", false);
        setup.prints_headings = node.flag("headings", false);
        // Both have to be on for lines to print.
        setup.prints_gridlines = node.flag("gridLines", false) && node.flag("gridLinesSet", true);
    }
    if let Some(node) = node(b"pageMargins") {
        let margins = &mut setup.margins;
        for (name, margin) in [
            ("left", &mut margins.left),
            ("right", &mut margins.right),
            ("top", &mut margins.top),
            ("bottom", &mut margins.bottom),
            ("header", &mut margins.header),
            ("footer", &mut margins.footer),
        ] {
            if let Some(stated) = node.number::<f64>(name).filter(|stated| stated.is_finite()) {
                *margin = stated;
            }
        }
    }
    if let Some(node) = node(b"pageSetup") {
        setup.paper_size = node.number("paperSize").unwrap_or(1);
        setup.is_landscape = node.attribute("orientation") == Some("landscape");
        setup.scale = node.number("scale").unwrap_or(100);
        setup.pages_wide = node.number("fitToWidth").unwrap_or(1);
        setup.pages_tall = node.number("fitToHeight").unwrap_or(1);
        setup.first_page_number = node
            .flag("useFirstPageNumber", false)
            .then(|| signed(&node, "firstPageNumber").unwrap_or(1));
        setup.goes_over_then_down = node.attribute("pageOrder") == Some("overThenDown");
        setup.is_black_and_white = node.flag("blackAndWhite", false);
        setup.is_draft = node.flag("draft", false);
        setup.notes = choice(&NOTES, &node, "cellComments");
        setup.errors = choice(&ERRORS, &node, "errors");
        setup.horizontal_quality = signed(&node, "horizontalDpi").unwrap_or(600);
        setup.vertical_quality = signed(&node, "verticalDpi").unwrap_or(600);
    }
    if let Some(node) = node(b"headerFooter") {
        let headers = &mut setup.headers_footers;
        headers.even_differs = node.flag("differentOddEven", false);
        headers.first_differs = node.flag("differentFirst", false);
        headers.scales_with_document = node.flag("scaleWithDoc", true);
        headers.aligns_with_margins = node.flag("alignWithMargins", true);
        for (kind, name) in TEXTS {
            let text = |place: &str| {
                node.child(&format!("{name}{place}"))
                    .map_or_else(String::new, |node| decode_cell_text(node.text.clone()))
            };
            let texts = headers.texts_mut(kind);
            texts.header = text("Header");
            texts.footer = text("Footer");
        }
    }
    setup
}

/// Attributes that change, in the order that Excel writes them.
type Changes = Vec<(&'static str, Option<String>)>;

fn flag(changes: &mut Changes, name: &'static str, old: bool, new: bool, default: bool) {
    if old != new {
        changes.push((name, (new != default).then(|| u8::from(new).to_string())));
    }
}

/// Writes how a sheet is printed where the model has it another way than the source.
pub(super) fn write_page_setup(
    xml: &[u8],
    children: &[Child],
    setup: &PageSetup,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<()> {
    let old = read_page_setup(xml, children);
    if old == *setup {
        return Ok(());
    }
    if old.fits_pages != setup.fits_pages {
        write_fits_pages(xml, children, setup.fits_pages, prefix, edits)?;
    }
    let mut put = |name: &str, changes: Changes| -> OmResult<()> {
        if changes.is_empty() {
            return Ok(());
        }
        let old = children
            .iter()
            .find(|child| child.local_name == name.as_bytes());
        match old {
            Some(old) => edits.push((
                old.open.clone(),
                with_attributes(&xml[old.open.clone()], &changes)?,
            )),
            None => {
                let tag = format!("<{prefix}{name}/>");
                insert(
                    children,
                    name,
                    with_attributes(tag.as_bytes(), &changes)?,
                    edits,
                );
            }
        }
        Ok(())
    };
    put("printOptions", print_options(&old, setup))?;
    put(
        "pageMargins",
        margins(&old.margins, &setup.margins, children),
    )?;
    put("pageSetup", page_attributes(&old, setup))?;
    if old.headers_footers != setup.headers_footers {
        write_headers_footers(
            xml,
            children,
            &old.headers_footers,
            &setup.headers_footers,
            prefix,
            edits,
        )?;
    }
    Ok(())
}

/// Adds an element after those that come before it in a sheet.
fn insert(children: &[Child], name: &str, element: Vec<u8>, edits: &mut Edits) {
    let before = ORDER
        .iter()
        .take_while(|found| **found != name.as_bytes())
        .collect::<Vec<_>>();
    let place = children
        .iter()
        .filter(|child| before.contains(&&child.local_name.as_slice()))
        .map(|child| child.span.end)
        .max()
        .or(children.first().map(|first| first.span.start));
    if let Some(place) = place {
        edits.push((place..place, element));
    }
}

fn write_fits_pages(
    xml: &[u8],
    children: &[Child],
    fits_pages: bool,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<()> {
    let changes = [("fitToPage", fits_pages.then(|| "1".to_string()))];
    let fresh = with_attributes(format!("<{prefix}pageSetUpPr/>").as_bytes(), &changes)?;
    let Some(properties) = children.iter().find(|child| child.local_name == b"sheetPr") else {
        let element = [
            format!("<{prefix}sheetPr>").as_bytes(),
            &fresh,
            format!("</{prefix}sheetPr>").as_bytes(),
        ]
        .concat();
        if let Some(first) = children.first() {
            // It comes before everything, also before views that are new at the same place.
            edits.insert(0, (first.span.start..first.span.start, element));
        }
        return Ok(());
    };
    let xml = &xml[properties.span.clone()];
    let start = properties.span.start;
    let node = parse_node(xml, None)?;
    if let Some(old) = node.child("pageSetUpPr") {
        edits.push((
            start + old.open.start..start + old.open.end,
            with_attributes(&xml[old.open.clone()], &changes)?,
        ));
        return Ok(());
    }
    // It comes last among the properties.
    if properties.open == properties.span {
        let tag = with_attributes(xml, &[])?;
        let element = [
            &tag[..tag.len() - 2],
            b">",
            &fresh,
            format!("</{prefix}sheetPr>").as_bytes(),
        ]
        .concat();
        edits.push((properties.span.clone(), element));
    } else {
        let end = node
            .children
            .last()
            .map_or(node.open.end, |last| last.span.end);
        edits.push((start + end..start + end, fresh));
    }
    Ok(())
}

fn print_options(old: &PageSetup, new: &PageSetup) -> Changes {
    let mut changes = Changes::new();
    flag(
        &mut changes,
        "horizontalCentered",
        old.is_centered_horizontally,
        new.is_centered_horizontally,
        false,
    );
    flag(
        &mut changes,
        "verticalCentered",
        old.is_centered_vertically,
        new.is_centered_vertically,
        false,
    );
    flag(
        &mut changes,
        "headings",
        old.prints_headings,
        new.prints_headings,
        false,
    );
    if old.prints_gridlines != new.prints_gridlines {
        let lines = new.prints_gridlines.then(|| "1".to_string());
        changes.push(("gridLines", lines));
        // It is on where the file does not say otherwise.
        changes.push(("gridLinesSet", None));
    }
    changes
}

fn margins(old: &PageMargins, new: &PageMargins, children: &[Child]) -> Changes {
    // The element needs all six.
    let is_new = !children
        .iter()
        .any(|child| child.local_name == b"pageMargins");
    if old == new {
        return Changes::new();
    }
    [
        ("left", old.left, new.left),
        ("right", old.right, new.right),
        ("top", old.top, new.top),
        ("bottom", old.bottom, new.bottom),
        ("header", old.header, new.header),
        ("footer", old.footer, new.footer),
    ]
    .into_iter()
    .filter(|(_, old, new)| is_new || old != new)
    .map(|(name, _, new)| (name, Some(new.to_string())))
    .collect()
}

fn page_attributes(old: &PageSetup, new: &PageSetup) -> Changes {
    let mut changes = Changes::new();
    let unsigned = |number: i32| (number as u32).to_string();
    if old.paper_size != new.paper_size {
        changes.push(("paperSize", Some(new.paper_size.to_string())));
        // Sizes of a paper that is no more.
        changes.extend(["paperHeight", "paperWidth"].map(|name| (name, None)));
    }
    if old.scale != new.scale {
        changes.push(("scale", Some(new.scale.to_string())));
    }
    if old.first_page_number != new.first_page_number {
        changes.push(("firstPageNumber", new.first_page_number.map(unsigned)));
        changes.push((
            "useFirstPageNumber",
            new.first_page_number.map(|_| "1".to_string()),
        ));
    }
    for (name, old, new) in [
        ("fitToWidth", old.pages_wide, new.pages_wide),
        ("fitToHeight", old.pages_tall, new.pages_tall),
    ] {
        if old != new {
            changes.push((name, Some(new.to_string())));
        }
    }
    if old.goes_over_then_down != new.goes_over_then_down {
        let order = new.goes_over_then_down.then(|| "overThenDown".to_string());
        changes.push(("pageOrder", order));
    }
    if old.is_landscape != new.is_landscape {
        let orientation = if new.is_landscape {
            "landscape"
        } else {
            "portrait"
        };
        changes.push(("orientation", Some(orientation.to_string())));
    }
    flag(
        &mut changes,
        "blackAndWhite",
        old.is_black_and_white,
        new.is_black_and_white,
        false,
    );
    flag(&mut changes, "draft", old.is_draft, new.is_draft, false);
    if old.notes != new.notes {
        changes.push(("cellComments", choice_name(&NOTES, new.notes)));
    }
    if old.errors != new.errors {
        changes.push(("errors", choice_name(&ERRORS, new.errors)));
    }
    for (name, old, new) in [
        (
            "horizontalDpi",
            old.horizontal_quality,
            new.horizontal_quality,
        ),
        ("verticalDpi", old.vertical_quality, new.vertical_quality),
    ] {
        if old != new {
            changes.push((name, Some(unsigned(new))));
        }
    }
    changes
}

fn write_headers_footers(
    xml: &[u8],
    children: &[Child],
    old: &HeadersFooters,
    new: &HeadersFooters,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<()> {
    let mut changes = Changes::new();
    for (name, old, new, default) in [
        (
            "differentOddEven",
            old.even_differs,
            new.even_differs,
            false,
        ),
        (
            "differentFirst",
            old.first_differs,
            new.first_differs,
            false,
        ),
        (
            "scaleWithDoc",
            old.scales_with_document,
            new.scales_with_document,
            true,
        ),
        (
            "alignWithMargins",
            old.aligns_with_margins,
            new.aligns_with_margins,
            true,
        ),
    ] {
        flag(&mut changes, name, old, new, default);
    }
    let source = children
        .iter()
        .find(|child| child.local_name == b"headerFooter");
    let fresh = format!("<{prefix}headerFooter/>");
    let fragment = source.map_or(fresh.as_bytes(), |child| &xml[child.span.clone()]);
    let node = parse_node(fragment, None)?;
    let mut content = Vec::new();
    for (kind, name) in TEXTS {
        let (old, new) = (old.texts(kind), new.texts(kind));
        for (place, old, new) in [
            ("Header", &old.header, &new.header),
            ("Footer", &old.footer, &new.footer),
        ] {
            let name = format!("{name}{place}");
            match node.child(&name) {
                Some(source) if old == new => content.extend(&fragment[source.span.clone()]),
                _ if new.is_empty() => {}
                _ => {
                    let space = if text_needs_space_preserved(new) {
                        " xml:space=\"preserve\""
                    } else {
                        ""
                    };
                    let text = encode_cell_text(new);
                    content
                        .extend(format!("<{prefix}{name}{space}>{text}</{prefix}{name}>").bytes());
                }
            }
        }
    }
    let mut element = with_attributes(&fragment[node.open.clone()], &changes)?;
    if !content.is_empty() {
        if element.ends_with(b"/>") {
            element.truncate(element.len() - 2);
            element.push(b'>');
        }
        element.extend(content);
        element.extend(format!("</{prefix}headerFooter>").bytes());
    } else if !element.ends_with(b"/>") {
        element.insert(element.len() - 1, b'/');
    }
    match source {
        Some(source) => edits.push((source.span.clone(), element)),
        None => insert(children, "headerFooter", element, edits),
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::super::{read_presentation, write_presentation};
    use super::*;
    use excel_model::WorksheetData;

    fn changed(content: &str, change: impl FnOnce(&mut PageSetup)) -> String {
        let xml = format!("<worksheet>{content}</worksheet>");
        let mut data = WorksheetData::default();
        read_presentation(xml.as_bytes(), &mut data.structural_owners);
        assert!(data.change_page_setup(change));
        let output = write_presentation(xml.as_bytes(), &data).unwrap();
        let mut again = WorksheetData::default();
        read_presentation(&output, &mut again.structural_owners);
        assert_eq!(again.page_setup(), data.page_setup());
        let output = String::from_utf8(output).unwrap();
        output["<worksheet>".len()..output.len() - "</worksheet>".len()].to_string()
    }

    #[test]
    fn elements_that_are_added_go_where_the_schema_has_them() {
        let output = changed(
            "<sheetPr><tabColor rgb=\"FF0000FF\"/></sheetPr><sheetData/><mergeCells/><drawing/>",
            |setup| {
                setup.margins.left = 0.25;
                setup.is_landscape = true;
                setup.is_centered_horizontally = true;
                setup.fits_pages = true;
                setup.pages_tall = 0;
                setup.headers_footers.odd.header = "&CA & B".to_string();
                setup.headers_footers.first.footer = " x".to_string();
                setup.headers_footers.first_differs = true;
            },
        );
        assert_eq!(
            output,
            "<sheetPr><tabColor rgb=\"FF0000FF\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>\
             <sheetData/><mergeCells/><printOptions horizontalCentered=\"1\"/>\
             <pageMargins left=\"0.25\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>\
             <pageSetup fitToHeight=\"0\" orientation=\"landscape\"/>\
             <headerFooter differentFirst=\"1\"><oddHeader>&amp;CA &amp; B</oddHeader>\
             <firstFooter xml:space=\"preserve\"> x</firstFooter></headerFooter><drawing/>"
        );
    }

    #[test]
    fn what_the_model_does_not_have_stays() {
        let source = "<sheetPr codeName=\"S\"/><sheetData/><printOptions gridLines=\"1\" gridLinesSet=\"0\"/><pageMargins left=\"1\" right=\"1\" top=\"1\" bottom=\"1\" header=\"0.5\" footer=\"0.5\"/><pageSetup paperSize=\"9\" paperHeight=\"297mm\" copies=\"2\" firstPageNumber=\"4294967293\" useFirstPageNumber=\"1\" r:id=\"rId1\"/><headerFooter><oddHeader>&amp;L_x000a_</oddHeader><extLst/></headerFooter>";
        let output = changed(source, |setup| {
            assert!(!setup.prints_gridlines);
            assert_eq!(setup.first_page_number, Some(-3));
            setup.prints_gridlines = true;
            setup.paper_size = 1;
            setup.fits_pages = true;
            setup.margins.top = 0.1;
            setup.first_page_number = None;
        });
        assert_eq!(
            output,
            "<sheetPr codeName=\"S\"><pageSetUpPr fitToPage=\"1\"/></sheetPr><sheetData/><printOptions gridLines=\"1\"/><pageMargins left=\"1\" right=\"1\" top=\"0.1\" bottom=\"1\" header=\"0.5\" footer=\"0.5\"/><pageSetup paperSize=\"1\" copies=\"2\" r:id=\"rId1\"/><headerFooter><oddHeader>&amp;L_x000a_</oddHeader><extLst/></headerFooter>"
        );
        // A text that did not change keeps its spelling, and all of them can go.
        let output = changed(source, |setup| {
            setup.headers_footers.odd.footer = "&RB".to_string();
        });
        assert!(
            output.ends_with("<headerFooter><oddHeader>&amp;L_x000a_</oddHeader><oddFooter>&amp;RB</oddFooter></headerFooter>"),
            "{output}"
        );
        let output = changed(source, |setup| {
            setup.headers_footers.odd.header.clear();
        });
        assert!(
            output.ends_with("r:id=\"rId1\"/><headerFooter/>"),
            "{output}"
        );
    }
}
