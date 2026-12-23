//! Reads the notes of a worksheet and writes the ones that changed: the text in the comments part,
//! the box in the legacy drawing, and the threaded comment that a note may stand in for.

use super::cell_text::{decode_cell_text, encode_cell_text, text_needs_space_preserved};
use super::cells::{cell_reference, parse_bounded_a1_rect};
use super::layout_changes::{child_edit, relationships_declaration, worksheet_children};
use super::outside_sheet_data;
use crate::dialect::{
    OoxmlDialect, OoxmlRelationshipKind, relationship_type, relationship_type_is,
};
use crate::package_parts::{
    PartRelationships, add_part, add_part_by_extension, remove_part, unused_part_uri,
};
use crate::relationships::RelationshipEntry;
use crate::structural_shift::shift_ref_attributes;
use crate::vml;
use crate::xml::root_element_prefix;
use crate::xml_tree::{Node, appended, parse_node, replace_spans, with_attributes};
use excel_model::{Note, NoteRun, NoteRunProperty, WorksheetData};
use office_common::{OmError, OmResult, StructuralShift};
use office_opc::OpcPackage;
use quick_xml::escape::escape;
use std::collections::{BTreeMap, BTreeSet};

const COMMENTS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";

/// The elements that come before `legacyDrawing` in a worksheet, `hyperlinks` and what comes
/// before it left out.
const BEFORE_LEGACY_DRAWING: [&[u8]; 23] = [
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
    b"colBreaks",
    b"customProperties",
    b"cellWatches",
    b"ignoredErrors",
];

/// The elements that come after those and before `legacyDrawing`.
const DRAWING_ELEMENTS: [&[u8]; 2] = [b"smartTags", b"drawing"];

/// How the author of a note begins that only repeats a threaded comment.
const THREAD: &str = "tc={";

/// The parts that the notes of a worksheet are in.
struct NoteParts {
    comments: Option<RelationshipEntry>,
    threads: Vec<RelationshipEntry>,
    drawing: Option<RelationshipEntry>,
    has_more_comments: bool,
}

fn note_parts(
    entries: &[RelationshipEntry],
    drawing_id: Option<&str>,
    dialect: OoxmlDialect,
) -> NoteParts {
    let of_kind = |kind| {
        entries
            .iter()
            .filter(move |entry| relationship_type_is(dialect, &entry.relationship_type, kind))
    };
    let mut comments = of_kind(OoxmlRelationshipKind::Comments);
    NoteParts {
        comments: comments.next().cloned(),
        has_more_comments: comments.next().is_some(),
        threads: entries
            .iter()
            .filter(|entry| entry.relationship_type.ends_with("/threadedComment"))
            .cloned()
            .collect(),
        drawing: of_kind(OoxmlRelationshipKind::VmlDrawing)
            .find(|entry| Some(entry.id.as_str()) == drawing_id)
            .cloned(),
    }
}

/// The relationship of the legacy drawing that a worksheet names.
fn legacy_drawing_id(xml: &[u8]) -> OmResult<Option<String>> {
    let xml = outside_sheet_data(xml);
    let children = worksheet_children(&xml)?;
    let Some(child) = children
        .iter()
        .find(|child| child.local_name == b"legacyDrawing")
    else {
        return Ok(None);
    };
    let node = parse_node(&xml[child.span.clone()], None)?;
    Ok(node.relationship().map(|(_, id)| id.to_string()))
}

fn cell_of(node: &Node, part_uri: &str) -> Option<(u32, u32)> {
    let range = parse_bounded_a1_rect(node.attribute("ref")?, part_uri, "comment").ok()?;
    Some((range.row_first, range.col_first))
}

/// The authors of a comments part and the elements of its comments.
fn authors_and_comments(root: &Node) -> (Vec<String>, Vec<&Node>) {
    let of = |list: &str, name: &'static str| {
        root.children
            .iter()
            .filter(|child| child.is(list))
            .flat_map(|list| &list.children)
            .filter(|child| child.is(name))
            .collect::<Vec<_>>()
    };
    let authors = of("authors", "author").into_iter();
    (
        authors
            .map(|author| decode_cell_text(author.text.clone()))
            .collect(),
        of("commentList", "comment"),
    )
}

fn author_of(node: &Node, authors: &[String]) -> String {
    let index = node.number::<usize>("authorId");
    let author = index.and_then(|index| authors.get(index));
    author.cloned().unwrap_or_default()
}

fn runs_of(node: &Node) -> Vec<NoteRun> {
    let text_of = |node: &Node| decode_cell_text(node.text.clone());
    let mut runs = Vec::new();
    for child in node
        .child("text")
        .into_iter()
        .flat_map(|text| &text.children)
    {
        if child.is("t") {
            runs.push(NoteRun {
                text: text_of(child),
                properties: None,
            });
        } else if child.is("r") {
            let properties = child.child("rPr").map(|properties| {
                properties
                    .children
                    .iter()
                    .map(|property| NoteRunProperty {
                        name: String::from_utf8_lossy(&property.local_name).into_owned(),
                        attributes: property.own_attributes().cloned().collect(),
                    })
                    .collect()
            });
            runs.push(NoteRun {
                text: child.child("t").map(text_of).unwrap_or_default(),
                properties,
            });
        }
    }
    runs
}

/// The notes of a worksheet by row and column.
pub(super) fn read_notes(
    package: &OpcPackage,
    part_uri: &str,
    entries: &[RelationshipEntry],
    dialect: OoxmlDialect,
) -> OmResult<Vec<Note>> {
    let parts = note_parts(entries, None, dialect);
    let Some(comments) = parts
        .comments
        .and_then(|comments| package.part(&comments.target))
    else {
        return Ok(Vec::new());
    };
    let drawing = match package.part(part_uri) {
        Some(part) => {
            let id = legacy_drawing_id(&part.bytes)?;
            note_parts(entries, id.as_deref(), dialect).drawing
        }
        None => None,
    };
    let drawing = drawing
        .and_then(|drawing| package.part(&drawing.target))
        .and_then(|part| vml::utf8(&part.bytes).ok())
        .unwrap_or_default();
    let shapes = vml::note_shapes(drawing)
        .into_iter()
        .map(|shape| (shape.cell, shape))
        .collect::<BTreeMap<_, _>>();
    let mut threads = BTreeSet::new();
    for thread in &parts.threads {
        if let Some(part) = package.part(&thread.target) {
            let root = parse_node(&part.bytes, None)?;
            let cells = root.children.iter();
            threads.extend(cells.filter_map(|node| cell_of(node, part_uri)));
        }
    }
    let root = parse_node(&comments.bytes, None)?;
    let (authors, nodes) = authors_and_comments(&root);
    let mut notes = BTreeMap::new();
    for (position, node) in nodes.into_iter().enumerate() {
        let Some(cell) = cell_of(node, part_uri) else {
            continue;
        };
        let author = author_of(node, &authors);
        let shape = shapes.get(&cell);
        notes.entry(cell).or_insert(Note {
            key: 0,
            cell,
            is_threaded: author.starts_with(THREAD) || threads.contains(&cell),
            author,
            runs: runs_of(node),
            is_visible: shape.is_some_and(|shape| shape.is_visible),
            shape: shape.map(|shape| drawing[shape.span.clone()].to_string()),
            position: Some(position),
        });
    }
    Ok(notes.into_values().collect())
}

fn text_xml(note: &Note, prefix: &str) -> String {
    let mut xml = format!("<{prefix}text>");
    for run in &note.runs {
        let space = if text_needs_space_preserved(&run.text) {
            " xml:space=\"preserve\""
        } else {
            ""
        };
        let text = format!(
            "<{prefix}t{space}>{}</{prefix}t>",
            encode_cell_text(&run.text)
        );
        let Some(properties) = &run.properties else {
            // Text without a font can only stand alone outside of a run.
            xml.push_str(&if note.runs.len() == 1 {
                text
            } else {
                format!("<{prefix}r>{text}</{prefix}r>")
            });
            continue;
        };
        xml.push_str(&format!("<{prefix}r><{prefix}rPr>"));
        for property in properties {
            xml.push_str(&format!("<{prefix}{}", property.name));
            for (name, value) in &property.attributes {
                xml.push_str(&format!(" {name}=\"{}\"", escape(value)));
            }
            xml.push_str("/>");
        }
        xml.push_str(&format!("</{prefix}rPr>{text}</{prefix}r>"));
    }
    xml.push_str(&format!("</{prefix}text>"));
    xml
}

/// The comments part with the notes that the model has.
fn write_comments(xml: &[u8], notes: &[Note], part_uri: &str) -> OmResult<Vec<u8>> {
    let root = parse_node(xml, None)?;
    let prefix = String::from_utf8_lossy(&root_element_prefix(xml)).into_owned();
    let (mut authors, nodes) = authors_and_comments(&root);
    let known = authors.len();
    let mut content = Vec::new();
    for note in notes {
        let reference = cell_reference(note.cell.0, note.cell.1);
        let source = note.position.and_then(|position| nodes.get(position));
        let is_kept = |node: &&&Node| author_of(node, &authors[..known]) == note.author;
        if let Some(node) = source.filter(is_kept) {
            let mut edits = Vec::new();
            if node.attribute("ref") != Some(&reference) {
                let tag = with_attributes(&xml[node.open.clone()], &[("ref", Some(reference))])?;
                edits.push((node.open.clone(), tag));
            }
            if runs_of(node) != note.runs {
                let text = text_xml(note, &prefix).into_bytes();
                edits.push(match node.child("text") {
                    Some(old) => (old.span.clone(), text),
                    None => appended(xml, node, text)?,
                });
            }
            for (span, _) in &mut edits {
                *span = span.start - node.span.start..span.end - node.span.start;
            }
            content.extend(replace_spans(&xml[node.span.clone()], edits));
            continue;
        }
        let author = authors.iter().position(|author| *author == note.author);
        let author = author.unwrap_or_else(|| {
            authors.push(note.author.clone());
            authors.len() - 1
        });
        let text = text_xml(note, &prefix);
        content.extend(
            format!(
                "<{prefix}comment ref=\"{reference}\" authorId=\"{author}\" shapeId=\"0\">{text}</{prefix}comment>"
            )
            .bytes(),
        );
    }
    // What could not be read stays.
    for node in nodes {
        if cell_of(node, part_uri).is_none() {
            content.extend_from_slice(&xml[node.span.clone()]);
        }
    }

    let mut edits = Vec::new();
    let list_xml = |name: &str, content: Vec<u8>| {
        let open = format!("<{prefix}{name}>").into_bytes();
        [open, content, format!("</{prefix}{name}>").into_bytes()].concat()
    };
    let new_authors = authors[known..]
        .iter()
        .map(|author| {
            format!(
                "<{prefix}author>{}</{prefix}author>",
                encode_cell_text(author)
            )
        })
        .collect::<String>()
        .into_bytes();
    let list = root.child("commentList");
    let mut added = Vec::new();
    match root.child("authors") {
        Some(node) if !new_authors.is_empty() => edits.push(appended(xml, node, new_authors)?),
        Some(_) => {}
        // The authors come first.
        None => match list {
            Some(list) => edits.push((
                list.span.start..list.span.start,
                list_xml("authors", new_authors),
            )),
            None => added = list_xml("authors", new_authors),
        },
    }
    match list {
        Some(list) => {
            let open = &xml[list.open.clone()];
            let content = if list.open == list.span {
                list_xml("commentList", content)
            } else {
                let close = format!("</{prefix}commentList>").into_bytes();
                [open.to_vec(), content, close].concat()
            };
            edits.push((list.span.clone(), content));
        }
        None => added.extend(list_xml("commentList", content)),
    }
    if !added.is_empty() {
        edits.push(appended(xml, &root, added)?);
    }
    Ok(replace_spans(xml, edits))
}

/// The cells that the notes of a comments part had, and the notes that the model has of them.
fn notes_by_source_cell<'n>(
    xml: &[u8],
    notes: &'n [Note],
    part_uri: &str,
) -> OmResult<BTreeMap<(u32, u32), Option<&'n Note>>> {
    let root = parse_node(xml, None)?;
    let (_, nodes) = authors_and_comments(&root);
    let kept = notes
        .iter()
        .filter_map(|note| Some((note.position?, note)))
        .collect::<BTreeMap<_, _>>();
    let mut cells = BTreeMap::new();
    for (position, node) in nodes.into_iter().enumerate() {
        if let Some(cell) = cell_of(node, part_uri) {
            cells
                .entry(cell)
                .or_insert_with(|| kept.get(&position).copied());
        }
    }
    Ok(cells)
}

/// The threaded comments whose notes the model still has, where those are now. Nothing where none
/// is left.
fn write_threads(
    xml: &[u8],
    cells: &BTreeMap<(u32, u32), Option<&Note>>,
    shifts: &[StructuralShift],
    part_uri: &str,
) -> OmResult<Option<Vec<u8>>> {
    let root = parse_node(xml, None)?;
    let mut edits = Vec::new();
    let mut count = 0;
    for node in &root.children {
        let known = cell_of(node, part_uri).and_then(|cell| cells.get(&cell));
        let element = &xml[node.span.clone()];
        let new = match known {
            Some(Some(note)) => {
                let reference = cell_reference(note.cell.0, note.cell.1);
                let open = &xml[node.open.clone()];
                let tag = with_attributes(open, &[("ref", Some(reference))])?;
                [&tag, &element[open.len()..]].concat()
            }
            Some(None) => Vec::new(),
            None => {
                shift_ref_attributes(element, shifts, &[b"threadedComment"], "threaded comment")?
            }
        };
        count += usize::from(!new.is_empty());
        if new != element {
            edits.push((node.span.clone(), new));
        }
    }
    Ok((count > 0).then(|| replace_spans(xml, edits)))
}

/// The legacy drawing with the boxes of the notes that the model has.
fn write_drawing(
    text: &str,
    notes: &[Note],
    cells: &BTreeMap<(u32, u32), Option<&Note>>,
    shifts: &[StructuralShift],
) -> OmResult<String> {
    let shifted = |text: &str| -> OmResult<String> {
        let mut bytes = text.as_bytes().to_vec();
        for &shift in shifts {
            bytes = vml::shift_vml_part(&bytes, shift)?;
        }
        Ok(vml::utf8(&bytes)?.to_string())
    };
    let mut output = String::with_capacity(text.len());
    let mut copied = 0;
    let mut drawn = BTreeSet::new();
    for shape in vml::note_shapes(text) {
        let Some(note) = cells.get(&shape.cell) else {
            continue;
        };
        output.push_str(&shifted(&text[copied..shape.span.start])?);
        copied = shape.span.end;
        let Some(note) = note else {
            continue;
        };
        if !drawn.insert(note.key) {
            continue;
        }
        // The box follows the edits, and then its note, which may have been moved in between.
        let old = &text[shape.span.clone()];
        let moved = shifted(old)?;
        let moved = if moved.is_empty() { old } else { &moved };
        let new = match vml::note_shapes(moved).first() {
            Some(shape) => vml::moved_note(moved, shape, note.cell, note.is_visible)?,
            None => moved.to_string(),
        };
        output.push_str(&new);
    }
    output.push_str(&shifted(&text[copied..])?);
    let added = notes
        .iter()
        .filter(|note| {
            // A note that the file has without a box stays without one until it has to show.
            !drawn.contains(&note.key) && (note.position.is_none() || note.is_visible)
        })
        .map(|note| vml::added_note(note.cell, note.is_visible, note.shape.as_deref()))
        .collect::<OmResult<Vec<_>>>()?;
    vml::with_added_shapes(&output, &added)
}

/// Writes the notes that the model has where they changed. The parts are as the source has them,
/// before any structural edit.
pub(super) fn save_notes(
    package: &mut OpcPackage,
    part_uri: &str,
    worksheet: &WorksheetData,
    dialect: OoxmlDialect,
) -> OmResult<()> {
    if !worksheet.layout_changes.notes {
        return Ok(());
    }
    let xml = package
        .part(part_uri)
        .ok_or_else(|| OmError::invalid_state(format!("the package has no {part_uri}")))?
        .bytes
        .clone();
    let notes = worksheet.notes();
    let shifts = &worksheet.structural_shifts;
    let mut relationships = PartRelationships::of(package, part_uri)?;
    let drawing_id = legacy_drawing_id(&xml)?;
    let parts = note_parts(&relationships.entries()?, drawing_id.as_deref(), dialect);
    if parts.has_more_comments {
        return Err(OmError::unsupported(
            "changing the notes of a worksheet with more than one comments part is not implemented",
        ));
    }
    if drawing_id.is_some() && parts.drawing.is_none() {
        return Err(OmError::unsupported(
            "changing notes is not implemented for a worksheet without its legacy drawing",
        ));
    }
    let bytes_of = |package: &OpcPackage, part_uri: &str| {
        package
            .part(part_uri)
            .map(|part| part.bytes.clone())
            .ok_or_else(|| OmError::invalid_state(format!("the package has no {part_uri}")))
    };
    let type_of = |kind| {
        relationship_type(dialect, kind).ok_or_else(|| {
            OmError::unsupported("note relationships are not defined for this dialect")
        })
    };

    let source = match &parts.comments {
        Some(comments) => bytes_of(package, &comments.target)?,
        None => format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<comments xmlns=\"{}\"><authors/><commentList/></comments>",
            dialect.spreadsheetml_namespace()
        )
        .into_bytes(),
    };
    let cells = notes_by_source_cell(&source, notes, part_uri)?;
    let written = write_comments(&source, notes, part_uri)?;
    let is_empty = authors_and_comments(&parse_node(&written, None)?)
        .1
        .is_empty();
    match &parts.comments {
        Some(comments) if is_empty => {
            relationships.remove(&comments.id);
            remove_part(package, &comments.target)?;
        }
        Some(comments) => package.replace_part_bytes(&comments.target, written)?,
        None if is_empty => {}
        None => {
            let uri = unused_part_uri(package, "xl/comments", "xml");
            add_part(package, &uri, COMMENTS_CONTENT_TYPE, written)?;
            relationships.add_part(type_of(OoxmlRelationshipKind::Comments)?, &uri);
        }
    }

    for thread in &parts.threads {
        let Some(part) = package.part(&thread.target) else {
            continue;
        };
        match write_threads(&part.bytes, &cells, shifts, part_uri)? {
            Some(xml) => package.replace_part_bytes(&thread.target, xml)?,
            None => {
                relationships.remove(&thread.id);
                remove_part(package, &thread.target)?;
            }
        }
    }

    let mut legacy_drawing = None;
    if let Some(drawing) = &parts.drawing {
        let bytes = bytes_of(package, &drawing.target)?;
        let old = vml::utf8(&bytes)?;
        let new = write_drawing(old, notes, &cells, shifts)?;
        if vml::has_shapes(old) && !vml::has_shapes(&new) {
            relationships.remove(&drawing.id);
            remove_part(package, &drawing.target)?;
            legacy_drawing = Some(None);
        } else {
            package.replace_part_bytes(&drawing.target, new.into_bytes())?;
        }
    } else {
        let blank = vml::empty_drawing(vml::unused_shape_block(package));
        let new = write_drawing(&blank, notes, &cells, shifts)?;
        if vml::has_shapes(&new) {
            let uri = unused_part_uri(package, "xl/drawings/vmlDrawing", "vml");
            add_part_by_extension(package, &uri, VML_CONTENT_TYPE, new.into_bytes())?;
            let kind = type_of(OoxmlRelationshipKind::VmlDrawing)?;
            legacy_drawing = Some(Some(relationships.add_part(kind, &uri)));
        }
    }
    relationships.save(package)?;
    let Some(id) = legacy_drawing else {
        return Ok(());
    };
    let children = worksheet_children(&xml)?;
    let element = id.map_or_else(Vec::new, |id| {
        let prefix = String::from_utf8_lossy(&root_element_prefix(&xml)).into_owned();
        let namespace = dialect.office_document_relationships_namespace();
        let declaration = relationships_declaration(&xml, &children, namespace);
        format!("<{prefix}legacyDrawing{declaration} r:id=\"{id}\"/>").into_bytes()
    });
    let before = [&BEFORE_LEGACY_DRAWING[..], &DRAWING_ELEMENTS[..]].concat();
    let edit = child_edit(&children, b"legacyDrawing", &before, element);
    package.replace_part_bytes(part_uri, replace_spans(&xml, edit.into_iter().collect()))
}
