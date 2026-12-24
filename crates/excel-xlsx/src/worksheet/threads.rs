//! Reads the threaded comments of a worksheet with the people who wrote them, and writes the ones
//! that changed.

use super::cell_text::{decode_cell_text, encode_attribute_text, encode_cell_text};
use super::cells::cell_reference;
use super::notes::cell_of;
use crate::package_parts::{PartRelationships, add_part, remove_part, unused_part_uri};
use crate::relationships::RelationshipEntry;
use crate::sheet_copies::persons_of;
use crate::structural_shift::shift_ref_attributes;
use crate::xml::root_element_prefix;
use crate::xml_tree::{Node, appended, parse_node, replace_spans, with_attributes};
use crate::{dialect::TRANSITIONAL_SPREADSHEETML_NAMESPACE, discover_workbook_main_document};
use excel_model::{Note, Person, Thread, ThreadComment};
use office_common::{OmResult, StructuralShift};
use office_opc::OpcPackage;
use quick_xml::escape::escape;
use std::collections::{BTreeMap, BTreeSet};

const NAMESPACE: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const THREADS_CONTENT_TYPE: &str = "application/vnd.ms-excel.threadedcomments+xml";
const THREADS_RELATIONSHIP: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const PERSONS_CONTENT_TYPE: &str = "application/vnd.ms-excel.person+xml";
const PERSONS_RELATIONSHIP: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/person";

type Cell = (u32, u32);

/// The threaded comments of the worksheet's parts, whose places are counted through all parts.
fn comments_of(roots: &[Node]) -> impl Iterator<Item = (usize, &Node)> {
    let nodes = roots.iter().flat_map(|root| &root.children);
    nodes.filter(|node| node.is("threadedComment")).enumerate()
}

fn text_of(node: &Node) -> String {
    let text = node.child("text").map(|text| text.text.clone());
    decode_cell_text(text.unwrap_or_default())
}

/// The threads by their cells. A comment that belongs to none is left out, and so is the second
/// thread of a cell.
fn threads_of(roots: &[Node], people: &[Person], part_uri: &str) -> BTreeMap<Cell, Thread> {
    let attribute = |node: &Node, name: &str| {
        let value = node.attribute(name).map(str::to_string);
        value.filter(|value| !value.is_empty())
    };
    // Ids are the same in both cases.
    let key = |id: &str| id.to_ascii_uppercase();
    let comment = |id: String, node: &Node, position: usize| {
        let person = attribute(node, "personId").unwrap_or_default();
        let known = people.iter().find(|known| key(&known.id) == key(&person));
        ThreadComment {
            id,
            person: known.cloned().unwrap_or(Person {
                id: person,
                ..Person::default()
            }),
            date: attribute(node, "dT"),
            text: text_of(node),
            position: Some(position),
        }
    };
    let mut cells = BTreeMap::new();
    let mut threads = BTreeMap::new();
    for (position, node) in comments_of(roots) {
        let (Some(id), None, Some(cell)) = (
            attribute(node, "id"),
            attribute(node, "parentId"),
            cell_of(node, part_uri),
        ) else {
            continue;
        };
        if cells.contains_key(&key(&id)) || threads.contains_key(&cell) {
            continue;
        }
        cells.insert(key(&id), cell);
        let thread = Thread {
            first: comment(id, node, position),
            replies: Vec::new(),
            is_done: node.flag("done", false),
        };
        threads.insert(cell, thread);
    }
    for (position, node) in comments_of(roots) {
        let (Some(id), Some(parent)) = (attribute(node, "id"), attribute(node, "parentId")) else {
            continue;
        };
        let cell = cells.get(&key(&parent)).copied();
        let Some((cell, thread)) = cell.and_then(|cell| Some((cell, threads.get_mut(&cell)?)))
        else {
            continue;
        };
        if let std::collections::btree_map::Entry::Vacant(entry) = cells.entry(key(&id)) {
            entry.insert(cell);
            thread.replies.push(comment(id, node, position));
        }
    }
    for thread in threads.values_mut() {
        thread
            .replies
            .sort_by(|one, other| one.date.cmp(&other.date));
    }
    threads
}

fn roots_of(package: &OpcPackage, parts: &[RelationshipEntry]) -> OmResult<Vec<Node>> {
    let parts = parts.iter().filter_map(|part| package.part(&part.target));
    parts.map(|part| parse_node(&part.bytes, None)).collect()
}

/// The people in the workbook's list, by which comments tell their authors.
fn people_of(root: &Node) -> Vec<Person> {
    let people = root.children.iter().filter(|node| node.is("person"));
    let text = |node: &Node, name: &str| {
        let value = node.attribute(name)?;
        Some(decode_cell_text(value.to_string()))
    };
    people
        .map(|node| Person {
            id: node.attribute("id").unwrap_or_default().to_string(),
            name: text(node, "displayName").unwrap_or_default(),
            user_id: text(node, "userId"),
            provider_id: text(node, "providerId"),
        })
        .collect()
}

/// The threads of a worksheet by their cells, and the cells of all its threaded comments, also of
/// those that belong to no thread.
pub(super) fn read_threads(
    package: &OpcPackage,
    parts: &[RelationshipEntry],
    part_uri: &str,
) -> OmResult<(BTreeMap<Cell, Thread>, BTreeSet<Cell>)> {
    let roots = roots_of(package, parts)?;
    if roots.is_empty() {
        return Ok(Default::default());
    }
    let persons = persons_of(package)?;
    let persons = persons.and_then(|persons| package.part(&persons.target));
    let people = match persons {
        Some(part) => people_of(&parse_node(&part.bytes, None)?),
        None => Vec::new(),
    };
    let cells = comments_of(&roots).filter_map(|(_, node)| cell_of(node, part_uri));
    let cells = cells.collect();
    Ok((threads_of(&roots, &people, part_uri), cells))
}

/// Adds the authors of new comments to the workbook's list. It gives the ids that these people
/// have there.
fn know_people<'n>(
    package: &mut OpcPackage,
    people: impl Iterator<Item = &'n Person>,
) -> OmResult<BTreeMap<&'n str, String>> {
    let mut ids = BTreeMap::new();
    let mut people = people.peekable();
    if people.peek().is_none() {
        return Ok(ids);
    }
    let persons = persons_of(package)?;
    let xml = match &persons {
        Some(persons) => package.part(&persons.target).map(|part| part.bytes.clone()),
        None => None,
    };
    let xml = xml.unwrap_or_else(|| {
        format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<personList xmlns=\"{NAMESPACE}\" xmlns:x=\"{TRANSITIONAL_SPREADSHEETML_NAMESPACE}\"></personList>"
        )
        .into_bytes().into()
    });
    let root = parse_node(&xml, None)?;
    let mut known = people_of(&root);
    let prefix = String::from_utf8_lossy(&root_element_prefix(&xml)).into_owned();
    let mut added = String::new();
    for person in people {
        let is_same = |known: &&Person| {
            let content = |person: &Person| {
                (
                    person.name.clone(),
                    person.user_id.clone(),
                    person.provider_id.clone(),
                )
            };
            content(known) == content(person)
        };
        let by_id = known
            .iter()
            .find(|known| known.id.eq_ignore_ascii_case(&person.id));
        if let Some(known) = by_id.or_else(|| known.iter().find(is_same)) {
            ids.insert(person.id.as_str(), known.id.clone());
            continue;
        }
        let attributes = [
            ("displayName", Some(&person.name)),
            ("id", Some(&person.id)),
            ("userId", person.user_id.as_ref()),
            ("providerId", person.provider_id.as_ref()),
        ];
        added.push_str(&format!("<{prefix}person"));
        for (name, value) in attributes {
            if let Some(value) = value.map(|value| encode_attribute_text(value)) {
                added.push_str(&format!(" {name}=\"{}\"", escape(&value)));
            }
        }
        added.push_str("/>");
        ids.insert(person.id.as_str(), person.id.clone());
        known.push(person.clone());
    }
    if added.is_empty() {
        return Ok(ids);
    }
    let edit = appended(&xml, &root, added.into_bytes())?;
    let xml = replace_spans(&xml, vec![edit]);
    if let Some(persons) = persons {
        package.replace_part_bytes(&persons.target, xml)?;
        return Ok(ids);
    }
    let uri = "xl/persons/person.xml".to_string();
    let uri = if package.contains(&uri) {
        unused_part_uri(package, "xl/persons/person", "xml")
    } else {
        uri
    };
    add_part(package, &uri, PERSONS_CONTENT_TYPE, xml)?;
    let document = discover_workbook_main_document(package)?;
    let mut relationships = PartRelationships::of(package, &document.part_uri)?;
    relationships.add_part(PERSONS_RELATIONSHIP, &uri);
    relationships.save(package)?;
    Ok(ids)
}

fn text_xml(text: &str, prefix: &str) -> Vec<u8> {
    format!("<{prefix}text>{}</{prefix}text>", encode_cell_text(text)).into_bytes()
}

fn new_comment(
    note: &Note,
    thread: &Thread,
    comment: &ThreadComment,
    people: &BTreeMap<&str, String>,
    prefix: &str,
) -> Vec<u8> {
    let mut xml = format!(
        "<{prefix}threadedComment ref=\"{}\"",
        cell_reference(note.cell.0, note.cell.1)
    );
    let mut attribute = |name: &str, value: &str| {
        xml.push_str(&format!(" {name}=\"{}\"", escape(value)));
    };
    if let Some(date) = &comment.date {
        attribute("dT", date);
    }
    let person = people.get(comment.person.id.as_str());
    attribute("personId", person.unwrap_or(&comment.person.id));
    attribute("id", &comment.id);
    if comment.id != thread.first.id {
        attribute("parentId", &thread.first.id);
    } else if thread.is_done {
        attribute("done", "1");
    }
    xml.push('>');
    let end = format!("</{prefix}threadedComment>").into_bytes();
    [xml.into_bytes(), text_xml(&comment.text, prefix), end].concat()
}

/// A comment of the source where its thread is now, with what the model changed.
fn kept_comment(
    xml: &[u8],
    node: &Node,
    note: &Note,
    is_done: Option<bool>,
    text: &str,
    prefix: &str,
) -> OmResult<Vec<u8>> {
    let element = &xml[node.span.clone()];
    let within =
        |span: &std::ops::Range<usize>| span.start - node.span.start..span.end - node.span.start;
    let mut changes = Vec::new();
    let reference = cell_reference(note.cell.0, note.cell.1);
    if node.attribute("ref") != Some(&reference) {
        changes.push(("ref", Some(reference)));
    }
    if let Some(is_done) = is_done.filter(|is_done| *is_done != node.flag("done", false)) {
        changes.push(("done", is_done.then(|| "1".to_string())));
    }
    let mut edits = Vec::new();
    if text_of(node) != text {
        let new = text_xml(text, prefix);
        match node.child("text") {
            Some(old) => edits.push((within(&old.span), new)),
            None if node.open == node.span => {
                let tag = with_attributes(element, &changes)?;
                let (_, whole) = appended(&tag, &parse_node(&tag, None)?, new)?;
                return Ok(whole);
            }
            None => edits.push((within(&(node.open.end..node.open.end)), new)),
        }
        // Mentions tell where names are in the old text.
        if let Some(mentions) = node.child("mentions") {
            edits.push((within(&mentions.span), Vec::new()));
        }
    }
    if !changes.is_empty() {
        let tag = with_attributes(&xml[node.open.clone()], &changes)?;
        edits.push((within(&node.open), tag));
    }
    Ok(replace_spans(element, edits))
}

/// Writes the threads of the model's notes into the parts of the worksheet. Comments that belong
/// to no thread stay with the note of their cell. `cells` are those that the notes of the source
/// had, with what became of them.
pub(super) fn save_threads(
    package: &mut OpcPackage,
    relationships: &mut PartRelationships,
    parts: &[RelationshipEntry],
    notes: &[Note],
    cells: &BTreeMap<Cell, Option<&Note>>,
    shifts: &[StructuralShift],
    part_uri: &str,
) -> OmResult<()> {
    let threads = notes
        .iter()
        .filter_map(|note| Some((note, note.thread.as_ref()?)))
        .collect::<Vec<_>>();
    let is_new = |comment: &&ThreadComment| comment.position.is_none();
    let new = threads.iter().flat_map(|(_, thread)| thread.comments());
    let people = know_people(package, new.filter(is_new).map(|comment| &comment.person))?;
    let new_comments = |note: &Note, thread: &Thread, prefix: &str| {
        let new = thread.comments().filter(is_new);
        let new = new.map(|comment| new_comment(note, thread, comment, &people, prefix));
        new.collect::<Vec<_>>().concat()
    };

    let roots = roots_of(package, parts)?;
    let known = threads_of(&roots, &[], part_uri);
    let known = known.values().flat_map(Thread::comments);
    let known = known
        .filter_map(|comment| comment.position)
        .collect::<BTreeSet<_>>();
    let mut kept = BTreeMap::new();
    let mut last = BTreeMap::new();
    for (note, thread) in &threads {
        let comments = thread.comments();
        let places = comments.filter_map(|comment| Some((comment.position?, comment)));
        let places = places.collect::<BTreeMap<_, _>>();
        if let Some((position, _)) = places.last_key_value() {
            last.insert(*position, (*note, *thread));
        }
        kept.extend(
            places
                .into_iter()
                .map(|(at, comment)| (at, (*note, *thread, comment))),
        );
    }
    let mut added = threads
        .iter()
        .filter(|(_, thread)| thread.comments().all(|comment| comment.position.is_none()))
        .collect::<Vec<_>>();

    let mut position = 0;
    let present = parts.iter().filter(|part| package.contains(&part.target));
    let present = present.cloned().collect::<Vec<_>>();
    for (part, root) in present.iter().zip(&roots) {
        let Some(source) = package.part(&part.target) else {
            continue;
        };
        let xml = &source.bytes;
        let prefix = String::from_utf8_lossy(&root_element_prefix(xml)).into_owned();
        let mut edits = Vec::new();
        let mut count = 0;
        for node in &root.children {
            if !node.is("threadedComment") {
                continue;
            }
            let element = &xml[node.span.clone()];
            let mut new = if let Some((note, thread, comment)) = kept.get(&position) {
                let is_first = comment.id == thread.first.id;
                let is_done = is_first.then_some(thread.is_done);
                kept_comment(xml, node, note, is_done, &comment.text, &prefix)?
            } else if known.contains(&position) {
                Vec::new()
            } else {
                match cell_of(node, part_uri).and_then(|cell| cells.get(&cell)) {
                    Some(Some(note)) => {
                        kept_comment(xml, node, note, None, &text_of(node), &prefix)?
                    }
                    Some(None) => Vec::new(),
                    None => {
                        const NAMES: [&[u8]; 1] = [b"threadedComment"];
                        shift_ref_attributes(element, shifts, &NAMES, "threaded comment")?
                    }
                }
            };
            if let Some((note, thread)) = last.get(&position) {
                new.extend(new_comments(note, thread, &prefix));
            }
            position += 1;
            count += usize::from(!new.is_empty());
            if new != element {
                edits.push((node.span.clone(), new));
            }
        }
        let new = added.drain(..);
        let new = new.map(|(note, thread)| new_comments(note, thread, &prefix));
        let new = new.collect::<Vec<_>>().concat();
        if !new.is_empty() {
            count += 1;
            edits.push(appended(xml, root, new)?);
        }
        if count == 0 {
            relationships.remove(&part.id);
            remove_part(package, &part.target)?;
        } else if !edits.is_empty() {
            let xml = replace_spans(xml, edits);
            package.replace_part_bytes(&part.target, xml)?;
        }
    }
    if added.is_empty() {
        return Ok(());
    }
    let new = added
        .iter()
        .map(|(note, thread)| new_comments(note, thread, ""));
    let xml = [
        format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<ThreadedComments xmlns=\"{NAMESPACE}\" xmlns:x=\"{TRANSITIONAL_SPREADSHEETML_NAMESPACE}\">"
        )
        .into_bytes(),
        new.collect::<Vec<_>>().concat(),
        b"</ThreadedComments>".to_vec(),
    ]
    .concat();
    let uri = unused_part_uri(package, "xl/threadedComments/threadedComment", "xml");
    add_part(package, &uri, THREADS_CONTENT_TYPE, xml)?;
    relationships.add_part(THREADS_RELATIONSHIP, &uri);
    Ok(())
}
