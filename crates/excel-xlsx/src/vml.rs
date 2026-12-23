//! The legacy VML drawings of worksheets, which have the boxes of notes and form controls. They are
//! edited as text because Excel's VML is not reliably XML.

use office_common::{ExcelLimits, OmError, OmResult, StructuralAxis, StructuralShift};
use office_opc::OpcPackage;
use std::ops::Range;

/// A row and a column, from 1.
type Key = (u32, u32);

/// The namespaces that the names in a new shape come from.
const NAMESPACES: [(&str, &str); 3] = [
    ("v", "urn:schemas-microsoft-com:vml"),
    ("o", "urn:schemas-microsoft-com:office:office"),
    ("x", "urn:schemas-microsoft-com:office:excel"),
];

/// The kind of shape that notes are.
const TEXT_BOX: &str = "_x0000_t202";

/// How Excel starts the identifiers of shapes, before a number.
const SHAPE_ID: &str = "_x0000_s";

/// The shapes that belong to one number in the `idmap` of a drawing.
const SHAPES_PER_BLOCK: u64 = 1024;

/// The first `ClientData` element in a text, and the prefix of the names in it.
fn client_data(text: &str) -> Option<(Range<usize>, &str)> {
    const NAME: &str = "ClientData";
    let mut searched = 0;
    while let Some(found) = text[searched..].find(NAME) {
        let name = searched + found;
        searched = name + NAME.len();
        let Some(open) = text[..name].rfind('<') else {
            continue;
        };
        let prefix = &text[open + 1..name];
        let is_prefix = prefix.is_empty()
            || prefix.strip_suffix(':').is_some_and(|prefix| {
                !prefix.is_empty() && prefix.chars().all(|ch| ch.is_alphanumeric())
            });
        if !is_prefix {
            continue;
        }
        let close = format!("</{prefix}{NAME}>");
        let end = searched + text[searched..].find(&close)? + close.len();
        return Some((open..end, prefix));
    }
    None
}

/// The elements that are one shape. Notes can have any of them.
const SHAPE_NAMES: [&str; 9] = [
    "shape",
    "rect",
    "roundrect",
    "oval",
    "line",
    "polyline",
    "arc",
    "curve",
    "image",
];

/// The spans of the shapes in a text.
fn shapes(text: &str) -> Vec<Range<usize>> {
    const OPEN: &str = "<v:";
    let mut shapes = Vec::new();
    let mut searched = 0;
    while let Some(found) = text[searched..].find(OPEN) {
        let start = searched + found;
        let name = start + OPEN.len();
        searched = name;
        // `v:shapetype` starts like a shape but is none.
        let length = text[name..].find(|ch: char| !ch.is_ascii_alphanumeric());
        let name = &text[name..length.map_or(text.len(), |length| name + length)];
        if !SHAPE_NAMES.contains(&name) {
            continue;
        }
        let Some(tag) = text[start..].find('>') else {
            break;
        };
        let tag = start + tag + 1;
        let close = format!("</v:{name}>");
        searched = if text[..tag].ends_with("/>") {
            tag
        } else {
            let Some(end) = text[tag..].find(&close) else {
                break;
            };
            tag + end + close.len()
        };
        shapes.push(start..searched);
    }
    shapes
}

/// The text of the first `<tag>…</tag>` in a block.
fn tag_text<'t>(block: &'t str, tag: &str) -> Option<&'t str> {
    let open = format!("<{tag}>");
    let start = block.find(&open)? + open.len();
    Some(&block[start..start + block[start..].find('<')?])
}

fn tag_number(block: &str, tag: &str) -> OmResult<Option<u32>> {
    tag_text(block, tag)
        .map(|text| {
            text.trim()
                .parse()
                .map_err(|_| OmError::parse(format!("legacy VML {tag} is not a number")))
        })
        .transpose()
}

/// The cell that a shape's client data belongs to.
fn client_cell(block: &str, prefix: &str) -> OmResult<Option<Key>> {
    let row = tag_number(block, &format!("{prefix}Row"))?;
    let column = tag_number(block, &format!("{prefix}Column"))?;
    Ok(row
        .zip(column)
        .filter(|(row, column)| {
            *row < ExcelLimits::MAX_ROW_INDEX && *column < ExcelLimits::MAX_COLUMN_INDEX
        })
        .map(|(row, column)| (row + 1, column + 1)))
}

/// Replaces the text of every `<tag>…</tag>` in a block.
fn replace_tag_text(
    block: &str,
    tag: &str,
    mut replace: impl FnMut(&str) -> OmResult<String>,
) -> OmResult<String> {
    let open = format!("<{tag}>");
    let close = format!("</{tag}>");
    let mut output = String::with_capacity(block.len());
    let mut rest = block;
    while let Some(start) = rest.find(&open) {
        let value_start = start + open.len();
        let Some(value_end) = rest[value_start..]
            .find(&close)
            .map(|end| value_start + end)
        else {
            break;
        };
        output.push_str(&rest[..value_start]);
        output.push_str(&replace(&rest[value_start..value_end])?);
        output.push_str(&close);
        rest = &rest[value_end + close.len()..];
    }
    output.push_str(rest);
    Ok(output)
}

/// Changes the numbers of a box: the column, the offset, the row, and the offset of its upper left
/// corner, and those of its lower right one.
fn replace_anchor(block: &str, prefix: &str, change: impl Fn(&mut [u32; 8])) -> OmResult<String> {
    replace_tag_text(block, &format!("{prefix}Anchor"), |value| {
        let numbers = value
            .split(',')
            .map(|part| part.trim().parse::<u32>())
            .collect::<Result<Vec<_>, _>>()
            .map_err(|_| OmError::parse(format!("legacy VML anchor is not numeric: {value}")))?;
        let mut numbers = <[u32; 8]>::try_from(numbers)
            .map_err(|_| OmError::parse(format!("legacy VML anchor needs 8 values: {value}")))?;
        change(&mut numbers);
        let leading = &value[..value.len() - value.trim_start().len()];
        let trailing = &value[value.trim_end().len()..];
        let numbers = numbers.map(|number| number.to_string()).join(", ");
        Ok(format!("{leading}{numbers}{trailing}"))
    })
}

/// Rewrites the cell and the box of every shape's client data, and takes out the notes whose cells
/// are deleted.
pub(crate) fn shift_vml_part(xml: &[u8], shift: StructuralShift) -> OmResult<Vec<u8>> {
    let text = utf8(xml)?;
    let mut output = String::with_capacity(text.len());
    let mut copied = 0;
    for shape in shapes(text) {
        output.push_str(&shift_client_data_blocks(
            &text[copied..shape.start],
            shift,
        )?);
        copied = shape.end;
        let shape = &text[shape];
        let cell = match client_data(shape) {
            Some((block, prefix)) => client_cell(&shape[block], prefix)?,
            None => None,
        };
        if cell.is_none_or(|cell| shift.shift_cell(cell).is_some()) {
            output.push_str(&shift_client_data_blocks(shape, shift)?);
        }
    }
    output.push_str(&shift_client_data_blocks(&text[copied..], shift)?);
    Ok(output.into_bytes())
}

pub(crate) fn utf8(xml: &[u8]) -> OmResult<&str> {
    std::str::from_utf8(xml).map_err(|_| OmError::parse("legacy VML drawing part is not UTF-8"))
}

/// Moves every `ClientData` block in a text.
fn shift_client_data_blocks(text: &str, shift: StructuralShift) -> OmResult<String> {
    let mut output = String::with_capacity(text.len());
    let mut rest = text;
    while let Some((block, prefix)) = client_data(rest) {
        output.push_str(&rest[..block.start]);
        output.push_str(&shift_client_data(&rest[block.clone()], prefix, shift)?);
        rest = &rest[block.end..];
    }
    output.push_str(rest);
    Ok(output)
}

/// Which numbers of a box are on the axis of a shift.
fn anchor_indices(shift: StructuralShift) -> [usize; 2] {
    match shift.axis {
        StructuralAxis::Rows => [2, 6],
        StructuralAxis::Columns => [0, 4],
    }
}

fn shift_client_data(block: &str, prefix: &str, shift: StructuralShift) -> OmResult<String> {
    let cell = client_cell(block, prefix)?;
    let moved = match cell {
        Some(cell) => Some(shift.shift_cell(cell).ok_or_else(|| {
            OmError::unsupported(
                "structural comment removal is not implemented for a VML note on a deleted cell",
            )
        })?),
        None => None,
    };
    if !shift.is_whole() {
        // A note in the band moves by as much as its cell and keeps the size of its box. Others
        // stay put.
        return match cell.zip(moved) {
            Some((from, to)) => moved_block(block, prefix, from, to),
            None => Ok(block.to_string()),
        };
    }
    let block = match moved {
        Some(cell) => placed_block(block, prefix, cell)?,
        None => block.to_string(),
    };
    // An edge inside a deleted span lands on the first index after the span.
    let collapsed = shift.first - 1;
    let [first, last] = anchor_indices(shift);
    replace_anchor(&block, prefix, |numbers| {
        for index in [first, last] {
            let moved = shift.shift_index(numbers[index].saturating_add(1));
            numbers[index] = moved.map_or(collapsed, |moved| moved - 1);
        }
        numbers[last] = numbers[last].max(numbers[first]);
    })
}

/// Client data that belongs to another cell, with its box where it is.
fn placed_block(block: &str, prefix: &str, cell: Key) -> OmResult<String> {
    let block = replace_tag_text(block, &format!("{prefix}Row"), |_| {
        Ok((cell.0 - 1).to_string())
    })?;
    replace_tag_text(&block, &format!("{prefix}Column"), |_| {
        Ok((cell.1 - 1).to_string())
    })
}

/// Client data that goes from one cell to another together with its box.
fn moved_block(block: &str, prefix: &str, from: Key, to: Key) -> OmResult<String> {
    if from == to {
        return Ok(block.to_string());
    }
    let block = placed_block(block, prefix, to)?;
    let displaced = |edges: [u32; 2], from: u32, to: u32, limit: u32| {
        // The box stays inside the worksheet.
        let least = edges[0].min(edges[1]);
        let most = edges[0].max(edges[1]);
        let by = (i64::from(to) - i64::from(from))
            .min(i64::from(limit - 1) - i64::from(most))
            .max(-i64::from(least));
        edges.map(|edge| u32::try_from(i64::from(edge) + by).unwrap_or(edge))
    };
    replace_anchor(&block, prefix, |numbers| {
        let columns = [numbers[0], numbers[4]];
        let rows = [numbers[2], numbers[6]];
        [numbers[0], numbers[4]] = displaced(columns, from.1, to.1, ExcelLimits::MAX_COLUMN_INDEX);
        [numbers[2], numbers[6]] = displaced(rows, from.0, to.0, ExcelLimits::MAX_ROW_INDEX);
    })
}

/// The box of a note in a drawing.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct NoteShape {
    pub(crate) span: Range<usize>,
    pub(crate) cell: Key,
    pub(crate) is_visible: bool,
}

/// The boxes of notes. Shapes of other kinds, and those that belong to no cell, are left out.
pub(crate) fn note_shapes(text: &str) -> Vec<NoteShape> {
    shapes(text)
        .into_iter()
        .filter_map(|span| {
            let shape = &text[span.clone()];
            let (block, prefix) = client_data(shape)?;
            let block = &shape[block];
            let tag = &block[..block.find('>')?];
            if attribute(tag, "ObjectType").map(|value| &tag[value]) != Some("Note") {
                return None;
            }
            let cell = client_cell(block, prefix).ok().flatten()?;
            // The element without a value says that it is so.
            let visible = format!("{prefix}Visible");
            let is_stated = block.contains(&format!("<{visible}/>"))
                || block.contains(&format!("<{visible} />"));
            let is_visible = match tag_text(block, &visible) {
                Some(value) => !matches!(value.trim(), "False" | "false" | "F" | "f" | "0"),
                None => {
                    is_stated
                        || style(shape)
                            .is_some_and(|style| visibility(&shape[style]) == Some("visible"))
                }
            };
            Some(NoteShape {
                span,
                cell,
                is_visible,
            })
        })
        .collect()
}

/// Where the value of an attribute is in a tag.
fn attribute(tag: &str, name: &str) -> Option<Range<usize>> {
    let mut searched = 0;
    while let Some(found) = tag[searched..].find(name) {
        let start = searched + found;
        searched = start + name.len();
        if !tag[..start].ends_with(char::is_whitespace) {
            continue;
        }
        let rest = tag[searched..].trim_start();
        let Some(rest) = rest.strip_prefix('=') else {
            continue;
        };
        let rest = rest.trim_start();
        let Some(quote) = rest.chars().next().filter(|ch| matches!(ch, '"' | '\'')) else {
            continue;
        };
        let value = tag.len() - rest.len() + 1;
        return Some(value..value + tag[value..].find(quote)?);
    }
    None
}

/// Where the style of a shape is.
fn style(shape: &str) -> Option<Range<usize>> {
    attribute(&shape[..shape.find('>')?], "style")
}

fn visibility(style: &str) -> Option<&str> {
    style.split(';').find_map(|part| {
        let (name, value) = part.split_once(':')?;
        (name.trim() == "visibility").then(|| value.trim())
    })
}

/// The box of a note that shows all the time, or only on demand.
fn with_visibility(shape: &str, is_visible: bool) -> OmResult<String> {
    let mut shape = shape.to_string();
    let value = if is_visible { "visible" } else { "hidden" };
    if let Some(range) = style(&shape) {
        let mut parts = shape[range.clone()]
            .split(';')
            .filter(|part| {
                !part.trim().is_empty()
                    && part
                        .split_once(':')
                        .is_none_or(|(name, _)| name.trim() != "visibility")
            })
            .map(str::to_string)
            .collect::<Vec<_>>();
        parts.push(format!("visibility:{value}"));
        shape.replace_range(range, &parts.join(";"));
    }
    let (block, prefix) = client_data(&shape)
        .map(|(block, prefix)| (block, prefix.to_string()))
        .ok_or_else(|| OmError::parse("legacy VML note has no client data"))?;
    let mut text = shape[block.clone()].to_string();
    // Whatever the element says, it goes first.
    for (open, close) in [
        (format!("<{prefix}Visible/>"), String::new()),
        (format!("<{prefix}Visible />"), String::new()),
        (format!("<{prefix}Visible>"), format!("</{prefix}Visible>")),
    ] {
        while let Some(start) = text.find(&open) {
            let Some(end) = text[start..].find(&close) else {
                break;
            };
            text.replace_range(start..start + end.max(open.len()) + close.len(), "");
        }
    }
    if is_visible {
        let end = text.len() - format!("</{prefix}ClientData>").len();
        text.insert_str(end, &format!("<{prefix}Visible/>"));
    }
    shape.replace_range(block, &text);
    Ok(shape)
}

/// The box of a note as it is after its cell moves.
pub(crate) fn moved_note(
    text: &str,
    shape: &NoteShape,
    cell: Key,
    is_visible: bool,
) -> OmResult<String> {
    let mut moved = text[shape.span.clone()].to_string();
    if shape.cell != cell {
        let (block, prefix) = client_data(&moved)
            .ok_or_else(|| OmError::parse("legacy VML note has no client data"))?;
        let new = moved_block(&moved[block.clone()], prefix, shape.cell, cell)?;
        moved.replace_range(block, &new);
    }
    if shape.is_visible != is_visible {
        moved = with_visibility(&moved, is_visible)?;
    }
    Ok(moved)
}

/// The box of a note that has none yet, next to its cell and as large as Excel makes it where rows
/// and columns have their usual sizes.
fn new_note(cell: Key, is_visible: bool) -> String {
    let (row, column) = (cell.0 - 1, cell.1 - 1);
    // At the right edge of the worksheet, the box is to the left of the cell.
    let left = if column + 3 < ExcelLimits::MAX_COLUMN_INDEX {
        column + 1
    } else {
        column - 3
    };
    let top = row.saturating_sub(1).min(ExcelLimits::MAX_ROW_INDEX - 5);
    let offset = if row == 0 { 2 } else { 10 };
    let (visibility, visible) = if is_visible {
        ("visible", "<x:Visible/>")
    } else {
        ("hidden", "")
    };
    format!(
        "<v:shape id=\"{SHAPE_ID}1\" type=\"#{TEXT_BOX}\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:{visibility}\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\"><v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{left}, 15, {top}, {offset}, {}, 31, {}, {}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{column}</x:Column>{visible}</x:ClientData></v:shape>",
        left + 2,
        top + 4,
        offset - 1,
    )
}

/// The box of a note that comes from elsewhere, like the one that it had there if that can be used
/// in any drawing.
pub(crate) fn added_note(cell: Key, is_visible: bool, old: Option<&str>) -> OmResult<String> {
    let usable = old.filter(|old| {
        // A picture has a relationship of the old drawing, which may define other kinds of shapes
        // as well.
        let tag = &old[..old.find('>').unwrap_or(old.len())];
        let kind = attribute(tag, "type").map(|kind| &tag[kind]);
        !old.contains("relid") && kind.is_none_or(|kind| kind.strip_prefix('#') == Some(TEXT_BOX))
    });
    if let Some(old) = usable
        && let [shape] = note_shapes(old).as_slice()
        && shape.span == (0..old.len())
    {
        return moved_note(old, shape, cell, is_visible);
    }
    Ok(new_note(cell, is_visible))
}

/// A drawing without shapes, whose shapes will have the numbers of a block.
pub(crate) fn empty_drawing(number: u64) -> String {
    let namespaces = NAMESPACES
        .map(|(prefix, namespace)| format!(" xmlns:{prefix}=\"{namespace}\""))
        .concat();
    format!(
        "<xml{namespaces}><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{number}\"/></o:shapelayout></xml>"
    )
}

/// The highest number among the identifiers of shapes.
fn last_shape_number(text: &str) -> Option<u64> {
    text.match_indices(SHAPE_ID)
        .filter_map(|(index, _)| {
            let digits = &text[index + SHAPE_ID.len()..];
            let end = digits
                .find(|ch: char| !ch.is_ascii_digit())
                .unwrap_or(digits.len());
            digits[..end].parse::<u64>().ok()
        })
        .max()
}

/// The numbers that `idmap` gives to the shapes of a drawing.
fn shape_blocks(text: &str) -> Option<(Range<usize>, Vec<u64>)> {
    let start = text.find("idmap")?;
    let tag = &text[start..start + text[start..].find('>')?];
    let value = attribute(tag, "data")?;
    let blocks = tag[value.clone()]
        .split(',')
        .filter_map(|block| block.trim().parse().ok())
        .collect();
    Some((start + value.start..start + value.end, blocks))
}

/// The first number for shapes that no drawing of the package uses.
pub(crate) fn unused_shape_block(package: &OpcPackage) -> u64 {
    package
        .parts()
        .iter()
        .filter(|part| part.name.to_ascii_lowercase().ends_with(".vml"))
        .filter_map(|part| shape_blocks(utf8(&part.bytes).ok()?))
        .flat_map(|(_, blocks)| blocks)
        .max()
        .unwrap_or(0)
        + 1
}

/// A drawing with shapes added at its end.
pub(crate) fn with_added_shapes(text: &str, added: &[String]) -> OmResult<String> {
    let mut output = text.to_string();
    if added.is_empty() {
        return Ok(output);
    }
    let end = text
        .rfind("</xml>")
        .ok_or_else(|| OmError::unsupported("a legacy VML drawing without an xml root"))?;
    let root = text.find("<xml").map_or("", |start| {
        let tag = &text[start..];
        &tag[..tag.find('>').unwrap_or(tag.len())]
    });
    let declared = |tag: &str| {
        NAMESPACES
            .iter()
            .filter(|(prefix, _)| {
                let declaration = format!("xmlns:{prefix}=");
                !root.contains(&declaration) && !tag.contains(&declaration)
            })
            .map(|(prefix, namespace)| format!(" xmlns:{prefix}=\"{namespace}\""))
            .collect::<String>()
    };
    let mut new = String::new();
    if !text.contains(&format!("id=\"{TEXT_BOX}\"")) {
        new.push_str(&format!(
            "<v:shapetype id=\"{TEXT_BOX}\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"{}><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>",
            declared("")
        ));
    }
    let old_blocks = shape_blocks(text);
    let mut blocks = old_blocks
        .as_ref()
        .map_or_else(Vec::new, |(_, blocks)| blocks.clone());
    let mut number = last_shape_number(text)
        .unwrap_or_else(|| blocks.first().copied().unwrap_or(1) * SHAPES_PER_BLOCK);
    for shape in added {
        number += 1;
        let block = number / SHAPES_PER_BLOCK;
        if block > 0 && !blocks.contains(&block) {
            blocks.push(block);
        }
        let tag = &shape[..shape.find('>').unwrap_or(shape.len())];
        let mut changes = vec![(tag.len()..tag.len(), declared(tag))];
        // Another identifier may repeat the old one.
        for name in ["id", "o:spid"] {
            changes
                .extend(attribute(tag, name).map(|value| (value, format!("{SHAPE_ID}{number}"))));
        }
        changes.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
        let mut shape = shape.clone();
        for (range, value) in changes {
            shape.replace_range(range, &value);
        }
        new.push_str(&shape);
    }
    output.insert_str(end, &new);
    if let Some((range, old)) = old_blocks
        && old != blocks
    {
        let blocks = blocks.iter().map(u64::to_string).collect::<Vec<_>>();
        output.replace_range(range, &blocks.join(","));
    }
    Ok(output)
}

/// Whether a drawing has shapes of any kind.
pub(crate) fn has_shapes(text: &str) -> bool {
    !shapes(text).is_empty() || text.contains("<v:group")
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rows(first: u32, count: u32, insert: bool) -> StructuralShift {
        StructuralShift {
            axis: StructuralAxis::Rows,
            first,
            count,
            insert,
            band: None,
            until: None,
            grows_from: None,
        }
    }

    fn shifted(vml: &str, shift: StructuralShift) -> String {
        String::from_utf8(shift_vml_part(vml.as_bytes(), shift).unwrap()).unwrap()
    }

    #[test]
    fn notes_have_boxes_of_any_kind() {
        let note = |name: &str, row: u32| {
            format!(
                "<v:{name} id=\"_x0000_s{row}\" arcsize=\"1f\"><x:ClientData ObjectType=\"Note\"><x:Row>{row}</x:Row><x:Column>0</x:Column></x:ClientData></v:{name}>"
            )
        };
        let vml = format!(
            "<v:shapetype id=\"a\"></v:shapetype><v:line id=\"b\"/>{}<v:shape id=\"c\" />{}",
            note("roundrect", 1),
            note("shape", 2)
        );
        let cells = |vml: &str| {
            let shapes = note_shapes(vml).into_iter();
            shapes.map(|shape| shape.cell).collect::<Vec<_>>()
        };
        assert_eq!(cells(&vml), [(2, 1), (3, 1)]);
        let left = shifted(&vml, rows(2, 1, false));
        assert_eq!(cells(&left), [(2, 1)]);
        assert!(
            left.contains("<v:line id=\"b\"/><v:shape id=\"c\" />"),
            "{left}"
        );
        // Such a box needs no other element of its drawing.
        let round = note("roundrect", 1);
        let added = added_note((5, 1), false, Some(&round)).unwrap();
        assert!(added.starts_with("<v:roundrect "), "{added}");
        let picture = round.replace("arcsize", "type=\"#_x0000_t75\" arcsize");
        let added = added_note((5, 1), false, Some(&picture)).unwrap();
        assert!(added.starts_with("<v:shape "), "{added}");
        assert!(has_shapes(&round) && !has_shapes("<v:shapetype id=\"a\"></v:shapetype>"));
    }

    #[test]
    fn note_rows_and_anchors_move() {
        let vml = "<v:shape><x:ClientData ObjectType=\"Note\"><x:Anchor>\n    2, 15, 2, 10, 4, 15, 6, 4</x:Anchor><x:Row>3</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>";
        let moved = shifted(vml, rows(3, 2, true));
        assert!(
            moved.contains("<x:Row>5</x:Row><x:Column>1</x:Column>"),
            "{moved}"
        );
        assert!(
            moved.contains("<x:Anchor>\n    2, 15, 4, 10, 4, 15, 8, 4</x:Anchor>"),
            "{moved}"
        );
        let columns = StructuralShift {
            axis: StructuralAxis::Columns,
            first: 1,
            count: 1,
            ..rows(1, 1, true)
        };
        let moved = shifted(vml, columns);
        assert!(
            moved.contains("<x:Row>3</x:Row><x:Column>2</x:Column>"),
            "{moved}"
        );
        assert!(moved.contains("3, 15, 2, 10, 5, 15, 6, 4"), "{moved}");
        assert_eq!(shifted(vml, rows(4, 1, false)), "");

        // Some writers have other prefixes.
        let other = vml.replace("x:", "xvml:");
        let moved = shifted(&other, rows(3, 2, true));
        assert!(moved.contains("<xvml:Row>5</xvml:Row>"), "{moved}");
        assert!(moved.contains("2, 15, 4, 10, 4, 15, 8, 4"), "{moved}");
    }

    #[test]
    fn a_box_moves_with_its_cell_and_stays_on_the_worksheet() {
        let mut banded = rows(2, 3, true);
        banded.band = Some((1, 5));
        let text = new_note((4, 2), false);
        let moved = shifted(&text, banded);
        assert!(moved.contains("2, 15, 5, 10, 4, 31, 9, 9"), "{moved}");
        assert_eq!(note_shapes(&moved)[0].cell, (7, 2));

        let shape = &note_shapes(&text)[0];
        assert_eq!(shape.span, 0..text.len());
        let top = moved_note(&text, shape, (1, 1), false).unwrap();
        assert!(top.contains("1, 15, 0, 10, 3, 31, 4, 9"), "{top}");
        let corner = moved_note(&text, shape, (1_048_576, 16_384), false).unwrap();
        assert!(
            corner.contains("16381, 15, 1048571, 10, 16383, 31, 1048575, 9"),
            "{corner}"
        );
        for cell in [(1, 1), (2, 3), (1_048_576, 16_384)] {
            let text = new_note(cell, true);
            let shape = &note_shapes(&text)[0];
            assert_eq!((shape.cell, shape.is_visible), (cell, true));
        }
    }

    #[test]
    fn notes_show_and_hide() {
        let hidden = new_note((1, 1), false);
        let shape = &note_shapes(&hidden)[0];
        assert!(!shape.is_visible);
        let visible = moved_note(&hidden, shape, (1, 1), true).unwrap();
        assert!(note_shapes(&visible)[0].is_visible);
        assert!(visible.contains("visibility:visible\""), "{visible}");
        assert!(visible.contains("<x:Visible/></x:ClientData>"), "{visible}");
        let again = moved_note(&visible, &note_shapes(&visible)[0], (1, 1), false).unwrap();
        assert_eq!(again, hidden);

        // Some writers state the value.
        let stated = hidden.replace("x:", "xvml:").replace(
            "</xvml:ClientData>",
            "<xvml:Visible>False</xvml:Visible></xvml:ClientData>",
        );
        assert!(!note_shapes(&stated)[0].is_visible);
        let visible = moved_note(&stated, &note_shapes(&stated)[0], (1, 1), true).unwrap();
        assert!(
            visible.contains("<xvml:Visible/></xvml:ClientData>"),
            "{visible}"
        );
        assert!(!visible.contains("False</xvml:Visible>"), "{visible}");
    }

    #[test]
    fn shapes_are_added_with_numbers_of_their_own() {
        let first = with_added_shapes(&empty_drawing(3), &[new_note((1, 1), false)]).unwrap();
        assert!(first.contains("id=\"_x0000_s3073\""), "{first}");
        assert_eq!(first.matches("<v:shapetype").count(), 1);
        let copied = added_note(
            (5, 5),
            false,
            Some(&first[note_shapes(&first)[0].span.clone()]),
        );
        let second = with_added_shapes(&first, &[copied.unwrap()]).unwrap();
        assert!(second.contains("id=\"_x0000_s3074\""), "{second}");
        assert_eq!(second.matches("<v:shapetype").count(), 1);
        assert_eq!(
            note_shapes(&second)
                .iter()
                .map(|shape| shape.cell)
                .collect::<Vec<_>>(),
            [(1, 1), (5, 5)]
        );

        // The numbers of a drawing go on in another block.
        let full = first.replace("_s3073", "_s4095");
        let next = with_added_shapes(&full, &[new_note((2, 2), false)]).unwrap();
        assert!(next.contains("data=\"3,4\""), "{next}");
        assert!(next.contains("id=\"_x0000_s4096\""), "{next}");

        let mut empty = second.clone();
        for shape in note_shapes(&second).into_iter().rev() {
            empty.replace_range(shape.span, "");
        }
        assert!(has_shapes(&second) && !has_shapes(&empty), "{empty}");
    }

    #[test]
    fn shapes_declare_the_names_that_the_root_does_not() {
        let bare = "<xml><v:shape id=\"_x0000_s1\" xmlns:v=\"urn:schemas-microsoft-com:vml\"></v:shape></xml>";
        let changed = with_added_shapes(bare, &[new_note((1, 1), false)]).unwrap();
        let shape = &changed[note_shapes(&changed)[0].span.clone()];
        let tag = &shape[..shape.find('>').unwrap()];
        for (prefix, _) in NAMESPACES {
            assert!(tag.contains(&format!("xmlns:{prefix}=")), "{changed}");
        }
        assert!(tag.contains("id=\"_x0000_s2\""), "{changed}");
    }

    #[test]
    fn a_picture_does_not_come_along() {
        let picture = new_note((1, 1), false).replace("<v:fill ", "<v:fill o:relid=\"rId1\" ");
        let added = added_note((2, 2), false, Some(&picture)).unwrap();
        assert_eq!(added, new_note((2, 2), false));
    }
}
