//! Replaying recorded structural shifts onto the parts a worksheet owns: comment anchors, legacy
//! VML shape anchors, hyperlink snapshots, and drawing anchors.

use super::vml::shift_vml_part;
use super::{
    WorksheetSupportParts, parse_comment_part_summary, parse_relationship_entries_for_part,
    parse_vml_drawing_part_summary, relationships_part_uri_for_part, replay_shifts_on_ref,
    xml_error, xml_local_name,
};
use excel_model::{WorkbookState, WorksheetData};
use office_common::{OmError, OmResult, StructuralAxis, StructuralShift};
use office_opc::OpcPackage;
use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, Writer};
use std::collections::BTreeSet;
use std::io::Cursor;

/// Rewrites every `comment@ref` in a comments part and removes the comments whose cells are
/// deleted. A part that loses every comment stays with an empty list, which the schema allows.
pub(crate) fn shift_comment_part(xml: &[u8], shift: StructuralShift) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(Cursor::new(xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    // Depth inside a removed comment element, whose events are skipped.
    let mut skipping = 0usize;
    loop {
        let event = reader.read_event_into(&mut buffer).map_err(xml_error)?;
        if skipping > 0 {
            match event {
                Event::Start(_) => skipping += 1,
                Event::End(_) => skipping -= 1,
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
            continue;
        }
        let event = match event {
            Event::Start(element) if xml_local_name(element.name().as_ref()) == b"comment" => {
                match shift_comment_element(&element, shift)? {
                    Some(element) => Event::Start(element),
                    None => {
                        skipping = 1;
                        buffer.clear();
                        continue;
                    }
                }
            }
            Event::Empty(element) if xml_local_name(element.name().as_ref()) == b"comment" => {
                match shift_comment_element(&element, shift)? {
                    Some(element) => Event::Empty(element),
                    None => {
                        buffer.clear();
                        continue;
                    }
                }
            }
            Event::Eof => break,
            event => event.into_owned(),
        };
        writer.write_event(event).map_err(xml_error)?;
        buffer.clear();
    }
    Ok(writer.into_inner().into_inner())
}

/// A comment element with its `ref` moved, or `None` when its cell is deleted.
fn shift_comment_element(
    element: &BytesStart<'_>,
    shift: StructuralShift,
) -> OmResult<Option<BytesStart<'static>>> {
    let mut shifted =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    for attribute in element.attributes() {
        let attribute = attribute.map_err(xml_error)?;
        if attribute.key.as_ref() == b"ref" {
            let reference = attribute.unescape_value().map_err(xml_error)?;
            let Some(moved) = replay_shifts_on_ref(&[shift], &reference)? else {
                return Ok(None);
            };
            shifted.push_attribute(("ref", moved.as_str()));
        } else {
            shifted.push_attribute(attribute);
        }
    }
    Ok(Some(shifted))
}

/// Replays structural shifts onto the cell anchors of every picture, shape, and other non-chart
/// object in a drawing part. Chart frames are skipped because the model moves their anchors.
/// Anchors are edited in place, so all other drawing bytes are preserved; `editAs="absolute"` and
/// `absoluteAnchor` objects do not move with cells.
pub(crate) fn shift_drawing_part(xml: &[u8], shifts: &[StructuralShift]) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut output = Vec::with_capacity(xml.len());
    let mut copied = 0usize;
    let mut depth = 0usize;
    let mut anchor_start = None::<usize>;
    loop {
        let before = usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
        match reader.read_event().map_err(xml_error)? {
            Event::Start(element) => {
                depth += 1;
                if depth == 2
                    && matches!(
                        xml_local_name(element.name().as_ref()),
                        b"twoCellAnchor" | b"oneCellAnchor"
                    )
                {
                    anchor_start = Some(before);
                }
            }
            Event::End(_) => {
                if depth == 2
                    && let Some(start) = anchor_start.take()
                {
                    let end = usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
                    let anchor = std::str::from_utf8(&xml[start..end])
                        .map_err(|_| OmError::parse("drawing anchor is not UTF-8"))?;
                    output.extend_from_slice(&xml[copied..start]);
                    output.extend_from_slice(shift_drawing_anchor(anchor, shifts)?.as_bytes());
                    copied = end;
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    output.extend_from_slice(&xml[copied..]);
    Ok(output)
}

fn shift_drawing_anchor(anchor: &str, shifts: &[StructuralShift]) -> OmResult<String> {
    if anchor.contains("http://schemas.openxmlformats.org/drawingml/2006/chart\"") {
        return Ok(anchor.to_string());
    }
    let open_end = anchor.find('>').unwrap_or(anchor.len());
    let open_tag = &anchor[..open_end];
    let name_end = open_tag[1..]
        .find(|ch: char| ch.is_whitespace() || ch == '>' || ch == '/')
        .map_or(open_tag.len(), |offset| offset + 1);
    let element_name = &open_tag[1..name_end];
    let prefix = element_name
        .rsplit_once(':')
        .map_or(String::new(), |(prefix, _)| format!("{prefix}:"));
    let one_cell = element_name.ends_with("oneCellAnchor");
    let edit_as = ["editAs=\"", "editAs='"]
        .iter()
        .find_map(|marker| {
            let start = open_tag.find(marker)? + marker.len();
            let end = open_tag[start..].find(['"', '\''])?;
            Some(&open_tag[start..start + end])
        })
        .unwrap_or("twoCell");
    if edit_as == "absolute" {
        return Ok(anchor.to_string());
    }
    let move_only = one_cell || edit_as == "oneCell";
    let marker = |anchor: &str, name: &str| -> Option<(u32, u32)> {
        let open = format!("<{prefix}{name}>");
        let close = format!("</{prefix}{name}>");
        let start = anchor.find(&open)? + open.len();
        let body = &anchor[start..start + anchor[start..].find(&close)?];
        let value = |tag: &str| -> Option<u32> {
            let open = format!("<{prefix}{tag}>");
            let start = body.find(&open)? + open.len();
            body[start..start + body[start..].find('<')?]
                .trim()
                .parse()
                .ok()
        };
        Some((value("col")?, value("row")?))
    };
    let mut anchor = anchor.to_string();
    for &shift in shifts {
        let Some(from) = marker(&anchor, "from") else {
            return Err(OmError::parse("drawing anchor has no from marker"));
        };
        let to = if one_cell {
            None
        } else {
            marker(&anchor, "to")
        };
        let axis = |cell: (u32, u32)| match shift.axis {
            StructuralAxis::Rows => cell.1,
            StructuralAxis::Columns => cell.0,
        };
        let moved = |zero_based: u32| match shift.shift_index(zero_based + 1) {
            Some(moved) => (moved - 1, false),
            None if shift.insert => (shift.axis_max() - 1, false),
            None => (shift.first - 1, true),
        };
        let (new_from, from_collapsed) = moved(axis(from));
        let new_to = to.map(|to| {
            if move_only {
                let span = axis(to).saturating_sub(axis(from));
                ((new_from + span).min(shift.axis_max() - 1), false)
            } else {
                let (value, collapsed) = moved(axis(to));
                (value.max(new_from), collapsed)
            }
        });
        let (tag, offset_tag) = match shift.axis {
            StructuralAxis::Rows => ("row", "rowOff"),
            StructuralAxis::Columns => ("col", "colOff"),
        };
        let mut markers = vec![("from", new_from, from_collapsed)];
        if let Some((value, collapsed)) = new_to {
            markers.push(("to", value, collapsed));
        }
        for (name, value, collapsed) in markers {
            let open = format!("<{prefix}{name}>");
            let close = format!("</{prefix}{name}>");
            let start = anchor.find(&open).map(|start| start + open.len());
            let Some(start) = start else { continue };
            let end = start + anchor[start..].find(&close).unwrap_or(0);
            let mut body =
                replace_tag_text(&anchor[start..end], &format!("{prefix}{tag}"), |_| {
                    Ok(value.to_string())
                })?;
            if collapsed {
                body = replace_tag_text(&body, &format!("{prefix}{offset_tag}"), |_| {
                    Ok("0".to_string())
                })?;
            }
            anchor.replace_range(start..end, &body);
        }
    }
    Ok(anchor)
}

/// Replays structural shifts onto the `ref` attribute of every element named in `local_names`.
/// A reference the shifts delete is refused, naming it as `owner`.
pub(crate) fn shift_ref_attributes(
    xml: &[u8],
    shifts: &[StructuralShift],
    local_names: &[&[u8]],
    owner: &str,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(Cursor::new(xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let shifted = |element: &BytesStart<'_>| -> OmResult<BytesStart<'static>> {
        let mut shifted =
            BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
        for attribute in element.attributes() {
            let attribute = attribute.map_err(xml_error)?;
            if attribute.key.as_ref() == b"ref" {
                let reference = attribute.unescape_value().map_err(xml_error)?;
                let moved = replay_shifts_on_ref(shifts, &reference)?.ok_or_else(|| {
                    OmError::invalid_state(format!(
                        "{owner} {reference} was deleted by a structural shift"
                    ))
                })?;
                shifted.push_attribute(("ref", moved.as_str()));
            } else {
                shifted.push_attribute(attribute);
            }
        }
        Ok(shifted)
    };
    let is_ranged =
        |element: &BytesStart<'_>| local_names.contains(&xml_local_name(element.name().as_ref()));
    loop {
        let event = reader.read_event_into(&mut buffer).map_err(xml_error)?;
        let event = match event {
            Event::Start(element) if is_ranged(&element) => Event::Start(shifted(&element)?),
            Event::Empty(element) if is_ranged(&element) => Event::Empty(shifted(&element)?),
            Event::Eof => break,
            event => event.into_owned(),
        };
        writer.write_event(event).map_err(xml_error)?;
        buffer.clear();
    }
    Ok(writer.into_inner().into_inner())
}

/// Replaces the text of every `<tag>…</tag>` in `block`.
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

impl WorksheetSupportParts {
    /// Moves the worksheet snapshot's hyperlink references through a whole-row or whole-column
    /// shift so save validation expects the rewritten worksheet, and drops the hyperlinks on
    /// deleted cells. Their relationships stay in the part, unused.
    pub fn apply_structural_shift(&mut self, shift: StructuralShift) -> OmResult<()> {
        if self.comment_part_uris.len() != self.comment_part_source_bytes.len()
            || self.vml_drawing_part_uris.len() != self.vml_drawing_part_source_bytes.len()
        {
            return Err(OmError::unsupported(
                "structural comment anchor retarget requires the source comment and VML parts",
            ));
        }
        // Comment and VML parts move as bytes; their expected summaries are re-read from the
        // moved bytes so save validation checks the parts the save writes.
        for (part_uri, bytes) in &mut self.comment_part_source_bytes {
            *bytes = shift_comment_part(bytes, shift)?.into();
            let summary = parse_comment_part_summary(bytes)?;
            if let Some(anchor_refs) = self.comment_anchor_refs.get_mut(part_uri) {
                *anchor_refs = summary
                    .comments
                    .iter()
                    .map(|comment| comment.reference.clone())
                    .collect();
            }
            if self.comment_summaries.contains_key(part_uri) {
                self.comment_summaries.insert(part_uri.clone(), summary);
            }
        }
        for (part_uri, bytes) in &mut self.vml_drawing_part_source_bytes {
            *bytes = shift_vml_part(bytes, shift)?.into();
            if self.vml_drawing_summaries.contains_key(part_uri) {
                self.vml_drawing_summaries
                    .insert(part_uri.clone(), parse_vml_drawing_part_summary(bytes)?);
            }
        }
        let shifts = [shift];
        let moved = |reference: &str| replay_shifts_on_ref(&shifts, reference);
        let mut references = Vec::with_capacity(self.hyperlink_refs.len());
        for reference in &self.hyperlink_refs {
            references.extend(moved(reference)?);
        }
        self.hyperlink_refs = references;
        let mut summaries = Vec::with_capacity(self.hyperlink_summaries.len());
        for mut summary in std::mem::take(&mut self.hyperlink_summaries) {
            if let Some(reference) = moved(&summary.reference)? {
                summary.reference = reference;
                summaries.push(summary);
            }
        }
        self.hyperlink_summaries = summaries;
        let mut bindings = Vec::with_capacity(self.hyperlink_bindings.len());
        for mut binding in std::mem::take(&mut self.hyperlink_bindings) {
            if let Some(reference) = moved(&binding.reference)? {
                binding.reference = reference;
                bindings.push(binding);
            }
        }
        self.hyperlink_bindings = bindings;
        if let Some(mut summary) = self.hyperlinks_part_summary.take() {
            let mut attr_maps = Vec::new();
            let mut inner_xmls = Vec::new();
            for (mut attributes, inner_xml) in summary
                .hyperlink_attr_maps
                .into_iter()
                .zip(summary.hyperlink_inner_xmls)
            {
                if let Some(reference) = attributes.get_mut("ref") {
                    let Some(moved) = moved(reference)? else {
                        let name = summary
                            .root_child_names
                            .iter()
                            .position(|name| xml_local_name(name.as_bytes()) == b"hyperlink");
                        if let Some(index) = name {
                            summary.root_child_names.remove(index);
                        }
                        continue;
                    };
                    *reference = moved;
                }
                attr_maps.push(attributes);
                inner_xmls.push(inner_xml);
            }
            summary.hyperlink_attr_maps = attr_maps;
            summary.hyperlink_inner_xmls = inner_xmls;
            // The worksheet drops an emptied `hyperlinks` element.
            if !summary.hyperlink_attr_maps.is_empty() {
                self.hyperlinks_part_summary = Some(summary);
            }
        }
        Ok(())
    }
}

/// Replays a worksheet's recorded structural shifts onto the `threadedComment@ref` anchors of its
/// threaded comment parts, which pair with the legacy comments that move in the comments part.
pub(crate) fn shift_threaded_comment_parts(
    package: &mut OpcPackage,
    worksheet_part_uri: &str,
    sheet_data: &WorksheetData,
) -> OmResult<()> {
    if sheet_data.structural_shifts.is_empty() {
        return Ok(());
    }
    let Some(relationships_part_uri) = relationships_part_uri_for_part(worksheet_part_uri) else {
        return Ok(());
    };
    let Some(relationships) = package.part(&relationships_part_uri) else {
        return Ok(());
    };
    let targets = parse_relationship_entries_for_part(&relationships.bytes, worksheet_part_uri)?
        .into_iter()
        .filter(|relationship| relationship.relationship_type.ends_with("/threadedComment"))
        .map(|relationship| relationship.target)
        .collect::<Vec<_>>();
    for target in targets {
        let Some(part) = package.part(&target) else {
            continue;
        };
        let shifted = shift_ref_attributes(
            &part.bytes,
            &sheet_data.structural_shifts,
            &[b"threadedComment"],
            "threaded comment",
        )?;
        package.replace_part_bytes(&target, shifted)?;
    }
    Ok(())
}

/// Moves pictures and shapes in each drawing part through its host worksheet's recorded
/// structural shifts. This runs after every chart-frame rewrite, which moves chart anchors
/// from the model.
pub(crate) fn shift_drawing_parts(package: &mut OpcPackage, state: &WorkbookState) -> OmResult<()> {
    let mut shifted_drawing_parts = BTreeSet::new();
    for drawing in state.drawings.values() {
        let Some(part_uri) = drawing.raw_part_uri.as_deref() else {
            continue;
        };
        if !shifted_drawing_parts.insert(part_uri) {
            continue;
        }
        let Some(shifts) = state
            .worksheet_data()
            .get(&drawing.host_sheet_id)
            .map(|worksheet| worksheet.structural_shifts.as_slice())
            .filter(|shifts| !shifts.is_empty())
        else {
            continue;
        };
        let Some(part) = package.part(part_uri) else {
            continue;
        };
        // Banded shifts leave drawing objects in place; the model refuses any they reach.
        let whole_shifts = shifts
            .iter()
            .copied()
            .filter(|shift| shift.is_whole())
            .collect::<Vec<_>>();
        if whole_shifts.is_empty() {
            continue;
        }
        let shifted = shift_drawing_part(&part.bytes, &whole_shifts)?;
        package.replace_part_bytes(part_uri, shifted)?;
    }
    Ok(())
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

    #[test]
    fn comment_refs_move_and_deleted_comments_are_removed() {
        let xml = br#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><commentList><comment ref="B4" authorId="0"><text><t>x</t></text></comment><comment ref="A1" authorId="0"/></commentList></comments>"#;
        let shifted =
            String::from_utf8(shift_comment_part(xml, rows(3, 2, true)).unwrap()).unwrap();
        assert!(
            shifted.contains(r#"<comment ref="B6" authorId="0">"#),
            "{shifted}"
        );
        assert!(
            shifted.contains(r#"<comment ref="A1" authorId="0"/>"#),
            "{shifted}"
        );
        let removed =
            String::from_utf8(shift_comment_part(xml, rows(4, 1, false)).unwrap()).unwrap();
        assert!(
            !removed.contains("B4") && !removed.contains("<t>x</t>"),
            "{removed}"
        );
        assert!(
            removed.contains(r#"<commentList><comment ref="A1" authorId="0"/></commentList>"#),
            "{removed}"
        );
        let emptied =
            String::from_utf8(shift_comment_part(xml, rows(1, 4, false)).unwrap()).unwrap();
        assert!(emptied.contains("<commentList></commentList>"), "{emptied}");
    }

    #[test]
    fn drawing_anchors_move_except_charts_and_absolute_objects() {
        let drawing = br#"<xdr:wsDr xmlns:xdr="urn:xdr"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>7</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:to><xdr:pic/><xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp/></xdr:twoCellAnchor><xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp/></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>"#;
        let shifted =
            String::from_utf8(shift_drawing_part(drawing, &[rows(5, 2, true)]).unwrap()).unwrap();
        assert!(
            shifted.contains("<xdr:row>3</xdr:row><xdr:rowOff>7</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row>"),
            "a picture spanning the insertion grows: {shifted}"
        );
        assert!(
            shifted.contains("<xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row>"),
            "a move-only shape keeps its height: {shifted}"
        );
        assert_eq!(
            shifted.matches("<xdr:row>9</xdr:row>").count(),
            2,
            "{shifted}"
        );
        let deleted =
            String::from_utf8(shift_drawing_part(drawing, &[rows(3, 2, false)]).unwrap()).unwrap();
        assert!(
            deleted.contains("<xdr:from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"),
            "an edge on a deleted row collapses: {deleted}"
        );
    }
}
