//! What the links of a worksheet look like in its XML, for the check that a save leaves the ones
//! that did not change alone.

use super::outside_sheet_data;
use crate::xml::reference_as_text;
use crate::{
    OmError, OmErrorCode, OmResult, WorksheetHyperlinkSummary, WorksheetHyperlinksPartSummary,
    xml_error,
};
use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, Writer};
use std::collections::BTreeMap;
use std::io::Cursor;

pub(crate) fn parse_worksheet_hyperlinks_part_summary(
    worksheet_xml: &[u8],
) -> OmResult<Option<WorksheetHyperlinksPartSummary>> {
    let worksheet_xml = &outside_sheet_data(worksheet_xml)[..];
    let mut reader = Reader::from_reader(Cursor::new(worksheet_xml));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut root_name = None::<String>;
    let mut root_attr_map = BTreeMap::new();
    let mut root_child_names = Vec::new();
    let mut root_extra_child_xmls = Vec::new();
    let mut hyperlink_attr_maps = Vec::new();
    let mut hyperlink_inner_xmls = Vec::new();
    let mut current_hyperlink_writer = None::<Writer<Cursor<Vec<u8>>>>;
    let mut current_hyperlink_depth = 0usize;
    let mut current_root_extra_writer = None::<Writer<Cursor<Vec<u8>>>>;
    let mut current_root_extra_depth = 0usize;
    let mut element_depth = 0usize;
    let parse_attrs =
        |element: &BytesStart<'_>, decoder: quick_xml::encoding::Decoder| -> OmResult<_> {
            let mut attr_map = BTreeMap::new();
            for attr in element.attributes() {
                let attr = attr.map_err(xml_error)?;
                let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
                let value = attr
                    .decode_and_unescape_value(decoder)
                    .map_err(xml_error)?
                    .into_owned();
                attr_map.insert(key, value);
            }
            Ok(attr_map)
        };

    loop {
        match reader.read_event_into(&mut buffer).map(reference_as_text) {
            Ok(Event::Start(element)) => {
                let qualified_name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
                let local_name = qualified_name
                    .rsplit(':')
                    .next()
                    .unwrap_or(qualified_name.as_str());

                if root_name.is_none() {
                    if element_depth == 1 && local_name == "hyperlinks" {
                        root_name = Some(qualified_name);
                        root_attr_map = parse_attrs(&element, reader.decoder())?;
                        element_depth += 1;
                        buffer.clear();
                        continue;
                    }
                    element_depth += 1;
                    buffer.clear();
                    continue;
                }

                if current_root_extra_depth > 0 {
                    current_root_extra_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost root extra child writer state",
                            )
                        })?
                        .write_event(Event::Start(element.into_owned()))
                        .map_err(xml_error)?;
                    current_root_extra_depth += 1;
                    element_depth += 1;
                    buffer.clear();
                    continue;
                }

                if current_hyperlink_depth > 0 {
                    current_hyperlink_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost hyperlink subtree writer state",
                            )
                        })?
                        .write_event(Event::Start(element.into_owned()))
                        .map_err(xml_error)?;
                    current_hyperlink_depth += 1;
                    element_depth += 1;
                    buffer.clear();
                    continue;
                }

                if element_depth == 2 {
                    root_child_names.push(qualified_name.clone());
                    if local_name == "hyperlink" {
                        hyperlink_attr_maps.push(parse_attrs(&element, reader.decoder())?);
                        current_hyperlink_writer = Some(Writer::new(Cursor::new(Vec::new())));
                        current_hyperlink_depth = 1;
                        element_depth += 1;
                        buffer.clear();
                        continue;
                    }

                    let mut writer = Writer::new(Cursor::new(Vec::new()));
                    writer
                        .write_event(Event::Start(element.into_owned()))
                        .map_err(xml_error)?;
                    current_root_extra_writer = Some(writer);
                    current_root_extra_depth = 1;
                    element_depth += 1;
                    buffer.clear();
                    continue;
                }

                element_depth += 1;
            }
            Ok(Event::Empty(element)) => {
                let qualified_name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
                let local_name = qualified_name
                    .rsplit(':')
                    .next()
                    .unwrap_or(qualified_name.as_str());

                if root_name.is_none() {
                    if element_depth == 1 && local_name == "hyperlinks" {
                        root_name = Some(qualified_name);
                        root_attr_map = parse_attrs(&element, reader.decoder())?;
                        break;
                    }
                    buffer.clear();
                    continue;
                }

                if current_root_extra_depth > 0 {
                    current_root_extra_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost root extra child writer state",
                            )
                        })?
                        .write_event(Event::Empty(element.into_owned()))
                        .map_err(xml_error)?;
                    buffer.clear();
                    continue;
                }

                if current_hyperlink_depth > 0 {
                    current_hyperlink_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost hyperlink subtree writer state",
                            )
                        })?
                        .write_event(Event::Empty(element.into_owned()))
                        .map_err(xml_error)?;
                    buffer.clear();
                    continue;
                }

                if element_depth == 2 {
                    root_child_names.push(qualified_name.clone());
                    if local_name == "hyperlink" {
                        hyperlink_attr_maps.push(parse_attrs(&element, reader.decoder())?);
                        hyperlink_inner_xmls.push(String::new());
                    } else {
                        let mut writer = Writer::new(Cursor::new(Vec::new()));
                        writer
                            .write_event(Event::Empty(element.into_owned()))
                            .map_err(xml_error)?;
                        root_extra_child_xmls.push(
                            String::from_utf8(writer.into_inner().into_inner())
                                .map_err(xml_error)?,
                        );
                    }
                }
            }
            Ok(Event::Text(text)) => {
                if current_root_extra_depth > 0 {
                    current_root_extra_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost root extra child writer state",
                            )
                        })?
                        .write_event(Event::Text(text.into_owned()))
                        .map_err(xml_error)?;
                } else if current_hyperlink_depth > 0 {
                    current_hyperlink_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost hyperlink subtree writer state",
                            )
                        })?
                        .write_event(Event::Text(text.into_owned()))
                        .map_err(xml_error)?;
                }
            }
            Ok(Event::CData(text)) => {
                if current_root_extra_depth > 0 {
                    current_root_extra_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost root extra child writer state",
                            )
                        })?
                        .write_event(Event::CData(text.into_owned()))
                        .map_err(xml_error)?;
                } else if current_hyperlink_depth > 0 {
                    current_hyperlink_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost hyperlink subtree writer state",
                            )
                        })?
                        .write_event(Event::CData(text.into_owned()))
                        .map_err(xml_error)?;
                }
            }
            Ok(Event::Comment(comment)) => {
                if current_root_extra_depth > 0 {
                    current_root_extra_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost root extra child writer state",
                            )
                        })?
                        .write_event(Event::Comment(comment.into_owned()))
                        .map_err(xml_error)?;
                } else if current_hyperlink_depth > 0 {
                    current_hyperlink_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost hyperlink subtree writer state",
                            )
                        })?
                        .write_event(Event::Comment(comment.into_owned()))
                        .map_err(xml_error)?;
                }
            }
            Ok(Event::End(element)) => {
                if root_name.is_none() {
                    if element_depth > 0 {
                        element_depth -= 1;
                    }
                    buffer.clear();
                    continue;
                }

                if current_root_extra_depth > 0 {
                    current_root_extra_writer
                        .as_mut()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet hyperlinks parser lost root extra child writer state",
                            )
                        })?
                        .write_event(Event::End(element.into_owned()))
                        .map_err(xml_error)?;
                    current_root_extra_depth -= 1;
                    if current_root_extra_depth == 0 {
                        let bytes = current_root_extra_writer
                            .take()
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "worksheet hyperlinks parser lost root extra child writer state",
                                )
                            })?
                            .into_inner()
                            .into_inner();
                        root_extra_child_xmls.push(String::from_utf8(bytes).map_err(xml_error)?);
                    }
                    if element_depth > 0 {
                        element_depth -= 1;
                    }
                    buffer.clear();
                    continue;
                }

                if current_hyperlink_depth > 0 {
                    current_hyperlink_depth -= 1;
                    if current_hyperlink_depth == 0 {
                        let bytes = current_hyperlink_writer
                            .take()
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "worksheet hyperlinks parser lost hyperlink subtree writer state",
                                )
                            })?
                            .into_inner()
                            .into_inner();
                        hyperlink_inner_xmls.push(String::from_utf8(bytes).map_err(xml_error)?);
                    } else {
                        current_hyperlink_writer
                            .as_mut()
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "worksheet hyperlinks parser lost hyperlink subtree writer state",
                                )
                            })?
                            .write_event(Event::End(element.into_owned()))
                            .map_err(xml_error)?;
                    }
                    if element_depth > 0 {
                        element_depth -= 1;
                    }
                    buffer.clear();
                    continue;
                }

                break;
            }
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(error) => return Err(xml_error(error)),
        }
        buffer.clear();
    }

    Ok(root_name.map(|root_name| WorksheetHyperlinksPartSummary {
        root_name,
        root_attr_map,
        root_child_names,
        root_extra_child_xmls,
        hyperlink_attr_maps,
        hyperlink_inner_xmls,
    }))
}

pub(crate) fn parse_worksheet_hyperlink_refs(worksheet_xml: &[u8]) -> OmResult<Vec<String>> {
    Ok(parse_worksheet_hyperlink_summaries(worksheet_xml)?
        .into_iter()
        .map(|summary| summary.reference)
        .collect())
}

pub(crate) fn parse_worksheet_hyperlink_summaries(
    worksheet_xml: &[u8],
) -> OmResult<Vec<WorksheetHyperlinkSummary>> {
    let worksheet_xml = &outside_sheet_data(worksheet_xml)[..];
    let mut reader = Reader::from_reader(Cursor::new(worksheet_xml));
    reader.config_mut().trim_text(true);
    let mut buffer = Vec::new();
    let mut summaries = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if element.name().as_ref() == b"hyperlink" =>
            {
                let mut reference = None;
                let mut relationship_id = None;
                let mut location = None;
                let mut display = None;
                let mut tooltip = None;
                for attr in element.attributes() {
                    let attr = attr.map_err(xml_error)?;
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?
                        .into_owned();
                    match attr.key.as_ref() {
                        b"ref" => reference = Some(value),
                        b"r:id" => relationship_id = Some(value),
                        b"location" => location = Some(value),
                        b"display" => display = Some(value),
                        b"tooltip" => tooltip = Some(value),
                        _ => {}
                    }
                }
                let reference = reference.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        "worksheet <hyperlink> is missing required ref",
                    )
                })?;
                summaries.push(WorksheetHyperlinkSummary {
                    reference,
                    relationship_id,
                    location,
                    display,
                    tooltip,
                });
            }
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(error) => return Err(xml_error(error)),
        }
        buffer.clear();
    }

    Ok(summaries)
}

pub(crate) fn parse_worksheet_hyperlink_reference_relationship_ids(
    worksheet_xml: &[u8],
) -> OmResult<Vec<(String, String)>> {
    let worksheet_xml = &outside_sheet_data(worksheet_xml)[..];
    let mut reader = Reader::from_reader(Cursor::new(worksheet_xml));
    reader.config_mut().trim_text(true);
    let mut buffer = Vec::new();
    let mut bindings = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if element.name().as_ref() == b"hyperlink" =>
            {
                let mut hyperlink_ref = None;
                let mut relationship_id = None;
                for attr in element.attributes() {
                    let attr = attr.map_err(xml_error)?;
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?
                        .into_owned();
                    match attr.key.as_ref() {
                        b"ref" => hyperlink_ref = Some(value),
                        b"r:id" => relationship_id = Some(value),
                        _ => {}
                    }
                }
                if let (Some(hyperlink_ref), Some(relationship_id)) =
                    (hyperlink_ref, relationship_id)
                {
                    if !bindings.iter().any(|existing| {
                        existing == &(hyperlink_ref.clone(), relationship_id.clone())
                    }) {
                        bindings.push((hyperlink_ref, relationship_id));
                    }
                }
            }
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(error) => return Err(xml_error(error)),
        }
        buffer.clear();
    }

    Ok(bindings)
}
