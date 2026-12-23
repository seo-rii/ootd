//! Reads the tables of a worksheet and writes the ones that changed.
//!
//! A table is written from its model onto the XML that the part has: what the model does not know
//! stays, and so does the spelling of what did not change.

use std::collections::{BTreeMap, BTreeSet};

use excel_model::{
    ColumnTotals, Table, TableColumn, TableFormula, TableKind, TableStyle, TotalsCalculation,
    WorksheetData, WorksheetStructuralOwners,
};
use office_common::{OmError, OmResult, decode_spreadsheet_text};
use office_opc::{CompressionMethod, OpcPackage, OpcPart};
use quick_xml::escape::partial_escape;

use super::cell_text::is_escape_sequence;
use super::cells::{parse_bounded_a1_rect, rect_reference};
use super::filters::{
    auto_filter_xml, element_xml, parse_auto_filter, parse_sort_state, sort_state_xml,
};
use super::formula_grammar::{file_formula_to_model, model_formula_to_file};
use super::layout_changes::replace_table_parts;
use crate::chart_graph::{
    append_content_type_override_if_missing, append_relationship, empty_relationships_xml,
    next_relationship_id, relationship_ids, relative_relationship_target,
};
use crate::dialect::{
    OoxmlDialect, OoxmlRelationshipKind, relationship_type, relationship_type_is,
    validate_known_relationship_dialect,
};
use crate::relationships::{
    parse_relationship_entries_with_options, relationship_base_segments_for_part,
    relationships_part_uri_for_part,
};
use crate::xml_tree::{Node, parse_node, replace_spans};

const TABLE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
const RELATIONSHIPS_CONTENT_TYPE: &str = "application/vnd.openxmlformats-package.relationships+xml";

pub(crate) fn resolve_table_structural_owners(
    structural_owners: &mut WorksheetStructuralOwners,
    worksheet_part_uri: &str,
    package: &OpcPackage,
    dialect: OoxmlDialect,
) -> OmResult<()> {
    let relationship_part_uri =
        relationships_part_uri_for_part(worksheet_part_uri).ok_or_else(|| {
            OmError::parse(format!("invalid worksheet part URI: {worksheet_part_uri}"))
        })?;
    let Some(relationship_part) = package.part(&relationship_part_uri) else {
        if structural_owners.table_relationship_ids.is_empty() {
            structural_owners.tables.clear();
            return Ok(());
        }
        return Err(OmError::parse(format!(
            "{worksheet_part_uri}: tablePart markers require worksheet relationships part {relationship_part_uri}"
        )));
    };
    let base_segments = relationship_base_segments_for_part(worksheet_part_uri);
    let relationship_entries = parse_relationship_entries_with_options(
        relationship_part.bytes.as_slice(),
        &base_segments,
        true,
    )
    .map_err(|error| {
        OmError::new(
            error.code,
            format!("{relationship_part_uri}: {}", error.message),
        )
    })?;
    validate_known_relationship_dialect(
        dialect,
        relationship_entries
            .iter()
            .map(|relationship| relationship.relationship_type.as_str()),
        &relationship_part_uri,
    )?;

    let declared_relationship_ids = structural_owners
        .table_relationship_ids
        .iter()
        .map(String::as_str)
        .collect::<BTreeSet<_>>();
    if declared_relationship_ids.len() != structural_owners.table_relationship_ids.len() {
        return Err(OmError::parse(format!(
            "{worksheet_part_uri}: duplicate tablePart relationship marker"
        )));
    }
    for relationship in relationship_entries.iter().filter(|relationship| {
        relationship_type_is(
            dialect,
            &relationship.relationship_type,
            OoxmlRelationshipKind::Table,
        )
    }) {
        if !declared_relationship_ids.contains(relationship.id.as_str()) {
            return Err(OmError::parse(format!(
                "{relationship_part_uri}: table relationship {} is not declared by worksheet tableParts",
                relationship.id,
            )));
        }
    }

    let mut canonical_table_targets = BTreeSet::new();
    let mut tables = Vec::with_capacity(structural_owners.table_relationship_ids.len());
    for relationship_id in &structural_owners.table_relationship_ids {
        let relationship = relationship_entries
            .iter()
            .find(|relationship| relationship.id == *relationship_id)
            .ok_or_else(|| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: tablePart relationship {relationship_id} is missing from {relationship_part_uri}"
                ))
            })?;
        if !relationship_type_is(
            dialect,
            &relationship.relationship_type,
            OoxmlRelationshipKind::Table,
        ) {
            return Err(OmError::parse(format!(
                "{relationship_part_uri}: worksheet tablePart relationship {relationship_id} has non-table type {}",
                relationship.relationship_type,
            )));
        }
        if relationship
            .target_mode
            .as_deref()
            .is_some_and(|mode| mode.eq_ignore_ascii_case("External"))
        {
            return Err(OmError::parse(format!(
                "{relationship_part_uri}: worksheet tablePart relationship {relationship_id} must target an internal part"
            )));
        }
        let canonical_target =
            OpcPackage::canonical_part_identity(&relationship.target).map_err(|error| {
                OmError::new(
                    error.code,
                    format!(
                        "{relationship_part_uri}: table relationship {relationship_id}: {}",
                        error.message
                    ),
                )
            })?;
        if !canonical_table_targets.insert(canonical_target) {
            return Err(OmError::parse(format!(
                "{relationship_part_uri}: multiple worksheet tablePart relationships target {}",
                relationship.target,
            )));
        }
        let table_part = package.part(&relationship.target).ok_or_else(|| {
            OmError::parse(format!(
                "{relationship_part_uri}: table relationship {relationship_id} targets missing part {}",
                relationship.target,
            ))
        })?;
        if table_part.content_type.as_deref() != Some(TABLE_CONTENT_TYPE) {
            return Err(OmError::parse(format!(
                "{}: worksheet table relationship {relationship_id} has unsupported content type {:?}",
                table_part.name, table_part.content_type,
            )));
        }
        tables.push(parse_table(
            table_part.bytes.as_slice(),
            dialect.spreadsheetml_namespace(),
            relationship_id,
            &table_part.name,
        )?);
    }
    structural_owners.tables = tables;
    Ok(())
}

/// Reads a table part. Its formulas and names are as the model has them.
pub(crate) fn parse_table(
    xml: &[u8],
    spreadsheet_namespace: &str,
    relationship_id: &str,
    part_uri: &str,
) -> OmResult<Table> {
    let in_part = |error: OmError| OmError::parse(format!("{part_uri}: {}", error.message));
    let root = parse_node(xml, Some(spreadsheet_namespace)).map_err(in_part)?;
    if !root.is("table") {
        return Err(OmError::parse(format!(
            "{part_uri}: expected one table root in the active SpreadsheetML namespace"
        )));
    }
    table_of(&root, xml, relationship_id, part_uri)
}

fn table_of(root: &Node, xml: &[u8], relationship_id: &str, part_uri: &str) -> OmResult<Table> {
    let reference = root.attribute("ref").ok_or_else(|| {
        OmError::parse(format!(
            "{part_uri}: table is missing an A1 range reference"
        ))
    })?;
    let range = parse_bounded_a1_rect(&reference.replace('$', ""), part_uri, "table")?;
    let columns = match root.child("tableColumns") {
        Some(columns) => columns
            .children
            .iter()
            .filter(|child| child.is("tableColumn"))
            .zip(1..)
            .map(|(column, number)| parse_column(column, number, part_uri))
            .collect::<OmResult<Vec<_>>>()?,
        None => Vec::new(),
    };
    let filter = root.child("autoFilter");
    let sort_state = root
        .child("sortState")
        .or_else(|| filter.and_then(|filter| filter.child("sortState")));
    Ok(Table {
        relationship_id: relationship_id.to_string(),
        part_uri: part_uri.to_string(),
        id: root.number("id").unwrap_or(0),
        name: root
            .attribute("displayName")
            .or_else(|| root.attribute("name"))
            .unwrap_or_default()
            .to_string(),
        comment: root.attribute("comment").map(str::to_string),
        range,
        columns,
        header_row: root.attribute("headerRowCount").is_none_or(is_not_zero),
        totals_row: root.attribute("totalsRowCount").is_some_and(is_not_zero),
        totals_row_shown: root.flag("totalsRowShown", true),
        insert_row: root.flag("insertRow", false),
        auto_filter: filter
            .map(|filter| parse_auto_filter(filter, xml, part_uri))
            .transpose()?,
        sort_state: sort_state
            .map(|sort| parse_sort_state(sort, part_uri))
            .transpose()?,
        style: root.child("tableStyleInfo").map(|style| TableStyle {
            name: style.attribute("name").map(str::to_string),
            first_column: style.flag("showFirstColumn", false),
            last_column: style.flag("showLastColumn", false),
            row_stripes: style.flag("showRowStripes", false),
            column_stripes: style.flag("showColumnStripes", false),
        }),
        kind: match root.attribute("tableType") {
            Some("queryTable") => TableKind::Query,
            Some("xml") => TableKind::Xml,
            _ => TableKind::Range,
        },
        changed: false,
    })
}

fn is_not_zero(count: &str) -> bool {
    count.trim() != "0"
}

const CALCULATIONS: [(&str, TotalsCalculation); 9] = [
    ("sum", TotalsCalculation::Sum),
    ("average", TotalsCalculation::Average),
    ("count", TotalsCalculation::Count),
    ("countNums", TotalsCalculation::CountNumbers),
    ("min", TotalsCalculation::Min),
    ("max", TotalsCalculation::Max),
    ("stdDev", TotalsCalculation::StandardDeviation),
    ("var", TotalsCalculation::Variance),
    ("custom", TotalsCalculation::Custom),
];

fn parse_column(column: &Node, number: u32, part_uri: &str) -> OmResult<TableColumn> {
    let text = |name: &str| {
        column
            .attribute(name)
            .map(|text| decode_spreadsheet_text(text).into_owned())
    };
    let formula = |name: &str| -> OmResult<Option<TableFormula>> {
        let Some(formula) = column.child(name) else {
            return Ok(None);
        };
        if !formula.children.is_empty() {
            return Err(OmError::parse(format!(
                "{part_uri}: table formula contains nested XML"
            )));
        }
        Ok(Some(TableFormula {
            text: file_formula_to_model(&formula.text),
            is_array: formula.flag("array", false),
        }))
    };
    let calculation = column.attribute("totalsRowFunction").and_then(|name| {
        CALCULATIONS
            .iter()
            .find(|(known, _)| *known == name)
            .map(|(_, calculation)| *calculation)
    });
    Ok(TableColumn {
        id: column.number("id").unwrap_or(number),
        name: text("name").unwrap_or_default(),
        formula: formula("calculatedColumnFormula")?,
        totals: ColumnTotals {
            calculation: calculation.unwrap_or_default(),
            label: text("totalsRowLabel"),
            formula: formula("totalsRowFormula")?,
        },
    })
}

/// The text of a name or a label in an attribute, where control characters have a spelling of
/// their own.
fn attribute_text(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    for (index, ch) in text.char_indices() {
        if ch < ' ' {
            output.push_str(&format!("_x{:04x}_", u32::from(ch)));
        } else if ch == '_' && is_escape_sequence(&text[index..]) {
            output.push_str("_x005f_");
        } else {
            output.push(ch);
        }
    }
    output
}

/// The XML of a table part after the changes of the model.
fn write_table(xml: &[u8], table: &Table, spreadsheet_namespace: &str) -> OmResult<Vec<u8>> {
    let root = parse_node(xml, Some(spreadsheet_namespace))?;
    let old = table_of(&root, xml, &table.relationship_id, &table.part_uri)?;
    let tag = &xml[root.open.clone()];
    let name = &tag[1..tag
        .iter()
        .position(|byte| matches!(byte, b' ' | b'>' | b'/' | b'\t' | b'\r' | b'\n'))
        .unwrap_or(tag.len())];
    let prefix = String::from_utf8_lossy(&name[..name.len() - "table".len()]).into_owned();

    let mut attributes = Vec::<(&'static str, Option<String>)>::new();
    let mut set = |name, is_changed: bool, value: Option<String>| {
        if is_changed {
            attributes.push((name, value));
        }
    };
    let flag = |value: bool| value.then(|| "1".to_string());
    set("id", table.id != old.id, Some(table.id.to_string()));
    let is_renamed = table.name != old.name;
    set("name", is_renamed, Some(table.name.clone()));
    set("displayName", is_renamed, Some(table.name.clone()));
    set(
        "comment",
        table.comment != old.comment,
        table.comment.clone(),
    );
    set(
        "ref",
        table.range != old.range,
        Some(rect_reference(&table.range)),
    );
    set(
        "headerRowCount",
        table.header_row != old.header_row,
        (!table.header_row).then(|| "0".to_string()),
    );
    set(
        "insertRow",
        table.insert_row != old.insert_row,
        flag(table.insert_row),
    );
    set(
        "insertRowShift",
        table.insert_row != old.insert_row && !table.insert_row,
        None,
    );
    set(
        "totalsRowCount",
        table.totals_row != old.totals_row,
        flag(table.totals_row),
    );
    set(
        "totalsRowShown",
        table.totals_row_shown != old.totals_row_shown,
        (!table.totals_row_shown).then(|| "0".to_string()),
    );

    let child = |name: &str| root.child(name).map(|node| (node, xml));
    let source = |name: &str| root.child(name).map(|node| xml[node.span.clone()].to_vec());
    let filter = match &table.auto_filter {
        filter if *filter == old.auto_filter && table.sort_state == old.sort_state => {
            source("autoFilter")
        }
        Some(filter) => Some(auto_filter_xml(filter, child("autoFilter"), &prefix)?),
        None => None,
    };
    let sort = match &table.sort_state {
        sort if *sort == old.sort_state => source("sortState"),
        Some(sort) => Some(sort_state_xml(sort, child("sortState"), &prefix)?),
        None => None,
    };
    let columns = if table.columns == old.columns {
        source("tableColumns")
    } else {
        Some(columns_xml(table, &old, child("tableColumns"), &prefix)?)
    };
    let style = match &table.style {
        style if *style == old.style => source("tableStyleInfo"),
        Some(style) => {
            let state = |value: bool| Some(u8::from(value).to_string());
            Some(element_xml(
                "tableStyleInfo",
                child("tableStyleInfo"),
                &[
                    ("name", style.name.clone()),
                    ("showFirstColumn", state(style.first_column)),
                    ("showLastColumn", state(style.last_column)),
                    ("showRowStripes", state(style.row_stripes)),
                    ("showColumnStripes", state(style.column_stripes)),
                ],
                Vec::new(),
                &prefix,
            )?)
        }
        None => None,
    };
    let others = root.children.iter().filter(|child| {
        !["autoFilter", "sortState", "tableColumns", "tableStyleInfo"]
            .iter()
            .any(|name| child.is(name))
    });
    let content = [filter, sort, columns, style]
        .into_iter()
        .flatten()
        .chain(others.map(|child| xml[child.span.clone()].to_vec()))
        .collect::<Vec<_>>()
        .concat();
    let element = element_xml("table", Some((&root, xml)), &attributes, content, &prefix)?;
    Ok(replace_spans(xml, vec![(root.span.clone(), element)]))
}

fn columns_xml(
    table: &Table,
    old: &Table,
    source: Option<(&Node, &[u8])>,
    prefix: &str,
) -> OmResult<Vec<u8>> {
    let sources = source
        .iter()
        .flat_map(|(node, _)| node.children.iter().filter(|child| child.is("tableColumn")))
        .zip(&old.columns)
        .map(|(node, column)| (column.id, (node, column)))
        .collect::<BTreeMap<_, _>>();
    let xml = source.map_or(&[][..], |(_, xml)| xml);
    let mut content = Vec::new();
    for column in &table.columns {
        let known = sources.get(&column.id);
        if let Some((node, _)) = known.filter(|(_, old)| *old == column) {
            content.extend(&xml[node.span.clone()]);
            continue;
        }
        content.extend(column_xml(
            table,
            column,
            known.map(|(node, old)| (*node, *old)),
            xml,
            prefix,
        )?);
    }
    element_xml(
        "tableColumns",
        source,
        &[("count", Some(table.columns.len().to_string()))],
        content,
        prefix,
    )
}

fn column_xml(
    table: &Table,
    column: &TableColumn,
    known: Option<(&Node, &TableColumn)>,
    xml: &[u8],
    prefix: &str,
) -> OmResult<Vec<u8>> {
    let blank = TableColumn::new(column.id, "");
    let old = known.map_or(&blank, |(_, old)| old);
    let mut attributes = Vec::<(&'static str, Option<String>)>::new();
    if known.is_none() {
        attributes.push(("id", Some(column.id.to_string())));
    }
    if known.is_none() || column.name != old.name {
        attributes.push(("name", Some(attribute_text(&column.name))));
    }
    if column.totals.calculation != old.totals.calculation {
        let name = CALCULATIONS
            .iter()
            .find(|(_, calculation)| *calculation == column.totals.calculation)
            .map(|(name, _)| (*name).to_string());
        attributes.push(("totalsRowFunction", name));
    }
    if column.totals.label != old.totals.label {
        let label = column.totals.label.as_deref().map(attribute_text);
        attributes.push(("totalsRowLabel", label));
    }
    let formula = |name: &str, new: &Option<TableFormula>, old: &Option<TableFormula>| {
        if new == old {
            return known
                .and_then(|(node, _)| node.child(name))
                .map(|node| String::from_utf8_lossy(&xml[node.span.clone()]).into_owned())
                .unwrap_or_default();
        }
        let Some(formula) = new else {
            return String::new();
        };
        format!(
            "<{prefix}{name}{}>{}</{prefix}{name}>",
            if formula.is_array { " array=\"1\"" } else { "" },
            partial_escape(&model_formula_to_file(&formula.text, &table.name))
        )
    };
    let mut content = formula("calculatedColumnFormula", &column.formula, &old.formula);
    content += &formula(
        "totalsRowFormula",
        &column.totals.formula,
        &old.totals.formula,
    );
    let mut content = content.into_bytes();
    let others = known.into_iter().flat_map(|(node, _)| {
        node.children
            .iter()
            .filter(|child| !child.is("calculatedColumnFormula") && !child.is("totalsRowFormula"))
    });
    for other in others {
        content.extend(&xml[other.span.clone()]);
    }
    element_xml(
        "tableColumn",
        known.map(|(node, _)| (node, xml)),
        &attributes,
        content,
        prefix,
    )
}

/// Brings the table parts of a worksheet, and the worksheet's list of them, in line with the
/// model.
pub(crate) fn save_tables(
    package: &mut OpcPackage,
    worksheet_part_uri: &str,
    worksheet: &WorksheetData,
    dialect: OoxmlDialect,
) -> OmResult<()> {
    let namespace = dialect.spreadsheetml_namespace();
    let mut new_tables = Vec::new();
    for table in &worksheet.structural_owners.tables {
        if table.part_uri.is_empty() {
            new_tables.push(table);
            continue;
        }
        if !table.changed {
            continue;
        }
        let source = package.part(&table.part_uri).ok_or_else(|| {
            OmError::invalid_state(format!("the package has no {}", table.part_uri))
        })?;
        let xml = write_table(&source.bytes, table, namespace)?;
        package.replace_part_bytes(&table.part_uri, xml)?;
    }
    if !worksheet.layout_changes.tables {
        return Ok(());
    }

    let relationships_part_uri =
        relationships_part_uri_for_part(worksheet_part_uri).ok_or_else(|| {
            OmError::invalid_state(format!("invalid worksheet part URI: {worksheet_part_uri}"))
        })?;
    let has_relationships = package.contains(&relationships_part_uri);
    let mut relationships = package
        .part(&relationships_part_uri)
        .map_or_else(empty_relationships_xml, |part| part.bytes.clone());
    let kept = worksheet
        .structural_owners
        .tables
        .iter()
        .map(|table| table.relationship_id.as_str())
        .collect::<BTreeSet<_>>();
    let entries = parse_relationship_entries_with_options(
        &relationships,
        &relationship_base_segments_for_part(worksheet_part_uri),
        true,
    )?;
    for entry in entries {
        if kept.contains(entry.id.as_str())
            || !relationship_type_is(
                dialect,
                &entry.relationship_type,
                OoxmlRelationshipKind::Table,
            )
        {
            continue;
        }
        relationships = without_relationship(&relationships, &entry.id)?;
        if let Some(own) = relationships_part_uri_for_part(&entry.target) {
            package.remove_part(&own);
        }
        package.remove_part(&entry.target);
        remove_content_type(package, &entry.target)?;
    }
    let mut ids = worksheet
        .structural_owners
        .tables
        .iter()
        .filter(|table| !table.relationship_id.is_empty())
        .map(|table| table.relationship_id.clone())
        .collect::<Vec<_>>();
    if !new_tables.is_empty() {
        let relationship_type = relationship_type(dialect, OoxmlRelationshipKind::Table)
            .ok_or_else(|| {
                OmError::unsupported("table relationships are not defined for this dialect")
            })?;
        let mut used_ids = relationship_ids(&relationships)?;
        for table in new_tables {
            let part_uri = (1..)
                .map(|number| format!("xl/tables/table{number}.xml"))
                .find(|candidate| !package.contains(candidate))
                .expect("the search for a part name is unbounded");
            let id = next_relationship_id(&mut used_ids);
            relationships = append_relationship(
                &relationships,
                &id,
                relationship_type,
                &relative_relationship_target(worksheet_part_uri, &part_uri),
            )?;
            let blank = format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<table xmlns=\"{namespace}\" id=\"0\" name=\"\" displayName=\"\" ref=\"XFD1048576\"/>"
            );
            let content_types = package
                .part("[Content_Types].xml")
                .map(|part| part.bytes.clone())
                .ok_or_else(|| OmError::invalid_state("the package has no content types"))?;
            package.add_part(OpcPart {
                name: part_uri.clone(),
                content_type: Some(TABLE_CONTENT_TYPE.to_string()),
                compression: CompressionMethod::Deflated,
                bytes: write_table(blank.as_bytes(), table, namespace)?,
            })?;
            package.replace_part_bytes(
                "[Content_Types].xml",
                append_content_type_override_if_missing(
                    &content_types,
                    &part_uri,
                    TABLE_CONTENT_TYPE,
                )?,
            )?;
            ids.push(id);
        }
    }
    if has_relationships {
        package.replace_part_bytes(&relationships_part_uri, relationships)?;
    } else if !ids.is_empty() {
        package.add_part(OpcPart {
            name: relationships_part_uri,
            content_type: Some(RELATIONSHIPS_CONTENT_TYPE.to_string()),
            compression: CompressionMethod::Deflated,
            bytes: relationships,
        })?;
    }
    let source = package.part(worksheet_part_uri).ok_or_else(|| {
        OmError::invalid_state(format!("the package has no {worksheet_part_uri}"))
    })?;
    let xml = replace_table_parts(
        &source.bytes,
        &ids,
        dialect.office_document_relationships_namespace(),
    )?;
    package.replace_part_bytes(worksheet_part_uri, xml)
}

fn without_relationship(xml: &[u8], id: &str) -> OmResult<Vec<u8>> {
    without_child(xml, "Id", id)
}

fn remove_content_type(package: &mut OpcPackage, part_uri: &str) -> OmResult<()> {
    let Some(part) = package.part("[Content_Types].xml") else {
        return Ok(());
    };
    let xml = without_child(
        &part.bytes,
        "PartName",
        &format!("/{}", part_uri.trim_start_matches('/')),
    )?;
    package.replace_part_bytes("[Content_Types].xml", xml)
}

/// The XML without the children of its root whose attribute has the value.
fn without_child(xml: &[u8], attribute: &str, value: &str) -> OmResult<Vec<u8>> {
    let edits = parse_node(xml, None)?
        .children
        .into_iter()
        .filter(|child| {
            child
                .attribute(attribute)
                .is_some_and(|found| found.eq_ignore_ascii_case(value))
        })
        .map(|child| (child.span, Vec::new()))
        .collect();
    Ok(replace_spans(xml, edits))
}

#[cfg(test)]
mod tests;
