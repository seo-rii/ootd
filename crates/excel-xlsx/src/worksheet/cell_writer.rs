//! Writes the rows of a worksheet: what did not change as its part has it, and the rest from the
//! cells of the model, with what the part says about them besides.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};

use excel_model::{CellData, FormulaGroup, FormulaGroupIndex, FormulaGroupKind, WorksheetData};
use office_common::{
    CellValue, FormulaSource, OmError, OmResult, Rect, RichTextSource, RichTextValue,
};
use quick_xml::escape::{escape, partial_escape};

use super::cell_metadata::WorkbookCellMetadata;
use super::cell_text::{encode_cell_text, text_needs_space_preserved};
use super::cells::{
    cell_reference, compute_dimension_ref_with_preserved, format_cell_error, rect_reference,
};
use super::formula_grammar::model_formula_to_file;
use super::source_cells::{
    CellContent, CellKey, Element, RowContent, SourceCell, SourceCells, SourceRow,
};

pub(super) struct CellWriter<'a> {
    worksheet: &'a WorksheetData,
    spreadsheet_namespace: &'a str,
    cell_metadata: &'a WorkbookCellMetadata,
    dynamic_array_cm: Option<String>,
    source: SourceCells<'a>,
    formula_groups: FormulaGroupIndex<'a>,
    dirty_rows: BTreeSet<u32>,
    /// Cells that the model does not have any more, but that a note or a link still names.
    anchored_cells: BTreeSet<CellKey>,
}

/// A cell and what is around it, while it is written.
struct Target<'a, 'b> {
    key: CellKey,
    cell: &'b CellData,
    /// The namespace prefix of the cell and its content.
    prefix: &'a str,
    group: Option<(CellKey, &'b FormulaGroup)>,
    /// Whether a formula or an array formula made the value.
    is_result: bool,
}

impl Target<'_, '_> {
    /// The range of the data table that starts at the cell.
    fn data_table_range(&self) -> Option<Rect> {
        let group = self.group.filter(|(anchor, group)| {
            group.kind == FormulaGroupKind::DataTable && *anchor == self.key
        });
        group.map(|(_, group)| group.range)
    }
}

impl<'a> CellWriter<'a> {
    pub(super) fn new(
        worksheet: &'a WorksheetData,
        spreadsheet_namespace: &'a str,
        cell_metadata: &'a WorkbookCellMetadata,
        anchors: &BTreeSet<CellKey>,
    ) -> OmResult<Self> {
        let dirty_rows = worksheet.dirty_cells.iter().map(|&(row, _)| row);
        let dirty_rows = dirty_rows.collect::<BTreeSet<_>>();
        let shifts = worksheet.structural_shifts.as_slice();
        let first_moved_row = SourceCells::first_moved_row(shifts);
        let mut source = SourceCells::read(&worksheet.source_xml, spreadsheet_namespace, |row| {
            first_moved_row.is_some_and(|first| row >= first) || dirty_rows.contains(&row)
        })?;
        source.follow(shifts);
        let is_anchored = |key: &&CellKey| {
            worksheet.dirty_cells.contains(key) && !worksheet.cells.contains_key(key)
        };
        Ok(Self {
            worksheet,
            spreadsheet_namespace,
            cell_metadata,
            dynamic_array_cm: cell_metadata
                .dynamic_array_index()
                .map(|index| index.to_string()),
            source,
            formula_groups: worksheet.formula_group_index(),
            anchored_cells: anchors.iter().filter(is_anchored).copied().collect(),
            dirty_rows,
        })
    }

    /// The name of the root element of the worksheet, with its namespace prefix.
    pub(super) fn worksheet_name(&self) -> &str {
        &self.source.worksheet_name
    }

    /// Whether the part has an element for the cell that is written as it is.
    fn is_kept(&self, key: CellKey, source: &SourceCell<'a>) -> bool {
        source.is_in_place && !self.worksheet.dirty_cells.contains(&key)
    }

    /// The cells of the part that are written as they are, or the outermost ones of a whole row.
    fn kept_cells(&self) -> impl Iterator<Item = CellKey> {
        let cells = self.source.cells.iter();
        let cells = cells.filter(|&(&key, source)| self.is_kept(key, source));
        let rows = self.source.rows.iter();
        let whole_rows =
            rows.filter(|&(row, source)| source.is_in_place && !self.dirty_rows.contains(row));
        let corners = whole_rows.filter_map(|(&row, source)| {
            let (first, last) = source.columns?;
            Some([(row, first), (row, last)])
        });
        cells.map(|(&key, _)| key).chain(corners.flatten())
    }

    pub(super) fn dimension(&self, anchors: &BTreeSet<CellKey>) -> String {
        let anchors = anchors.iter().copied().filter(|key| {
            !self.worksheet.dirty_cells.contains(key) || self.anchored_cells.contains(key)
        });
        compute_dimension_ref_with_preserved(
            &self.worksheet.cells,
            self.kept_cells().chain(anchors),
        )
    }

    /// Writes the content of `sheetData`. An element that the part does not have gets `prefix`.
    pub(super) fn write_rows(&self, out: &mut Vec<u8>, prefix: &str) -> OmResult<()> {
        let mut rows = self
            .kept_cells()
            .map(|(row, _)| row)
            .collect::<BTreeSet<_>>();
        rows.extend(self.worksheet.cells.keys().map(|&(row, _)| row));
        rows.extend(self.anchored_cells.iter().map(|&(row, _)| row));
        for (&row, source) in &self.source.rows {
            // A row without cells is there for what it says about itself.
            for attribute in source.element.attributes() {
                let (name, _) = attribute?;
                if name != "r" && !self.is_stale_hint(name) {
                    rows.insert(row);
                }
            }
        }
        for row in rows {
            let source = self.source.rows.get(&row);
            match source {
                Some(source) if source.is_in_place && !self.dirty_rows.contains(&row) => {
                    out.extend_from_slice(source.element.raw);
                }
                _ => self.write_row(out, row, source, prefix)?,
            }
        }
        Ok(())
    }

    /// Whether an attribute of a row is the hint about its columns, which does not follow its cells.
    fn is_stale_hint(&self, attribute: &str) -> bool {
        attribute == "spans" && self.source.has_stale_spans
    }

    fn write_row(
        &self,
        out: &mut Vec<u8>,
        row: u32,
        source: Option<&SourceRow<'a>>,
        prefix: &str,
    ) -> OmResult<()> {
        let prefix = source.map_or(prefix, |source| source.element.prefix());
        let row_text = row.to_string();
        let mut tag = StartTag::new(out, prefix, "row");
        let mut has_reference = false;
        for attribute in source.iter().flat_map(|source| source.element.attributes()) {
            match attribute? {
                ("r", _) => {
                    tag.attribute("r", &row_text);
                    has_reference = true;
                }
                (name, _) if self.is_stale_hint(name) => {}
                (name, value) => tag.attribute(name, &value),
            }
        }
        if !has_reference {
            tag.attribute("r", &row_text);
        }
        tag.open();

        let mut cells = BTreeMap::<u32, Option<&CellData>>::new();
        let all = (row, 0)..=(row, u32::MAX);
        for (&(_, col), cell) in self.worksheet.cells.range(all.clone()) {
            cells.insert(col, Some(cell));
        }
        for (&key, source) in self.source.cells.range(all.clone()) {
            if self.is_kept(key, source) {
                cells.entry(key.1).or_insert(None);
            }
        }
        for &(_, col) in self.anchored_cells.range(all) {
            cells.entry(col).or_insert(None);
        }

        let content = source.map_or(&[][..], |source| self.source.row_content(source));
        let column = |content: &RowContent<'_>| match content {
            RowContent::Cell((_, col)) => Some(*col),
            RowContent::Other(_) => None,
        };
        let columns = content.iter().filter_map(column).collect::<BTreeSet<_>>();
        let new_cells = cells.iter().filter(|(col, _)| !columns.contains(col));
        let mut new_cells = new_cells.peekable();
        let mut write_new_cells = |out: &mut Vec<u8>, before: Option<u32>| -> OmResult<()> {
            while let Some((&col, &cell)) =
                new_cells.next_if(|&(&col, _)| before.is_none_or(|before| col < before))
            {
                self.write_cell(out, (row, col), cell, prefix)?;
            }
            Ok(())
        };
        let mut is_before_cells = !columns.is_empty();
        for (place, item) in content.iter().enumerate() {
            match item {
                RowContent::Other(raw) => {
                    if !is_before_cells {
                        let next = content[place + 1..].iter().find_map(column);
                        write_new_cells(out, next)?;
                    }
                    out.extend_from_slice(raw);
                }
                RowContent::Cell((_, col)) => {
                    write_new_cells(out, Some(*col))?;
                    let cell = cells.get(col).copied().flatten();
                    self.write_cell(out, (row, *col), cell, prefix)?;
                    is_before_cells = false;
                }
            }
        }
        write_new_cells(out, None)?;
        end_tag(out, prefix, "row");
        Ok(())
    }

    /// Writes a cell, if anything still names it.
    fn write_cell(
        &self,
        out: &mut Vec<u8>,
        key: CellKey,
        cell: Option<&CellData>,
        row_prefix: &str,
    ) -> OmResult<()> {
        let source = self.source.cells.get(&key);
        if let Some(source) = source
            && self.is_kept(key, source)
        {
            out.extend_from_slice(source.element.raw);
            return Ok(());
        }
        let prefix = source.map_or(row_prefix, |source| source.element.prefix());
        if let Some(cell) = cell {
            let group = self.formula_groups.owner(key);
            // Excel writes the text that an array formula put in another cell as a formula result.
            let is_result = cell.formula.is_some()
                || self.worksheet.spill_owners.contains_key(&key)
                || group.is_some_and(|(_, group)| group.kind == FormulaGroupKind::LegacyArray);
            let target = Target {
                key,
                cell,
                prefix,
                group,
                is_result,
            };
            self.write_model_cell(out, &target, source)
        } else if self.anchored_cells.contains(&key) {
            self.write_empty_cell(out, key, prefix, source)
        } else {
            Ok(())
        }
    }

    fn is_stale_dynamic_array_cm(&self, value: &str) -> bool {
        let index = value.parse::<u32>();
        index.is_ok_and(|index| self.cell_metadata.dynamic_array_indices.contains(&index))
    }

    fn content<'s>(&'s self, source: Option<&SourceCell<'a>>) -> &'s [CellContent<'a>] {
        source.map_or(&[], |source| self.source.cell_content(source))
    }

    fn write_empty_cell(
        &self,
        out: &mut Vec<u8>,
        key: CellKey,
        prefix: &str,
        source: Option<&SourceCell<'a>>,
    ) -> OmResult<()> {
        let reference = cell_reference(key.0, key.1);
        let mut tag = StartTag::new(out, prefix, "c");
        let mut has_reference = false;
        for attribute in source.iter().flat_map(|source| source.element.attributes()) {
            match attribute? {
                ("r", _) => {
                    tag.attribute("r", &reference);
                    has_reference = true;
                }
                ("t", _) => {}
                ("cm", value) if self.is_stale_dynamic_array_cm(&value) => {}
                (name, value) => tag.attribute(name, &value),
            }
        }
        if !has_reference {
            tag.attribute("r", &reference);
        }
        let others = self
            .content(source)
            .iter()
            .filter_map(|content| match content {
                CellContent::Other(raw) => Some(*raw).filter(|raw| !raw.trim_ascii().is_empty()),
                _ => None,
            });
        let mut others = others.peekable();
        if others.peek().is_none() {
            tag.close();
            return Ok(());
        }
        tag.open();
        others.for_each(|raw| out.extend_from_slice(raw));
        end_tag(out, prefix, "c");
        Ok(())
    }

    fn write_model_cell(
        &self,
        out: &mut Vec<u8>,
        target: &Target<'_, '_>,
        source: Option<&SourceCell<'a>>,
    ) -> OmResult<()> {
        let Target {
            key,
            cell,
            prefix,
            group,
            is_result,
        } = *target;
        let reference = cell_reference(key.0, key.1);
        if cell.formula.is_some() && matches!(cell.value, CellValue::RichText(_)) {
            return Err(OmError::invalid_state(format!(
                "worksheet cell {reference} cannot use rich text as a formula cache"
            )));
        }
        let mut style = cell.style_id.map(|style| style.0.to_string());
        let mut cell_type = match cell.value {
            CellValue::Bool(_) => Some("b"),
            CellValue::Text(_) if is_result => Some("str"),
            CellValue::Text(_) | CellValue::RichText(_) => Some("inlineStr"),
            CellValue::Error(_) => Some("e"),
            CellValue::IsoDateTime(_) => Some("d"),
            CellValue::Blank | CellValue::Number(_) => None,
        };
        let is_dynamic_array = self.worksheet.dynamic_array_formulas.contains(&key);
        let mut cell_metadata = self
            .dynamic_array_cm
            .as_deref()
            .filter(|_| is_dynamic_array);
        let mut tag = StartTag::new(out, prefix, "c");
        let mut has_reference = false;
        for attribute in source.iter().flat_map(|source| source.element.attributes()) {
            match attribute? {
                ("r", _) => {
                    tag.attribute("r", &reference);
                    has_reference = true;
                }
                ("s", _) => tag.optional_attribute("s", style.take().as_deref()),
                ("t", _) => tag.optional_attribute("t", cell_type.take()),
                ("cm", value) => {
                    if let Some(index) = cell_metadata.take() {
                        tag.attribute("cm", index);
                    } else if !self.is_stale_dynamic_array_cm(&value) {
                        tag.attribute("cm", &value);
                    }
                }
                (name, value) => tag.attribute(name, &value),
            }
        }
        if !has_reference {
            tag.attribute("r", &reference);
        }
        tag.optional_attribute("s", style.as_deref());
        tag.optional_attribute("t", cell_type);
        tag.optional_attribute("cm", cell_metadata);

        let is_empty =
            cell.formula.is_none() && group.is_none() && matches!(cell.value, CellValue::Blank);
        if is_empty && cell.style_id.is_some() {
            tag.close();
            return Ok(());
        }
        tag.open();
        let content = self.content(source);
        // A formula comes before the value, also in a cell that had only a value.
        let mut formula = cell.formula.as_ref();
        if !content
            .iter()
            .any(|content| matches!(content, CellContent::Formula(_)))
            && let Some(formula) = formula.take()
        {
            self.write_formula(out, target, formula, None)?;
        }
        // Children of a shared formula and anchors of data tables have their group in an `f`
        // without text. A runtime may give such a child its own text; the element of the source
        // stays what counts.
        let keeps_formula = group.is_some_and(|(anchor, group)| {
            cell.formula.is_none() || group.kind == FormulaGroupKind::Shared && anchor != key
        });
        let mut has_value = false;
        for content in content {
            match content {
                CellContent::Other(raw) => out.extend_from_slice(raw),
                CellContent::Formula(element) if keeps_formula => {
                    self.write_kept_formula(out, target, element)?;
                }
                CellContent::Formula(element) => {
                    if let Some(formula) = formula.take() {
                        self.write_formula(out, target, formula, Some(element))?;
                    }
                }
                CellContent::Value | CellContent::InlineString(_) => {
                    if !std::mem::replace(&mut has_value, true) {
                        let inline = match content {
                            CellContent::InlineString(raw) => Some(*raw),
                            _ => None,
                        };
                        self.write_value(out, target, inline)?;
                    }
                }
            }
        }
        if !has_value {
            self.write_value(out, target, None)?;
        }
        end_tag(out, prefix, "c");
        Ok(())
    }

    /// Writes the formula element of the source, which a data table names its range on.
    fn write_kept_formula(
        &self,
        out: &mut Vec<u8>,
        target: &Target<'_, '_>,
        element: &Element<'a>,
    ) -> OmResult<()> {
        let range = target
            .data_table_range()
            .map(|range| rect_reference(&range));
        let attributes = element.attributes().collect::<OmResult<Vec<_>>>()?;
        let is_moved = |range: &String| {
            attributes
                .iter()
                .any(|(name, value)| *name == "ref" && value != range)
        };
        let Some(range) = range.filter(is_moved) else {
            out.extend_from_slice(element.raw);
            return Ok(());
        };
        let mut tag = StartTag::new(out, target.prefix, "f");
        for (name, value) in &attributes {
            tag.attribute(name, if *name == "ref" { &range } else { value });
        }
        tag.close();
        Ok(())
    }

    fn write_formula(
        &self,
        out: &mut Vec<u8>,
        target: &Target<'_, '_>,
        formula: &FormulaSource,
        source: Option<&Element<'a>>,
    ) -> OmResult<()> {
        let key = target.key;
        let own_cell = Rect::single_cell(key.0, key.1);
        // An array formula names its range on its anchor.
        let array_range = if self.worksheet.dynamic_array_formulas.contains(&key) {
            Some(
                self.worksheet
                    .spill_ranges
                    .get(&key)
                    .copied()
                    .unwrap_or(own_cell),
            )
        } else {
            let group = target.group.filter(|(anchor, group)| {
                group.kind == FormulaGroupKind::LegacyArray && *anchor == key
            });
            group.map(|(_, group)| group.range)
        };
        // The cell that took over the text of a shared formula did not name its range before.
        let mut shared = target.group.and_then(|(anchor, group)| {
            (group.kind == FormulaGroupKind::Shared && anchor == key).then_some(())?;
            Some([
                ("t", Some("shared".to_owned())),
                ("ref", Some(rect_reference(&group.range))),
                ("si", Some(group.shared_index?.to_string())),
            ])
        });
        let table_range = target.data_table_range();
        let left_its_group = target.group.is_none()
            && array_range.is_none()
            && self.worksheet.dirty_cells.contains(&key);
        let mut tag = StartTag::new(out, target.prefix, "f");
        for attribute in source.iter().flat_map(|source| source.attributes()) {
            let (name, value) = attribute?;
            let is_of_group = matches!(name, "t" | "ref" | "si");
            if array_range.is_some() && is_of_group
                || left_its_group && (is_of_group || name == "aca")
            {
                continue;
            }
            if let Some(range) = table_range.filter(|_| name == "ref") {
                tag.attribute(name, &rect_reference(&range));
                continue;
            }
            for (missing, value) in shared.iter_mut().flatten() {
                if *missing == name {
                    *value = None;
                }
            }
            tag.attribute(name, &value);
        }
        if let Some(range) = array_range {
            tag.attribute("t", "array");
            tag.attribute("ref", &rect_reference(&range));
        }
        for (name, value) in shared.iter().flatten() {
            tag.optional_attribute(name, value.as_deref());
        }
        tag.open();
        let table = self.worksheet.table_over(own_cell);
        let text = model_formula_to_file(&formula.text, table.map_or("", |table| &table.name));
        out.extend_from_slice(partial_escape(text.as_str()).as_bytes());
        end_tag(out, target.prefix, "f");
        Ok(())
    }

    /// Writes the value of a cell. `inline` is the inline text that the part has for the cell.
    fn write_value(
        &self,
        out: &mut Vec<u8>,
        target: &Target<'_, '_>,
        inline: Option<&[u8]>,
    ) -> OmResult<()> {
        let prefix = target.prefix;
        let content = match &target.cell.value {
            CellValue::Blank => return Ok(()),
            CellValue::Bool(value) => Cow::Borrowed(CellValue::boolean_lexical(*value)),
            CellValue::Number(value) => Cow::Owned(CellValue::number_lexical(*value)),
            CellValue::Error(error) => partial_escape(format_cell_error(error)),
            CellValue::IsoDateTime(value) => partial_escape(value.as_str()),
            CellValue::Text(value) if target.is_result => encode_cell_text(value),
            CellValue::Text(value) => {
                StartTag::new(out, prefix, "is").open();
                let mut tag = StartTag::new(out, prefix, "t");
                if text_needs_space_preserved(value) {
                    tag.attribute("xml:space", "preserve");
                }
                tag.open();
                out.extend_from_slice(encode_cell_text(value).as_bytes());
                end_tag(out, prefix, "t");
                end_tag(out, prefix, "is");
                return Ok(());
            }
            CellValue::RichText(value) => {
                return self.write_rich_text(out, target.key, value, inline);
            }
        };
        StartTag::new(out, prefix, "v").open();
        out.extend_from_slice(content.as_bytes());
        end_tag(out, prefix, "v");
        Ok(())
    }

    fn write_rich_text(
        &self,
        out: &mut Vec<u8>,
        key: CellKey,
        value: &RichTextValue,
        inline: Option<&[u8]>,
    ) -> OmResult<()> {
        let namespace = self.spreadsheet_namespace;
        let cell = || cell_reference(key.0, key.1);
        if value.spreadsheet_namespace() != namespace {
            return Err(OmError::invalid_state(format!(
                "worksheet cell {} rich-text dialect does not match the target workbook",
                cell()
            )));
        }
        if value.source() == RichTextSource::InlineString && inline == Some(value.raw_item_xml()) {
            out.extend_from_slice(value.raw_item_xml());
            return Ok(());
        }
        let declarations = value.namespace_declarations();
        let default_namespace = declarations.iter().find(|(name, _)| name == "xmlns");
        // The text inside keeps its own names, so its root goes by what they mean.
        let prefix = match default_namespace {
            Some((_, default)) if default != namespace => {
                let prefix = declarations.iter().find_map(|(name, declared)| {
                    name.strip_prefix("xmlns:")
                        .filter(|_| declared == namespace)
                });
                let prefix = prefix.ok_or_else(|| {
                    OmError::invalid_state(format!(
                        "worksheet cell {} rich text has no prefix for its SpreadsheetML namespace",
                        cell()
                    ))
                })?;
                format!("{prefix}:")
            }
            _ => String::new(),
        };
        let mut tag = StartTag::new(out, &prefix, "is");
        if default_namespace.is_none() {
            tag.attribute("xmlns", namespace);
        }
        for (name, namespace) in declarations {
            if name != "xmlns:xml" {
                tag.attribute(name, namespace);
            }
        }
        for (name, value) in value.root_attributes() {
            tag.attribute(name, value);
        }
        tag.open();
        out.extend_from_slice(value.raw_inner_xml());
        end_tag(out, &prefix, "is");
        Ok(())
    }
}

/// A start tag that takes attributes until it is opened or closed.
struct StartTag<'o>(&'o mut Vec<u8>);

impl<'o> StartTag<'o> {
    fn new(out: &'o mut Vec<u8>, prefix: &str, name: &str) -> Self {
        for part in ["<", prefix, name] {
            out.extend_from_slice(part.as_bytes());
        }
        Self(out)
    }

    fn attribute(&mut self, name: &str, value: &str) {
        for part in [" ", name, "=\"", &escape(value), "\""] {
            self.0.extend_from_slice(part.as_bytes());
        }
    }

    fn optional_attribute(&mut self, name: &str, value: Option<&str>) {
        if let Some(value) = value {
            self.attribute(name, value);
        }
    }

    fn open(self) {
        self.0.push(b'>');
    }

    /// Ends the element, which has no content.
    fn close(self) {
        self.0.extend_from_slice(b"/>");
    }
}

fn end_tag(out: &mut Vec<u8>, prefix: &str, name: &str) {
    for part in ["</", prefix, name, ">"] {
        out.extend_from_slice(part.as_bytes());
    }
}
