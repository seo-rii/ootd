//! The series of charts that show pivot tables.
//!
//! Such a chart has a series for each column of its pivot table that is no total. What a pivot
//! table looks like after a refresh or a change is not known here: the caller says which series
//! there are, and this puts them into the chart part, with the looks that they had.

use super::chart_source::in_schema_order;
use super::pivot_caches::{ChartSource, with_chart_source};
use super::reference_shift::{Changes, moved_chart};
use super::xml_tree::{Node, parse_node, replace_spans};
use super::{
    LoadedXlsxWorkbook, encode_chart_model_xml, loaded_chart_model, parse_bounded_a1_rect,
    parse_chart_part_summary,
};
use crate::pivot_reading::listed;
use crate::worksheet::rect_reference;
use office_common::{
    CellValue, OmError, OmResult, Rect, SharedBytes, SheetId, sheet_qualifier_text,
};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

/// Excel shows no more series than these in a chart.
const MOST_SERIES: usize = 255;

/// The groups of series that charts of pivot tables can have. Excel refuses the other ones.
const GROUPS: [&[u8]; 13] = [
    b"areaChart",
    b"area3DChart",
    b"lineChart",
    b"line3DChart",
    b"radarChart",
    b"pieChart",
    b"pie3DChart",
    b"doughnutChart",
    b"barChart",
    b"bar3DChart",
    b"ofPieChart",
    b"surfaceChart",
    b"surface3DChart",
];

/// The elements that come before the series of a group.
const BEFORE_SERIES: [&[u8]; 6] = [
    b"barDir",
    b"grouping",
    b"varyColors",
    b"radarStyle",
    b"ofPieType",
    b"wireframe",
];

/// The number that the areas of a pivot table name its values by.
const VALUES_REFERENCE: &str = "4294967294";
const VALUES_FIELD: i64 = -2;

/// A column of a pivot table as a series of a chart.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotChartSeries {
    /// The cells above the values, and what the series is called.
    pub name_cells: Rect,
    pub name: String,
    pub values_cells: Rect,
    /// The values of the points that have one, by the numbers of the points.
    pub values: Vec<(u32, CellValue, String)>,
    /// The items that the column is for: the numbers of their fields, `-2` for the values, and
    /// their places among the items there.
    pub items: BTreeSet<(i64, usize)>,
    /// The column of the sheet that had the same items before.
    pub column_before: Option<u32>,
}

/// The labels of the rows of a pivot table as the categories of a chart.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotChartCategories {
    pub cells: Rect,
    /// The labels by their fields, the innermost first, each with the point that it begins at.
    pub levels: Vec<Vec<(u32, String)>>,
}

/// What charts of a pivot table show.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotChartData {
    pub sheet_id: SheetId,
    pub table_name: String,
    pub table_part_uri: String,
    pub categories: Option<PivotChartCategories>,
    pub series: Vec<PivotChartSeries>,
    pub point_count: u32,
    /// The cells that the table had before, and the new places of the points that it had.
    pub cells_before: Rect,
    pub points_before: Vec<Option<u32>>,
}

/// The parts of an element's name before its own.
fn prefix_of<'x>(xml: &'x [u8], node: &Node) -> &'x str {
    let tag = std::str::from_utf8(&xml[node.open.clone()]).unwrap_or_default();
    let name = tag.trim_start_matches('<');
    let end = name.find([' ', '>', '/', '\t', '\r', '\n']);
    let name = &name[..end.unwrap_or(name.len())];
    name.rfind(':').map_or("", |colon| &name[..=colon])
}

fn text(text: &str) -> String {
    quick_xml::escape::partial_escape(text).into_owned()
}

fn number_text(value: &CellValue) -> Option<String> {
    match value {
        CellValue::Number(number) => Some(number.to_string()),
        CellValue::Bool(flag) => Some(u8::from(*flag).to_string()),
        CellValue::Error(error) => Some(super::format_cell_error(error).to_string()),
        CellValue::Blank
        | CellValue::Text(_)
        | CellValue::RichText(_)
        | CellValue::IsoDateTime(_) => None,
    }
}

/// Writes the elements of a chart with the prefix that the chart has for them.
struct Writer<'a> {
    prefix: &'a str,
    sheet: String,
}

impl Writer<'_> {
    fn element(&self, name: &str, content: &str) -> String {
        let prefix = self.prefix;
        format!("<{prefix}{name}>{content}</{prefix}{name}>")
    }

    fn value(&self, name: &str, value: impl std::fmt::Display) -> String {
        format!("<{}{name} val=\"{value}\"/>", self.prefix)
    }

    fn formula(&self, cells: Rect) -> String {
        let cells = rect_reference(&cells);
        let ends = cells.split(':').map(|end| {
            let split = end.find(|ch: char| ch.is_ascii_digit()).unwrap_or(0);
            format!("${}${}", &end[..split], &end[split..])
        });
        let cells = ends.collect::<Vec<_>>().join(":");
        let formula = format!("{}{cells}", sheet_qualifier_text(&self.sheet));
        self.element("f", &text(&formula))
    }

    fn points<'t>(&self, points: impl Iterator<Item = (u32, &'t str)>) -> String {
        let prefix = self.prefix;
        let points = points.map(|(place, value)| {
            let value = self.element("v", &text(value));
            format!("<{prefix}pt idx=\"{place}\">{value}</{prefix}pt>")
        });
        points.collect()
    }

    fn name(&self, series: &PivotChartSeries) -> String {
        let points = self.points(std::iter::once((0, series.name.as_str())));
        let cache = self.element("strCache", &(self.value("ptCount", 1) + &points));
        let content = self.formula(series.name_cells) + &cache;
        self.element("tx", &self.element("strRef", &content))
    }

    fn categories(&self, categories: &PivotChartCategories, count: u32) -> String {
        let count = self.value("ptCount", count);
        let levels = categories.levels.iter().map(|level| {
            let points = level.iter().map(|(place, label)| (*place, label.as_str()));
            self.points(points)
        });
        let levels = levels.collect::<Vec<_>>();
        let (reference, cache) = match levels.as_slice() {
            [] => ("strRef", self.element("strCache", &count)),
            [only] => ("strRef", self.element("strCache", &(count + only))),
            levels => {
                let levels = levels.iter().map(|level| self.element("lvl", level));
                let levels = levels.collect::<String>();
                (
                    "multiLvlStrRef",
                    self.element("multiLvlStrCache", &(count + &levels)),
                )
            }
        };
        let content = self.formula(categories.cells) + &cache;
        self.element("cat", &self.element(reference, &content))
    }

    fn values(&self, series: &PivotChartSeries, count: u32) -> String {
        let format = series.values.first().map_or("General", |value| &value.2);
        let points = series.values.iter().filter_map(|(place, value, own)| {
            let value = self.element("v", &number_text(value)?);
            let own = (own != format).then(|| {
                let own = crate::xml_tree::attribute_value(own);
                format!(" formatCode=\"{own}\"")
            });
            let (prefix, own) = (self.prefix, own.unwrap_or_default());
            Some(format!(
                "<{prefix}pt idx=\"{place}\"{own}>{value}</{prefix}pt>"
            ))
        });
        let points = points.collect::<String>();
        let content = self.element("formatCode", &text(format)) + &self.value("ptCount", count);
        let cache = self.element("numCache", &(content + &points));
        let content = self.formula(series.values_cells) + &cache;
        self.element("val", &self.element("numRef", &content))
    }
}

/// The formula and the first cached text of the cells that a series has for its name or values.
fn source_of(node: &Node) -> (Option<&str>, Option<&str>) {
    let reference = node
        .children
        .iter()
        .find(|child| child.child("f").is_some());
    let formula = reference.and_then(|reference| reference.child("f"));
    let mut caches = reference.into_iter().flat_map(|node| &node.children);
    let cache = caches.find(|child| child.child("ptCount").is_some());
    let point = cache.and_then(|cache| cache.child("pt")?.child("v"));
    (
        formula.map(|formula| formula.text.as_str()),
        point.map(|point| point.text.as_str()),
    )
}

/// The cells that a formula names, without its sheet.
fn cells_of(formula: &str) -> Option<Rect> {
    let (_, cells) = formula.rsplit_once('!')?;
    parse_bounded_a1_rect(&cells.replace('$', ""), "a chart", "f").ok()
}

/// A chart part while its series are made anew.
struct Chart<'a> {
    xml: &'a [u8],
    data: &'a PivotChartData,
    writer: Writer<'a>,
    /// The groups of series and those that they have.
    groups: Vec<(&'a Node, Vec<&'a Node>)>,
    /// The looks for the items of columns, from the chart and its pivot table.
    looks: Vec<(BTreeSet<(i64, usize)>, &'a Node)>,
}

impl Chart<'_> {
    /// The place of the series that shows the same column as an old one. Where the old one does
    /// not refer to the cells that the table had, its name has to do.
    fn place_of(&self, series: &Node) -> Option<usize> {
        let source = |name| series.child(name).map_or((None, None), source_of);
        let mut new = self.data.series.iter();
        let cells = source("val").0.and_then(cells_of);
        let before = self.data.cells_before;
        match cells {
            Some(cells)
                if before.contains(cells.row_first, cells.col_first)
                    && before.contains(cells.row_last, cells.col_last) =>
            {
                new.position(|new| new.column_before == Some(cells.col_first))
            }
            _ => {
                let name = source("tx").1?;
                new.position(|new| new.name == name)
            }
        }
    }

    fn part(&self, node: &Node) -> String {
        String::from_utf8_lossy(&self.xml[node.span.clone()]).into_owned()
    }

    /// The places of points in elements that are for one point each. Excel gives every point of
    /// some charts its own look by its place; other looks stay with the item of the point.
    fn point_places<'n>(&self, nodes: &[&'n Node]) -> Vec<(Option<u32>, &'n Node)> {
        let number = |node: &Node| node.child("idx")?.number::<u32>("val");
        let known = nodes.iter().filter_map(|node| number(node));
        let known = known.collect::<BTreeSet<_>>();
        let points = &self.data.points_before;
        let is_by_place = known.len() >= points.len();
        let place = |old: u32| {
            if is_by_place {
                Some(old).filter(|old| *old < self.data.point_count)
            } else {
                points.get(old as usize).copied().flatten()
            }
        };
        let mut places = nodes
            .iter()
            .map(|node| (number(node).and_then(place), *node))
            .collect::<Vec<_>>();
        places.sort_by_key(|(place, _)| (place.is_none(), *place));
        places
    }

    /// Lets the elements that are for one point each follow their points.
    fn points_moved(&self, nodes: &[&Node], edits: &mut Vec<(Range<usize>, Vec<u8>)>) {
        let places = self.point_places(nodes);
        // They stand one after another, so that each gets the place of one of the others.
        for (node, (place, moved)) in nodes.iter().zip(&places) {
            let new = match (place, moved.child("idx")) {
                (Some(place), Some(number)) => {
                    let start = moved.span.start;
                    let own = &self.xml[moved.span.clone()];
                    let span = number.span.start - start..number.span.end - start;
                    replace_spans(own, vec![(span, self.writer.value("idx", place).into())])
                }
                _ => Vec::new(),
            };
            edits.push((node.span.clone(), new));
        }
    }

    /// A series that the chart had, for the column that it shows now.
    fn kept_series(&self, old: &Node, place: usize) -> String {
        let new = &self.data.series[place];
        let writer = &self.writer;
        let start = old.span.start;
        let mut edits = Vec::new();
        let mut content = String::new();
        let mut replace = |name: &str, new: String| match old.child(name) {
            Some(child) => edits.push((child.span.clone(), new.into_bytes())),
            None => content.push_str(&new),
        };
        replace("idx", writer.value("idx", place));
        replace("order", writer.value("order", place));
        replace("tx", writer.name(new));
        let categories = self.data.categories.as_ref();
        let count = self.data.point_count;
        let categories = categories.map(|categories| writer.categories(categories, count));
        replace("cat", categories.unwrap_or_default());
        replace("val", writer.values(new, count));
        // What was missing goes in after the start; the order is set right in the end.
        edits.push((old.open.end..old.open.end, content.into_bytes()));
        let of_points = |node: &Node, name: &str| -> Vec<usize> {
            let children = node.children.iter().enumerate();
            let children = children.filter(|(_, child)| child.is(name));
            children.map(|(place, _)| place).collect()
        };
        let points = of_points(old, "dPt");
        let points = points.iter().map(|place| &old.children[*place]);
        self.points_moved(&points.collect::<Vec<_>>(), &mut edits);
        if let Some(labels) = old.child("dLbls") {
            let points = of_points(labels, "dLbl");
            let points = points.iter().map(|place| &labels.children[*place]);
            self.points_moved(&points.collect::<Vec<_>>(), &mut edits);
        }
        let edits = edits.into_iter();
        let edits = edits.map(|(span, new)| (span.start - start..span.end - start, new));
        let xml = replace_spans(&self.xml[old.span.clone()], edits.collect());
        String::from_utf8_lossy(&xml).into_owned()
    }

    /// A series for a column that the chart did not have. It is like another one of its group,
    /// and has the looks that the pivot table knows for its items.
    fn new_series(&self, group: &Node, like: Option<&Node>, place: usize) -> String {
        let new = &self.data.series[place];
        let writer = &self.writer;
        // Of the looks for all of its items or some, the one for most of them counts.
        let looks = self.looks.iter();
        let looks = looks.filter(|(items, _)| items.is_subset(&new.items));
        let look = looks.max_by_key(|(items, _)| items.len());
        let look = look.map(|(_, look)| *look);
        let mut content = writer.value("idx", place) + &writer.value("order", place);
        content += &writer.name(new);
        if let Some(shape) = look.and_then(|look| look.child("spPr")) {
            content += &self.part(shape);
        }
        let has_markers = matches!(group.local_name.as_slice(), b"lineChart" | b"radarChart");
        let is_plain = |marker: &&Node| {
            let symbol = marker.child("symbol");
            symbol.and_then(|symbol| symbol.attribute("val")) == Some("none")
        };
        let own = look.and_then(|look| look.child("marker"));
        let marker = own.or_else(|| like?.child("marker").filter(is_plain));
        if let Some(marker) = marker.filter(|_| has_markers) {
            content += &self.part(marker);
        }
        for name in ["invertIfNegative", "smooth", "shape"] {
            if let Some(child) = like.and_then(|like| like.child(name)) {
                content += &self.part(child);
            }
        }
        let count = self.data.point_count;
        if let Some(categories) = &self.data.categories {
            content += &writer.categories(categories, count);
        }
        content += &writer.values(new, count);
        writer.element("ser", &content)
    }

    fn written(&self) -> OmResult<Vec<u8>> {
        let mut places = BTreeMap::new();
        for (group, (_, series)) in self.groups.iter().enumerate() {
            for old in series {
                if let Some(place) = self.place_of(old) {
                    places.entry(place).or_insert((group, *old));
                }
            }
        }
        let count = self.data.series.len().min(MOST_SERIES);
        let mut edits = Vec::new();
        for (number, (group, series)) in self.groups.iter().enumerate() {
            let content = (0..count).filter_map(|place| match places.get(&place) {
                Some((own, old)) if *own == number => Some(self.kept_series(old, place)),
                Some(_) => None,
                // New series come into the first group.
                None if number == 0 => Some(self.new_series(group, series.last().copied(), place)),
                None => None,
            });
            let content = content.collect::<String>().into_bytes();
            let first = series.first().map(|series| series.span.start);
            let last = group.children.iter().rev();
            let mut last =
                last.filter(|child| BEFORE_SERIES.contains(&child.local_name.as_slice()));
            let place = first.or_else(|| last.next().map(|child| child.span.end));
            let place = place.unwrap_or(group.open.end);
            if group.open == group.span {
                return Err(OmError::unsupported("a chart has a group without content"));
            }
            edits.push((place..place, content));
            let old = series.iter();
            edits.extend(old.map(|series| (series.span.clone(), Vec::new())));
        }
        in_schema_order(replace_spans(self.xml, edits))
    }
}

/// The items that a format of a pivot table is for, if it is for a whole series.
fn series_items(format: &Node) -> Option<BTreeSet<(i64, usize)>> {
    let area = format.child("pivotArea")?;
    let references = listed(area, "references", "reference");
    let items = references.map(|reference| {
        let field = reference.attribute("field")?;
        let field = match field {
            VALUES_REFERENCE => VALUES_FIELD,
            field => field.parse().ok()?,
        };
        let mut items = reference.children.iter().filter(|child| child.is("x"));
        let item = items.next()?.number::<usize>("v")?;
        items.next().is_none().then_some((field, item))
    });
    items.collect()
}

/// The chart with the series that its pivot table has now, `None` for a kind of chart that Excel
/// does not make for pivot tables. `table` is the pivot table.
fn with_series(
    xml: &[u8],
    data: &PivotChartData,
    sheet: &str,
    table: &Node,
) -> OmResult<Option<Vec<u8>>> {
    let root = parse_node(xml, None)?;
    let chart = root.child("chart");
    let Some(area) = chart.and_then(|chart| chart.child("plotArea")) else {
        return Ok(None);
    };
    let is_group = |child: &&Node| child.local_name.ends_with(b"Chart");
    let groups = area.children.iter().filter(is_group);
    let groups = groups.map(|group| {
        let series = group.children.iter().filter(|child| child.is("ser"));
        (group, series.collect::<Vec<_>>())
    });
    let groups = groups.collect::<Vec<_>>();
    let mut names = groups.iter().map(|(group, _)| group.local_name.as_slice());
    if groups.is_empty() || !names.all(|name| GROUPS.contains(&name)) {
        return Ok(None);
    }
    let source = root.child("pivotSource");
    let own = source.and_then(|source| source.child("fmtId")?.attribute("val"));
    let shapes = chart.into_iter();
    let shapes = shapes.flat_map(|chart| listed(chart, "pivotFmts", "pivotFmt"));
    let shapes = shapes.filter_map(|shape| Some((shape.child("idx")?.attribute("val")?, shape)));
    let shapes = shapes.collect::<BTreeMap<_, _>>();
    let formats = listed(table, "chartFormats", "chartFormat");
    let formats =
        formats.filter(|format| format.attribute("chart") == own && format.flag("series", false));
    let looks = formats.filter_map(|format| {
        let look = shapes.get(format.attribute("format")?)?;
        Some((series_items(format)?, *look))
    });
    let chart = Chart {
        xml,
        data,
        writer: Writer {
            prefix: prefix_of(xml, area),
            sheet: sheet.to_string(),
        },
        looks: looks.collect(),
        groups,
    };
    chart.written().map(Some)
}

impl LoadedXlsxWorkbook {
    /// The charts of a pivot table, by their parts.
    fn pivot_chart_parts(&self, sheet_id: SheetId, table: &str) -> OmResult<Vec<String>> {
        let mut sheets = self.state.worksheets().iter();
        let Some(sheet) = sheets.find(|sheet| sheet.id == sheet_id) else {
            return Ok(Vec::new());
        };
        let (name, table) = (sheet.name.to_lowercase(), table.to_lowercase());
        let mut found = Vec::new();
        for part in self.package.parts() {
            // The part has the name that the sheet had when it was read.
            let changes = Changes::of_part(&self.state, &part.name, None);
            let mut is_own = false;
            with_chart_source(&part.bytes, |sheet, other| {
                let sheet = changes.sheet(sheet);
                is_own = sheet.is_some_and(|sheet| sheet.to_lowercase() == name)
                    && other.to_lowercase() == table;
                ChartSource::Same
            })?;
            if is_own {
                found.push(part.name.clone());
            }
        }
        Ok(found)
    }

    /// Whether there are charts of a pivot table.
    pub fn has_pivot_charts(&self, sheet_id: SheetId, table: &str) -> OmResult<bool> {
        Ok(!self.pivot_chart_parts(sheet_id, table)?.is_empty())
    }

    /// Gives the charts of a pivot table the series that the table has now.
    pub fn write_pivot_chart_series(&mut self, data: &PivotChartData) -> OmResult<()> {
        let parts = self.pivot_chart_parts(data.sheet_id, &data.table_name)?;
        if parts.is_empty() {
            return Ok(());
        }
        let mut sheets = self.state.worksheets().iter();
        let sheet = sheets.find(|sheet| sheet.id == data.sheet_id);
        let sheet = sheet.map_or_else(String::new, |sheet| sheet.name.clone());
        let table = self.part_bytes(&data.table_part_uri)?;
        let table = parse_node(&table, None)?;
        for part_uri in parts {
            let xml = self.current_chart_xml(&part_uri)?;
            if let Some(xml) = with_series(&xml, data, &sheet, &table)? {
                self.replace_chart_part(&part_uri, xml)?;
            }
        }
        Ok(())
    }

    /// A chart part as a save would write it now.
    fn current_chart_xml(&self, part_uri: &str) -> OmResult<Vec<u8>> {
        let xml = self.part_bytes(part_uri)?;
        let xml = moved_chart(&xml, &Changes::of_part(&self.state, part_uri, None))?;
        let mut charts = self.state.charts.values();
        let is_changed = |chart: &&excel_model::ChartModel| {
            chart.dirty && chart.raw_part_uri.as_deref() == Some(part_uri)
        };
        match charts.find(is_changed) {
            Some(chart) => encode_chart_model_xml(Some(&xml), chart),
            None => Ok(xml),
        }
    }

    /// Puts new bytes into a chart part that change nothing that its model has.
    pub(crate) fn put_chart_bytes(&mut self, part_uri: &str, xml: Vec<u8>) -> OmResult<()> {
        let xml = SharedBytes::from(xml);
        for parts in self.sheet_drawing_support_parts.values_mut() {
            if let Some(bytes) = parts.chart_part_source_bytes.get_mut(part_uri) {
                bytes.clone_from(&xml);
            }
        }
        self.package.replace_part_bytes(part_uri, xml)
    }

    /// Puts a changed chart into its part, with all changes that were made before, and reads its
    /// model anew.
    pub(crate) fn replace_chart_part(&mut self, part_uri: &str, xml: Vec<u8>) -> OmResult<()> {
        let mut read = parse_chart_part_summary(&xml)?;
        let mut sheet_id = SheetId(0);
        for (sheet, parts) in &mut self.sheet_drawing_support_parts {
            if let Some(summary) = parts.chart_summaries.get_mut(part_uri) {
                read.relationships_part_uri
                    .clone_from(&summary.relationships_part_uri);
                read.support_relationships
                    .clone_from(&summary.support_relationships);
                read.opaque_relationships
                    .clone_from(&summary.opaque_relationships);
                *summary = read.clone();
                sheet_id = *sheet;
            }
        }
        self.put_chart_bytes(part_uri, xml)?;
        let changes = self.state.reference_changes.len();
        self.state.later_parts.insert(part_uri.to_string(), changes);
        let ids = self.state.charts.iter();
        let ids = ids.filter(|(_, chart)| chart.raw_part_uri.as_deref() == Some(part_uri));
        for id in ids.map(|(id, _)| *id).collect::<Vec<_>>() {
            let model = loaded_chart_model(
                (id, part_uri),
                Some(&read),
                (self.state.model().id, &self.state.model().display_name),
                self.state.worksheets(),
                &self.state.defined_names,
                sheet_id,
            );
            self.state.charts.insert(id, model);
        }
        Ok(())
    }
}
