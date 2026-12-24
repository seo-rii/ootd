//! Charts ([MS-XLS] 2.1.7.20.1), which are written as `DrawingML` charts.

mod axes;
mod data;
mod groups;
mod labels;
mod paint;
mod series;
pub(super) mod sheet;
mod text;
mod tree;

use self::axes::Frame;
use self::data::Caches;
use self::groups::{Group, Shape, usual_text};
use self::paint::{Automatic, BLACK, HAIRLINE, Paint, WHITE};
use self::series::Series;
use self::text::{Layout, Text, later_layout, part_of_chart, write_layout};
use self::tree::{Node, Setting, first, kind, settings, tree};
use super::kind as sheet_kind;
use super::page::Page;
use super::sheet::Context;
use super::sizes::Box;
use super::stream::Substream;
use super::styles::FontLook;
use crate::xml::{RELATIONSHIPS, Xml};
use std::collections::BTreeSet;

pub(super) const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const MAIN: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

/// Excel 2007. It and later versions say in XML how charts look, and always write it anew.
const EXCEL_2007: u8 = 4;

/// The parts of a chart.
#[derive(Debug)]
struct Chart<'n> {
    /// What stands around the chart, such as its data.
    around: &'n [Node<'n>],
    nodes: &'n [Node<'n>],
    series: Vec<Series<'n>>,
    frames: Vec<Frame<'n>>,
    texts: Vec<Text<'n>>,
}

impl<'n> Chart<'n> {
    fn read(around: &'n [Node<'n>]) -> Option<Self> {
        let nodes = &first(around, kind::CHART)?.children[..];
        let series = tree::all(nodes, kind::SERIES).enumerate();
        // Texts behind a number say how others look.
        let usual = nodes
            .windows(2)
            .filter(|pair| pair[0].kind == kind::DEFAULT_TEXT);
        let usual = usual
            .map(|pair| std::ptr::from_ref(&pair[1]))
            .collect::<Vec<_>>();
        let texts = tree::all(nodes, kind::TEXT);
        let mut series = series
            .map(|(index, node)| Series::read(index, node))
            .collect::<Vec<_>>();
        tell_apart(&mut series);
        Some(Self {
            around,
            nodes,
            series,
            frames: tree::all(nodes, kind::AXIS_PARENT)
                .map(Frame::read)
                .collect(),
            texts: texts
                .filter(|text| !usual.contains(&std::ptr::from_ref(*text)))
                .map(Text)
                .collect(),
        })
    }

    fn groups(&self) -> impl Iterator<Item = &Group<'n>> {
        self.frames.iter().flat_map(|frame| &frame.groups)
    }

    /// The series of a group in the order that they are drawn in.
    fn series_of(&self, group: &Group<'_>) -> Vec<&Series<'n>> {
        let is_meant = |series: &&Series<'_>| series.group == Some(group.number);
        self.drawn().filter(is_meant).collect()
    }

    /// The series that are no trend lines and no error bars.
    fn drawn(&self) -> impl Iterator<Item = &Series<'n>> {
        self.series
            .iter()
            .filter(|series| series.group.is_some() && series.parent.is_none())
    }

    /// The place of a series among all that are drawn.
    fn rank(&self, series: &Series<'_>) -> usize {
        self.drawn()
            .take_while(|other| other.index < series.index)
            .count()
    }

    /// The trend lines and error bars of a series.
    fn belonging_to(&self, series: &Series<'_>) -> impl Iterator<Item = &Series<'n>> + use<'_, 'n> {
        let index = series.index;
        self.series
            .iter()
            .filter(move |other| other.parent == Some(index))
    }

    fn usual_text(&self, number: u8) -> Option<Text<'n>> {
        usual_text(self.nodes, number)
    }

    /// The title, and the labels of a series.
    fn title(&self) -> Option<Text<'n>> {
        let mut texts = self.texts.iter().copied();
        texts.find(|text| text.link().is_some_and(|link| link[0] == 1))
    }

    fn labels_of(&self, series: usize) -> impl Iterator<Item = Text<'n>> + use<'_, 'n> {
        self.texts.iter().copied().filter(move |text| {
            let link = text.link();
            link.is_some_and(|link| link[0] == 4 && usize::from(link[1]) == series)
        })
    }
}

/// Writes the part of one chart.
struct Writer<'c, 'x, 'n> {
    context: &'c mut Context<'x>,
    /// The part of the chart.
    part: usize,
    chart: &'n Chart<'n>,
    caches: Caches,
    /// The fonts that only the chart has, behind those of the workbook.
    fonts: Vec<FontLook>,
    usual_font: Option<u16>,
    /// Whether a version since 2007 wrote it.
    is_later: bool,
}

/// Writes the part of a chart and gives its number, if there is a chart.
pub(super) fn chart(stream: &Substream<'_>, size: Box, context: &mut Context<'_>) -> Option<usize> {
    let nodes = tree(&stream.records);
    let chart = Chart::read(&nodes)?;
    chart.groups().next()?;
    let mut fonts = Vec::new();
    let mut page = Page::default();
    for record in &stream.records {
        if record.kind == sheet_kind::SX_VIEW_LINK {
            let what = "which pivot tables charts belong to";
            context.report.leave_out(what);
        } else if record.kind == sheet_kind::FONT {
            // One that is damaged still has its number.
            let font = context.styles.read_font(record.pieces());
            fonts.push(font.unwrap_or_else(|_| context.styles.look(0)));
        } else {
            // How a chart is printed that is damaged there says nothing about the chart.
            let _ = page.take(record);
        }
    }
    let is_later = stream.saved_by >= EXCEL_2007;
    if is_later {
        // What looks automatic has colors of the theme.
        context.styles.need_theme();
    }
    let number = context.art.next_chart();
    let name = format!("xl/charts/chart{number}.xml");
    let part = context.package.add(name, CONTENT_TYPE, Vec::new());
    let usual = chart.usual_text(3).or_else(|| chart.usual_text(2));
    let usual_font = usual.and_then(|text| text.0.first(kind::FONT));
    let mut writer = Writer {
        context,
        part,
        chart: &chart,
        caches: Caches::read(&nodes),
        fonts,
        usual_font: usual_font.map(|font| font.u16(0)),
        is_later,
    };
    let bytes = writer.write(stream, size, &page);
    context.package.set_bytes(part, bytes);
    Some(part)
}

impl<'n> Writer<'_, '_, 'n> {
    fn write(&mut self, stream: &Substream<'_>, size: Box, page: &Page) -> Vec<u8> {
        let chart = self.chart;
        let mut out = Xml::new();
        out.start("c:chartSpace").attribute("xmlns:c", CHART);
        out.attribute("xmlns:a", MAIN)
            .attribute("xmlns:r", RELATIONSHIPS);
        let is_1904 = self.context.globals.is_1904();
        out.value("c:date1904", u8::from(is_1904));
        out.value("c:roundedCorners", 0);
        let later = settings(chart.around, 2);
        let style = later.iter().find_map(|(tag, setting)| match setting {
            Setting::Whole(style @ 1..=48) if *tag == 3 => Some(*style),
            _ => None,
        });
        if let Some(style) = style.filter(|_| self.is_later) {
            out.value("c:style", style);
        }
        self.write_chart(&mut out);
        if let Some(frame) = first(chart.nodes, kind::FRAME) {
            self.write_box(frame, &mut out);
        } else if !self.is_later {
            out.start("c:spPr").start("a:noFill").end();
            out.start("a:ln").start("a:noFill").end().end().end();
        }
        let stream_of_all = chart
            .nodes
            .iter()
            .rev()
            .find(|node| node.kind == kind::TEXT_STREAM);
        let font = self.font(self.usual_font.unwrap_or(0));
        self.write_letters(stream_of_all, &font, None, &mut out);
        out.insert(page.print_settings());
        if let Some(id) = self.write_shapes(stream, size) {
            out.start("c:userShapes").attribute("r:id", id).end();
        }
        out.end();
        out.into_bytes()
    }

    fn write_chart(&mut self, out: &mut Xml) {
        let chart = self.chart;
        out.start("c:chart");
        let title = chart.title().filter(|title| !title.is_deleted());
        if let Some(title) = title {
            self.write_title(title, out);
        }
        out.value("c:autoTitleDeleted", u8::from(title.is_none()));
        let deep = chart.frames.iter().find_map(|frame| {
            let group = frame.groups.iter().find(|group| group.is_3d)?;
            Some((frame, group))
        });
        if let Some((frame, group)) = deep {
            write_view(group, out);
            self.write_walls(frame, out);
        }
        self.write_plot(out);
        let legends = chart.groups().filter_map(Group::legend);
        if let Some(legend) = legends.into_iter().next() {
            self.write_legend(legend, out);
        }
        let properties = first(chart.nodes, kind::SHEET_PROPERTIES);
        let shows_visible = properties.is_none_or(|properties| properties.has(0, 1));
        out.value("c:plotVisOnly", u8::from(shows_visible));
        let blanks = match properties.map_or(0, |properties| properties.u8(2)) {
            1 => "zero",
            2 => "span",
            _ => "gap",
        };
        out.value("c:dispBlanksAs", blanks);
        out.end();
    }

    fn write_plot(&mut self, out: &mut Xml) {
        let chart = self.chart;
        out.start("c:plotArea");
        let layout = self.plot_layout();
        let is_inner = layout.as_ref().is_some_and(|(_, is_inner)| *is_inner);
        write_layout(layout.map(|(layout, _)| layout).as_ref(), is_inner, out);
        for frame in &chart.frames {
            for group in &frame.groups {
                let series = chart.series_of(group);
                let axes = frame.axes_of(group);
                self.write_group(group, &series, &axes, out);
            }
        }
        for frame in &chart.frames {
            self.write_axes(frame, out);
        }
        if let Some(table) = first(chart.nodes, kind::DATA_TABLE) {
            self.write_table(table, out);
        }
        let frame = chart.frames.first().and_then(|frame| {
            let nodes = &frame.node.children;
            let place = nodes.iter().position(|node| node.kind == kind::PLOT_AREA)?;
            nodes.get(place + 1).filter(|node| node.kind == kind::FRAME)
        });
        if let Some(frame) = frame {
            self.write_box(frame, out);
        } else if !self.is_later {
            out.start("c:spPr").start("a:noFill").end().end();
        }
        out.end();
    }

    /// Where the plot area is, if Excel does not choose it, and whether that is without the
    /// labels of the axes.
    fn plot_layout(&self) -> Option<(Layout, bool)> {
        let nodes = self.chart.nodes;
        if let Some(later) = first(nodes, kind::PLOT_LAYOUT).filter(|_| self.is_later) {
            return Some((later_layout(later, 26)?, later.has(16, 0)));
        }
        let properties = first(nodes, kind::SHEET_PROPERTIES)?;
        let position = self.chart.frames.first()?.node.first(kind::POSITION)?;
        if !properties.has(0, 4) || (position.u16(0), position.u16(2)) != (2, 2) {
            return None;
        }
        let [x, y, width, height] = [4, 8, 12, 16].map(|place| {
            let value = part_of_chart(position.i16(place).into());
            value.clamp(0.0, 1.0)
        });
        let layout = Layout {
            is_from_edge: true,
            place: [x, y],
            size: Some([width, height]),
        };
        (width > 0.0 && height > 0.0).then_some((layout, false))
    }

    /// What is behind something and around it.
    fn write_box(&mut self, frame: &'n Node<'n>, out: &mut Xml) {
        let automatic = Automatic {
            line: Some((BLACK, HAIRLINE)),
            area: Some(WHITE),
        };
        let mut paint = Paint::of(&frame.children);
        paint.has_shadow = frame.u16(0) == 4;
        self.write_paint(&paint, automatic, out);
    }

    fn write_legend(&mut self, legend: &'n Node<'n>, out: &mut Xml) {
        let later = legend.first(kind::LAYOUT).filter(|_| self.is_later);
        let side = later.map_or_else(
            || legend.u8(16),
            |later| u8::try_from(later.u16(16) >> 1 & 0xF).unwrap_or(3),
        );
        out.start("c:legend");
        let place = match side {
            0 => "b",
            1 => "tr",
            2 => "t",
            3 => "r",
            4 => "l",
            _ => nearest_side(legend),
        };
        out.value("c:legendPos", place);
        self.write_exceptions(out);
        let layout = match later {
            Some(later) => later_layout(later, 18),
            None => own_layout(legend),
        };
        write_layout(layout.as_ref(), false, out);
        out.value("c:overlay", u8::from(self.stands_over(legend, 0xF)));
        if let Some(frame) = legend.first(kind::FRAME) {
            self.write_box(frame, out);
        } else if !self.is_later {
            out.start("c:spPr");
            paint::solid_white(out);
            paint::write_line(BLACK, 0, HAIRLINE, out);
            out.end();
        }
        self.write_legend_letters(legend, out);
        out.end();
    }

    fn write_legend_letters(&self, legend: &'n Node<'n>, out: &mut Xml) {
        let text = legend.first(kind::TEXT).map(Text);
        let stream = legend.first(kind::TEXT_STREAM);
        if let Some(text) = text.filter(|_| stream.is_none() || !self.is_later) {
            self.write_letters_of(text, out);
        } else {
            let font = self.font(self.usual_font.unwrap_or(0));
            self.write_letters(stream, &font, None, out);
        }
    }

    /// Writes which entries of the legend are not there, or have other letters.
    fn write_exceptions(&mut self, out: &mut Xml) {
        let chart = self.chart;
        // Trend lines stand behind the series.
        let trends = chart.series.iter().filter(|series| series.is_trend());
        let mut found = Vec::new();
        for (place, series) in chart.drawn().chain(trends).enumerate() {
            for exception in series.exceptions() {
                let point = exception.u16(0);
                let entry = if point == 0xFFFF {
                    place
                } else {
                    usize::from(point)
                };
                found.push((entry, exception));
            }
        }
        found.sort_by_key(|(entry, _)| *entry);
        found.dedup_by_key(|(entry, _)| *entry);
        for (entry, exception) in found {
            let is_deleted = exception.has(2, 0);
            let text = exception.first(kind::TEXT).map(Text);
            if !is_deleted && text.is_none() {
                continue;
            }
            out.start("c:legendEntry").value("c:idx", entry);
            if is_deleted {
                out.value("c:delete", 1);
            } else if let Some(text) = text {
                self.write_letters_of(text, out);
            }
            out.end();
        }
    }

    /// Writes the table with the values under the plot area.
    fn write_table(&mut self, table: &'n Node<'n>, out: &mut Xml) {
        out.start("c:dTable");
        for (name, bit) in [
            ("c:showHorzBorder", 0),
            ("c:showVertBorder", 1),
            ("c:showOutline", 2),
            ("c:showKeys", 3),
        ] {
            out.value(name, u8::from(table.has(0, bit)));
        }
        if let Some(legend) = table.first(kind::LEGEND) {
            if let Some(frame) = legend.first(kind::FRAME) {
                self.write_box(frame, out);
            }
            self.write_legend_letters(legend, out);
        }
        out.end();
    }

    /// Whether a text or a legend covers what is behind it, and leaves it no other place.
    fn stands_over(&self, node: &Node<'_>, element: u16) -> bool {
        let settings = settings(&node.children, element);
        self.is_later && settings.contains(&(0x2F, Setting::Bool(true)))
    }

    /// Writes the part with the shapes that stand in the chart.
    fn write_shapes(&mut self, stream: &Substream<'_>, size: Box) -> Option<String> {
        super::drawn::write_shapes_of_chart(stream, size, self.part, self.context)
    }
}

/// Gives series other numbers whose own ones are taken.
fn tell_apart(series: &mut [Series<'_>]) {
    let mut taken = BTreeSet::new();
    let drawn = series.iter_mut().filter(|series| series.parent.is_none());
    let mut doubled = Vec::new();
    for series in drawn {
        if !taken.insert(series.number) {
            doubled.push(series);
        }
    }
    for series in doubled {
        let free = (0..u16::MAX).find(|number| !taken.contains(number));
        series.number = free.unwrap_or(series.number);
        taken.insert(series.number);
    }
}

/// The side of the chart next to a legend that somebody has moved, which also says whether its
/// entries stand beside each other or below each other.
fn nearest_side(legend: &Node<'_>) -> &'static str {
    let is_before_middle = |place: usize| {
        let (start, size) = (legend.i32(place), legend.i32(place + 8));
        part_of_chart(start) + part_of_chart(size) / 2.0 < 0.5
    };
    match (legend.has(18, 4), is_before_middle(0), is_before_middle(4)) {
        (true, true, _) => "l",
        (true, false, _) => "r",
        (false, _, true) => "t",
        (false, _, false) => "b",
    }
}

/// Where a legend is that does not stand at its usual place.
fn own_layout(legend: &Node<'_>) -> Option<Layout> {
    if legend.has(18, 0) {
        return None;
    }
    let [x, y, width, height] = [0, 4, 8, 12].map(|place| {
        let value = part_of_chart(legend.i32(place));
        value.clamp(0.0, 1.0)
    });
    // How large it is follows from its texts, unless somebody has said it.
    let is_free = legend
        .first(kind::FRAME)
        .is_none_or(|frame| frame.has(2, 0));
    Some(Layout {
        is_from_edge: true,
        place: [x, y],
        size: (!is_free && width > 0.0 && height > 0.0).then_some([width, height]),
    })
}

/// Writes from where a chart with a depth is seen.
fn write_view(group: &Group<'_>, out: &mut Xml) {
    let Some(view) = group.view() else {
        return;
    };
    let is_pie = group.shape == Shape::Pie;
    out.start("c:view3D");
    out.value("c:rotX", view.i16(2).clamp(-90, 90));
    if is_pie || !view.has(12, 2) {
        out.value("c:hPercent", view.u16(6).clamp(5, 500));
    }
    out.value("c:rotY", view.u16(0).min(360));
    out.value("c:depthPercent", view.u16(8).clamp(20, 2_000));
    let has_perspective = is_pie || view.has(12, 0);
    out.value("c:rAngAx", u8::from(!has_perspective));
    if has_perspective {
        out.value("c:perspective", view.u16(4).min(240));
    }
    out.end();
}

#[cfg(test)]
mod tests {
    use super::super::stream::Biff;

    /// A record without others.
    pub(super) fn record(kind: u16, data: &[u8]) -> Biff<'static> {
        Biff::new(kind, data.to_vec())
    }
}
