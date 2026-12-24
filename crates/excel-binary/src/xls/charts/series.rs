//! The series of a chart, with their points, trend lines, and error bars.

use super::Writer;
use super::data::{CATEGORIES, SIZES, VALUES};
use super::groups::{Group, Shape};
use super::paint::{
    Automatic, BLACK, MEDIUM, NARROW, Paint, area_color, fill_of, line_color, stream_of,
    write_marker_look,
};
use super::text::{Source, sources, write_strings};
use super::tree::{Node, Setting, kind, settings};
use crate::xml::Xml;
use std::collections::BTreeMap;

/// The number of points that get a color each, at most.
const MAX_COLORED: u16 = 1_000;

/// A series, or what belongs to one: a trend line, or error bars.
#[derive(Debug)]
pub(super) struct Series<'n> {
    /// Its place among all of them, in the order that they are drawn in.
    pub index: usize,
    node: &'n Node<'n>,
    /// The number that it was made with, which chooses its colors.
    pub number: u16,
    /// The group of series that are drawn in one way.
    pub group: Option<u16>,
    /// The series that it belongs to.
    pub parent: Option<usize>,
    pub whole: Option<&'n Node<'n>>,
    pub points: BTreeMap<u16, &'n Node<'n>>,
}

impl<'n> Series<'n> {
    pub fn read(index: usize, node: &'n Node<'n>) -> Self {
        let formats = node.all(kind::DATA_FORMAT);
        let (whole, points) = formats.partition::<Vec<_>, _>(|format| format.u16(0) == 0xFFFF);
        let whole = whole.first().copied();
        Self {
            index,
            node,
            number: whole.map_or(0, |format| format.u16(4)),
            group: node.first(kind::SERIES_GROUP).map(|group| group.u16(0)),
            parent: node
                .first(kind::SERIES_PARENT)
                .and_then(|parent| usize::from(parent.u16(0)).checked_sub(1)),
            whole,
            points: points
                .into_iter()
                .map(|format| (format.u16(0), format))
                .collect(),
        }
    }

    fn source(&self, role: u8) -> Option<Source<'n>> {
        sources(&self.node.children).find(|source| source.role() == role)
    }

    pub fn values(&self) -> Option<Source<'n>> {
        self.source(1)
    }

    pub fn categories(&self) -> Option<Source<'n>> {
        self.source(2)
    }

    pub fn is_trend(&self) -> bool {
        self.node.first(kind::TREND_LINE).is_some()
    }

    /// The entries of the legend that are not like the others.
    pub fn exceptions(&self) -> impl Iterator<Item = &'n Node<'n>> {
        self.node.all(kind::LEGEND_EXCEPTION)
    }

    /// How many points it has.
    fn count(&self, role: u16) -> u16 {
        self.node.u16(match role {
            CATEGORIES => 4,
            SIZES => 10,
            _ => 6,
        })
    }

    /// How long its error bars are, one by one. Those that lie are where the horizontal values
    /// of other series are.
    fn lengths(&self, are_lying: bool) -> Option<(Source<'n>, u16)> {
        let has_some = |source: &Source<'n>| !source.is_automatic();
        let across = self
            .categories()
            .filter(|source| are_lying && has_some(source));
        let across = across.map(|source| (source, CATEGORIES));
        across.or_else(|| self.values().map(|source| (source, VALUES)))
    }
}

/// The records about the look of a series or a point, from those that count most on. What none
/// of them says is what Excel chooses.
#[derive(Debug, Clone, Copy)]
pub(super) struct Formats<'n>(pub [Option<&'n Node<'n>>; 3]);

impl<'n> Formats<'n> {
    pub fn find(&self, kind: u16) -> Option<&'n Node<'n>> {
        self.0
            .iter()
            .flatten()
            .find_map(|format| format.first(kind))
    }

    fn holder(&self, kinds: &[u16]) -> Option<&'n Node<'n>> {
        let mut formats = self.0.iter().flatten();
        formats
            .find(|format| kinds.iter().any(|kind| format.first(*kind).is_some()))
            .copied()
    }

    /// How far a piece of a pie stands away from its middle, in percent.
    fn explosion(&self) -> Option<u16> {
        self.find(kind::PIE_FORMAT).map(|format| format.u16(0))
    }

    fn paint(&self) -> Paint<'n> {
        let holder = self.holder(&[kind::LINE_FORMAT, kind::AREA_FORMAT]);
        Paint {
            line: self.find(kind::LINE_FORMAT),
            area: self.find(kind::AREA_FORMAT),
            fill: holder.and_then(|holder| fill_of(&holder.children)),
            stream: holder.and_then(|holder| stream_of(&holder.children, 0)),
            missing: [true, true],
            has_shadow: false,
        }
    }
}

/// The markers that Excel gives to the series one after the other.
const MARKERS: [&str; 9] = [
    "diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash",
];

impl<'n> Writer<'_, '_, 'n> {
    /// Writes a series into the element of its group.
    pub fn write_series(
        &mut self,
        series: &Series<'n>,
        group: &Group<'n>,
        is_alone: bool,
        out: &mut Xml,
    ) {
        let formats = Formats([None, series.whole, group.format()]);
        let shape = group.shape;
        out.start("c:ser").value("c:idx", series.number);
        out.value("c:order", self.chart.rank(series));
        self.write_name(series, out);
        let is_varied = group.is_varied && (is_alone || shape.is_round());
        let automatic = self.automatic(shape, series.number, None);
        self.write_look(&formats, automatic, out);
        if shape.has_markers() {
            self.write_marker(&formats, series.number, None, out);
        }
        if shape.has_negative_look() && !group.is_3d {
            let area = formats.find(kind::AREA_FORMAT);
            let inverts = area.is_some_and(|area| area.has(10, 1));
            out.value("c:invertIfNegative", u8::from(inverts));
        } else if shape.has_negative_look() {
            out.value("c:invertIfNegative", 0);
        }
        self.write_picture_use(&formats, shape, out);
        let share = formats.explosion().unwrap_or(0);
        if share > 0 && shape.is_round() {
            out.value("c:explosion", share);
        }
        self.write_points(series, group, is_varied, out);
        self.write_labels(series, group, out);
        if shape.has_trends() {
            self.write_trends(series, out);
            self.write_error_bars(series, shape, out);
        }
        let [across, along] = if shape.has_two_values() {
            ["c:xVal", "c:yVal"]
        } else {
            ["c:cat", "c:val"]
        };
        if let Some(source) = series.categories() {
            let count = series.count(CATEGORIES);
            self.write_data(across, &source, CATEGORIES, series.index, count, out);
        }
        if let Some(source) = series.values() {
            self.write_data(
                along,
                &source,
                VALUES,
                series.index,
                series.count(VALUES),
                out,
            );
        }
        if shape == Shape::Bubble {
            if let Some(source) = series.source(3) {
                let count = series.count(SIZES);
                self.write_data("c:bubbleSize", &source, SIZES, series.index, count, out);
            }
            let flags = formats.find(kind::SERIES_FORMAT);
            let is_3d = flags.is_some_and(|flags| flags.has(0, 1));
            out.value("c:bubble3D", u8::from(is_3d));
        }
        if shape.is_bar()
            && group.is_3d
            && let Some(form) = series
                .whole
                .and_then(|format| format.first(kind::BAR_SHAPE))
        {
            out.value("c:shape", bar_shape(form));
        }
        if matches!(shape, Shape::Line | Shape::Scatter) {
            let flags = formats.find(kind::SERIES_FORMAT);
            let is_smooth = flags.is_some_and(|flags| flags.has(0, 0));
            out.value("c:smooth", u8::from(is_smooth));
        }
        out.end();
    }

    fn write_name(&self, series: &Series<'_>, out: &mut Xml) {
        let Some(source) = series.source(0) else {
            return;
        };
        let text = source.text();
        if let Some(reference) = self.reference(&source) {
            out.start("c:tx").start("c:strRef");
            out.element("c:f", &reference);
            write_strings("c:strCache", &[text], out);
            out.end().end();
        } else if let Some(text) = text.filter(|text| !text.is_empty()) {
            out.start("c:tx").element("c:v", &text).end();
        }
    }

    fn write_look(&mut self, formats: &Formats<'n>, automatic: Automatic, out: &mut Xml) {
        let mut paint = formats.paint();
        if automatic.area.is_none() {
            // A line, whose area is nothing at all.
            (paint.area, paint.missing[1]) = (None, false);
        }
        if self.is_later {
            // The style of the chart says how it looks.
            paint.missing = [false, false];
        }
        self.write_paint(&paint, automatic, out);
    }

    /// What Excel chooses for a series, or for a point that has a color of its own.
    fn automatic(&self, shape: Shape, number: u16, point: Option<u16>) -> Automatic {
        let index = point.unwrap_or(number);
        if shape.has_markers() {
            return Automatic {
                line: Some((line_color(index, self.palette()), NARROW)),
                area: None,
            };
        }
        Automatic {
            line: Some((BLACK, NARROW)),
            area: Some(area_color(index, self.palette())),
        }
    }

    fn write_marker(
        &mut self,
        formats: &Formats<'n>,
        number: u16,
        point: Option<u16>,
        out: &mut Xml,
    ) {
        let index = point.unwrap_or(number);
        let holder = formats.holder(&[kind::MARKER_FORMAT]);
        let marker = holder.and_then(|holder| holder.first(kind::MARKER_FORMAT));
        let nodes = holder.map_or(&[][..], |holder| &holder.children);
        let is_automatic = marker.is_none_or(|marker| marker.has(10, 0));
        let mut inside = Xml::piece();
        let stream = stream_of(nodes, 1);
        if is_automatic {
            if self.is_later {
                let settings = settings(nodes, 0x13);
                if let Some(symbol) = later_symbol(&settings) {
                    inside.value("c:symbol", symbol);
                }
                if let Some(xml) = self.streamed(stream, "c:spPr", None) {
                    inside.insert(xml);
                }
            } else {
                inside.value("c:symbol", MARKERS[usize::from(index) % MARKERS.len()]);
                let line = formats.find(kind::LINE_FORMAT);
                let weight = line
                    .filter(|line| !line.has(8, 0))
                    .map_or(0, |line| line.i16(6));
                inside.value("c:size", 5 + 2 * weight.clamp(-1, 2));
                let color = line_color(index, self.palette());
                write_marker_look([Some(color), Some(color)], &mut inside);
            }
        } else if let Some(marker) = marker {
            let symbol = match marker.u16(8) {
                0 => "none",
                1 => "square",
                2 => "diamond",
                3 => "triangle",
                4 => "x",
                5 => "star",
                6 => "dot",
                7 => "dash",
                8 => "circle",
                _ => "plus",
            };
            inside.value("c:symbol", symbol);
            inside.value("c:size", (marker.u32(16) / 20).clamp(2, 72));
            if let Some(xml) = self.streamed(stream, "c:spPr", None) {
                inside.insert(xml);
            } else if symbol != "none" {
                let border = (!marker.has(10, 5)).then(|| marker.color(0));
                let fill = (!marker.has(10, 4)).then(|| marker.color(4));
                write_marker_look([border, fill], &mut inside);
            }
        }
        if !inside.is_empty() {
            out.start("c:marker").insert(inside).end();
        }
    }

    /// Says how a picture fills the bars.
    fn write_picture_use(&self, formats: &Formats<'_>, shape: Shape, out: &mut Xml) {
        let is_used = shape.is_bar() && self.has_picture(&formats.paint());
        let Some(format) = formats.find(kind::PICTURE_FORMAT).filter(|_| is_used) else {
            return;
        };
        let (name, unit) = match format.u16(0) {
            2 => ("stack", None),
            3 => ("stackScale", format.f64(6).filter(|unit| *unit > 0.0)),
            _ => ("stretch", None),
        };
        out.start("c:pictureOptions").value("c:pictureFormat", name);
        if let Some(unit) = unit {
            out.value("c:pictureStackUnit", unit);
        }
        out.end();
    }

    fn write_points(
        &mut self,
        series: &Series<'n>,
        group: &Group<'n>,
        is_varied: bool,
        out: &mut Xml,
    ) {
        let shape = group.shape;
        if shape == Shape::Surface {
            return;
        }
        let mut points = series
            .points
            .iter()
            .map(|(point, format)| (*point, Some(*format)))
            .collect::<BTreeMap<_, _>>();
        if is_varied && !self.is_later {
            // The style of a new chart has other colors.
            for point in 0..series.count(VALUES).min(MAX_COLORED) {
                points.entry(point).or_default();
            }
        }
        for (point, format) in points {
            let formats = Formats([format, series.whole, group.format()]);
            let own = Formats([format, None, None]);
            let index = Some(point).filter(|_| is_varied);
            let mut inside = Xml::piece();
            if shape.has_markers() && (index.is_some() || own.find(kind::MARKER_FORMAT).is_some()) {
                self.write_marker(&formats, series.number, index, &mut inside);
            }
            let has_marker = !inside.is_empty();
            let usual = Formats([None, series.whole, group.format()]);
            let usual = usual.explosion().unwrap_or(0);
            let share = own
                .explosion()
                .filter(|_| shape.is_round())
                .unwrap_or(usual);
            if share > 0 && shape.is_round() || share != usual {
                inside.value("c:explosion", share);
            }
            let has_explosion = share != usual;
            let mut look = Xml::piece();
            let has_look = own
                .holder(&[kind::LINE_FORMAT, kind::AREA_FORMAT])
                .is_some();
            if has_look || index.is_some() && !shape.has_markers() {
                let automatic = self.automatic(shape, series.number, index);
                self.write_look(&formats, automatic, &mut look);
                self.write_picture_use(&own, shape, &mut look);
            }
            if !has_marker && !has_explosion && look.is_empty() {
                continue;
            }
            inside.insert(look);
            out.start("c:dPt").value("c:idx", point);
            if shape == Shape::Bubble {
                out.value("c:bubble3D", 0);
            }
            out.insert(inside).end();
        }
    }

    fn write_trends(&mut self, series: &Series<'n>, out: &mut Xml) {
        for trend in self.chart.belonging_to(series) {
            let Some(line) = trend.node.first(kind::TREND_LINE) else {
                continue;
            };
            out.start("c:trendline");
            let name = trend.source(0).and_then(|source| source.text());
            if let Some(name) = name.filter(|name| !name.is_empty()) {
                out.element("c:name", &name);
            }
            let automatic = Automatic {
                line: Some((BLACK, MEDIUM)),
                area: None,
            };
            let formats = Formats([None, trend.whole, None]);
            self.write_look(&formats, automatic, out);
            let order = line.u8(1);
            let name = match line.u8(0) {
                0 if order <= 1 => "linear",
                0 => "poly",
                1 => "exp",
                2 => "log",
                3 => "power",
                _ => "movingAvg",
            };
            out.value("c:trendlineType", name);
            match name {
                "poly" => {
                    out.value("c:order", order.min(6));
                }
                "movingAvg" => {
                    out.value("c:period", order.max(2));
                }
                _ => {}
            }
            for (name, place) in [("c:forward", 12), ("c:backward", 20)] {
                if let Some(value) = line.f64(place).filter(|value| *value > 0.0) {
                    out.value(name, value);
                }
            }
            if let Some(value) = line
                .f64(2)
                .filter(|_| matches!(name, "linear" | "poly" | "exp"))
            {
                out.value("c:intercept", value);
            }
            out.value("c:dispRSqr", u8::from(line.u8(11) != 0));
            out.value("c:dispEq", u8::from(line.u8(10) != 0));
            self.write_trend_label(trend.index, out);
            out.end();
        }
    }

    fn write_error_bars(&mut self, series: &Series<'n>, shape: Shape, out: &mut Xml) {
        let mut sides: [Option<(&Series<'n>, &Node<'n>)>; 4] = [None; 4];
        for bars in self.chart.belonging_to(series) {
            if let Some(bar) = bars.node.first(kind::ERROR_BAR) {
                let side = usize::from(bar.u8(0)).wrapping_sub(1);
                if let Some(side) = sides.get_mut(side) {
                    *side = Some((bars, bar));
                }
            }
        }
        for (direction, pair) in [("x", [sides[0], sides[1]]), ("y", [sides[2], sides[3]])] {
            let Some((bars, bar)) = pair[0].or(pair[1]) else {
                continue;
            };
            out.start("c:errBars");
            if shape.has_two_values() {
                out.value("c:errDir", direction);
            }
            let sides = match pair {
                [Some(_), Some(_)] => "both",
                [Some(_), None] => "plus",
                _ => "minus",
            };
            out.value("c:errBarType", sides);
            let kind = match bar.u8(1) {
                1 => "percentage",
                2 => "fixedVal",
                3 => "stdDev",
                4 => "cust",
                _ => "stdErr",
            };
            out.value("c:errValType", kind);
            out.value("c:noEndCap", u8::from(bar.u8(2) == 0));
            if kind == "cust" {
                for (name, side) in ["c:plus", "c:minus"].into_iter().zip(pair) {
                    if let Some((bars, _)) = side
                        && let Some((source, role)) = bars.lengths(direction == "x")
                    {
                        self.write_data(name, &source, role, bars.index, bars.count(role), out);
                    }
                }
            } else if kind != "stdErr" {
                out.value("c:val", bar.f64(4).unwrap_or(0.0));
            }
            let automatic = Automatic {
                line: Some((BLACK, NARROW)),
                area: None,
            };
            let formats = Formats([None, bars.whole, None]);
            self.write_look(&formats, automatic, out);
            out.end();
        }
    }
}

/// The form of a bar with a depth.
pub(super) fn bar_shape(form: &Node<'_>) -> &'static str {
    match (form.u8(0), form.u8(1)) {
        (0, 0) => "box",
        (0, 1) => "pyramid",
        (0, _) => "pyramidToMax",
        (_, 0) => "cylinder",
        (_, 1) => "cone",
        _ => "coneToMax",
    }
}

/// The marker that a later version says.
fn later_symbol(settings: &[(u16, Setting)]) -> Option<&'static str> {
    let symbol = settings.iter().find_map(|(tag, setting)| match setting {
        Setting::Token(token) if *tag == 0x22 => Some(*token),
        _ => None,
    });
    Some(match symbol? {
        0x23 => "none",
        0x24 => "diamond",
        0x25 => "square",
        0x26 => "triangle",
        0x27 => "x",
        0x28 => "star",
        0x29 => "dot",
        0x2A => "dash",
        0x2B => "circle",
        0x2C => "plus",
        _ => return None,
    })
}
