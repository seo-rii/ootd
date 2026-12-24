//! The axes of a chart.

use super::Writer;
use super::groups::{Group, Shape};
use super::paint::{Automatic, BLACK, HAIRLINE, Paint, WHITE, fill_of, stream_of};
use super::text::{Text, write_layout};
use super::tree::{Node, Setting, first, kind, settings};
use crate::xml::Xml;

/// What axes there are, by the number that the old format gives them.
const CATEGORY: usize = 0;
const VALUE: usize = 1;
const SERIES: usize = 2;

/// The number of the format `0%`.
const PERCENT: u16 = 9;

/// The groups that share their axes, which are the first ones of the chart or the second ones.
#[derive(Debug)]
pub(super) struct Frame<'n> {
    pub node: &'n Node<'n>,
    pub is_second: bool,
    pub groups: Vec<Group<'n>>,
}

impl<'n> Frame<'n> {
    pub fn read(node: &'n Node<'n>) -> Self {
        let groups = node.all(kind::CHART_FORMAT);
        Self {
            node,
            is_second: node.u16(0) == 1,
            groups: groups.filter_map(Group::read).collect(),
        }
    }

    fn axis(&self, number: usize) -> Option<&'n Node<'n>> {
        let mut axes = self.node.all(kind::AXIS);
        axes.find(|axis| usize::from(axis.u16(0)) == number)
    }

    fn title(&self, number: usize) -> Option<Text<'n>> {
        let link = [3, 2, 7][number];
        let mut texts = self.node.all(kind::TEXT).map(Text);
        texts.find(|text| text.link().is_some_and(|to| to[0] == link))
    }

    /// The numbers that the axes have in the new format, for the groups that have any.
    pub fn axes_of(&self, group: &Group<'_>) -> Vec<u32> {
        if group.shape.is_round() {
            return Vec::new();
        }
        let count = if self.has_third() { 3 } else { 2 };
        (0..count).map(|number| self.id(number)).collect()
    }

    fn id(&self, number: usize) -> u32 {
        let first = if self.is_second { 201 } else { 101 };
        first + u32::try_from(number).unwrap_or(0)
    }

    fn has_third(&self) -> bool {
        self.groups.iter().any(Group::has_depth)
    }

    fn has_axes(&self) -> bool {
        self.groups.iter().any(|group| !group.shape.is_round())
    }

    /// Whether the first axis has values, too.
    fn has_two_values(&self) -> bool {
        self.axis(CATEGORY).map_or_else(
            || self.groups.iter().all(|group| group.shape.has_two_values()),
            |axis| axis.first(kind::VALUE_RANGE).is_some(),
        )
    }

    fn is_lying(&self) -> bool {
        let mut groups = self.groups.iter();
        groups.any(|group| group.shape == Shape::Bar { is_lying: true })
    }

    /// The walls or the floor of a chart with a depth.
    fn wall(&self, number: usize) -> Option<Paint<'n>> {
        let lines = lines(self.axis(number)?, 3)?;
        let mut paint = Paint::of(lines);
        paint.stream = stream_of(lines, 3);
        paint.fill = fill_of(lines);
        Some(paint)
    }
}

/// Whether an axis is there only because the groups need one.
///
/// Its line is not drawn then. Axes without a line that show their labels are not such ones.
fn is_hidden(frame: &Frame<'_>, axis: &Node<'_>) -> bool {
    let line = lines(axis, 0).and_then(|nodes| first(nodes, kind::LINE_FORMAT));
    let is_drawn = line.is_none_or(|line| line.u16(4) != 5 || line.has(8, 2));
    let is_second = frame.is_second && axis.u16(0) == 0;
    !is_drawn && (is_second || axis.first(kind::TICK).is_none())
}

/// The records from the one on that announces a line of an axis.
fn lines<'n>(axis: &'n Node<'n>, number: u16) -> Option<&'n [Node<'n>]> {
    let mut nodes = axis.children.iter();
    let place = nodes.position(|node| node.kind == kind::AXIS_LINE && node.u16(0) == number)?;
    Some(&axis.children[place + 1..])
}

fn days_before(year: i64, month: i64) -> i64 {
    const DAYS: [i64; 12] = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
    let is_leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
    let past = year - 1;
    let in_year = DAYS[usize::try_from(month % 12).unwrap_or(0)] + i64::from(is_leap && month > 1);
    past * 365 + past / 4 - past / 100 + past / 400 + in_year
}

/// The serial number of a date that the old format counts in days, months, or years.
fn serial(value: u16, unit: u16, is_1904: bool) -> i64 {
    let value = i64::from(value);
    let months = match unit {
        1 => value,
        2 => value * 12,
        _ => return value,
    };
    let (first_year, first) = if is_1904 { (1904, 0) } else { (1900, 1) };
    let (year, month) = (first_year + months / 12, months % 12);
    let days = days_before(year, month) - days_before(first_year, 0) + first;
    // Excel believes that there was a 29th of February in 1900.
    days + i64::from(!is_1904 && days > 59)
}

fn unit(number: u16) -> &'static str {
    match number {
        1 => "months",
        2 => "years",
        _ => "days",
    }
}

/// Where an axis crosses the other one.
enum Crossing {
    Automatic,
    Last,
    At(f64),
}

/// Reads where the axis is crossed that some records are about.
fn crossing(axis: Option<&Node<'_>>, is_1904: bool, is_later: bool) -> Crossing {
    let Some(axis) = axis else {
        return Crossing::Automatic;
    };
    if let Some(range) = axis.first(kind::VALUE_RANGE) {
        if range.has(40, 7) {
            return Crossing::Last;
        }
        let value = range.f64(32).filter(|_| !range.has(40, 4));
        return value.map_or(Crossing::Automatic, |value| {
            Crossing::At(if range.has(40, 5) {
                10_f64.powf(value)
            } else {
                value
            })
        });
    }
    let Some(range) = axis.first(kind::CATEGORY_RANGE) else {
        return Crossing::Automatic;
    };
    if range.has(6, 1) {
        return Crossing::Last;
    }
    let dates = axis
        .first(kind::DATE_RANGE)
        .filter(|dates| dates.has(16, 4));
    if let Some(dates) = dates {
        if dates.has(16, 6) {
            return Crossing::Automatic;
        }
        let unit = if is_later { 0 } else { dates.u16(12) };
        let value = serial(dates.u16(14), unit, is_1904);
        return Crossing::At(f64::from(i32::try_from(value).unwrap_or(0)));
    }
    match range.i16(0) {
        ..=1 => Crossing::Automatic,
        value => Crossing::At(value.into()),
    }
}

impl<'n> Writer<'_, '_, 'n> {
    /// Writes the axes that some groups share.
    pub fn write_axes(&mut self, frame: &Frame<'n>, out: &mut Xml) {
        if !frame.has_axes() {
            return;
        }
        let has_two_values = frame.has_two_values();
        let is_lying = frame.is_lying();
        let across = if frame.is_second { "t" } else { "b" };
        let along = if frame.is_second { "r" } else { "l" };
        let places = if is_lying {
            [along, across]
        } else {
            ["b", along]
        };
        let dates = frame
            .axis(CATEGORY)
            .and_then(|axis| axis.first(kind::DATE_RANGE));
        let dates = dates.filter(|dates| dates.has(16, 4) && !has_two_values);
        let name = match (has_two_values, dates) {
            (true, _) => "c:valAx",
            (false, Some(_)) => "c:dateAx",
            (false, None) => "c:catAx",
        };
        out.start(name);
        self.write_axis(frame, CATEGORY, VALUE, places[0], out);
        if has_two_values {
            self.write_end_of_values(frame, CATEGORY, out);
        } else if let Some(dates) = dates {
            self.write_end_of_dates(frame, dates, out);
        } else {
            self.write_end_of_categories(frame, out);
        }
        out.end();
        out.start("c:valAx");
        self.write_axis(frame, VALUE, CATEGORY, places[1], out);
        self.write_end_of_values(frame, VALUE, out);
        out.end();
        if frame.has_third() {
            out.start("c:serAx");
            self.write_axis(frame, SERIES, CATEGORY, "b", out);
            let range = frame
                .axis(SERIES)
                .and_then(|axis| axis.first(kind::CATEGORY_RANGE));
            write_intervals(range, true, out);
            out.end();
        }
    }

    /// Writes what all kinds of axes have.
    fn write_axis(
        &mut self,
        frame: &Frame<'n>,
        number: usize,
        crossed: usize,
        place: &str,
        out: &mut Xml,
    ) {
        let axis = frame.axis(number);
        out.value("c:axId", frame.id(number));
        self.write_scaling(axis, out);
        out.value(
            "c:delete",
            u8::from(axis.is_none_or(|axis| is_hidden(frame, axis))),
        );
        out.value("c:axPos", place);
        if let Some(axis) = axis {
            for (name, line) in [("c:majorGridlines", 1), ("c:minorGridlines", 2)] {
                if let Some(nodes) = lines(axis, line) {
                    out.start(name);
                    self.write_axis_line(nodes, line, out);
                    out.end();
                }
            }
        }
        if let Some(title) = frame.title(number).filter(|title| !title.is_deleted()) {
            self.write_title(title, out);
        }
        let format = axis.and_then(|axis| axis.first(kind::NUMBER_FORMAT));
        match format {
            Some(format) => self.write_format(format.u16(0), false, out),
            None if number == VALUE && frame.groups.iter().any(Group::has_shares) => {
                self.write_format(PERCENT, true, out);
            }
            None => self.write_format(self.format_of_cells(frame, number), true, out),
        }
        let tick = axis.and_then(|axis| axis.first(kind::TICK));
        let marks = |kind: u8| match kind {
            0 => "none",
            1 => "in",
            2 => "out",
            _ => "cross",
        };
        out.value("c:majorTickMark", marks(tick.map_or(2, |tick| tick.u8(0))));
        out.value("c:minorTickMark", marks(tick.map_or(0, |tick| tick.u8(1))));
        let has_names = number != CATEGORY
            || frame.groups.iter().all(|group| {
                let is_net = matches!(group.shape, Shape::Radar | Shape::FilledRadar);
                !is_net || group.kind.has(0, 0)
            });
        let labels = match tick.map_or(3, |tick| tick.u8(2)) {
            _ if !has_names => "none",
            0 => "none",
            1 => "low",
            2 => "high",
            _ => "nextTo",
        };
        out.value("c:tickLblPos", labels);
        if let Some(axis) = axis {
            self.write_axis_line(lines(axis, 0).unwrap_or_default(), 0, out);
            if labels != "none" {
                self.write_axis_letters(axis, tick, out);
            }
        }
        out.value("c:crossAx", frame.id(crossed));
        // The other axis knows where this one crosses it.
        let other = frame.axis(crossed);
        let is_1904 = self.context.globals.is_1904();
        let crossing = match number {
            SERIES => Crossing::Automatic,
            _ => crossing(other, is_1904, self.is_later),
        };
        match crossing {
            Crossing::Automatic => out.value("c:crosses", "autoZero"),
            Crossing::Last => out.value("c:crosses", "max"),
            Crossing::At(value) => out.value("c:crossesAt", value),
        };
    }

    /// The number format of the cells that an axis is about.
    fn format_of_cells(&self, frame: &Frame<'n>, number: usize) -> u16 {
        let groups = frame.groups.iter();
        let mut groups = groups.flat_map(|group| self.chart.series_of(group));
        let series = groups.next();
        let source = series.and_then(|series| match number {
            CATEGORY => series.categories(),
            VALUE => series.values(),
            _ => None,
        });
        source.map_or(0, |source| source.format())
    }

    fn write_axis_line(&mut self, nodes: &'n [Node<'n>], context: u16, out: &mut Xml) {
        let end = nodes.iter().position(|node| node.kind == kind::AXIS_LINE);
        let own = &nodes[..end.unwrap_or(nodes.len())];
        let paint = Paint {
            line: own.iter().find(|node| node.kind == kind::LINE_FORMAT),
            stream: stream_of(nodes, context),
            missing: [!self.is_later, false],
            ..Paint::default()
        };
        let automatic = Automatic {
            line: Some((BLACK, HAIRLINE)),
            area: None,
        };
        self.write_paint(&paint, automatic, out);
    }

    fn write_axis_letters(
        &mut self,
        axis: &'n Node<'n>,
        tick: Option<&'n Node<'n>>,
        out: &mut Xml,
    ) {
        let mut font = self.font_of(&axis.children);
        let color = tick
            .filter(|tick| !tick.has(24, 0))
            .map(|tick| tick.color(4));
        font.color = color.unwrap_or(BLACK);
        let rotation = tick
            .filter(|tick| !tick.has(24, 5))
            .map(|tick| tick.u16(28));
        self.write_letters(axis.first(kind::TEXT_STREAM), &font, rotation, out);
    }

    fn write_scaling(&self, axis: Option<&Node<'_>>, out: &mut Xml) {
        out.start("c:scaling");
        let range = axis.and_then(|axis| axis.first(kind::VALUE_RANGE));
        let categories = axis.and_then(|axis| axis.first(kind::CATEGORY_RANGE));
        let is_log = range.is_some_and(|range| range.has(40, 5));
        if is_log {
            let settings = axis
                .map(|axis| settings(&axis.children, 1))
                .unwrap_or_default();
            let base = settings.iter().find_map(|(tag, setting)| match setting {
                Setting::Number(base) if *tag == 0 => Some(*base),
                _ => None,
            });
            let base = base.filter(|base| self.is_later && (2.0..=1000.0).contains(base));
            out.value("c:logBase", base.unwrap_or(10.0));
        }
        let is_reversed = range.map_or_else(
            || categories.is_some_and(|range| range.has(6, 2)),
            |range| range.has(40, 6),
        );
        let direction = if is_reversed { "maxMin" } else { "minMax" };
        out.value("c:orientation", direction);
        if let Some(range) = range {
            for (name, place, bit) in [("c:max", 8, 1), ("c:min", 0, 0)] {
                if let Some(value) = value_of(range, place, bit) {
                    out.value(name, value);
                }
            }
        }
        let dates = axis.and_then(|axis| axis.first(kind::DATE_RANGE));
        if let Some(dates) = dates.filter(|dates| range.is_none() && dates.has(16, 4)) {
            let unit = if self.is_later { 0 } else { dates.u16(12) };
            for (name, place, bit) in [("c:max", 2, 1), ("c:min", 0, 0)] {
                if !dates.has(16, bit) {
                    let is_1904 = self.context.globals.is_1904();
                    out.value(name, serial(dates.u16(place), unit, is_1904));
                }
            }
        }
        out.end();
    }

    fn write_end_of_values(&mut self, frame: &Frame<'n>, number: usize, out: &mut Xml) {
        let other = frame.axis(if number == VALUE { CATEGORY } else { VALUE });
        let categories = other.and_then(|axis| axis.first(kind::CATEGORY_RANGE));
        let has_two_values = frame.has_two_values();
        let is_between = categories.map_or(!has_two_values, |range| range.has(6, 0));
        let place = if is_between { "between" } else { "midCat" };
        out.value("c:crossBetween", place);
        let Some(axis) = frame.axis(number) else {
            return;
        };
        if let Some(range) = axis.first(kind::VALUE_RANGE) {
            for (name, place, bit) in [("c:majorUnit", 16, 2), ("c:minorUnit", 24, 3)] {
                if let Some(value) = value_of(range, place, bit).filter(|value| *value > 0.0) {
                    out.value(name, value);
                }
            }
        }
        if let Some(units) = axis.first(kind::DISPLAY_UNITS) {
            self.write_units(axis, units, out);
        }
    }

    fn write_units(&mut self, axis: &'n Node<'n>, units: &Node<'_>, out: &mut Xml) {
        const UNITS: [&str; 9] = [
            "hundreds",
            "thousands",
            "tenThousands",
            "hundredThousands",
            "millions",
            "tenMillions",
            "hundredMillions",
            "billions",
            "trillions",
        ];
        let number = units.i16(4);
        let name = usize::try_from(number)
            .ok()
            .and_then(|number| number.checked_sub(1));
        let name = name.and_then(|index| UNITS.get(index));
        let own = units.f64(6).filter(|unit| number == -1 && *unit > 0.0);
        if name.is_none() && own.is_none() {
            return;
        }
        out.start("c:dispUnits");
        if let Some(name) = name {
            out.value("c:builtInUnit", name);
        } else if let Some(own) = own {
            out.value("c:custUnit", own);
        }
        let mut texts = axis.all(kind::TEXT).map(Text);
        let text = texts.find(|text| text.link().is_some_and(|link| link[0] == 12));
        if units.has(14, 1) {
            out.start("c:dispUnitsLbl");
            if let Some(text) = text {
                write_layout(text.layout().as_ref(), false, out);
                let is_rich = self.write_content(text, out);
                self.write_frame(text, out);
                if !is_rich {
                    self.write_letters_of(text, out);
                }
            }
            out.end();
        }
        out.end();
    }

    fn write_end_of_categories(&self, frame: &Frame<'n>, out: &mut Xml) {
        out.value("c:auto", 1);
        let axis = frame.axis(CATEGORY);
        let labels = axis.and_then(|axis| axis.first(kind::CATEGORY_LABELS));
        let place = match labels.map_or(2, |labels| labels.u16(6)) {
            1 => "l",
            3 => "r",
            _ => "ctr",
        };
        out.value("c:lblAlgn", place);
        let offset = labels.map_or(100, |labels| labels.u16(4).min(1_000));
        out.value("c:lblOffset", offset);
        let range = axis.and_then(|axis| axis.first(kind::CATEGORY_RANGE));
        let is_free = labels.is_some_and(|labels| labels.has(8, 0));
        write_intervals(range, !is_free, out);
        let settings = axis
            .map(|axis| settings(&axis.children, 4))
            .unwrap_or_default();
        let is_flat = settings.contains(&(0x2E, Setting::Bool(true)));
        out.value("c:noMultiLvlLbl", u8::from(is_flat && self.is_later));
    }

    fn write_end_of_dates(&self, frame: &Frame<'n>, dates: &Node<'_>, out: &mut Xml) {
        out.value("c:auto", u8::from(dates.has(16, 7)));
        let axis = frame.axis(CATEGORY);
        let labels = axis.and_then(|axis| axis.first(kind::CATEGORY_LABELS));
        let offset = labels.map_or(100, |labels| labels.u16(4).min(1_000));
        out.value("c:lblOffset", offset);
        if !dates.has(16, 5) {
            out.value("c:baseTimeUnit", unit(dates.u16(12)));
        }
        for ([name, unit_name], place, bit) in [
            (["c:majorUnit", "c:majorTimeUnit"], 4, 2),
            (["c:minorUnit", "c:minorTimeUnit"], 8, 3),
        ] {
            if !dates.has(16, bit) && dates.u16(place) > 0 {
                out.value(name, dates.u16(place));
                out.value(unit_name, unit(dates.u16(place + 2)));
            }
        }
    }

    /// Writes the floor and the walls of a chart with a depth.
    pub fn write_walls(&mut self, frame: &Frame<'n>, out: &mut Xml) {
        // Automatic floors are grey in the old format.
        let grey = [0xC0; 3];
        let walls = [
            ("c:floor", VALUE, grey),
            ("c:sideWall", CATEGORY, WHITE),
            ("c:backWall", CATEGORY, WHITE),
        ];
        for (name, axis, color) in walls {
            if let Some(paint) = frame.wall(axis) {
                out.start(name).value("c:thickness", 0);
                let automatic = Automatic {
                    line: Some((BLACK, HAIRLINE)),
                    area: Some(color),
                };
                self.write_paint(&paint, automatic, out);
                out.end();
            }
        }
    }
}

/// A value of an axis, unless Excel chooses it. The old format has the exponents of the values if
/// the axis is logarithmic.
fn value_of(range: &Node<'_>, place: usize, bit: u32) -> Option<f64> {
    let value = range.f64(place).filter(|_| !range.has(40, bit))?;
    Some(if range.has(40, 5) {
        10_f64.powf(value)
    } else {
        value
    })
}

/// Writes how many categories stand between two labels, and between two marks.
fn write_intervals(range: Option<&Node<'_>>, has_labels: bool, out: &mut Xml) {
    let Some(range) = range else {
        return;
    };
    for (name, place) in [("c:tickLblSkip", 2), ("c:tickMarkSkip", 4)] {
        let count = range.i16(place);
        if count > 1 && (has_labels || place == 4) {
            out.value(name, count);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_are_counted_in_their_unit() {
        assert_eq!(serial(39_000, 0, false), 39_000);
        assert_eq!(serial(0, 1, false), 1);
        assert_eq!(serial(1, 1, false), 32);
        // The first of March, after a day that never was.
        assert_eq!(serial(2, 1, false), 61);
        assert_eq!(serial(100, 2, false), 36_526);
        assert_eq!(serial(12 * 100 + 2, 1, false), 36_586);
        assert_eq!(serial(96, 2, true), 35_064);
    }
}
