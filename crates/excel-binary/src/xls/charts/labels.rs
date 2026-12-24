//! The labels of the points of a chart.

use super::Writer;
use super::groups::{Group, Shape};
use super::series::{Formats, Series};
use super::text::{Text, write_layout};
use super::tree::{Node, kind};
use crate::xml::Xml;
use std::collections::BTreeMap;

/// What a label says.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
struct Content {
    key: bool,
    value: bool,
    category: bool,
    series: bool,
    percent: bool,
    size: bool,
    separator: Option<String>,
}

impl Content {
    fn of_text(text: Text<'_>, shape: Shape) -> Self {
        let mut content = Self {
            key: text.has(1),
            value: text.has(2),
            category: text.has(11) || text.has(14),
            series: false,
            percent: text.has(11) || text.has(12),
            size: text.has(13),
            separator: None,
        };
        content.follow(shape);
        // Later versions can say more.
        if let Some(later) = text.0.first(kind::LABEL_CONTENT) {
            let [series, category, value, percent, size] =
                [0, 1, 2, 3, 4].map(|bit| later.has(12, bit));
            let mut values = later.pieces();
            let count = values.skip(14).and_then(|()| values.u16()).unwrap_or(0);
            let separator = values.text_of(count.into()).ok();
            content = Self {
                key: content.key,
                value,
                category,
                series,
                percent,
                size,
                separator: separator.filter(|separator| !separator.is_empty()),
            };
        }
        content
    }

    fn of_flags(flags: &Node<'_>, shape: Shape) -> Self {
        let has = |bit: u32| flags.has(0, bit);
        let mut content = Self {
            key: false,
            value: has(0),
            category: has(2) || has(4),
            series: has(6),
            percent: has(1) || has(2),
            size: has(5),
            separator: None,
        };
        content.follow(shape);
        content
    }

    /// The label of an area has the name of the series where others have a category.
    fn follow(&mut self, shape: Shape) {
        if matches!(shape, Shape::Area | Shape::FilledRadar) && self.category {
            (self.category, self.series) = (false, true);
        }
    }

    fn is_empty(&self) -> bool {
        !(self.value || self.category || self.series || self.percent || self.size)
    }

    fn write(&self, out: &mut Xml) {
        for (name, value) in [
            ("c:showLegendKey", self.key),
            ("c:showVal", self.value),
            ("c:showCatName", self.category),
            ("c:showSerName", self.series),
            ("c:showPercent", self.percent),
            ("c:showBubbleSize", self.size),
        ] {
            out.value(name, u8::from(value));
        }
        if let Some(separator) = &self.separator {
            out.start("c:separator").text(separator).end();
        }
    }
}

/// Where a label stands, if the chart is one that has labels there. Excel does not open charts
/// with labels at other places.
fn placement(text: Text<'_>, group: &Group<'_>) -> Option<&'static str> {
    let place = match text.placement() {
        1 => "outEnd",
        2 => "inEnd",
        3 => "ctr",
        4 => "inBase",
        5 => "t",
        6 => "b",
        7 => "l",
        8 => "r",
        9 => "bestFit",
        _ => return None,
    };
    let places: &[&str] = match group.shape {
        _ if group.is_3d && !group.shape.is_round() => &[],
        Shape::Bar { .. } if group.is_stacked() => &["ctr", "inBase", "inEnd"],
        Shape::Bar { .. } => &["ctr", "inBase", "inEnd", "outEnd"],
        Shape::Line | Shape::Scatter | Shape::Bubble => &["t", "b", "l", "r", "ctr"],
        Shape::Pie | Shape::PieOfPie => &["bestFit", "ctr", "inEnd", "outEnd"],
        _ => &[],
    };
    places.contains(&place).then_some(place)
}

impl<'n> Writer<'_, '_, 'n> {
    /// Writes the labels of a series, if it has any.
    pub fn write_labels(&mut self, series: &Series<'n>, group: &Group<'n>, out: &mut Xml) {
        let chart = self.chart;
        let shape = group.shape;
        if shape == Shape::Surface {
            return;
        }
        let mut whole = None;
        let mut points = BTreeMap::new();
        for text in chart.labels_of(series.index) {
            match text.link() {
                Some([_, _, 0xFFFF]) => whole = Some(text),
                Some([_, _, point]) => {
                    points.insert(point, text);
                }
                None => {}
            }
        }
        let formats = Formats([None, series.whole, group.format()]);
        let flags = formats.find(kind::ATTACHED_LABEL);
        let usual = match (whole, flags) {
            (Some(text), _) if text.is_deleted() => Content::default(),
            (Some(text), _) => Content::of_text(text, shape),
            (None, Some(flags)) => Content::of_flags(flags, shape),
            (None, None) => Content::default(),
        };
        let mut inside = Xml::piece();
        let own_flags = series.points.iter().filter_map(|(point, format)| {
            let flags = format.first(kind::ATTACHED_LABEL)?;
            Some((*point, Content::of_flags(flags, shape)))
        });
        let own_flags = own_flags.collect::<BTreeMap<_, _>>();
        let numbers = points.keys().chain(own_flags.keys());
        let numbers = numbers.copied().collect::<std::collections::BTreeSet<_>>();
        for point in numbers {
            let text = points.get(&point).copied();
            let content = match (text, own_flags.get(&point)) {
                (Some(text), _) if text.is_deleted() => Content::default(),
                (Some(text), _) => Content::of_text(text, shape),
                (None, Some(content)) => content.clone(),
                (None, None) => continue,
            };
            if text.is_none() && content == usual {
                continue;
            }
            inside.start("c:dLbl").value("c:idx", point);
            if content.is_empty() {
                inside.value("c:delete", 1);
            } else {
                let text = text.or(whole).or_else(|| self.usual_label(group, &content));
                self.write_label(text, group, &content, true, &mut inside);
            }
            inside.end();
        }
        if usual.is_empty() && inside.is_empty() {
            return;
        }
        let text = whole.or_else(|| self.usual_label(group, &usual));
        self.write_label(text, group, &usual, false, &mut inside);
        if shape.is_round() {
            let lines = group.lines(3);
            let has_lines = group.kind.has(4, 1) && !usual.is_empty();
            inside.value("c:showLeaderLines", u8::from(has_lines));
            if let Some(line) = lines.filter(|_| has_lines) {
                inside.start("c:leaderLines");
                self.write_chart_line(line, 2, &mut inside);
                inside.end();
            }
        }
        out.start("c:dLbls").insert(inside).end();
    }

    /// The text that says how labels look that no other text is about.
    fn usual_label(&self, group: &Group<'n>, content: &Content) -> Option<Text<'n>> {
        let number = u8::from(content.value || content.percent);
        group
            .usual_text(number)
            .or_else(|| self.chart.usual_text(number))
    }

    fn write_label(
        &mut self,
        text: Option<Text<'n>>,
        group: &Group<'n>,
        content: &Content,
        is_point: bool,
        out: &mut Xml,
    ) {
        if let Some(text) = text.filter(|_| !content.is_empty()) {
            let mut is_rich = false;
            if is_point {
                let layout = text.layout();
                if layout.is_some() {
                    write_layout(layout.as_ref(), false, out);
                }
                is_rich = self.write_content(text, out);
            }
            let source = text.source();
            if let Some(format) = source.and_then(|source| source.own_format()) {
                self.write_format(format, false, out);
            }
            self.write_frame(text, out);
            if !is_rich {
                self.write_letters_of(text, out);
            }
            if let Some(place) = placement(text, group) {
                out.value("c:dLblPos", place);
            }
        }
        content.write(out);
    }

    /// Writes how the formula of a trend line looks, if it was changed.
    pub fn write_trend_label(&mut self, index: usize, out: &mut Xml) {
        let Some(text) = self.chart.labels_of(index).next() else {
            return;
        };
        if text.is_deleted() {
            return;
        }
        out.start("c:trendlineLbl");
        write_layout(text.layout().as_ref(), false, out);
        let is_rich = self.write_content(text, out);
        let own = text.source().and_then(|source| source.own_format());
        self.write_format(own.unwrap_or(0), false, out);
        self.write_frame(text, out);
        if !is_rich {
            self.write_letters_of(text, out);
        }
        out.end();
    }
}
