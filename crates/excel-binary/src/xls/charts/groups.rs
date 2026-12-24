//! The groups of series that a chart draws in one way each.

use super::Writer;
use super::paint::{Automatic, BLACK, HAIRLINE, Paint, WHITE, stream_of};
use super::series::{Series, bar_shape};
use super::text::Text;
use super::tree::{Node, kind};
use crate::xml::Xml;

/// How the series of a group are drawn.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Shape {
    Bar {
        is_lying: bool,
    },
    Line,
    Pie,
    Ring,
    /// A pie with another one, or with a bar, for its smallest parts.
    PieOfPie,
    Area,
    Scatter,
    Bubble,
    Radar,
    FilledRadar,
    Surface,
}

impl Shape {
    fn of(kind: &Node<'_>) -> Option<Self> {
        Some(match kind.kind {
            kind::BAR => Self::Bar {
                is_lying: kind.has(4, 0),
            },
            kind::LINE => Self::Line,
            kind::PIE if kind.u16(2) > 0 => Self::Ring,
            kind::PIE => Self::Pie,
            kind::PIE_OF_PIE => Self::PieOfPie,
            kind::AREA => Self::Area,
            kind::SCATTER if kind.has(4, 0) => Self::Bubble,
            kind::SCATTER => Self::Scatter,
            kind::RADAR => Self::Radar,
            kind::RADAR_AREA => Self::FilledRadar,
            kind::SURFACE => Self::Surface,
            _ => return None,
        })
    }

    pub fn is_bar(self) -> bool {
        matches!(self, Self::Bar { .. })
    }

    /// Whether it has no axes, and a color for each point.
    pub fn is_round(self) -> bool {
        matches!(self, Self::Pie | Self::Ring | Self::PieOfPie)
    }

    /// Whether the series are lines with markers.
    pub fn has_markers(self) -> bool {
        matches!(self, Self::Line | Self::Scatter | Self::Radar)
    }

    /// Whether negative values can look otherwise.
    pub fn has_negative_look(self) -> bool {
        matches!(self, Self::Bar { .. } | Self::Bubble)
    }

    /// Whether points have a value on each axis, and no category.
    pub fn has_two_values(self) -> bool {
        matches!(self, Self::Scatter | Self::Bubble)
    }

    pub fn has_trends(self) -> bool {
        matches!(
            self,
            Self::Bar { .. } | Self::Line | Self::Area | Self::Scatter | Self::Bubble
        )
    }
}

/// Some series that are drawn in one way.
#[derive(Debug)]
pub(super) struct Group<'n> {
    pub number: u16,
    node: &'n Node<'n>,
    pub kind: &'n Node<'n>,
    pub shape: Shape,
    pub is_3d: bool,
    /// Whether each point has its own color, if there is only one series.
    pub is_varied: bool,
}

impl<'n> Group<'n> {
    pub fn read(node: &'n Node<'n>) -> Option<Self> {
        let mut kinds = node.children.iter();
        let (kind, shape) = kinds.find_map(|kind| Some((kind, Shape::of(kind)?)))?;
        Some(Self {
            number: node.u16(18),
            node,
            kind,
            shape,
            is_3d: node.first(kind::CHART_3D).is_some()
                && !matches!(shape, Shape::Ring | Shape::PieOfPie | Shape::Scatter)
                && !matches!(shape, Shape::Bubble | Shape::Radar | Shape::FilledRadar),
            is_varied: node.has(16, 0),
        })
    }

    /// How its series look that do not say otherwise.
    pub fn format(&self) -> Option<&'n Node<'n>> {
        self.node.first(kind::DATA_FORMAT)
    }

    pub fn view(&self) -> Option<&'n Node<'n>> {
        self.node.first(kind::CHART_3D)
    }

    pub fn legend(&self) -> Option<&'n Node<'n>> {
        self.node.first(kind::LEGEND)
    }

    /// The text that one of the numbers for usual texts stands before.
    pub fn usual_text(&self, number: u8) -> Option<Text<'n>> {
        usual_text(&self.node.children, number)
    }

    /// The records from the one on that announces one of the lines of the group.
    pub fn lines(&self, kind: u16) -> Option<&'n [Node<'n>]> {
        let nodes = &self.node.children;
        let place = nodes
            .iter()
            .position(|node| node.kind == kind::CHART_LINE && node.u16(0) == kind)?;
        Some(&nodes[place..])
    }

    pub fn is_stacked(&self) -> bool {
        self.stacking() != [false, false]
    }

    /// Whether its series are the highest, the lowest, and the last price of something, behind
    /// the first one if there are bars from the first to the last. The old format has them as
    /// lines.
    fn is_stock(&self, count: usize) -> bool {
        let has_bars = self.node.first(kind::DROP_BAR).is_some();
        self.shape == Shape::Line
            && !self.is_3d
            && !self.is_stacked()
            && self.lines(1).is_some()
            && count == if has_bars { 4 } else { 3 }
    }

    /// Whether its axis has the shares of a whole.
    pub fn has_shares(&self) -> bool {
        self.stacking()[1]
    }

    /// Whether its series are piled up, and whether all of them fill the axis then.
    fn stacking(&self) -> [bool; 2] {
        match self.shape {
            Shape::Bar { .. } => [self.kind.has(4, 1), self.kind.has(4, 2)],
            Shape::Line | Shape::Area => [self.kind.has(0, 0), self.kind.has(0, 1)],
            _ => [false, false],
        }
    }

    /// Whether the series stand behind each other.
    pub fn has_depth(&self) -> bool {
        let clusters = self.view().is_none_or(|view| view.has(12, 1));
        self.is_3d
            && match self.shape {
                Shape::Bar { .. } => !clusters && !self.is_stacked(),
                Shape::Line | Shape::Area => !self.is_stacked(),
                Shape::Surface => true,
                _ => false,
            }
    }

    fn grouping(&self) -> &'static str {
        match self.stacking() {
            [_, true] => "percentStacked",
            [true, false] => "stacked",
            _ if self.shape.is_bar() && !self.has_depth() => "clustered",
            _ => "standard",
        }
    }

    /// Whether it shows the surface from above, and nothing of its height.
    fn is_flat(&self) -> bool {
        let view = self.view();
        view.is_none_or(|view| view.u16(0) == 0 && view.i16(2) == 90)
    }
}

/// The usual text with a number among some records.
pub(super) fn usual_text<'n>(nodes: &'n [Node<'n>], number: u8) -> Option<Text<'n>> {
    let mut pairs = nodes.windows(2);
    let pair = pairs.find(|pair| {
        pair[0].kind == kind::DEFAULT_TEXT && pair[0].u8(0) == number && pair[1].kind == kind::TEXT
    })?;
    Some(Text(&pair[1]))
}

/// The points whose bits are set. There is one bit more than there are points, and the last one is
/// the lowest of the last byte.
fn second_points(count: u16, bits: &[u8]) -> Vec<usize> {
    let count = usize::from(count);
    let Some(unused) = (bits.len() * 8).checked_sub(count) else {
        return Vec::new();
    };
    let is_set = |point: &usize| {
        let bit = unused + point;
        bits[bit / 8] >> (7 - bit % 8) & 1 != 0
    };
    (0..count.saturating_sub(1)).filter(is_set).collect()
}

impl<'n> Writer<'_, '_, 'n> {
    /// Writes a group with its series, and the numbers of its axes.
    pub fn write_group(
        &mut self,
        group: &Group<'n>,
        series: &[&Series<'n>],
        axes: &[u32],
        out: &mut Xml,
    ) {
        let shape = group.shape;
        let kind = group.kind;
        let (flat, deep) = match shape {
            Shape::Bar { .. } => ("c:barChart", "c:bar3DChart"),
            Shape::Line => ("c:lineChart", "c:line3DChart"),
            Shape::Pie => ("c:pieChart", "c:pie3DChart"),
            Shape::Ring => ("c:doughnutChart", ""),
            Shape::PieOfPie => ("c:ofPieChart", ""),
            Shape::Area => ("c:areaChart", "c:area3DChart"),
            Shape::Scatter => ("c:scatterChart", ""),
            Shape::Bubble => ("c:bubbleChart", ""),
            Shape::Radar | Shape::FilledRadar => ("c:radarChart", ""),
            Shape::Surface if group.is_flat() => ("c:surfaceChart", "c:surfaceChart"),
            Shape::Surface => ("c:surface3DChart", "c:surface3DChart"),
        };
        let is_stock = group.is_stock(series.len());
        out.start(match (is_stock, group.is_3d) {
            (true, _) => "c:stockChart",
            (false, true) => deep,
            (false, false) => flat,
        });
        match shape {
            Shape::Bar { is_lying } => {
                out.value("c:barDir", if is_lying { "bar" } else { "col" });
            }
            Shape::PieOfPie => {
                let second = if kind.u8(0) == 2 { "bar" } else { "pie" };
                out.value("c:ofPieType", second);
            }
            Shape::Scatter => {
                out.value("c:scatterStyle", "lineMarker");
            }
            Shape::Radar => {
                out.value("c:radarStyle", "marker");
            }
            Shape::FilledRadar => {
                out.value("c:radarStyle", "filled");
            }
            Shape::Surface => {
                out.value("c:wireframe", u8::from(!kind.has(0, 0)));
            }
            _ => {}
        }
        if matches!(shape, Shape::Bar { .. } | Shape::Line | Shape::Area) && !is_stock {
            out.value("c:grouping", group.grouping());
        }
        if shape != Shape::Surface && !is_stock {
            out.value("c:varyColors", u8::from(group.is_varied));
        }
        for one in series {
            self.write_series(one, group, series.len() == 1, out);
        }
        self.write_rest(group, out);
        if shape == Shape::Line && !group.is_3d && !is_stock {
            out.value("c:marker", 1);
        }
        for axis in axes {
            out.value("c:axId", axis);
        }
        if axes.len() == 2 && matches!(shape, Shape::Line | Shape::Bar { .. }) && group.is_3d {
            // The third one must be named, though there is none.
            out.value("c:axId", 0);
        }
        out.end();
    }

    /// Writes what follows the series.
    fn write_rest(&mut self, group: &Group<'n>, out: &mut Xml) {
        let kind = group.kind;
        let depth = group.view().map_or(150, |view| view.u16(10).min(500));
        match group.shape {
            Shape::Bar { .. } => {
                out.value("c:gapWidth", kind.u16(2).min(500));
                if group.is_3d {
                    out.value("c:gapDepth", depth);
                    let format = group.format();
                    let form = format.and_then(|format| format.first(kind::BAR_SHAPE));
                    out.value("c:shape", form.map_or("box", bar_shape));
                } else {
                    // The old format says how far bars stand apart.
                    let overlap = -i32::from(kind.i16(0));
                    if overlap != 0 {
                        out.value("c:overlap", overlap.clamp(-100, 100));
                    }
                    self.write_lines("c:serLines", group, 2, 3, out);
                }
            }
            Shape::Line if group.is_3d => {
                self.write_lines("c:dropLines", group, 0, 0, out);
                out.value("c:gapDepth", depth);
            }
            Shape::Line => {
                self.write_lines("c:dropLines", group, 0, 0, out);
                self.write_lines("c:hiLowLines", group, 1, 1, out);
                self.write_drop_bars(group, out);
            }
            Shape::Area => {
                self.write_lines("c:dropLines", group, 0, 0, out);
                if group.is_3d {
                    out.value("c:gapDepth", depth);
                }
            }
            Shape::Pie if group.is_3d => {}
            Shape::Pie | Shape::Ring => {
                out.value("c:firstSliceAng", kind.u16(0).min(360));
                if group.shape == Shape::Ring {
                    out.value("c:holeSize", kind.u16(2).clamp(1, 90));
                }
            }
            Shape::PieOfPie => self.write_second_pie(group, out),
            Shape::Bubble => {
                out.value("c:bubbleScale", kind.u16(0).min(300));
                out.value("c:showNegBubbles", u8::from(kind.has(4, 1)));
                if kind.u16(2) == 2 {
                    out.value("c:sizeRepresents", "w");
                }
            }
            Shape::Scatter | Shape::Radar | Shape::FilledRadar | Shape::Surface => {}
        }
    }

    fn write_second_pie(&mut self, group: &Group<'n>, out: &mut Xml) {
        let kind = group.kind;
        out.value("c:gapWidth", kind.u16(10).min(500));
        let is_automatic = kind.u8(1) != 0;
        let (name, value) = match kind.u16(2) {
            1 => ("val", kind.f64(12).unwrap_or(0.0)),
            2 => ("percent", kind.u16(6).into()),
            3 => ("cust", 0.0),
            _ => ("pos", kind.u16(4).into()),
        };
        if !is_automatic {
            out.value("c:splitType", name);
            if name == "cust" {
                self.write_custom_split(group, out);
            } else {
                out.value("c:splitPos", value);
            }
        }
        out.value("c:secondPieSize", kind.u16(8).clamp(5, 200));
        self.write_lines("c:serLines", group, 2, 3, out);
    }

    /// Writes which points belong to the second pie.
    fn write_custom_split(&self, group: &Group<'n>, out: &mut Xml) {
        let points = group.node.first(kind::PIE_OF_PIE_POINTS);
        out.start("c:custSplit");
        if let Some(points) = points {
            let bits = points.data().get(2..).unwrap_or_default();
            for point in second_points(points.u16(0), bits) {
                out.value("c:secondPiePt", point);
            }
        }
        out.end();
    }

    fn write_lines(
        &mut self,
        name: &'static str,
        group: &Group<'n>,
        number: u16,
        context: u16,
        out: &mut Xml,
    ) {
        if let Some(lines) = group.lines(number) {
            out.start(name);
            self.write_chart_line(lines, context, out);
            out.end();
        }
    }

    /// Writes how a line looks that the first of some records announces.
    pub fn write_chart_line(&mut self, nodes: &'n [Node<'n>], context: u16, out: &mut Xml) {
        let paint = Paint {
            line: nodes.get(1).filter(|node| node.kind == kind::LINE_FORMAT),
            stream: stream_of(nodes, context),
            ..Paint::default()
        };
        let automatic = Automatic {
            line: Some((BLACK, HAIRLINE)),
            area: None,
        };
        self.write_paint(&paint, automatic, out);
    }

    fn write_drop_bars(&mut self, group: &Group<'n>, out: &mut Xml) {
        let mut bars = group.node.all(kind::DROP_BAR);
        let Some(first) = bars.next() else {
            return;
        };
        out.start("c:upDownBars");
        out.value("c:gapWidth", first.u16(0).min(500));
        let bars = [Some(first), bars.next()];
        for ((name, color), bar) in [("c:upBars", WHITE), ("c:downBars", BLACK)]
            .into_iter()
            .zip(bars)
        {
            if let Some(bar) = bar {
                out.start(name);
                let automatic = Automatic {
                    line: Some((BLACK, HAIRLINE)),
                    area: Some(color),
                };
                self.write_paint(&Paint::of(&bar.children), automatic, out);
                out.end();
            }
        }
        out.end();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_bits_of_points_stand_at_the_end() {
        // Four points and one more: the second and the fourth one are in the second pie.
        assert_eq!(second_points(5, &[0b0000_1010]), [1, 3]);
        // Nine points, and six bits that are nothing.
        assert_eq!(second_points(10, &[0b0000_0010, 0b0000_0011]), [0, 8]);
        assert!(second_points(20, &[0xFF]).is_empty());
    }
}
