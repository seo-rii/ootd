//! The records of a chart as the tree that they are: some of them have others inside.

use crate::xls::stream::{Biff, Pieces};

/// The kinds of the records that only charts have.
pub(super) mod kind {
    pub const CHART: u16 = 0x1002;
    pub const SERIES: u16 = 0x1003;
    pub const DATA_FORMAT: u16 = 0x1006;
    pub const LINE_FORMAT: u16 = 0x1007;
    pub const MARKER_FORMAT: u16 = 0x1009;
    pub const AREA_FORMAT: u16 = 0x100A;
    pub const PIE_FORMAT: u16 = 0x100B;
    pub const ATTACHED_LABEL: u16 = 0x100C;
    pub const SERIES_TEXT: u16 = 0x100D;
    pub const CHART_FORMAT: u16 = 0x1014;
    pub const LEGEND: u16 = 0x1015;
    pub const BAR: u16 = 0x1017;
    pub const LINE: u16 = 0x1018;
    pub const PIE: u16 = 0x1019;
    pub const AREA: u16 = 0x101A;
    pub const SCATTER: u16 = 0x101B;
    pub const CHART_LINE: u16 = 0x101C;
    pub const AXIS: u16 = 0x101D;
    pub const TICK: u16 = 0x101E;
    pub const VALUE_RANGE: u16 = 0x101F;
    pub const CATEGORY_RANGE: u16 = 0x1020;
    pub const AXIS_LINE: u16 = 0x1021;
    pub const DEFAULT_TEXT: u16 = 0x1024;
    pub const TEXT: u16 = 0x1025;
    pub const FONT: u16 = 0x1026;
    pub const OBJECT_LINK: u16 = 0x1027;
    pub const FRAME: u16 = 0x1032;
    pub const BEGIN: u16 = 0x1033;
    pub const END: u16 = 0x1034;
    pub const PLOT_AREA: u16 = 0x1035;
    pub const CHART_3D: u16 = 0x103A;
    pub const PICTURE_FORMAT: u16 = 0x103C;
    pub const DROP_BAR: u16 = 0x103D;
    pub const RADAR: u16 = 0x103E;
    pub const SURFACE: u16 = 0x103F;
    pub const RADAR_AREA: u16 = 0x1040;
    pub const AXIS_PARENT: u16 = 0x1041;
    pub const LEGEND_EXCEPTION: u16 = 0x1043;
    pub const SHEET_PROPERTIES: u16 = 0x1044;
    pub const SERIES_GROUP: u16 = 0x1045;
    pub const SERIES_PARENT: u16 = 0x104A;
    pub const TREND_LINE: u16 = 0x104B;
    pub const NUMBER_FORMAT: u16 = 0x104E;
    pub const POSITION: u16 = 0x104F;
    pub const TEXT_RUNS: u16 = 0x1050;
    pub const SOURCE: u16 = 0x1051;
    pub const ERROR_BAR: u16 = 0x105B;
    pub const SERIES_FORMAT: u16 = 0x105D;
    pub const BAR_SHAPE: u16 = 0x105F;
    pub const PIE_OF_PIE: u16 = 0x1061;
    pub const DATE_RANGE: u16 = 0x1062;
    pub const DATA_TABLE: u16 = 0x1063;
    pub const DATA_INDEX: u16 = 0x1065;
    pub const FILL: u16 = 0x1066;
    pub const PIE_OF_PIE_POINTS: u16 = 0x1067;
    pub const CATEGORY_LABELS: u16 = 0x856;
    pub const DISPLAY_UNITS: u16 = 0x857;
    pub const LABEL_CONTENT: u16 = 0x86B;
    pub const LAYOUT: u16 = 0x89D;
    pub const MORE: u16 = 0x89E;
    pub const MORE_CONTINUED: u16 = 0x89F;
    pub const SHAPE_STREAM: u16 = 0x8A4;
    pub const TEXT_STREAM: u16 = 0x8A5;
    pub const RICH_TEXT_STREAM: u16 = 0x8A6;
    pub const PLOT_LAYOUT: u16 = 0x8A7;
}

/// Nothing in a real chart is deeper.
const MAX_DEPTH: usize = 16;

/// A record with those inside of it.
#[derive(Debug)]
pub(super) struct Node<'a> {
    pub kind: u16,
    record: &'a Biff<'a>,
    pub children: Vec<Node<'a>>,
}

/// The records that stand beside each other, each with those between its begin and its end.
pub(super) fn tree<'a>(records: &'a [Biff<'a>]) -> Vec<Node<'a>> {
    let mut place = 0;
    let mut nodes = Vec::new();
    // An end without a begin is one too many, and what follows still belongs to the chart.
    while place < records.len() {
        nodes.append(&mut level(records, &mut place, 0));
    }
    nodes
}

fn level<'a>(records: &'a [Biff<'a>], place: &mut usize, depth: usize) -> Vec<Node<'a>> {
    let mut nodes: Vec<Node<'a>> = Vec::new();
    while let Some(record) = records.get(*place) {
        *place += 1;
        match record.kind {
            kind::END => break,
            kind::BEGIN if depth < MAX_DEPTH => {
                let mut children = level(records, place, depth + 1);
                if let Some(node) = nodes.last_mut() {
                    node.children.append(&mut children);
                }
            }
            kind::BEGIN => {}
            kind => nodes.push(Node {
                kind,
                record,
                children: Vec::new(),
            }),
        }
    }
    nodes
}

/// The records of a kind among others.
pub(super) fn all<'n, 'a>(
    nodes: &'n [Node<'a>],
    kind: u16,
) -> impl DoubleEndedIterator<Item = &'n Node<'a>> + Clone {
    nodes.iter().filter(move |node| node.kind == kind)
}

pub(super) fn first<'n, 'a>(nodes: &'n [Node<'a>], kind: u16) -> Option<&'n Node<'a>> {
    all(nodes, kind).next()
}

/// The values of a record by their places. What a record is too short for is zero.
impl<'a> Node<'a> {
    pub fn first(&self, kind: u16) -> Option<&Node<'a>> {
        first(&self.children, kind)
    }

    pub fn all(&self, kind: u16) -> impl DoubleEndedIterator<Item = &Node<'a>> + Clone {
        all(&self.children, kind)
    }

    pub fn data(&self) -> &'a [u8] {
        &self.record.data
    }

    pub fn pieces(&self) -> Pieces<'a> {
        self.record.pieces()
    }

    fn array<const N: usize>(&self, place: usize) -> [u8; N] {
        let bytes = self.data().get(place..place + N);
        bytes.map_or([0; N], |bytes| bytes.try_into().expect("its size"))
    }

    pub fn u8(&self, place: usize) -> u8 {
        self.array::<1>(place)[0]
    }

    pub fn u16(&self, place: usize) -> u16 {
        u16::from_le_bytes(self.array(place))
    }

    pub fn i16(&self, place: usize) -> i16 {
        i16::from_le_bytes(self.array(place))
    }

    pub fn u32(&self, place: usize) -> u32 {
        u32::from_le_bytes(self.array(place))
    }

    pub fn i32(&self, place: usize) -> i32 {
        i32::from_le_bytes(self.array(place))
    }

    /// A number that says nothing if it is not one.
    pub fn f64(&self, place: usize) -> Option<f64> {
        Some(f64::from_le_bytes(self.array(place))).filter(|value| value.is_finite())
    }

    /// Whether a bit of the two bytes at a place is set.
    pub fn has(&self, place: usize, bit: u32) -> bool {
        self.u16(place) >> bit & 1 != 0
    }

    /// Red, green, and blue.
    pub fn color(&self, place: usize) -> [u8; 3] {
        self.array(place)
    }
}

/// A setting that only versions since 2007 know.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Setting {
    Bool(bool),
    Number(f64),
    Whole(i32),
    Token(u16),
}

/// Reads what [`kind::MORE`] says, if it is about the given element.
pub(super) fn settings(nodes: &[Node<'_>], element: u16) -> Vec<(u16, Setting)> {
    let mut settings = Vec::new();
    let mut nodes = nodes.iter().peekable();
    while let Some(node) = nodes.next() {
        if node.kind != kind::MORE {
            continue;
        }
        let mut data = node.data().get(12..).unwrap_or_default().to_vec();
        while let Some(more) = nodes.next_if(|node| node.kind == kind::MORE_CONTINUED) {
            data.extend_from_slice(more.data().get(12..).unwrap_or_default());
        }
        let mut values = Pieces::new(&data);
        let size = values.u32().unwrap_or(0) as usize;
        let mut values = Pieces::new(values.rest().get(..size).unwrap_or(values.rest()));
        let is_meant = values.skip(2).is_ok() && values.u16().ok() == Some(element);
        if is_meant {
            while let Ok(Some(setting)) = setting(&mut values) {
                settings.extend(setting);
            }
        }
    }
    settings
}

/// The next setting. Some of them are nothing that is used here.
fn setting(values: &mut Pieces<'_>) -> office_common::OmResult<Option<Option<(u16, Setting)>>> {
    if values.is_empty() {
        return Ok(None);
    }
    let kind = values.u8()?;
    values.skip(1)?;
    let tag = values.u16()?;
    let setting = match kind {
        2 => Setting::Bool(values.u16()? & 0xFF != 0),
        3 => {
            values.skip(4)?;
            Setting::Number(values.f64()?)
        }
        4 => Setting::Whole(values.u32()?.cast_signed()),
        5 => {
            let size = values.u32()? as usize;
            values.skip(size.saturating_mul(2))?;
            return Ok(Some(None));
        }
        6 => Setting::Token(values.u16()?),
        7 => {
            let size = values.u32()? as usize;
            values.skip(size)?;
            return Ok(Some(None));
        }
        _ => return Ok(Some(None)),
    };
    Ok(Some(Some((tag, setting))))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xls::charts::tests::record;

    #[test]
    fn records_stand_inside_of_others() {
        let records = [
            record(kind::CHART, &[1]),
            record(kind::BEGIN, &[]),
            record(kind::SERIES, &[2, 0, 0xFF, 0xFF]),
            record(kind::BEGIN, &[]),
            record(kind::SOURCE, &[]),
            record(kind::END, &[]),
            record(kind::SERIES, &[3]),
            record(kind::END, &[]),
            // One too many.
            record(kind::END, &[]),
            record(kind::DATA_INDEX, &[]),
        ];
        let nodes = tree(&records);
        assert_eq!(nodes.len(), 2);
        let series = nodes[0].all(kind::SERIES).collect::<Vec<_>>();
        assert_eq!(series.len(), 2);
        assert_eq!(series[0].children.len(), 1);
        assert_eq!((series[0].u16(0), series[0].i16(2)), (2, -1));
        // What is not there is zero.
        assert_eq!((series[1].u16(0), series[1].f64(4)), (0, Some(0.0)));
        assert_eq!(nodes[1].kind, kind::DATA_INDEX);
    }

    #[test]
    fn settings_belong_to_elements() {
        let chain = |element: u8, tokens: &[u8]| {
            let size = u8::try_from(tokens.len() + 4).unwrap();
            let head = [&[0; 12][..], &[size, 0, 0, 0], &[0, 0, element, 0]];
            [head.concat().as_slice(), tokens, &[9; 4]].concat()
        };
        let text = [5, 0, 0x76, 0, 1, 0, 0, 0, b'd', 0];
        let whole = [4, 0, 3, 0, 18, 0, 0, 0];
        let bool = [2, 0, 0x2F, 0, 1, 7];
        let token = [6, 0, 0x22, 0, 0x25, 0];
        let records = [
            record(kind::MORE, &chain(2, &[&text[..], &whole].concat())),
            record(kind::MORE, &chain(5, &[&bool[..], &token].concat())),
        ];
        let nodes = tree(&records);
        assert_eq!(settings(&nodes, 2), [(3, Setting::Whole(18))]);
        let expected = [(0x2F, Setting::Bool(true)), (0x22, Setting::Token(0x25))];
        assert_eq!(settings(&nodes, 5), expected);
        assert_eq!(settings(&nodes, 4), []);
    }
}
