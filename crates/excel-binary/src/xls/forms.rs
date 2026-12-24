//! The forms of shapes: what the numbers of the old format are called in DrawingML, how the
//! places of their handles are counted there, and forms that somebody has drawn.

use super::art::{Properties, element_size, property};
use super::sizes::Box;
use crate::records::Values;
use crate::xml::Xml;

/// What a handle is relative to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Base {
    /// The shorter side.
    Short,
    Width,
    Height,
    /// Nothing, for it is an angle.
    Angle,
}

/// Where a handle is: which of the old values it comes from, and what to add to that after
/// multiplying it.
type Handle = (usize, i64, i64, Base);

struct Form {
    number: u16,
    name: &'static str,
    /// The values of the handles that nobody has moved.
    usual: &'static [i64],
    /// None of them if DrawingML counts too differently.
    handles: &'static [Handle],
}

const fn form(
    number: u16,
    name: &'static str,
    usual: &'static [i64],
    handles: &'static [Handle],
) -> Form {
    Form {
        number,
        name,
        usual,
        handles,
    }
}

/// Most forms count in a square of this size.
const FULL: i64 = 21_600;
const HALF: i64 = FULL / 2;
const STRAIGHT: i64 = 180 << 16;

use Base::{Angle, Height, Short, Width};

/// The forms that have a name in DrawingML, in the order of their numbers ([MS-ODRAW] 2.4.24).
const FORMS: &[Form] = &[
    form(1, "rect", &[], &[]),
    form(2, "roundRect", &[3_600], &[(0, 1, 0, Short)]),
    form(3, "ellipse", &[], &[]),
    form(4, "diamond", &[], &[]),
    form(5, "triangle", &[10_800], &[(0, 1, 0, Short)]),
    form(6, "rtTriangle", &[], &[]),
    form(7, "parallelogram", &[5_400], &[(0, 1, 0, Width)]),
    form(9, "hexagon", &[5_400], &[(0, 1, 0, Width)]),
    form(10, "octagon", &[6_326], &[(0, 1, 0, Short)]),
    form(11, "plus", &[5_400], &[(0, 1, 0, Short)]),
    form(12, "star5", &[], &[]),
    form(
        13,
        "rightArrow",
        &[16_200, 5_400],
        &[(1, -2, FULL, Short), (0, -1, FULL, Width)],
    ),
    form(14, "rightArrow", &[], &[]),
    form(15, "homePlate", &[16_200], &[(0, -1, FULL, Width)]),
    form(16, "cube", &[5_400], &[(0, 1, 0, Short)]),
    form(17, "wedgeRoundRectCallout", &[], &[]),
    form(18, "star16", &[2_700], &[(0, -1, HALF, Short)]),
    form(
        19,
        "arc",
        &[-90 << 16, 0],
        &[(0, 1, 0, Angle), (1, 1, 0, Angle)],
    ),
    form(20, "line", &[], &[]),
    form(21, "plaque", &[3_600], &[(0, 1, 0, Short)]),
    form(22, "can", &[5_400], &[(0, 1, 0, Height)]),
    form(23, "donut", &[5_400], &[(0, 1, 0, Short)]),
    form(32, "straightConnector1", &[], &[]),
    form(33, "bentConnector2", &[], &[]),
    form(34, "bentConnector3", &[10_800], &[(0, 1, 0, Short)]),
    form(
        35,
        "bentConnector4",
        &[10_800, 10_800],
        &[(0, 1, 0, Short), (1, 1, 0, Short)],
    ),
    form(
        36,
        "bentConnector5",
        &[10_800, 10_800, 10_800],
        &[(0, 1, 0, Short), (1, 1, 0, Short), (2, 1, 0, Short)],
    ),
    form(37, "curvedConnector2", &[], &[]),
    form(38, "curvedConnector3", &[10_800], &[(0, 1, 0, Short)]),
    form(
        39,
        "curvedConnector4",
        &[10_800, 10_800],
        &[(0, 1, 0, Short), (1, 1, 0, Short)],
    ),
    form(
        40,
        "curvedConnector5",
        &[10_800, 10_800, 10_800],
        &[(0, 1, 0, Short), (1, 1, 0, Short), (2, 1, 0, Short)],
    ),
    form(41, "callout1", LINE_1, REVERSED_4),
    form(42, "callout2", LINE_2, REVERSED_6),
    form(43, "callout3", LINE_3, REVERSED_8),
    form(44, "accentCallout1", LINE_1, REVERSED_4),
    form(45, "accentCallout2", LINE_2, REVERSED_6),
    form(46, "accentCallout3", LINE_3, REVERSED_8),
    form(47, "borderCallout1", LINE_1, REVERSED_4),
    form(48, "borderCallout2", LINE_2, REVERSED_6),
    form(49, "borderCallout3", LINE_3, REVERSED_8),
    form(50, "accentBorderCallout1", LINE_1, REVERSED_4),
    form(51, "accentBorderCallout2", LINE_2, REVERSED_6),
    form(52, "accentBorderCallout3", LINE_3, REVERSED_8),
    form(53, "ribbon", &[], &[]),
    form(54, "ribbon2", &[], &[]),
    form(55, "chevron", &[16_200], &[(0, -1, FULL, Width)]),
    form(56, "pentagon", &[], &[]),
    form(57, "noSmoking", &[2_700], &[(0, 1, 0, Short)]),
    form(58, "star8", &[2_538], &[(0, -1, HALF, Short)]),
    form(59, "star16", &[2_700], &[(0, -1, HALF, Short)]),
    form(60, "star32", &[2_700], &[(0, -1, HALF, Short)]),
    form(61, "wedgeRectCallout", &[1_350, 25_920], POINT),
    form(62, "wedgeRoundRectCallout", &[1_350, 25_920], POINT),
    form(63, "wedgeEllipseCallout", &[1_350, 25_920], POINT),
    form(
        64,
        "wave",
        &[2_809, 10_800],
        &[(0, 1, 0, Short), (1, 1, -HALF, Short)],
    ),
    form(65, "foldedCorner", &[18_900], &[(0, -1, FULL, Short)]),
    form(
        66,
        "leftArrow",
        &[5_400, 5_400],
        &[(1, -2, FULL, Short), (0, 1, 0, Width)],
    ),
    form(
        67,
        "downArrow",
        &[16_200, 5_400],
        &[(1, -2, FULL, Short), (0, -1, FULL, Height)],
    ),
    form(
        68,
        "upArrow",
        &[5_400, 5_400],
        &[(1, -2, FULL, Short), (0, 1, 0, Height)],
    ),
    form(
        69,
        "leftRightArrow",
        &[4_320, 5_400],
        &[(1, -2, FULL, Short), (0, 1, 0, Width)],
    ),
    form(
        70,
        "upDownArrow",
        &[5_400, 4_320],
        &[(0, -2, FULL, Short), (1, 1, 0, Height)],
    ),
    form(71, "irregularSeal1", &[], &[]),
    form(72, "irregularSeal2", &[], &[]),
    form(73, "lightningBolt", &[], &[]),
    form(74, "heart", &[], &[]),
    form(75, "rect", &[], &[]),
    form(
        76,
        "quadArrow",
        &[6_480, 8_640, 4_320],
        &[(1, -2, FULL, Short), (0, -1, HALF, Short), (2, 1, 0, Short)],
    ),
    form(
        77,
        "leftArrowCallout",
        &[7_200, 5_400, 3_600, 8_100],
        &[
            (3, -2, FULL, Height),
            (1, -1, HALF, Height),
            (2, 1, 0, Width),
            (0, -1, FULL, Short),
        ],
    ),
    form(
        78,
        "rightArrowCallout",
        &[14_400, 5_400, 18_000, 8_100],
        &[
            (3, -2, FULL, Height),
            (1, -1, HALF, Height),
            (2, -1, FULL, Width),
            (0, 1, 0, Short),
        ],
    ),
    form(
        79,
        "upArrowCallout",
        &[7_200, 5_400, 3_600, 8_100],
        &[
            (3, -2, FULL, Width),
            (1, -1, HALF, Width),
            (2, 1, 0, Height),
            (0, -1, FULL, Short),
        ],
    ),
    form(
        80,
        "downArrowCallout",
        &[14_400, 5_400, 18_000, 8_100],
        &[
            (3, -2, FULL, Width),
            (1, -1, HALF, Width),
            (2, -1, FULL, Height),
            (0, 1, 0, Short),
        ],
    ),
    form(
        81,
        "leftRightArrowCallout",
        &[5_400, 5_400, 2_700, 8_100],
        &[
            (3, -2, FULL, Height),
            (1, -1, HALF, Height),
            (2, 1, 0, Width),
            (0, -2, FULL, Short),
        ],
    ),
    form(
        82,
        "upDownArrowCallout",
        &[5_400, 5_400, 2_700, 8_100],
        &[
            (3, -2, FULL, Width),
            (1, -1, HALF, Width),
            (2, 1, 0, Height),
            (0, -2, FULL, Short),
        ],
    ),
    form(
        83,
        "quadArrowCallout",
        &[5_400, 8_100, 2_700, 9_450],
        &[
            (3, -2, FULL, Short),
            (1, -1, HALF, Short),
            (2, 1, 0, Short),
            (0, -2, FULL, Short),
        ],
    ),
    form(84, "bevel", &[2_700], &[(0, 1, 0, Short)]),
    form(85, "leftBracket", &[1_800], &[(0, 1, 0, Height)]),
    form(86, "rightBracket", &[1_800], &[(0, 1, 0, Height)]),
    form(87, "leftBrace", &[1_800, 10_800], BRACE),
    form(88, "rightBrace", &[1_800, 10_800], BRACE),
    form(89, "leftUpArrow", &[], &[]),
    form(90, "bentUpArrow", &[], &[]),
    form(91, "bentArrow", &[], &[]),
    form(92, "star24", &[2_700], &[(0, -1, HALF, Short)]),
    form(
        93,
        "stripedRightArrow",
        &[16_200, 5_400],
        &[(1, -2, FULL, Short), (0, -1, FULL, Width)],
    ),
    form(
        94,
        "notchedRightArrow",
        &[16_200, 5_400],
        &[(1, -2, FULL, Short), (0, -1, FULL, Width)],
    ),
    form(
        95,
        "blockArc",
        &[STRAIGHT, 5_400],
        &[
            (0, 1, 0, Angle),
            (0, -1, STRAIGHT, Angle),
            (1, -1, HALF, Short),
        ],
    ),
    form(96, "smileyFace", &[17_520], &[(0, 1, -16_515, Short)]),
    form(97, "verticalScroll", &[2_700], &[(0, 1, 0, Short)]),
    form(98, "horizontalScroll", &[2_700], &[(0, 1, 0, Short)]),
    form(99, "circularArrow", &[], &[]),
    form(100, "circularArrow", &[], &[]),
    form(101, "uturnArrow", &[], &[]),
    form(102, "curvedRightArrow", &[], &[]),
    form(103, "curvedLeftArrow", &[], &[]),
    form(104, "curvedUpArrow", &[], &[]),
    form(105, "curvedDownArrow", &[], &[]),
    form(106, "cloudCallout", &[1_350, 25_920], POINT),
    form(107, "ellipseRibbon", &[], &[]),
    form(108, "ellipseRibbon2", &[], &[]),
    form(109, "flowChartProcess", &[], &[]),
    form(110, "flowChartDecision", &[], &[]),
    form(111, "flowChartInputOutput", &[], &[]),
    form(112, "flowChartPredefinedProcess", &[], &[]),
    form(113, "flowChartInternalStorage", &[], &[]),
    form(114, "flowChartDocument", &[], &[]),
    form(115, "flowChartMultidocument", &[], &[]),
    form(116, "flowChartTerminator", &[], &[]),
    form(117, "flowChartPreparation", &[], &[]),
    form(118, "flowChartManualInput", &[], &[]),
    form(119, "flowChartManualOperation", &[], &[]),
    form(120, "flowChartConnector", &[], &[]),
    form(121, "flowChartPunchedCard", &[], &[]),
    form(122, "flowChartPunchedTape", &[], &[]),
    form(123, "flowChartSummingJunction", &[], &[]),
    form(124, "flowChartOr", &[], &[]),
    form(125, "flowChartCollate", &[], &[]),
    form(126, "flowChartSort", &[], &[]),
    form(127, "flowChartExtract", &[], &[]),
    form(128, "flowChartMerge", &[], &[]),
    form(129, "flowChartOfflineStorage", &[], &[]),
    form(130, "flowChartOnlineStorage", &[], &[]),
    form(131, "flowChartMagneticTape", &[], &[]),
    form(132, "flowChartMagneticDisk", &[], &[]),
    form(133, "flowChartMagneticDrum", &[], &[]),
    form(134, "flowChartDisplay", &[], &[]),
    form(135, "flowChartDelay", &[], &[]),
    form(176, "flowChartAlternateProcess", &[], &[]),
    form(177, "flowChartOffpageConnector", &[], &[]),
    form(178, "callout1", LINE_90, REVERSED_4),
    form(179, "accentCallout1", LINE_90, REVERSED_4),
    form(180, "borderCallout1", LINE_90, REVERSED_4),
    form(181, "accentBorderCallout1", LINE_90, REVERSED_4),
    form(182, "leftRightUpArrow", &[], &[]),
    form(183, "sun", &[5_400], &[(0, 1, 0, Short)]),
    form(184, "moon", &[10_800], &[(0, 1, 0, Short)]),
    form(185, "bracketPair", &[3_600], &[(0, 1, 0, Short)]),
    form(186, "bracePair", &[1_800], &[(0, 1, 0, Short)]),
    form(187, "star4", &[8_100], &[(0, -1, HALF, Short)]),
    form(
        188,
        "doubleWave",
        &[1_404, 10_800],
        &[(0, 1, 0, Short), (1, 1, -HALF, Short)],
    ),
    form(189, "actionButtonBlank", &[], &[]),
    form(190, "actionButtonHome", &[], &[]),
    form(191, "actionButtonHelp", &[], &[]),
    form(192, "actionButtonInformation", &[], &[]),
    form(193, "actionButtonForwardNext", &[], &[]),
    form(194, "actionButtonBackPrevious", &[], &[]),
    form(195, "actionButtonEnd", &[], &[]),
    form(196, "actionButtonBeginning", &[], &[]),
    form(197, "actionButtonReturn", &[], &[]),
    form(198, "actionButtonDocument", &[], &[]),
    form(199, "actionButtonSound", &[], &[]),
    form(200, "actionButtonMovie", &[], &[]),
    form(202, "rect", &[], &[]),
];

const POINT: &[Handle] = &[(0, 1, -HALF, Short), (1, 1, -HALF, Short)];
const BRACE: &[Handle] = &[(0, 1, 0, Height), (1, 1, 0, Short)];
/// The lines of callouts begin at the text now, and they ended there before.
const LINE_1: &[i64] = &[-8_280, 24_300, -1_800, 4_050];
const LINE_90: &[i64] = &[-1_800, 24_300, -1_800, 4_050];
const LINE_2: &[i64] = &[-10_080, 24_300, -3_600, 4_050, -1_800, 4_050];
const LINE_3: &[i64] = &[23_400, 24_400, 25_200, 21_600, 25_200, 4_050, 23_400, 4_050];
const REVERSED_4: &[Handle] = &[
    (3, 1, 0, Short),
    (2, 1, 0, Short),
    (1, 1, 0, Short),
    (0, 1, 0, Short),
];
const REVERSED_6: &[Handle] = &[
    (5, 1, 0, Short),
    (4, 1, 0, Short),
    (3, 1, 0, Short),
    (2, 1, 0, Short),
    (1, 1, 0, Short),
    (0, 1, 0, Short),
];
const REVERSED_8: &[Handle] = &[
    (7, 1, 0, Short),
    (6, 1, 0, Short),
    (5, 1, 0, Short),
    (4, 1, 0, Short),
    (3, 1, 0, Short),
    (2, 1, 0, Short),
    (1, 1, 0, Short),
    (0, 1, 0, Short),
];

/// The forms that letters take, from the number 136 on.
const TEXT_FORMS: [&str; 40] = [
    "textPlain",
    "textStop",
    "textTriangle",
    "textTriangleInverted",
    "textChevron",
    "textChevronInverted",
    "textRingInside",
    "textRingOutside",
    "textArchUp",
    "textArchDown",
    "textCircle",
    "textButton",
    "textArchUpPour",
    "textArchDownPour",
    "textCirclePour",
    "textButtonPour",
    "textCurveUp",
    "textCurveDown",
    "textCascadeUp",
    "textCascadeDown",
    "textWave1",
    "textWave2",
    "textDoubleWave1",
    "textWave4",
    "textInflate",
    "textDeflate",
    "textInflateBottom",
    "textDeflateBottom",
    "textInflateTop",
    "textDeflateTop",
    "textDeflateInflate",
    "textDeflateInflateDeflate",
    "textFadeRight",
    "textFadeLeft",
    "textFadeUp",
    "textFadeDown",
    "textSlantUp",
    "textSlantDown",
    "textCanUp",
    "textCanDown",
];

/// The form of the letters in a shape that consists of a text, if it is one.
pub(super) fn text_form(number: u16) -> Option<&'static str> {
    match number {
        // Some of the first shapes were such texts too.
        24..=31 => Some("textPlain"),
        _ => TEXT_FORMS
            .get(usize::from(number).checked_sub(136)?)
            .copied(),
    }
}

/// How many handles a form can have.
const HANDLES: usize = 10;

/// The form whose long side is at the top in the old format, and at the bottom in DrawingML.
/// Turned upside down it is the same, so its text can stay as it is.
pub(super) const TRAPEZOID: u16 = 8;

/// Writes the form of a shape, and says whether it is exactly what it was.
pub(super) fn write_form(
    number: u16,
    properties: &Properties,
    place: &Box,
    is_upside_down: bool,
    out: &mut Xml,
) -> bool {
    // The points of a form that has a name can be there too, but they add nothing.
    let known = FORMS.binary_search_by_key(&number, |form| form.number);
    let has_points = properties.data(property::POINTS).is_some();
    let mut handles = [None; HANDLES];
    for (number, handle) in (property::FIRST_ADJUST..).zip(&mut handles) {
        *handle = properties
            .get(number)
            .map(|value| i64::from(value.cast_signed()));
    }
    if number == TRAPEZOID {
        let part = handles[0].unwrap_or(5_400);
        if is_upside_down {
            let short = place.width.min(place.height).max(1);
            let value = part * 100_000 / FULL * place.width / short;
            start_preset("trapezoid", out);
            write_handle("adj", value, out);
            out.end().end();
        } else {
            let points = [(0, 0), (FULL, 0), (FULL - part, FULL), (part, FULL)];
            write_polygon(&points, out);
        }
        return true;
    }
    let Ok(known) = known else {
        if has_points {
            return write_points(properties, out);
        }
        start_preset("rect", out).end().end();
        // Shapes that only stand for something else have no form.
        return matches!(number, 0 | 201);
    };
    let form = &FORMS[known];
    start_preset(form.name, out);
    for (index, (handle, factor, sum, base)) in form.handles.iter().enumerate() {
        let value = handles[*handle].unwrap_or(form.usual[*handle]) * factor + sum;
        let short = place.width.min(place.height).max(1);
        let value = match base {
            Angle => (value * 60_000 / 65_536).rem_euclid(21_600_000),
            Short => value * 100_000 / FULL,
            Width => value * 100_000 / FULL * place.width / short,
            Height => value * 100_000 / FULL * place.height / short,
        };
        let name = if form.handles.len() == 1 && !form.name.contains("Connector") {
            "adj".to_string()
        } else {
            format!("adj{}", index + 1)
        };
        write_handle(&name, value, out);
    }
    out.end().end();
    !(form.handles.is_empty() && handles.iter().any(Option::is_some))
}

fn start_preset<'a>(name: &str, out: &'a mut Xml) -> &'a mut Xml {
    out.start("a:prstGeom")
        .attribute("prst", name)
        .start("a:avLst")
}

fn write_handle(name: &str, value: i64, out: &mut Xml) {
    out.start("a:gd").attribute("name", name);
    out.attribute("fmla", format!("val {value}")).end();
}

fn start_drawn(out: &mut Xml) {
    out.start("a:custGeom");
    for name in ["a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst"] {
        out.start(name).end();
    }
    out.start("a:rect");
    for (name, edge) in [("l", "0"), ("t", "0"), ("r", "r"), ("b", "b")] {
        out.attribute(name, edge);
    }
    out.end().start("a:pathLst");
}

fn point((x, y): (i64, i64), out: &mut Xml) {
    out.start("a:pt").attribute("x", x).attribute("y", y).end();
}

fn write_polygon(points: &[(i64, i64)], out: &mut Xml) {
    start_drawn(out);
    out.start("a:path").attribute("w", FULL);
    out.attribute("h", FULL);
    for (index, place) in points.iter().enumerate() {
        out.start(if index == 0 { "a:moveTo" } else { "a:lnTo" });
        point(*place, out);
        out.end();
    }
    out.start("a:close").end().end().end().end();
}

/// The elements of an array in a property, as numbers of two or four bytes.
fn array(data: &[u8], parts: usize) -> Option<Vec<i64>> {
    let mut values = Values::new(data);
    let count = usize::from(values.u16().ok()?);
    values.skip(2).ok()?;
    let size = element_size(values.u16().ok()?);
    let mut numbers = Vec::with_capacity((count * parts).min(data.len()));
    for _ in 0..count * parts {
        numbers.push(if size / parts >= 4 {
            i64::from(values.u32().ok()?.cast_signed())
        } else {
            i64::from(values.i16().ok()?)
        });
    }
    Some(numbers)
}

/// One step of a path.
enum Step {
    Move,
    Line,
    Curve,
    Close,
    /// What follows is a path of its own.
    End,
    WithoutFill,
    WithoutLine,
    /// A curve of another kind, which has as many points.
    Other(usize),
}

/// The steps of a path, and how often each is repeated.
fn steps(properties: &Properties) -> Option<Vec<(Step, usize)>> {
    let Some(segments) = properties.data(property::SEGMENTS) else {
        // Without steps, all points belong to one path.
        let kind = properties.get(property::PATH_KIND).unwrap_or(1);
        let step = if matches!(kind, 2 | 3) {
            Step::Curve
        } else {
            Step::Line
        };
        let mut steps = vec![(Step::Move, 1), (step, usize::MAX)];
        if matches!(kind, 1 | 3) {
            steps.push((Step::Close, 1));
        }
        return Some(steps);
    };
    let segments = array(segments, 1)?.into_iter();
    let steps = segments.map(|segment| {
        let count = usize::try_from(segment & 0x1FFF).unwrap_or(0);
        match segment >> 13 & 7 {
            0 => (Step::Line, count.max(1)),
            1 => (Step::Curve, count.max(1)),
            2 => (Step::Move, count.max(1)),
            3 => (Step::Close, 1),
            4 => (Step::End, 1),
            _ => {
                let count = count & 0xFF;
                match segment >> 8 & 0x1F {
                    1..=2 => (Step::Other(3), count),
                    3..=6 => (Step::Other(4), count),
                    7 | 8 => (Step::Other(1), count),
                    9 => (Step::Other(2), count),
                    10 => (Step::WithoutFill, 1),
                    11 => (Step::WithoutLine, 1),
                    // Whether a point is a corner only matters to who edits it.
                    _ => (Step::Other(0), 0),
                }
            }
        }
    });
    Some(steps.collect())
}

/// Writes a form that somebody has drawn, and says whether nothing is missing.
fn write_points(properties: &Properties, out: &mut Xml) -> bool {
    let corner = |number: u16, usual: i64| {
        let value = properties.get(number);
        value.map_or(usual, |value| i64::from(value.cast_signed()))
    };
    let (left, top) = (
        corner(property::GEOMETRY_LEFT, 0),
        corner(property::GEOMETRY_TOP, 0),
    );
    let width = corner(property::GEOMETRY_RIGHT, FULL) - left;
    let height = corner(property::GEOMETRY_BOTTOM, FULL) - top;
    let points = properties.data(property::POINTS);
    let points = points.and_then(|points| array(points, 2));
    let (Some(points), Some(steps)) = (points, steps(properties)) else {
        start_preset("rect", out).end().end();
        return false;
    };
    let mut is_exact = true;
    // Numbers of formulas stand in the place of some points.
    let formula = i64::from(i32::MIN)..=i64::from(i32::MIN) + 0xFFFF;
    is_exact &= !points.iter().any(|value| formula.contains(value));
    let mut points = points.chunks_exact(2).map(|place| {
        let [x, y] =
            [place[0], place[1]].map(|value| if formula.contains(&value) { 0 } else { value });
        (x - left, y - top)
    });
    start_drawn(out);
    // A path with its answers to whether it has a fill and a line.
    let mut path = Xml::piece();
    let (mut has_fill, mut has_line, mut has_steps) = (true, true, false);
    let finish = |path: &mut Xml, has: [bool; 2], out: &mut Xml| {
        let path = std::mem::replace(path, Xml::piece());
        if path.is_empty() {
            return;
        }
        out.start("a:path").attribute("w", width.max(0));
        out.attribute("h", height.max(0));
        if !has[0] {
            out.attribute("fill", "none");
        }
        out.flag("stroke", has[1], true);
        out.insert(path).end();
    };
    'steps: for (step, count) in steps {
        let (name, size) = match step {
            Step::Move => ("a:moveTo", 1),
            Step::Line => ("a:lnTo", 1),
            Step::Curve => ("a:cubicBezTo", 3),
            Step::Close => {
                if has_steps {
                    path.start("a:close").end();
                }
                continue;
            }
            Step::End => {
                finish(&mut path, [has_fill, has_line], out);
                (has_fill, has_line, has_steps) = (true, true, false);
                continue;
            }
            Step::WithoutFill => {
                has_fill = false;
                continue;
            }
            Step::WithoutLine => {
                has_line = false;
                continue;
            }
            Step::Other(0) => continue,
            Step::Other(size) => {
                is_exact = false;
                for _ in 0..count {
                    let Some(last) = points.nth(size - 1) else {
                        break 'steps;
                    };
                    path.start(if has_steps { "a:lnTo" } else { "a:moveTo" });
                    point(last, &mut path);
                    path.end();
                    has_steps = true;
                }
                continue;
            }
        };
        for _ in 0..count {
            let places = points.by_ref().take(size).collect::<Vec<_>>();
            if places.len() < size {
                break;
            }
            // Every path must begin with a move.
            path.start(if has_steps { name } else { "a:moveTo" });
            for place in if has_steps { &places[..] } else { &places[..1] } {
                point(*place, &mut path);
            }
            path.end();
            has_steps = true;
        }
    }
    finish(&mut path, [has_fill, has_line], out);
    out.end().end();
    is_exact
}

#[cfg(test)]
mod tests {
    use super::*;

    const PLACE: Box = Box {
        x: 0,
        y: 0,
        width: 2_000,
        height: 1_000,
    };

    fn handles(number: u16, values: &[(u16, i32)]) -> (String, bool) {
        let values = values.iter().map(|(index, value)| {
            let number = property::FIRST_ADJUST + index;
            (number, value.cast_unsigned())
        });
        let properties = Properties::from_values(&values.collect::<Vec<_>>());
        let mut out = Xml::piece();
        let is_exact = write_form(number, &properties, &PLACE, true, &mut out);
        let text = out.as_str().to_string();
        let values = text.split("fmla=\"val ").skip(1);
        let values = values.map(|value| value.split('"').next().unwrap_or_default());
        let name = text.split('"').nth(1).unwrap_or_default();
        let list = values.collect::<Vec<_>>().join(" ");
        (format!("{name} {list}").trim().to_string(), is_exact)
    }

    #[test]
    fn forms_are_in_order_and_have_values_for_all_handles() {
        assert!(FORMS.is_sorted_by_key(|form| form.number));
        for form in FORMS {
            for (handle, ..) in form.handles {
                assert!(*handle < form.usual.len(), "{}", form.name);
            }
        }
        assert_eq!(text_form(136), Some("textPlain"));
        assert_eq!(text_form(175), Some("textCanDown"));
        assert_eq!((text_form(135), text_form(176)), (None, None));
    }

    #[test]
    fn handles_count_in_the_way_of_drawingml() {
        for (number, moved, expected) in [
            (1, &[][..], "rect"),
            (2, &[], "roundRect 16666"),
            (2, &[(0, 10_800)], "roundRect 50000"),
            (5, &[(0, 0)], "triangle 0"),
            // The width is twice the height, and the head is as long as the arrow is high.
            (13, &[(0, 10_800)], "rightArrow 50000 100000"),
            (8, &[], "trapezoid 50000"),
            (19, &[], "arc 16200000 0"),
            (47, &[], "borderCallout1 18750 -8333 112500 -38333"),
            (61, &[(1, 10_800)], "wedgeRectCallout -43750 0"),
            (95, &[(0, 90 << 16)], "blockArc 5400000 5400000 25000"),
            (96, &[(0, 16_515)], "smileyFace 0"),
            (187, &[], "star4 12500"),
        ] {
            let (found, is_exact) = handles(number, moved);
            assert_eq!((found.as_str(), is_exact), (expected, true));
        }
        assert_eq!(handles(99, &[]), ("circularArrow".to_string(), true));
        assert_eq!(handles(99, &[(0, 5)]), ("circularArrow".to_string(), false));
        assert_eq!(handles(250, &[]), ("rect".to_string(), false));
    }

    #[test]
    fn drawn_forms_keep_their_points() {
        let array = |size: u16, values: &[i32], parts: usize| {
            let count = u16::try_from(values.len() / parts).expect("few");
            let mut data = [count, count, size].map(u16::to_le_bytes).concat();
            for value in values {
                let value = value.to_le_bytes();
                data.extend(if usize::from(size) / parts == 4 {
                    &value[..]
                } else {
                    &value[..2]
                });
            }
            data
        };
        let mut properties = Properties::from_values(&[
            (property::GEOMETRY_LEFT, 10),
            (property::GEOMETRY_RIGHT, 110),
            (property::GEOMETRY_BOTTOM, 50),
        ]);
        let points = [10, 0, 110, 50, 20, 30, 40, 50, 60, 0, 10, 0];
        properties.set_data(property::POINTS, array(4, &points, 2));
        let steps = [0x4000, 0x0001, 0xAA00, 0x2001, 0x6000, 0x8000, 0x4000];
        properties.set_data(property::SEGMENTS, array(2, &steps, 1));
        let mut out = Xml::piece();
        assert!(write_form(0, &properties, &PLACE, true, &mut out));
        let path = out.as_str().split("<a:pathLst>").nth(1).expect("paths");
        assert_eq!(
            path,
            concat!(
                r#"<a:path w="100" h="50" fill="none"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>"#,
                r#"<a:lnTo><a:pt x="100" y="50"/></a:lnTo><a:cubicBezTo><a:pt x="10" y="30"/>"#,
                r#"<a:pt x="30" y="50"/><a:pt x="50" y="0"/></a:cubicBezTo><a:close/></a:path>"#,
                r#"<a:path w="100" h="50"><a:moveTo><a:pt x="0" y="0"/></a:moveTo></a:path>"#,
                "</a:pathLst></a:custGeom>",
            )
        );

        // Only points, one of which comes from a formula.
        let mut properties = Properties::default();
        let points = [0, 0, 21_600, i32::MIN + 1, 0, 21_600];
        properties.set_data(property::POINTS, array(8, &points, 2));
        let mut out = Xml::piece();
        assert!(!write_form(0, &properties, &PLACE, true, &mut out));
        assert_eq!(out.as_str().matches("<a:lnTo>").count(), 2);
        assert_eq!(out.as_str().matches("<a:close/>").count(), 1);
    }
}
