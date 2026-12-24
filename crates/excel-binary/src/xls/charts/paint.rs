//! How the parts of a chart look: their lines, their fills, and the colors that Excel chooses.

use super::Writer;
use super::tree::{Node, first, kind};
use crate::xls::art::{Properties, fill_picture, property};
use crate::xls::colors::{Look, Rgb, hexadecimal, numbered};
use crate::xls::pictures::Picture;
use crate::xls::shapes::{Fill, solid, write_picture_fill};
use crate::xml::Xml;
use quick_xml::events::{BytesEnd, BytesText, Event};
use quick_xml::name::ResolveResult;
use quick_xml::{NsReader, Writer as XmlWriter};

pub(super) const BLACK: Rgb = [0; 3];
pub(super) const WHITE: Rgb = [0xFF; 3];

/// The lines that Excel draws itself, from the thinnest one on.
pub(super) const HAIRLINE: i16 = -1;
pub(super) const NARROW: i16 = 0;
pub(super) const MEDIUM: i16 = 1;

/// The colors that Excel gives to the series of a chart one after the other. It has one list for
/// lines and one for areas, and both go through the palette.
pub(super) fn line_color(index: u16, palette: &[Rgb]) -> Rgb {
    let number = match index % 56 {
        index @ 0..31 => index + 32,
        index @ 31..55 => index - 31 + 8,
        _ => 63,
    };
    numbered(number, palette)
}

pub(super) fn area_color(index: u16, palette: &[Rgb]) -> Rgb {
    numbered((index % 56 + 16) % 56 + 8, palette)
}

/// What Excel chooses where a chart leaves the choice to it: the color and the weight of the
/// line, and the color of the area.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct Automatic {
    pub line: Option<(Rgb, i16)>,
    pub area: Option<Rgb>,
}

/// The records that say how one thing looks.
#[derive(Debug, Clone, Copy, Default)]
pub(super) struct Paint<'n> {
    pub line: Option<&'n Node<'n>>,
    pub area: Option<&'n Node<'n>>,
    /// The first record with a fill that is more than a color, and what stands behind it.
    pub fill: Option<&'n [Node<'n>]>,
    /// What versions since 2007 say instead.
    pub stream: Option<&'n Node<'n>>,
    /// Whether Excel chooses the line and the area where no record is about them.
    pub missing: [bool; 2],
    pub has_shadow: bool,
}

impl<'n> Paint<'n> {
    /// The records of something with one line and one area.
    pub fn of(nodes: &'n [Node<'n>]) -> Self {
        Self {
            line: first(nodes, kind::LINE_FORMAT),
            area: first(nodes, kind::AREA_FORMAT),
            fill: fill_of(nodes),
            stream: stream_of(nodes, 0),
            ..Self::default()
        }
    }
}

/// The records from the first one with a fill on.
pub(super) fn fill_of<'n>(nodes: &'n [Node<'n>]) -> Option<&'n [Node<'n>]> {
    let place = nodes.iter().position(|node| node.kind == kind::FILL)?;
    Some(&nodes[place..])
}

/// The record with the XML for one of the things that some records are about.
pub(super) fn stream_of<'n>(nodes: &'n [Node<'n>], context: u16) -> Option<&'n Node<'n>> {
    let mut nodes = nodes.iter();
    nodes.find(|node| node.kind == kind::SHAPE_STREAM && node.u16(12) == context)
}

/// The XML in a record, with another name for its root. It must stand on its own.
///
/// Where it is about letters, the letters in it are not the real ones, and only say how many of
/// them look the same. The text has them.
pub(super) fn renamed(xml: &[u8], name: &str, text: Option<&str>) -> Option<String> {
    let mut reader = NsReader::from_reader(xml);
    reader.config_mut().expand_empty_elements = true;
    let mut writer = XmlWriter::new(Vec::new());
    let mut depth = 0_usize;
    let mut has_root = false;
    let mut letters = text.map(|text| text.encode_utf16().collect::<Vec<_>>().into_iter());
    let mut paragraphs = 0;
    let mut is_in_letters = false;
    loop {
        let (namespace, event) = reader.read_resolved_event().ok()?;
        let event = match event {
            Event::Start(mut start) => {
                // Other parts that it leads to are not there.
                let is_own = |key: &[u8]| {
                    !key.contains(&b':') || key.starts_with(b"xmlns:") || key.starts_with(b"xml:")
                };
                let mut attributes = start.attributes();
                if matches!(namespace, ResolveResult::Unknown(_))
                    || !attributes.all(|found| found.is_ok_and(|found| is_own(found.key.0)))
                {
                    return None;
                }
                match start.local_name().as_ref() {
                    b"t" => is_in_letters = true,
                    b"p" => paragraphs += 1,
                    _ => {}
                }
                let breaks = match start.local_name().as_ref() {
                    b"p" => paragraphs > 1,
                    b"br" => true,
                    _ => false,
                };
                if breaks && let Some(letters) = &mut letters {
                    letters.next().filter(|letter| matches!(letter, 10 | 13))?;
                }
                if depth == 0 {
                    if std::mem::replace(&mut has_root, true) {
                        return None;
                    }
                    start.set_name(name.as_bytes());
                }
                depth += 1;
                Event::Start(start)
            }
            Event::End(end) => {
                is_in_letters = false;
                depth = depth.checked_sub(1)?;
                Event::End(if depth == 0 { BytesEnd::new(name) } else { end })
            }
            Event::Text(held) if depth > 0 => match &mut letters {
                Some(letters) if is_in_letters => {
                    let count = held.decode().ok()?.encode_utf16().count();
                    let units = letters.by_ref().take(count).collect::<Vec<_>>();
                    let real = String::from_utf16(&units).ok()?;
                    if units.len() < count || real.contains(['\n', '\r']) {
                        return None;
                    }
                    Event::Text(BytesText::new(&real).into_owned())
                }
                _ => Event::Text(held),
            },
            event @ Event::GeneralRef(_) if depth > 0 => event,
            Event::Text(_) | Event::Decl(_) | Event::Comment(_) => continue,
            Event::Eof if depth == 0 && has_root => {
                if letters.is_some_and(|mut letters| letters.next().is_some()) {
                    return None;
                }
                return String::from_utf8(writer.into_inner()).ok();
            }
            _ => return None,
        };
        writer.write_event(event).ok()?;
    }
}

fn width(weight: i16) -> u32 {
    match weight {
        ..=HAIRLINE => 3_175,
        MEDIUM => 25_400,
        2.. => 38_100,
        _ => 12_700,
    }
}

/// Writes a line of a chart. The numbers of the styles are those of the old format.
pub(super) fn write_line(color: Rgb, style: u16, weight: i16, out: &mut Xml) {
    out.start("a:ln").attribute("w", width(weight));
    match style {
        5 => {
            out.start("a:noFill").end();
        }
        6..=8 => {
            let share = ["pct75", "pct50", "pct25"][usize::from(style - 6)];
            write_pattern(share, [color, WHITE], out);
        }
        _ => {
            solid(color, 1 << 16, out);
            let dashes = match style {
                1 => "lgDash",
                2 => "sysDash",
                3 => "lgDashDot",
                4 => "lgDashDotDot",
                _ => "solid",
            };
            out.value("a:prstDash", dashes);
        }
    }
    out.end();
}

pub(super) fn solid_white(out: &mut Xml) {
    solid(WHITE, 1 << 16, out);
}

/// Writes how a marker looks: its border and its fill.
pub(super) fn write_marker_look([border, fill]: [Option<Rgb>; 2], out: &mut Xml) {
    out.start("c:spPr");
    match fill {
        Some(color) => solid(color, 1 << 16, out),
        None => {
            out.start("a:noFill").end();
        }
    }
    let style = if border.is_some() { 0 } else { 5 };
    write_line(border.unwrap_or(BLACK), style, NARROW, out);
    out.end();
}

fn write_pattern(name: &str, [marks, behind]: [Rgb; 2], out: &mut Xml) {
    out.start("a:pattFill").attribute("prst", name);
    for (name, color) in [("a:fgClr", marks), ("a:bgClr", behind)] {
        out.start(name).value("a:srgbClr", hexadecimal(color)).end();
    }
    out.end();
}

/// The patterns of areas from the number 2 on.
const PATTERNS: [&str; 17] = [
    "pct50", "pct75", "pct25", "dkHorz", "dkVert", "dkDnDiag", "dkUpDiag", "smCheck", "trellis",
    "ltHorz", "ltVert", "ltDnDiag", "ltUpDiag", "smGrid", "openDmnd", "pct20", "pct10",
];

impl Writer<'_, '_, '_> {
    pub fn palette(&self) -> &[Rgb] {
        self.context.styles.palette()
    }

    /// The XML that a version since 2007 wrote for something, if one saved the chart last.
    /// Nothing at all in it means that the style of the chart says how it looks.
    pub fn streamed(&self, node: Option<&Node<'_>>, name: &str, text: Option<&str>) -> Option<Xml> {
        let node = node.filter(|_| self.is_later)?;
        let head = if node.kind == kind::SHAPE_STREAM {
            20
        } else {
            16
        };
        let size = node.u32(head) as usize;
        if size == 0 {
            return Some(Xml::piece());
        }
        let xml = node.data().get(head + 4..)?;
        let xml = renamed(xml.get(..size)?, name, text)?;
        // An element with nothing in it says nothing either.
        let is_empty = xml.matches('<').count() < 3;
        Some(if is_empty {
            Xml::piece()
        } else {
            Xml::finished(xml)
        })
    }

    /// Writes how something looks. Where nothing says how, it looks the way that Excel chooses.
    pub fn write_paint(&mut self, paint: &Paint<'_>, automatic: Automatic, out: &mut Xml) {
        if let Some(xml) = self.streamed(paint.stream, "c:spPr", None) {
            out.insert(xml);
            return;
        }
        let mut inside = Xml::piece();
        let is_chosen = |node: &Node<'_>, flags: usize| !node.has(flags, 0);
        let area = paint.area.filter(|area| is_chosen(area, 10));
        if let Some(area) = area {
            self.write_area(area, paint.fill, &mut inside);
        } else if paint.area.is_some() || paint.missing[1] {
            match automatic.area {
                Some(color) => solid(color, 1 << 16, &mut inside),
                None => {
                    inside.start("a:noFill").end();
                }
            }
        }
        let line = paint.line.filter(|line| is_chosen(line, 8));
        if let Some(line) = line {
            write_line(line.color(0), line.u16(4), line.i16(6), &mut inside);
        } else if paint.line.is_some() || paint.missing[0] {
            match automatic.line {
                Some((color, weight)) => write_line(color, 0, weight, &mut inside),
                None => write_line(BLACK, 5, NARROW, &mut inside),
            }
        }
        if paint.has_shadow {
            inside.start("a:effectLst").start("a:outerShdw");
            inside.attribute("dist", 35_921).attribute("dir", 2_700_000);
            inside.attribute("algn", "br");
            inside.value("a:srgbClr", "000000").end().end();
        }
        if !inside.is_empty() {
            out.start("c:spPr").insert(inside).end();
        }
    }

    fn write_area(&mut self, area: &Node<'_>, fill: Option<&[Node<'_>]>, out: &mut Xml) {
        let pattern = area.u16(8);
        if pattern == 0 {
            out.start("a:noFill").end();
        } else if let Some(fill) = fill {
            self.write_fill(fill, out);
        } else if let Some(name) = PATTERNS.get(usize::from(pattern).wrapping_sub(2)) {
            write_pattern(name, [area.color(0), area.color(4)], out);
        } else {
            solid(area.color(0), 1 << 16, out);
        }
    }

    /// Writes a fill with several colors, or with a picture.
    fn write_fill(&mut self, nodes: &[Node<'_>], out: &mut Xml) {
        let fills = nodes.iter().take_while(|node| node.kind == kind::FILL);
        let data = fills.fold(Vec::new(), |mut data, node| {
            data.extend_from_slice(node.data());
            data
        });
        let properties = Properties::of(&data);
        let look = Look {
            properties: &properties,
            defaults: &Properties::default(),
            palette: self.context.styles.palette(),
        };
        let fill = Fill::of(&look, true);
        let own = fill_picture(&properties);
        let (picture, is_tiled, instead) = match fill {
            Fill::None => {
                out.start("a:noFill").end();
                return;
            }
            Fill::Solid(color, opacity) => {
                solid(color, opacity, out);
                return;
            }
            Fill::Gradient(xml) => {
                out.insert(xml);
                return;
            }
            Fill::Pattern { front, back } => {
                let picture = own
                    .as_ref()
                    .and_then(|own| Picture::pattern(own, front, back));
                (picture, true, front)
            }
            Fill::Picture { is_tiled, instead } => {
                (own.as_ref().and_then(Picture::read), is_tiled, instead)
            }
        };
        let Some(picture) = picture else {
            solid(instead, 1 << 16, out);
            return;
        };
        let inside = self.context.art.media.add(picture, self.context.package);
        let id = self.context.package.relate(self.part, "image", inside);
        write_picture_fill(&id, is_tiled, out);
    }

    /// Whether an area is filled with a picture, which bars show in different ways.
    pub fn has_picture(&self, paint: &Paint<'_>) -> bool {
        let is_automatic = paint.area.is_none_or(|area| area.has(10, 0));
        let fill = paint
            .fill
            .and_then(<[Node<'_>]>::first)
            .filter(|_| !is_automatic);
        fill.is_some_and(|fill| {
            let properties = Properties::of(fill.data());
            matches!(properties.get(property::FILL_KIND), Some(2 | 3))
        })
    }
}
