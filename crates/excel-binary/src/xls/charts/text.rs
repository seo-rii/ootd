//! The texts of a chart: titles, labels, the letters of axes, and what cells they come from.

use super::Writer;
use super::paint::{Automatic, BLACK, HAIRLINE, Paint, WHITE};
use super::tree::{Node, first, kind};
use crate::xls::shapes::write_font;
use crate::xls::styles::FontLook;
use crate::xml::Xml;

/// Where a part of a chart comes from, with its text if that is one.
#[derive(Debug, Clone, Copy)]
pub(super) struct Source<'n> {
    node: &'n Node<'n>,
    text: Option<&'n Node<'n>>,
}

/// The sources among some records, which their texts stand behind.
pub(super) fn sources<'n>(nodes: &'n [Node<'n>]) -> impl Iterator<Item = Source<'n>> {
    let nodes = nodes.iter().enumerate().map(|(place, node)| Source {
        node,
        text: nodes[place + 1..]
            .first()
            .filter(|node| node.kind == kind::SERIES_TEXT),
    });
    nodes.filter(|source| source.node.kind == kind::SOURCE)
}

impl Source<'_> {
    /// What it is of a series: its name, its values, its categories, or the sizes of its bubbles.
    pub fn role(&self) -> u8 {
        self.node.u8(0)
    }

    /// The number format, if it is not that of the cells.
    pub fn own_format(&self) -> Option<u16> {
        self.node.has(2, 0).then(|| self.node.u16(4))
    }

    /// The number format that the cells had.
    pub fn format(&self) -> u16 {
        self.node.u16(4)
    }

    pub fn text(&self) -> Option<String> {
        let mut values = self.text?.pieces();
        values.skip(2).ok()?;
        values.short_text().ok()
    }

    /// Whether Excel chooses, and nobody has said where it comes from.
    pub fn is_automatic(&self) -> bool {
        self.node.u8(1) == 0
    }

    pub fn is_in_cells(&self) -> bool {
        self.node.u8(1) == 2
    }

    pub fn tokens(&self) -> Option<Vec<u8>> {
        let size = usize::from(self.node.u16(6));
        let tokens = self.node.data().get(8..8 + size)?;
        (self.is_in_cells() && size > 0).then(|| tokens.to_vec())
    }
}

/// How texts are turned: not at all, up or down, or with one letter below the other.
pub(super) fn write_body(rotation: Option<u16>, out: &mut Xml) {
    out.start("a:bodyPr");
    if let Some(rotation) = rotation {
        let (angle, direction) = match rotation {
            0xFF => (0, "wordArtVert"),
            0..=90 => (-60_000 * i32::from(rotation), "horz"),
            91..=180 => (60_000 * i32::from(rotation - 90), "horz"),
            _ => (0, "horz"),
        };
        out.attribute("rot", angle).attribute("vert", direction);
    }
    out.end();
}

/// Where a text or a legend stands, in parts of the chart.
pub(super) struct Layout {
    pub is_from_edge: bool,
    pub place: [f64; 2],
    pub size: Option<[f64; 2]>,
}

/// Writes where something stands that is not at its usual place.
pub(super) fn write_layout(layout: Option<&Layout>, is_inner: bool, out: &mut Xml) {
    out.start("c:layout");
    if let Some(layout) = layout {
        out.start("c:manualLayout");
        if is_inner {
            out.value("c:layoutTarget", "inner");
        }
        if layout.is_from_edge {
            out.value("c:xMode", "edge").value("c:yMode", "edge");
        }
        let values = [Some(layout.place), layout.size];
        let names = [["c:x", "c:y"], ["c:w", "c:h"]];
        for (names, values) in names.iter().zip(values) {
            for (name, value) in names.iter().zip(values.into_iter().flatten()) {
                out.value(name, value);
            }
        }
        out.end();
    }
    out.end();
}

/// Reads the layout that versions since 2007 have.
pub(super) fn later_layout(node: &Node<'_>, start: usize) -> Option<Layout> {
    let modes = [0, 2, 4, 6].map(|place| node.u16(start + place));
    let value = |index: usize| node.f64(start + 8 + 8 * index);
    let place = [value(0)?, value(1)?];
    if modes[0] == 0 || modes[0] != modes[1] {
        return None;
    }
    let mut size = [value(2)?, value(3)?];
    for index in 0..2 {
        // The other corner, or how large it is.
        if modes[2 + index] == 2 {
            size[index] -= place[index];
        }
    }
    let has_size = modes[2] != 0 && modes[3] != 0 && size.iter().all(|size| *size > 0.0);
    Some(Layout {
        is_from_edge: modes[0] == 2,
        place,
        size: has_size.then_some(size),
    })
}

/// The number of 4,000 that a place in a chart is, as a part of the chart.
pub(super) fn part_of_chart(value: i32) -> f64 {
    f64::from(value) / 4_000.0
}

/// A text with the records that say how it looks.
#[derive(Debug, Clone, Copy)]
pub(super) struct Text<'n>(pub &'n Node<'n>);

impl<'n> Text<'n> {
    /// What the text belongs to: the chart, one of its axes, or a series and a point of it.
    pub fn link(&self) -> Option<[u16; 3]> {
        let link = self.0.first(kind::OBJECT_LINK)?;
        Some([0, 2, 4].map(|place| link.u16(place)))
    }

    /// What the flags of the text say.
    pub fn has(&self, bit: u32) -> bool {
        self.0.has(24, bit)
    }

    pub fn is_deleted(&self) -> bool {
        self.has(6)
    }

    pub fn placement(&self) -> u16 {
        self.0.u16(28) & 0xF
    }

    pub fn source(&self) -> Option<Source<'n>> {
        sources(&self.0.children).next()
    }

    fn rotation(&self) -> u16 {
        self.0.u16(30)
    }

    fn alignment(&self) -> &'static str {
        match self.0.u8(0) {
            1 => "l",
            3 => "r",
            4 => "just",
            7 => "dist",
            _ => "ctr",
        }
    }

    /// Where the text stands since it was moved. Later versions say it in the way of the new
    /// format, and a sum shows whether nothing has changed the old record since.
    pub fn layout(&self) -> Option<Layout> {
        let position = self.0.first(kind::POSITION)?;
        let moves = [4, 8].map(|place| i32::from(position.i16(place)));
        let is_moved = self.placement() == 10;
        if let Some(later) = self.0.first(kind::LAYOUT)
            && later.i32(12) == moves[0] ^ moves[1] ^ i32::from(is_moved)
        {
            return later_layout(later, 18);
        }
        let is_title = self.link().is_some_and(|link| link[0] != 4);
        if !is_moved || !is_title || moves == [0, 0] {
            return None;
        }
        let place = [8, 12].map(|place| part_of_chart(self.0.i32(place)).clamp(0.0, 1.0));
        Some(Layout {
            is_from_edge: true,
            place,
            size: None,
        })
    }
}

/// The places at which other letters begin, with their fonts.
fn runs(text: &Node<'_>) -> Vec<(usize, u16)> {
    let Some(runs) = text.first(kind::TEXT_RUNS) else {
        return Vec::new();
    };
    let count = usize::from(runs.u16(0)).min(runs.data().len() / 4);
    let runs = (0..count).map(|index| {
        let place = 2 + 4 * index;
        (usize::from(runs.u16(place)), runs.u16(place + 2))
    });
    runs.collect()
}

/// The pieces of the text between the places where other letters begin.
fn pieces(text: &str, runs: &[(usize, u16)]) -> Vec<(String, Option<u16>)> {
    let units = text.encode_utf16().collect::<Vec<_>>();
    let mut starts = vec![(0, None)];
    for &(start, font) in runs {
        if start > starts[starts.len() - 1].0 && start < units.len() {
            starts.push((start, Some(font)));
        } else if start == 0 {
            starts[0].1 = Some(font);
        }
    }
    let ends = starts[1..].iter().map(|(start, _)| *start);
    let ends = ends.chain([units.len()]).collect::<Vec<_>>();
    let pieces = starts.into_iter().zip(ends);
    let pieces = pieces.map(|((start, font), end)| {
        let piece = String::from_utf16_lossy(&units[start..end]);
        (piece, font)
    });
    pieces.collect()
}

impl Writer<'_, '_, '_> {
    pub fn font(&self, number: u16) -> FontLook {
        self.context.styles.look_in_chart(number, &self.fonts)
    }

    /// The letters that some records ask for, in the color that stands elsewhere.
    pub fn font_of(&self, nodes: &[Node<'_>]) -> FontLook {
        let own = first(nodes, kind::FONT).map(|node| node.u16(0));
        self.font(own.or(self.usual_font).unwrap_or(0))
    }

    fn font_of_text(&self, text: Text<'_>) -> FontLook {
        let mut font = self.font_of(&text.0.children);
        font.color = if text.has(0) { BLACK } else { text.0.color(4) };
        font
    }

    /// The cells that something comes from.
    pub fn reference(&self, source: &Source<'_>) -> Option<String> {
        let tokens = source.tokens()?;
        let is_name = matches!(tokens[0] & 0x1F, 0x03 | 0x19) && tokens[0] >= 0x20;
        let text = self.context.formula(&tokens)?;
        // The name of a workbook stands behind the number of the workbook.
        Some(if is_name && !text.contains('!') {
            format!("[0]!{text}")
        } else {
            text
        })
    }

    /// Writes the letters of a text that stands elsewhere.
    pub fn write_letters(
        &self,
        stream: Option<&Node<'_>>,
        font: &FontLook,
        rotation: Option<u16>,
        out: &mut Xml,
    ) {
        if let Some(xml) = self.streamed(stream, "c:txPr", None) {
            out.insert(xml);
            return;
        }
        out.start("c:txPr");
        write_body(rotation, out);
        out.start("a:lstStyle").end();
        out.start("a:p").start("a:pPr");
        write_font("a:defRPr", font, out);
        out.end();
        out.start("a:endParaRPr").attribute("lang", "en-US").end();
        out.end().end();
    }

    pub fn write_letters_of(&self, text: Text<'_>, out: &mut Xml) {
        let stream = text.0.first(kind::TEXT_STREAM);
        let font = self.font_of_text(text);
        self.write_letters(stream, &font, Some(text.rotation()), out);
    }

    fn write_rich(&self, text: Text<'_>, content: &str, out: &mut Xml) {
        let stream = text.0.first(kind::RICH_TEXT_STREAM);
        let streamed = self.streamed(stream, "c:rich", Some(content));
        if let Some(xml) = streamed.filter(|xml| !xml.is_empty()) {
            out.insert(xml);
            return;
        }
        let usual = self.font_of_text(text);
        let runs = runs(text.0);
        out.start("c:rich");
        write_body(Some(text.rotation()), out);
        out.start("a:lstStyle").end();
        let start = |out: &mut Xml| {
            out.start("a:p").start("a:pPr");
            out.attribute("algn", text.alignment());
            write_font("a:defRPr", &usual, out);
            out.end();
        };
        start(out);
        let own = text.0.first(kind::FONT).map(|node| node.u16(0));
        for (piece, font) in pieces(content, &runs) {
            let font = font
                .filter(|font| Some(*font) != own)
                .map(|font| self.font(font));
            for (index, line) in piece.split('\n').enumerate() {
                if index > 0 {
                    out.end();
                    start(out);
                }
                let line = line.trim_end_matches('\r');
                if !line.is_empty() {
                    out.start("a:r");
                    write_font("a:rPr", font.as_ref().unwrap_or(&usual), out);
                    out.start("a:t").text(line).end().end();
                }
            }
        }
        out.end().end();
    }

    /// Writes the text itself, unless Excel makes it.
    pub fn write_content(&mut self, text: Text<'_>, out: &mut Xml) -> bool {
        let Some(source) = text.source() else {
            return false;
        };
        let content = source.text();
        if let Some(reference) = self.reference(&source) {
            out.start("c:tx").start("c:strRef");
            out.element("c:f", &reference);
            write_strings("c:strCache", &[content], out);
            out.end().end();
            return false;
        }
        let Some(content) = content.filter(|content| !content.is_empty() && !text.has(4)) else {
            return false;
        };
        out.start("c:tx");
        self.write_rich(text, &content, out);
        out.end();
        true
    }

    /// Writes the title of the chart or of an axis.
    pub fn write_title(&mut self, text: Text<'_>, out: &mut Xml) {
        out.start("c:title");
        let is_rich = self.write_content(text, out);
        write_layout(text.layout().as_ref(), false, out);
        out.value("c:overlay", u8::from(self.stands_over(text.0, 0x19)));
        self.write_frame(text, out);
        if !is_rich {
            self.write_letters_of(text, out);
        }
        out.end();
    }

    /// What stands behind a text, and around it.
    pub fn write_frame(&mut self, text: Text<'_>, out: &mut Xml) {
        if let Some(frame) = text.0.first(kind::FRAME) {
            let automatic = Automatic {
                line: Some((BLACK, HAIRLINE)),
                area: Some(WHITE),
            };
            self.write_paint(&Paint::of(&frame.children), automatic, out);
        }
    }
}

/// Writes texts that cells had, some of which may be missing.
pub(super) fn write_strings(name: &'static str, texts: &[Option<String>], out: &mut Xml) {
    out.start(name).value("c:ptCount", texts.len());
    for (index, text) in texts.iter().enumerate() {
        if let Some(text) = text {
            out.start("c:pt").attribute("idx", index);
            out.element("c:v", text).end();
        }
    }
    out.end();
}
