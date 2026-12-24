//! What the chart keeps of the cells that it shows, and where these are.

use super::Writer;
use super::text::{Source, write_strings};
use super::tree::{Node, kind};
use crate::formula::error_text;
use crate::xls::kind as cell;
use crate::xml::{Xml, number};
use std::collections::BTreeMap;

/// More points than a series can have.
const MAX_POINTS: usize = 32_000;

#[derive(Debug, Clone, PartialEq)]
pub(super) enum Value {
    Number(f64),
    Text(String),
}

/// The values of the points that have one.
type Points = BTreeMap<u16, Value>;

/// The values that the chart had when it was saved, by what they are and by the series.
#[derive(Debug, Default)]
pub(super) struct Caches(BTreeMap<(u16, u16), Points>);

pub(super) const VALUES: u16 = 1;
pub(super) const CATEGORIES: u16 = 2;
pub(super) const SIZES: u16 = 3;

impl Caches {
    pub fn read(nodes: &[Node<'_>]) -> Self {
        let mut caches = Self::default();
        let mut role = 0;
        for node in nodes {
            if node.kind == kind::DATA_INDEX {
                role = node.u16(0);
                continue;
            }
            let value = match node.kind {
                cell::NUMBER => node.f64(6).map(Value::Number),
                cell::LABEL => {
                    let mut values = node.pieces();
                    let text = values.skip(6).and_then(|()| values.text());
                    text.ok().map(Value::Text)
                }
                cell::BOOL_ERR if node.u8(7) == 0 => Some(Value::Number(node.u8(6).into())),
                cell::BOOL_ERR => error_text(node.u8(6)).map(|text| Value::Text(text.to_string())),
                _ => None,
            };
            if let Some(value) = value {
                let points = caches.0.entry((role, node.u16(2))).or_default();
                points.insert(node.u16(0), value);
            }
        }
        caches
    }

    fn of(&self, role: u16, series: usize) -> Option<&Points> {
        self.0.get(&(role, u16::try_from(series).ok()?))
    }
}

/// Whether the cells are in several rows and several columns, so that categories have levels.
fn has_levels(tokens: &[u8]) -> bool {
    let pair = |place: usize| u16::from_le_bytes([tokens[place], tokens[place + 1]]);
    tokens.len() == 11
        && tokens[0] & 0x1F == 0x1B
        && tokens[0] >= 0x20
        && pair(3) != pair(5)
        && pair(7) & 0xFF != pair(9) & 0xFF
}

impl Writer<'_, '_, '_> {
    fn code(&self, format: u16) -> &str {
        self.context
            .styles
            .number_format(format)
            .unwrap_or("General")
    }

    /// Writes one of the sources of a series, with the values that it had.
    pub fn write_data(
        &self,
        name: &'static str,
        source: &Source<'_>,
        role: u16,
        series: usize,
        count: u16,
        out: &mut Xml,
    ) {
        if source.is_automatic() {
            return;
        }
        let none = Points::new();
        let points = self.caches.of(role, series).unwrap_or(&none);
        let past_last = points
            .keys()
            .next_back()
            .map_or(0, |last| usize::from(*last) + 1);
        let count = past_last.max(count.into()).min(MAX_POINTS);
        let reference = self.reference(source);
        if reference.is_none() && points.is_empty() {
            return;
        }
        // Excel reads the values from the cells then, as the old format leaves it to.
        let has_values = !points.is_empty();
        let is_text = name == "c:cat" || name == "c:xVal";
        let is_text = is_text && points.values().any(|value| matches!(value, Value::Text(_)));
        out.start(name);
        if let Some(reference) = &reference {
            let levels = role == CATEGORIES && source.tokens().is_some_and(|it| has_levels(&it));
            out.start(match (levels, is_text) {
                (true, _) => "c:multiLvlStrRef",
                (false, true) => "c:strRef",
                (false, false) => "c:numRef",
            });
            out.element("c:f", reference);
            // The values say nothing about levels.
            if levels || !has_values {
                out.end().end();
                return;
            }
        }
        if is_text {
            let texts = (0..count).map(|point| match points.get(&u16::try_from(point).ok()?)? {
                Value::Text(text) => Some(text.clone()),
                Value::Number(value) => Some(number(*value)),
            });
            let name = if reference.is_some() {
                "c:strCache"
            } else {
                "c:strLit"
            };
            write_strings(name, &texts.collect::<Vec<_>>(), out);
        } else {
            out.start(if reference.is_some() {
                "c:numCache"
            } else {
                "c:numLit"
            });
            out.element("c:formatCode", self.code(source.format()));
            out.value("c:ptCount", count);
            for (point, value) in points.iter().take(MAX_POINTS) {
                let text = match value {
                    Value::Number(value) => number(*value),
                    Value::Text(text) => text.clone(),
                };
                out.start("c:pt").attribute("idx", point);
                out.element("c:v", &text).end();
            }
            out.end();
        }
        if reference.is_some() {
            out.end();
        }
        out.end();
    }

    /// Writes a number format, which can be the one of the cells.
    pub fn write_format(&self, format: u16, is_linked: bool, out: &mut Xml) {
        out.start("c:numFmt")
            .attribute("formatCode", self.code(format));
        out.attribute("sourceLinked", u8::from(is_linked)).end();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn categories_have_levels_where_their_cells_are_a_block() {
        let tokens = |rows: [u8; 2], columns: [u8; 2]| {
            [
                0x3B, 0, 0, rows[0], 0, rows[1], 0, columns[0], 0xC0, columns[1], 0xC0,
            ]
        };
        assert!(has_levels(&tokens([1, 5], [0, 1])));
        assert!(!has_levels(&tokens([1, 5], [0, 0])));
        assert!(!has_levels(&tokens([1, 1], [0, 4])));
        assert!(!has_levels(&tokens([1, 5], [0, 1])[..7]));
    }
}
