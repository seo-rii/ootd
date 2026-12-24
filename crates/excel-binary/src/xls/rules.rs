//! Conditional formats and data validation.
//!
//! Excel 2003 had three conditional formats for each range. Later versions write those as before
//! and tell the rest of them, and all other kinds, in records that Excel 2003 leaves alone.

use super::build::{Bytes, Records};
use super::formula::{Place, Widened, widen};
use super::sheet::{Context, ranges};
use super::stream::{Biff, Pieces};
use super::{Report, kind};
use crate::records::{Range, addresses, damaged};
use crate::xlsb::kind as new;
use office_common::OmResult;

/// The rules of some ranges.
struct Group {
    /// Its number, by which other records name it.
    id: u16,
    ranges: Vec<Range>,
    rules: Vec<Rule>,
}

#[derive(Default)]
struct Rule {
    kind: u8,
    template: u16,
    /// How it compares, or what else its template needs.
    parameter: u32,
    format: Option<u32>,
    priority: Option<u16>,
    stops: bool,
    is_off: bool,
    is_bottom: bool,
    is_percent: bool,
    formulas: Vec<Widened>,
    text: Option<String>,
    /// The colors, bars, or icons.
    measure: Records,
    /// Why it cannot be taken over.
    refused: Option<String>,
}

#[derive(Default)]
pub(super) struct Rules {
    groups: Vec<Group>,
    /// The group that gets the next rule of a later version.
    current: Option<usize>,
    window: Option<Bytes>,
    validations: Vec<Validation>,
}

/// What is allowed in some cells.
struct Validation {
    /// The entries of a list, if commas alone cannot tell them apart.
    entries: Option<Bytes>,
    data: Bytes,
}

/// The cell from which a rule counts: the upper left corner of the box around its ranges.
fn base(ranges: &[Range]) -> Place {
    let row = ranges.iter().map(|range| range.first_row).min();
    let column = ranges.iter().map(|range| range.first_column).min();
    Place::Rule(row.unwrap_or(0), column.unwrap_or(0))
}

impl Rules {
    pub fn take(&mut self, record: &Biff<'_>, context: &mut Context<'_>) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::COND_FMT => {
                self.groups.push(Group::read(values)?);
                self.current = None;
            }
            kind::COND_FMT12 => {
                values.skip(12)?;
                self.groups.push(Group::read(values)?);
                self.current = Some(self.groups.len() - 1);
            }
            kind::CF => {
                let group = self.groups.last_mut();
                let group = group.ok_or_else(|| damaged("a rule has no ranges"))?;
                let rule = Rule::read(values, base(&group.ranges), context);
                // Other records count the rules, so a damaged one keeps its place.
                group.rules.push(rule.unwrap_or_else(|_| Rule::damaged()));
            }
            kind::CF_EX => self.extend(values, context)?,
            kind::CF12 => {
                values.skip(12)?;
                let group = self.current.and_then(|index| self.groups.get_mut(index));
                let group = group.ok_or_else(|| damaged("a rule has no ranges"))?;
                let rule = Rule::read_later(values, base(&group.ranges), context)?;
                group.rules.push(rule);
            }
            kind::D_VAL => {
                let flags = values.u16()?;
                let window = Bytes::default().u16(flags & 1);
                self.window = Some(window.u32(values.u32()?).u32(values.u32()?));
            }
            kind::DV => self.validations.extend(validation(values, context)?),
            _ => return Ok(false),
        }
        Ok(true)
    }

    /// Reads what later versions say about a rule that Excel 2003 knew, or to which group the
    /// next rule belongs.
    fn extend(&mut self, mut values: Pieces<'_>, context: &mut Context<'_>) -> OmResult<()> {
        values.skip(12)?;
        let is_later = values.u32()? != 0;
        let id = values.u16()?;
        let group = self.groups.iter().position(|group| group.id == id);
        let group = group.ok_or_else(|| damaged("a rule has no ranges"))?;
        if is_later {
            self.current = Some(group);
            return Ok(());
        }
        let rule = usize::from(values.u16()?);
        let rule = self.groups[group].rules.get_mut(rule);
        let rule = rule.ok_or_else(|| damaged("there is no such rule"))?;
        values.skip(1)?;
        let template = u16::from(values.u8()?);
        rule.priority = Some(values.u16()?);
        let flags = values.u8()?;
        rule.is_off = flags & 1 == 0;
        rule.stops = flags & 2 != 0;
        if values.u8()? != 0 {
            rule.format = format(&mut values, context)?;
        }
        values.skip(1)?;
        rule.apply_template(template, values)
    }

    pub fn write(mut self, out: &mut Records, report: &mut Report) {
        let rules = self.groups.iter_mut().flat_map(|group| &mut group.rules);
        let rules = rules.collect::<Vec<_>>();
        let last = rules.iter().filter_map(|rule| rule.priority).max();
        let mut next = last.unwrap_or(0);
        for rule in rules {
            if rule.priority.is_none() {
                next = next.saturating_add(1);
                rule.priority = Some(next);
            }
        }
        for group in &self.groups {
            for rule in &group.rules {
                if let Some(why) = &rule.refused {
                    let ranges = addresses(&group.ranges);
                    report.leave_out(format!("a conditional format of {ranges}: {why}"));
                }
            }
            let kept = group.rules.iter();
            let kept = kept.filter(|rule| rule.refused.is_none() && !rule.is_off);
            let kept = kept.collect::<Vec<_>>();
            if kept.is_empty() || group.ranges.is_empty() {
                continue;
            }
            let data = Bytes::default().count(kept.len()).u32(0_u32);
            out.add(
                new::BEGIN_CONDITIONAL_FORMATTING,
                &data.ranges(&group.ranges),
            );
            for rule in kept {
                out.add(new::BEGIN_CF_RULE, &rule.bytes());
                out.append(rule.measure.clone());
                out.mark(new::END_CF_RULE);
            }
            out.mark(new::END_CONDITIONAL_FORMATTING);
        }
        if self.validations.is_empty() {
            return;
        }
        let window = self.window.unwrap_or_else(|| Bytes(vec![0; 10]));
        let window = window.count(self.validations.len());
        out.add(new::BEGIN_D_VALS, &window);
        for validation in &self.validations {
            if let Some(entries) = &validation.entries {
                out.add(new::D_VAL_LIST, entries);
            }
            out.add(new::D_VAL, &validation.data);
        }
        out.mark(new::END_D_VALS);
    }
}

impl Group {
    fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        values.skip(2)?;
        let id = values.u16()? >> 1;
        values.skip(8)?;
        Ok(Self {
            id,
            ranges: ranges(&mut values)?,
            rules: Vec::new(),
        })
    }
}

/// Reads a format after its size (`DXFN12`).
fn format(values: &mut Pieces<'_>, context: &mut Context<'_>) -> OmResult<Option<u32>> {
    let size = values.u32()? as usize;
    if size == 0 {
        values.skip(2)?;
        return Ok(None);
    }
    context.styles.read_difference(values, Some(size))
}

impl Rule {
    fn damaged() -> Self {
        Self {
            refused: Some("it is damaged".to_string()),
            ..Self::default()
        }
    }

    /// Reads the kind of the rule, how it compares, and the sizes of its formulas.
    fn start(values: &mut Pieces<'_>) -> OmResult<(Self, [usize; 2])> {
        let kind = values.u8()?;
        let rule = Self {
            kind,
            template: u16::from(kind == 2),
            parameter: values.u8()?.into(),
            ..Self::default()
        };
        Ok((rule, [values.u16()?.into(), values.u16()?.into()]))
    }

    fn read_formula(
        &mut self,
        tokens: &[u8],
        place: Place,
        context: &Context<'_>,
    ) -> Option<Widened> {
        match widen(tokens, &[], place, context.scope) {
            Ok(formula) => Some(formula),
            Err(why) => {
                self.refused = Some(why.0);
                None
            }
        }
    }

    fn read_formulas(
        &mut self,
        values: &mut Pieces<'_>,
        sizes: [usize; 2],
        place: Place,
        context: &Context<'_>,
    ) -> OmResult<()> {
        for size in sizes.into_iter().filter(|size| *size > 0) {
            let tokens = values.take(size)?;
            let formula = self.read_formula(tokens, place, context);
            self.formulas.extend(formula);
        }
        Ok(())
    }

    /// Reads a rule as Excel 2003 knew them. There, the first one that is true was the only one.
    fn read(mut values: Pieces<'_>, place: Place, context: &mut Context<'_>) -> OmResult<Self> {
        let (mut rule, sizes) = Self::start(&mut values)?;
        if !matches!(rule.kind, 1 | 2) {
            return Err(damaged("a rule has an unknown kind"));
        }
        rule.stops = true;
        rule.format = context.styles.read_difference(&mut values, None)?;
        rule.read_formulas(&mut values, sizes, place, context)?;
        Ok(rule)
    }

    /// Reads a rule that only later versions know.
    fn read_later(
        mut values: Pieces<'_>,
        place: Place,
        context: &mut Context<'_>,
    ) -> OmResult<Self> {
        let (mut rule, sizes) = Self::start(&mut values)?;
        rule.format = format(&mut values, context)?;
        rule.read_formulas(&mut values, sizes, place, context)?;
        let condition = usize::from(values.u16()?);
        values.skip(condition)?;
        if condition > 0 && rule.kind > 2 {
            context
                .report
                .leave_out("when colors, bars, or icons are shown");
        }
        let flags = values.u8()?;
        rule.stops = flags & 2 != 0;
        rule.priority = Some(values.u16()?);
        let template = values.u16()?;
        let size = usize::from(values.u8()?);
        rule.apply_template(template, Pieces::new(values.take(size)?))?;
        match rule.kind {
            1 | 2 => {}
            3 => rule.read_scale(values, place, context)?,
            4 => rule.read_bar(values, place, context)?,
            5 => {
                values.skip(3)?;
                rule.read_top(&mut values)?;
            }
            6 => rule.read_icons(values, place, context)?,
            _ => return Err(damaged("a rule has an unknown kind")),
        }
        Ok(rule)
    }

    /// Reads what the template of the rule needs, which its formula says in other words.
    fn apply_template(&mut self, template: u16, mut values: Pieces<'_>) -> OmResult<()> {
        if self.kind != 2 {
            return Ok(());
        }
        self.template = template;
        match template {
            // The first or the last values. The formula says it for versions without this kind.
            0x05 => {
                self.kind = 5;
                self.read_top(&mut values)?;
                self.formulas.clear();
            }
            // The text only stands in the formula. If that gets it from a cell, it is all there is.
            0x08 => {
                self.parameter = values.u16()?.into();
                let formula = self.formulas.first();
                self.text = formula.and_then(|formula| searched_text(&formula.tokens));
                if self.text.is_none() {
                    self.template = 1;
                }
            }
            0x19 | 0x1A | 0x1D | 0x1E => self.parameter = values.u16()?.into(),
            _ => {}
        }
        Ok(())
    }

    /// Reads how many of the first or last values a rule is for.
    fn read_top(&mut self, values: &mut Pieces<'_>) -> OmResult<()> {
        let flags = values.u8()?;
        self.is_bottom = flags & 1 == 0;
        self.is_percent = flags & 2 != 0;
        self.parameter = values.u16()?.into();
        Ok(())
    }

    /// Reads a value from which colors, bars, or icons change (`CFVO`).
    fn threshold(
        &mut self,
        values: &mut Pieces<'_>,
        place: Place,
        context: &Context<'_>,
    ) -> OmResult<Threshold> {
        let kind = values.u8()?;
        let size = usize::from(values.u16()?);
        let tokens = values.take(size)?;
        let mut threshold = Threshold {
            kind,
            ..Threshold::default()
        };
        if size > 0 {
            threshold.formula = self.read_formula(tokens, place, context);
        } else if !matches!(kind, 2 | 3) {
            threshold.value = values.f64()?;
        }
        Ok(threshold)
    }

    fn read_scale(
        &mut self,
        mut values: Pieces<'_>,
        place: Place,
        context: &mut Context<'_>,
    ) -> OmResult<()> {
        values.skip(3)?;
        let (thresholds, colors) = (values.u8()?, values.u8()?);
        values.skip(1)?;
        self.measure.mark(new::BEGIN_COLOR_SCALE);
        for _ in 0..thresholds {
            let threshold = self.threshold(&mut values, place, context)?;
            values.skip(8)?;
            self.measure.add(new::CFVO, &threshold.bytes());
        }
        for _ in 0..colors {
            values.skip(8)?;
            self.read_color(&mut values, context)?;
        }
        self.measure.mark(new::END_COLOR_SCALE);
        Ok(())
    }

    fn read_bar(
        &mut self,
        mut values: Pieces<'_>,
        place: Place,
        context: &mut Context<'_>,
    ) -> OmResult<()> {
        values.skip(3)?;
        let flags = values.u8()?;
        if flags & 1 != 0 {
            context.report.leave_out("the direction of bars in cells");
        }
        let lengths = Bytes::default().u8(values.u8()?).u8(values.u8()?);
        let mut color = Pieces::new(values.take(16)?);
        // The specification says the opposite, but Excel sets this for bars without a value.
        let shows_value = flags & 2 == 0;
        self.measure
            .add(new::BEGIN_DATABAR, &lengths.u8(shows_value.into()));
        for _ in 0..2 {
            let threshold = self.threshold(&mut values, place, context)?;
            self.measure.add(new::CFVO, &threshold.bytes());
        }
        self.read_color(&mut color, context)?;
        self.measure.mark(new::END_DATABAR);
        Ok(())
    }

    fn read_icons(
        &mut self,
        mut values: Pieces<'_>,
        place: Place,
        context: &mut Context<'_>,
    ) -> OmResult<()> {
        values.skip(3)?;
        let count = values.u8()?;
        let set = values.u8()?;
        let flags = values.u8()?;
        let flags = u16::from(flags & 1) << 1 | u16::from(flags & 4);
        let data = Bytes::default().u32(set).u16(flags);
        self.measure.add(new::BEGIN_ICON_SET, &data);
        for _ in 0..count {
            let mut threshold = self.threshold(&mut values, place, context)?;
            threshold.is_included = Some(values.u8()? != 0);
            values.skip(4)?;
            self.measure.add(new::CFVO, &threshold.bytes());
        }
        self.measure.mark(new::END_ICON_SET);
        Ok(())
    }

    fn read_color(&mut self, values: &mut Pieces<'_>, context: &mut Context<'_>) -> OmResult<()> {
        let color = super::styles::rule_color(values)?;
        let color = color.unwrap_or(super::styles::AUTOMATIC);
        context.styles.uses(color);
        self.measure.add(new::COLOR, &Bytes(color.to_vec()));
        Ok(())
    }

    fn bytes(&self) -> Bytes {
        let flags = u16::from(self.stops) << 1
            | u16::from(self.is_bottom) << 3
            | u16::from(self.is_percent) << 4;
        let data = Bytes::default().u32(self.kind).u32(self.template);
        let data = data.u32(self.format.unwrap_or(u32::MAX));
        let data = data.i32(self.priority.unwrap_or(1).into());
        let mut data = data.u32(self.parameter).bytes(&[0; 8]).u16(flags);
        for index in 0..3 {
            let formula = self.formulas.get(index);
            let size = formula.map_or(0, |formula| formula.tokens.len() + formula.extra.len() + 8);
            data = data.count(size);
        }
        let data = data.optional_text(self.text.as_deref());
        self.formulas.iter().fold(data, Bytes::formula)
    }
}

/// The text that a rule looks for in cells: the first token of its formula if the text can be
/// anywhere, and the last but one if it is at an end.
fn searched_text(tokens: &[u8]) -> Option<String> {
    let text_at = |start: usize| {
        let (kind, size) = (tokens.get(start)?, tokens.get(start + 1..start + 3)?);
        let size = usize::from(u16::from_le_bytes([size[0], size[1]])) * 2;
        let units = tokens.get(start + 3..start + 3 + size)?;
        let units = units.chunks_exact(2);
        let units = units.map(|unit| u16::from_le_bytes([unit[0], unit[1]]));
        let text = String::from_utf16_lossy(&units.collect::<Vec<_>>());
        (*kind == 0x17).then_some((text, start + 3 + size))
    };
    if let Some((text, _)) = text_at(0) {
        return Some(text);
    }
    let end = tokens.len().checked_sub(1)?;
    // It is compared with the beginning or the end of the cell.
    (tokens[end] == 0x0B).then_some(())?;
    let mut texts = (0..end).filter_map(text_at);
    texts.find(|(_, after)| *after == end).map(|(text, _)| text)
}

#[derive(Default)]
struct Threshold {
    kind: u8,
    value: f64,
    is_included: Option<bool>,
    formula: Option<Widened>,
}

impl Threshold {
    fn bytes(&self) -> Bytes {
        let data = Bytes::default().u32(self.kind).f64(self.value);
        let data = data.u32(self.is_included.is_some());
        let data = data.u32(self.is_included.unwrap_or(true));
        let data = data.u32(self.formula.is_some());
        match &self.formula {
            Some(formula) => data.formula(formula),
            None => data,
        }
    }
}

/// Reads what is allowed in some cells. Between the entries of a list is a zero, not a comma.
fn validation(mut values: Pieces<'_>, context: &mut Context<'_>) -> OmResult<Option<Validation>> {
    let flags = values.u32()?;
    let mut texts = [const { String::new() }; 4];
    for text in &mut texts {
        *text = values.text()?;
    }
    let mut formulas = [const { Vec::new() }; 2];
    for formula in &mut formulas {
        let size = usize::from(values.u16()?);
        values.skip(2)?;
        *formula = values.take(size)?.to_vec();
    }
    let ranges = ranges(&mut values)?;
    if ranges.is_empty() {
        return Ok(None);
    }
    // Files have values that nothing is compared with. Only two operators have a second one.
    let (kind, operator) = (flags & 0xF, flags >> 20 & 0xF);
    if kind == 0 {
        formulas[0].clear();
    }
    if matches!(kind, 0 | 3 | 7) || operator > 1 {
        formulas[1].clear();
    }
    let mut entries = None;
    if flags & 0x8F == 0x83 {
        let mut list = Pieces::new(&formulas[0]);
        if list.u8().is_ok_and(|token| token == 0x17)
            && let Ok(text) = list.short_text()
        {
            let list = text.split('\0').collect::<Vec<_>>();
            if list.iter().any(|entry| entry.contains([',', '"'])) {
                let quoted = |entry: &&str| format!("\"{}\"", entry.replace('"', "\"\""));
                entries = Some(list.iter().map(quoted).collect::<Vec<_>>().join(","));
            }
            let text = list.join(",").encode_utf16().collect::<Vec<_>>();
            let length = text.len().to_le_bytes()[0];
            formulas[0] = vec![0x17, length, 1];
            formulas[0].extend(text.into_iter().flat_map(u16::to_le_bytes));
        }
    }
    let place = base(&ranges);
    let [prompt_title, error_title, prompt, error] = &texts;
    let data = Bytes::default().u32(flags & 0x00FF_FFFF).ranges(&ranges);
    let texts = [error_title, error, prompt_title, prompt];
    let mut data = texts.into_iter().fold(data, |data, text| {
        // An empty text is one with a zero.
        let text = Some(text.as_str()).filter(|text| !matches!(*text, "" | "\0"));
        data.optional_text(text)
    });
    for formula in formulas {
        match widen(&formula, &[], place, context.scope) {
            Ok(formula) => data = data.formula(&formula),
            Err(why) => {
                let what = format!("a validation of {}: {}", addresses(&ranges), why.0);
                context.report.leave_out(what);
                return Ok(None);
            }
        }
    }
    Ok(Some(Validation {
        entries: entries.map(|entries| Bytes::default().text(&entries)),
        data,
    }))
}
