//! How a sheet is printed.

use super::build::{Bytes, Records};
use super::formula::{OLD_COLUMNS, OLD_ROWS};
use super::kind;
use super::sheet::Context;
use super::stream::Biff;
use crate::records::{COLUMNS, ROWS};
use crate::xlsb::kind as new;
use office_common::OmResult;

const SETTINGS_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";

/// The record `Setup`.
struct Setup {
    paper: u16,
    scale: u16,
    first_page: i16,
    pages: [u16; 2],
    flags: u16,
    resolution: [u16; 2],
    copies: u16,
}

#[derive(Default)]
pub(super) struct Page {
    /// Whether it is centered in two ways, and whether headings and lines are printed.
    options: u16,
    /// Left, right, top, bottom, header, and footer.
    margins: [Option<f64>; 6],
    setup: Option<Setup>,
    /// Those of odd, even, and first pages, each with a header and a footer.
    texts: [Option<String>; 6],
    /// Whether some pages differ, and how headers follow the sheet.
    text_flags: Option<u16>,
    row_breaks: Vec<[u16; 3]>,
    column_breaks: Vec<[u16; 3]>,
    settings: Option<Vec<u8>>,
}

impl Page {
    /// Takes a record, if it is about printing.
    pub fn take(&mut self, record: &Biff<'_>) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::H_CENTER => self.options |= values.u16()? & 1,
            kind::V_CENTER => self.options |= (values.u16()? & 1) << 1,
            kind::PRINT_ROW_COL => self.options |= (values.u16()? & 1) << 2,
            kind::PRINT_GRID => self.options |= (values.u16()? & 1) << 3,
            kind::LEFT_MARGIN => self.margins[0] = Some(values.f64()?),
            kind::RIGHT_MARGIN => self.margins[1] = Some(values.f64()?),
            kind::TOP_MARGIN => self.margins[2] = Some(values.f64()?),
            kind::BOTTOM_MARGIN => self.margins[3] = Some(values.f64()?),
            kind::SETUP => {
                let (paper, scale) = (values.u16()?, values.u16()?);
                let first_page = values.u16()?.cast_signed();
                let pages = [values.u16()?, values.u16()?];
                let flags = values.u16()?;
                let resolution = [values.u16()?, values.u16()?];
                self.margins[4] = Some(values.f64()?);
                self.margins[5] = Some(values.f64()?);
                let copies = values.u16()?;
                self.setup = Some(Setup {
                    paper,
                    scale,
                    first_page,
                    pages,
                    flags,
                    resolution,
                    copies,
                });
            }
            kind::HEADER | kind::FOOTER => {
                let place = usize::from(record.kind == kind::FOOTER);
                self.texts[place] = None;
                if !values.is_empty() {
                    self.texts[place] = Some(values.text()?).filter(|text| !text.is_empty());
                }
            }
            kind::HEADER_FOOTER => {
                values.skip(12)?;
                // Others are those of views that a user has saved.
                if values.take(16)? == [0; 16] {
                    self.text_flags = Some(values.u16()? & 0xF);
                    let mut lengths = [0; 4];
                    for length in &mut lengths {
                        *length = values.u16()?;
                    }
                    for (place, length) in lengths.into_iter().enumerate() {
                        if length != 0 {
                            self.texts[place + 2] = Some(values.text()?);
                        }
                    }
                }
            }
            kind::HORIZONTAL_PAGE_BREAKS | kind::VERTICAL_PAGE_BREAKS => {
                let list = if record.kind == kind::HORIZONTAL_PAGE_BREAKS {
                    &mut self.row_breaks
                } else {
                    &mut self.column_breaks
                };
                for _ in 0..values.u16()? {
                    list.push([values.u16()?, values.u16()?, values.u16()?]);
                }
            }
            kind::PLS => {
                // What another system than Windows knows of its printer helps nobody here.
                if values.u16()? == 0 && !values.rest().is_empty() {
                    self.settings = Some(values.rest().to_vec());
                }
            }
            _ => return Ok(false),
        }
        Ok(true)
    }

    pub fn write(mut self, out: &mut Records, context: &mut Context<'_>) {
        if self.options != 0 {
            out.add(new::PRINT_OPTIONS, &Bytes::default().u16(self.options));
        }
        if self.margins.iter().any(Option::is_some) {
            const USUAL: [f64; 6] = [0.75, 0.75, 1.0, 1.0, 0.5, 0.5];
            let margins = self.margins.into_iter().zip(USUAL);
            let data = margins.fold(Bytes::default(), |data, (margin, usual)| {
                let is_margin = |inches: &f64| (0.0..49.0).contains(inches);
                data.f64(margin.filter(is_margin).unwrap_or(usual))
            });
            out.add(new::MARGINS, &data);
        }
        self.write_setup(out, context);
        if self.text_flags.is_some() || self.texts.iter().any(Option::is_some) {
            let flags = self.text_flags.unwrap_or(0xC);
            let data = Bytes::default().u16(flags);
            let data = self
                .texts
                .iter()
                .fold(data, |data, text| data.optional_text(text.as_deref()));
            out.add(new::BEGIN_HEADER_FOOTER, &data);
            out.mark(new::END_HEADER_FOOTER);
        }
        let kinds = [new::BEGIN_RW_BRK, new::END_RW_BRK];
        write_breaks(out, kinds, &self.row_breaks, OLD_COLUMNS, COLUMNS);
        let kinds = [new::BEGIN_COL_BRK, new::END_COL_BRK];
        write_breaks(out, kinds, &self.column_breaks, OLD_ROWS, ROWS);
    }

    fn write_setup(&mut self, out: &mut Records, context: &mut Context<'_>) {
        let Some(setup) = &self.setup else { return };
        let has = |bit: u32| setup.flags >> bit & 1;
        // Without a printer some of the values say nothing.
        let is_set = has(2) == 0;
        let number = |value: u16, usual: u32| if is_set { value.into() } else { usual };
        let flags = has(0)
            | (!has(1) & 1) << 1
            | has(3) << 3
            | has(4) << 4
            | has(5) << 5
            | u16::from(!is_set || has(6) != 0) << 6
            | has(7) << 7
            | has(9) << 8
            | (setup.flags >> 10 & 3) << 9;
        let settings = self.settings.take().map(|settings| {
            let name = format!(
                "xl/printerSettings/printerSettings{}.bin",
                context.number + 1
            );
            let part = context.package.add(name, SETTINGS_TYPE, settings);
            context
                .package
                .relate(context.part, "printerSettings", part)
        });
        let scale = match number(setup.scale, 100) {
            0 => 100,
            scale => scale.clamp(10, 400),
        };
        let data = Bytes::default().u32(number(setup.paper, 1)).u32(scale);
        let data = data.u32(number(setup.resolution[0], 600));
        let data = data.u32(number(setup.resolution[1], 600));
        let data = data.u32(number(setup.copies, 1));
        let data = data.i32(setup.first_page.into());
        let data = data.u32(setup.pages[0]).u32(setup.pages[1]);
        let data = data.u16(flags).optional_text(settings.as_deref());
        out.add(new::PAGE_SETUP, &data);
    }
}

fn write_breaks(
    out: &mut Records,
    [begin, end]: [u16; 2],
    breaks: &[[u16; 3]],
    old_count: u32,
    count: u32,
) {
    if breaks.is_empty() {
        return;
    }
    let number = Bytes::default().count(breaks.len()).count(breaks.len());
    out.add(begin, &number);
    for [id, first, last] in breaks.iter().copied() {
        // A break over the whole worksheet is one over the whole larger worksheet.
        let (first, last) = (u32::from(first), u32::from(last));
        let last = if first == 0 && last + 1 >= old_count {
            count - 1
        } else {
            last
        };
        let data = Bytes::default().u32(id).u32(first).u32(last);
        out.add(new::BRK, &data.u32(1_u32).u32(0_u32));
    }
    out.mark(end);
}
