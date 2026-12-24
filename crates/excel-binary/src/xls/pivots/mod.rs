//! Pivot tables and the caches with their data.
//!
//! The workbook lists the caches and where their data come from, a stream beside it has the data
//! of each, and the sheets have the tables. All of them become the parts that an `.xlsb` file has.

mod areas;
mod cache;
mod table;

use super::build::{Bytes, Package, Records};
use super::formula::OLD_ROWS;
use super::globals::Globals;
use super::links::address_of;
use super::sheet::{small_range, widened};
use super::stream::{Biff, Pieces, records_of};
use super::{Report, kind};
use crate::records::{Range, damaged};
use crate::xlsb::{PIVOT_TABLES, kind as new};
use cache::cache;
use office_common::OmResult;
use std::collections::BTreeMap;

pub(super) use table::Tables;

/// The streams with data, by the numbers that are their names.
pub(super) type Streams = BTreeMap<u16, Vec<u8>>;

/// The number of a stream, which is its name.
pub(super) fn stream_number(name: &str) -> Option<u16> {
    let is_number = name.len() == 4 && name.bytes().all(|digit| digit.is_ascii_hexdigit());
    is_number.then(|| u16::from_str_radix(name, 16).ok())?
}

/// Goes through records that belong together.
struct Cursor<'r, 'a> {
    records: &'r [&'r Biff<'a>],
    place: usize,
}

impl<'r, 'a> Cursor<'r, 'a> {
    fn new(records: &'r [&'r Biff<'a>]) -> Self {
        Self { records, place: 0 }
    }

    /// The kind of the next record.
    fn peek(&self) -> Option<u16> {
        self.records.get(self.place).map(|record| record.kind)
    }

    fn next(&mut self) -> Option<&'r Biff<'a>> {
        let record = self.records.get(self.place)?;
        self.place += 1;
        Some(record)
    }

    /// The values of the next record, which must be of that kind.
    fn expect(&mut self, kind: u16) -> OmResult<Pieces<'r>> {
        let record = self.next().filter(|record| record.kind == kind);
        let record = record.ok_or_else(|| {
            damaged(&format!(
                "a pivot table has no record {kind:04X} in a place"
            ))
        })?;
        Ok(record.pieces())
    }
}

/// The number of an item, with those that stand for the one before, the one after, all, or none.
fn all_items(number: u16) -> u32 {
    let number = u32::from(number);
    if number < 0x7FFB {
        number
    } else {
        number - 0x7FFB + 0x10_00FC
    }
}

/// What a record that later versions added is about, and its data.
fn addition<'r>(record: &'r Biff<'_>) -> OmResult<(u8, u8, Pieces<'r>)> {
    let mut values = record.pieces();
    values.skip(4)?;
    Ok((values.u8()?, values.u8()?, values))
}

/// A text of such a record (`SXAddl_SXString`).
fn added_text(values: &mut Pieces<'_>) -> OmResult<String> {
    values.skip(6)?;
    values.text()
}

/// Where data come from: cells or a name, the sheet, and the address of another workbook.
struct Source {
    cells: Cells,
    sheet: Option<String>,
    book: Option<(String, String)>,
}

enum Cells {
    Range(Range),
    Name(String),
}

impl Source {
    fn read(record: &Biff<'_>, globals: &Globals, rows_of_excel_95: bool) -> OmResult<Self> {
        let mut values = record.pieces();
        let cells = match record.kind {
            kind::D_CON_REF => {
                let mut range = small_range(&mut values)?;
                if rows_of_excel_95 && (range.first_row, range.last_row) == (0, 0x3FFF) {
                    range.last_row = OLD_ROWS - 1;
                }
                Cells::Range(widened(range))
            }
            kind::D_CON_NAME => Cells::Name(globals.renamed(&values.text()?)),
            _ => {
                let number = usize::from(values.u8()?);
                values.skip(3)?;
                let name = super::globals::OWN_NAMES.get(number);
                let name = name.ok_or_else(|| damaged("there is no such name"))?;
                Cells::Name(format!("_xlnm.{name}"))
            }
        };
        let count = usize::from(values.u16()?);
        let file = values.text_of(count)?;
        let (sheet, book) = if let Some(sheet) = file.strip_prefix('\u{2}') {
            (Some(sheet.to_string()), None)
        } else if file.is_empty() {
            (None, None)
        } else {
            let sheet = file.split_once(']').map(|(_, sheet)| sheet.to_string());
            (sheet, Some(address_of(&file)))
        };
        let is_known = match cells {
            Cells::Range(_) => sheet.is_some(),
            Cells::Name(_) => true,
        };
        if !is_known {
            return Err(damaged("the data of a pivot table have no sheet"));
        }
        Ok(Self { cells, sheet, book })
    }

    /// Adds what a record says about it. `part` is the part of the cache.
    fn bytes(&self, data: Bytes, package: &mut Package, part: usize) -> Bytes {
        let book = self.book.as_ref();
        let book = book.map(|(kind, address)| package.relate_out(part, kind, address));
        let is_name = matches!(self.cells, Cells::Name(_));
        let flags = u8::from(book.is_some()) | u8::from(self.sheet.is_some()) << 1;
        let mut data = data.u8(is_name.into()).u8(0).u8(flags);
        for text in [&self.sheet, &book].into_iter().flatten() {
            data = data.text(text);
        }
        match &self.cells {
            Cells::Range(range) => data.range(*range),
            Cells::Name(name) => data.text(name),
        }
    }
}

/// Several ranges whose data are put together (`SXTBL`).
struct Consolidation {
    makes_page: bool,
    /// For each range the numbers of its items.
    places: Vec<Vec<u16>>,
    pages: Vec<Vec<String>>,
}

/// How the workbook lists a cache.
#[derive(Default)]
struct Listed {
    stream: u16,
    kind: u16,
    sources: Vec<Source>,
    consolidation: Option<Consolidation>,
    is_damaged: bool,
    kept_items: Option<i32>,
    /// The versions of Excel that refreshed it, that can refresh it, and that made it.
    versions: [u8; 3],
    is_refreshable: Option<bool>,
    is_invalid: Option<bool>,
}

impl Listed {
    fn read(&mut self, record: &Biff<'_>, globals: &Globals) -> OmResult<()> {
        let mut values = record.pieces();
        match record.kind {
            kind::SXVS => self.kind = values.u16()?,
            kind::D_CON_REF | kind::D_CON_NAME | kind::D_CON_BIN => {
                let is_part = self.consolidation.is_some();
                self.sources.push(Source::read(record, globals, is_part)?);
            }
            kind::SX_TBL => {
                values.skip(4)?;
                self.consolidation = Some(Consolidation {
                    makes_page: values.u16()? >> 15 != 0,
                    places: Vec::new(),
                    pages: Vec::new(),
                });
            }
            kind::SX_TBPG => {
                if let Some(consolidation) = &mut self.consolidation {
                    let mut places = Vec::new();
                    while !values.is_empty() {
                        places.push(values.u16()?);
                    }
                    consolidation.places.push(places);
                }
            }
            kind::SX_TBRGIITM => {
                if let Some(consolidation) = &mut self.consolidation {
                    consolidation.pages.push(Vec::new());
                }
            }
            kind::SX_STRING => {
                let consolidation = self.consolidation.as_mut();
                if let Some(page) = consolidation.and_then(|list| list.pages.last_mut()) {
                    page.push(values.text()?);
                }
            }
            kind::SX_ADDL => {
                let (class, kind, mut values) = addition(record)?;
                let version = |version: u8| if version == u8::MAX { 0 } else { version };
                match (class, kind) {
                    (3, 0x02) => {
                        values.skip(6)?;
                        self.kept_items = Some(values.u32()?.cast_signed());
                        self.versions[0] = version(values.u8()?);
                        self.versions[1] = version(values.u8()?);
                    }
                    (3, 0x18) => self.versions[2] = version(values.u8()?),
                    (3, 0x34) => {
                        let flags = values.u8()?;
                        self.is_refreshable = Some(flags & 1 != 0);
                        self.is_invalid = Some(flags & 2 != 0);
                    }
                    _ => {}
                }
            }
            _ => {}
        }
        Ok(())
    }

    fn write_source(&self, out: &mut Records, package: &mut Package, part: usize) -> OmResult<()> {
        let kind = match (self.kind, &self.sources[..], &self.consolidation) {
            (1, [_], None) => 0,
            (4, [_, ..], Some(_)) => 2,
            (0x10, [], None) => 3,
            // A database, whose connection is not translated.
            _ => return Err(damaged("the data of a pivot table come from elsewhere")),
        };
        let data = Bytes::default().u32(kind as u32).u32(0_u32);
        out.add(new::BEGIN_PCD_SOURCE, &data);
        if let Some(consolidation) = &self.consolidation {
            self.write_consolidation(out, consolidation, package, part);
        } else if let [source] = &self.sources[..] {
            let data = source.bytes(Bytes::default(), package, part);
            out.add(new::BEGIN_PCDS_RANGE, &data);
            out.mark(new::END_PCDS_RANGE);
        }
        out.mark(new::END_PCD_SOURCE);
        Ok(())
    }

    fn write_consolidation(
        &self,
        out: &mut Records,
        consolidation: &Consolidation,
        package: &mut Package,
        part: usize,
    ) {
        let Consolidation {
            makes_page,
            places,
            pages,
        } = consolidation;
        let data = Bytes::default().u16(u16::from(*makes_page));
        out.add(new::BEGIN_PCDS_CONSOL, &data);
        if !pages.is_empty() {
            let count = Bytes::default().count(pages.len());
            out.add(new::BEGIN_PCDSC_PAGES, &count);
            for page in pages {
                let count = Bytes::default().count(page.len());
                out.add(new::BEGIN_PCDSC_PAGE, &count);
                for item in page {
                    out.add(new::BEGIN_PCDSCP_ITEM, &Bytes::default().text(item));
                    out.mark(new::END_PCDSCP_ITEM);
                }
                out.mark(new::END_PCDSC_PAGE);
            }
            out.mark(new::END_PCDSC_PAGES);
        }
        let count = Bytes::default().count(self.sources.len());
        out.add(new::BEGIN_PCDSC_SETS, &count);
        for (index, source) in self.sources.iter().enumerate() {
            let places = places.get(index).map_or(&[][..], |places| places);
            let place = |page: usize| match places.get(page) {
                Some(place) if place.cast_signed() >= 0 => u32::from(*place),
                _ => u32::MAX,
            };
            let data = (0..4).fold(Bytes::default(), |data, page| data.u32(place(page)));
            out.add(new::BEGIN_PCDSC_SET, &source.bytes(data, package, part));
            out.mark(new::END_PCDSC_SET);
        }
        out.mark(new::END_PCDSC_SETS);
        out.mark(new::END_PCDS_CONSOL);
    }

    /// Makes the parts of the cache.
    fn write(
        &self,
        streams: &Streams,
        package: &mut Package,
        number: usize,
        is_1904: bool,
    ) -> OmResult<Known> {
        if self.is_damaged {
            return Err(damaged(
                "the data of a pivot table come from an unknown place",
            ));
        }
        let stream = streams.get(&self.stream);
        let stream = stream.ok_or_else(|| damaged("the data of a pivot table are missing"))?;
        let stream = records_of(stream)?;
        let cache = cache(&stream.records, is_1904)?;
        let part = package.add(
            format!("xl/pivotCache/pivotCacheDefinition{number}.bin"),
            "application/vnd.ms-excel.pivotCacheDefinition",
            Vec::new(),
        );
        let mut inner = Records::default();
        // Parts that nothing leads to do no harm if this fails.
        self.write_source(&mut inner, package, part)?;
        let has = |bit: u16| cache.flags >> bit & 1 != 0;
        let has_records = has(0);
        let relationship = has_records.then(|| {
            let mut out = Records::default();
            let count = Bytes::default().count(cache.record_count);
            out.add(new::BEGIN_PIVOT_CACHE_RECORDS, &count);
            out.append(cache.records);
            out.mark(new::END_PIVOT_CACHE_RECORDS);
            let records = package.add(
                format!("xl/pivotCache/pivotCacheRecords{number}.bin"),
                "application/vnd.ms-excel.pivotCacheRecords",
                out.into_bytes(),
            );
            package.relate(part, "pivotCacheRecords", records)
        });
        let flags = [
            has_records,
            self.is_invalid.unwrap_or(has(1)),
            has(2),
            has(3),
            self.is_refreshable.unwrap_or(has(5)),
            has(4),
            // Later versions do so with all caches of old files.
            true,
        ];
        let bits = |flags: &[bool]| {
            let flags = flags.iter().enumerate();
            flags.map(|(bit, is_set)| u8::from(*is_set) << bit).sum()
        };
        let data = self.versions.into_iter().fold(Bytes::default(), Bytes::u8);
        let data = data.u8(bits(&flags)).i32(self.kept_items.unwrap_or(-1));
        let data = data.f64(cache.date);
        let data = data.u8(bits(&[cache.who.is_some(), relationship.is_some()]));
        let data = data.count(cache.record_count);
        let texts = [&cache.who, &relationship].into_iter().flatten();
        let data = texts.fold(data, |data, text| data.text(text));
        let mut out = Records::default();
        out.add(new::BEGIN_PIVOT_CACHE_DEF, &data);
        out.append(inner).append(cache.fields);
        out.mark(new::END_PIVOT_CACHE_DEF);
        package.set_bytes(part, out.into_bytes());
        Ok(Known {
            part,
            names: cache.names,
        })
    }
}

/// A cache that has been translated.
struct Known {
    part: usize,
    /// The names of its fields.
    names: Vec<String>,
}

/// The caches by the order in which the workbook lists them.
pub(super) struct Caches {
    list: Vec<Option<Known>>,
    /// The records of the workbook about them.
    pub records: Records,
    /// How many tables have been made so far.
    tables: usize,
}

impl Caches {
    /// Makes the parts of all caches. `records` are those of the workbook, and `main` is its part.
    pub fn write(
        records: &[Biff<'_>],
        streams: &Streams,
        globals: &Globals,
        package: &mut Package,
        main: usize,
        report: &mut Report,
    ) -> Self {
        let mut listed = Vec::<Listed>::new();
        for record in records {
            if record.kind == kind::SX_STREAM_ID {
                let number = record.pieces().u16();
                listed.push(Listed {
                    is_damaged: number.is_err(),
                    stream: number.unwrap_or(0),
                    ..Listed::default()
                });
            } else if let Some(cache) = listed.last_mut() {
                cache.is_damaged |= cache.read(record, globals).is_err();
            }
        }
        let mut caches = Self {
            list: Vec::new(),
            records: Records::default(),
            tables: 0,
        };
        let mut ids = Records::default();
        for (index, cache) in listed.iter().enumerate() {
            let known = cache.write(streams, package, index + 1, globals.is_1904());
            if let Ok(known) = &known {
                let id = package.relate(main, "pivotCacheDefinition", known.part);
                let data = Bytes::default().count(index + 1).text(&id);
                ids.add(new::BEGIN_PIVOT_CACHE_ID, &data);
                ids.mark(new::END_PIVOT_CACHE_ID);
            } else {
                report.leave_out(PIVOT_TABLES);
            }
            caches.list.push(known.ok());
        }
        if !ids.is_empty() {
            let count = caches.list.iter().flatten().count();
            let count = Bytes::default().count(count);
            caches.records.add(new::BEGIN_PIVOT_CACHE_IDS, &count);
            caches.records.append(ids).mark(new::END_PIVOT_CACHE_IDS);
        }
        caches
    }
}
