//! Workbooks that Excel writes as `.xlsb` ([MS-XLSB]).
//!
//! They are packages like `.xlsx`, with the same parts and relationships. The parts that `.xlsx`
//! writes as elements consist of records here. Each of these parts is translated, and the others
//! (drawings, charts, the theme, macros) are taken over as they are.

mod chartsheet;
mod comments;
mod connections;
mod externals;
mod extras;
mod filters;
mod future;
pub(crate) mod kind;
mod metadata;
pub(crate) mod package;
mod passwords;
mod pivots;
mod rules;
mod sparklines;
mod strings;
mod styles;
mod tables;
mod workbook;
mod worksheet;

use crate::Converted;
use crate::formula::Book;
use crate::records::{Record, damaged, records};
use crate::xml::Xml;
use office_common::OmResult;
use office_opc::{OpcPackage, OpcPart};
use package::{Outcome, Parts};
use std::collections::BTreeSet;
use strings::SharedStrings;
use workbook::{Link, Workbook};
use worksheet::Shared;

const BINARY_WORKBOOK: &str = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";

pub(crate) const PIVOT_TABLES: &str = "pivot tables, whose cells stay as they are";

/// Whether a package holds a workbook in the binary format.
pub fn is_binary_workbook(package: &OpcPackage) -> bool {
    // Most packages are of the XML format, and need no closer look.
    package.parts().iter().any(is_main_part)
        && Parts::read(package).is_ok_and(|parts| main_part(&parts, package).is_some())
}

fn is_main_part(part: &OpcPart) -> bool {
    let content_type = part.content_type.as_deref();
    content_type.is_some_and(|name| name.eq_ignore_ascii_case(BINARY_WORKBOOK))
}

fn main_part(parts: &Parts<'_>, package: &OpcPackage) -> Option<usize> {
    let mut relationships = parts.root.iter();
    let main = relationships.find(|relationship| relationship.name() == "officeDocument");
    main?
        .part
        .filter(|main| is_main_part(&package.parts()[*main]))
}

/// What a sheet consists of.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SheetKind {
    Cells,
    Macro,
    InternationalMacro,
    Dialog,
    Chart,
}

impl SheetKind {
    fn named(relationship: &str) -> Option<Self> {
        Some(match relationship {
            "worksheet" => Self::Cells,
            "xlMacrosheet" => Self::Macro,
            "xlIntlMacrosheet" => Self::InternationalMacro,
            "dialogsheet" => Self::Dialog,
            "chartsheet" => Self::Chart,
            _ => return None,
        })
    }

    fn content_type(self) -> &'static str {
        match self {
            Self::Cells => {
                "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
            }
            Self::Macro => "application/vnd.ms-excel.macrosheet+xml",
            Self::InternationalMacro => "application/vnd.ms-excel.intlmacrosheet+xml",
            Self::Dialog => {
                "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml"
            }
            Self::Chart => {
                "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
            }
        }
    }
}

struct Sheet<'a> {
    kind: SheetKind,
    name: &'a str,
}

/// What the binary workbook has and the translation does not know.
#[derive(Debug, Default)]
pub(crate) struct Report {
    pub(crate) left_out: Vec<String>,
    known: BTreeSet<String>,
}

impl Report {
    pub(crate) fn leave_out(&mut self, what: impl Into<String>) {
        let what = what.into();
        if self.known.insert(what.clone()) {
            self.left_out.push(what);
        }
    }

    fn leave_out_kind(&mut self, part: &str, kind: u16) {
        self.leave_out(format!("records of the kind {kind} in {part}"));
    }

    /// Writes something that the workbook can do without, unless it is damaged.
    fn attempt(&mut self, xml: &mut Xml, what: &str, write: impl FnOnce(&mut Xml) -> OmResult<()>) {
        let mut piece = Xml::piece();
        match write(&mut piece) {
            Ok(()) => {
                xml.insert(piece);
            }
            Err(_) => self.leave_out(what),
        }
    }
}

/// The records of a part. Those that only other applications than Excel need are not among them:
/// they stand between marks, so that readers can skip them.
fn records_of(part: &[u8]) -> OmResult<Vec<Record<'_>>> {
    let mut records = records(part)?;
    let mut depth = 0_usize;
    records.retain(|record| match record.kind {
        kind::AC_BEGIN => {
            depth += 1;
            false
        }
        kind::AC_END => {
            depth = depth.saturating_sub(1);
            false
        }
        kind => depth == 0 || kind == kind::D_VAL_LIST,
    });
    Ok(records)
}

/// The records up to one that ends them, which is passed too.
fn children<'a, 'b>(records: &'b [Record<'a>], position: &mut usize, end: u16) -> &'b [Record<'a>] {
    let rest = &records[*position..];
    let count = rest.iter().position(|record| record.kind == end);
    let count = count.unwrap_or(rest.len());
    *position = (*position + count + 1).min(records.len());
    &rest[..count]
}

/// The binary parts that are translated apart from the workbook and its sheets.
fn companion_type(relationship: &str) -> Option<&'static str> {
    Some(match relationship {
        "styles" => "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
        "sharedStrings" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
        }
        "externalLink" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
        }
        "sheetMetadata" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
        }
        "table" => "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
        "comments" => "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
        "connections" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"
        }
        "queryTable" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"
        }
        "pivotCacheDefinition" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"
        }
        "pivotCacheRecords" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"
        }
        "pivotTable" => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
        }
        _ => return None,
    })
}

/// Whether a part consists of records. Some other parts (macros, printer settings, embedded
/// objects) are binary in `.xlsx` too.
fn has_records(package: &OpcPackage, part: usize) -> bool {
    let part = &package.parts()[part];
    match part.content_type.as_deref().map(str::to_ascii_lowercase) {
        Some(content_type) => {
            content_type.starts_with("application/vnd.ms-excel.")
                && !content_type.ends_with("+xml")
                && content_type != "application/vnd.ms-excel.attachedtoolbars"
        }
        None => part.name.to_ascii_lowercase().ends_with(".bin"),
    }
}

/// Translates a workbook into the XML format.
pub fn convert(package: &OpcPackage) -> OmResult<Converted> {
    let parts = Parts::read(package)?;
    let main = main_part(&parts, package).ok_or_else(|| damaged("it has no workbook"))?;
    let mut report = Report::default();
    let workbook = Workbook::read(parts.bytes(main), &mut report)?;

    let relationship = |id: &str| {
        let mut relationships = parts.of(main).iter();
        relationships.find(|relationship| relationship.id == id)
    };
    let mut books = Vec::new();
    let mut other_books = 0;
    for link in &workbook.links {
        books.push(match link {
            Link::Itself => Book::Itself,
            Link::Placeholders(names) => Book::Placeholders(names.clone()),
            Link::Relationship(id) => {
                other_books += 1;
                let part = relationship(id).and_then(|relationship| relationship.part);
                let book = part.map(|part| externals::book(parts.bytes(part), other_books));
                match book {
                    Some(Ok(book)) => book,
                    _ => Book::Other {
                        number: other_books,
                        sheets: Vec::new(),
                        names: Vec::new(),
                    },
                }
            }
        });
    }
    let mut references = workbook.references(books);
    for listed in &workbook.sheets {
        let sheet = relationship(&listed.relationship).and_then(|sheet| sheet.part);
        for table in sheet.into_iter().flat_map(|sheet| parts.of(sheet)) {
            if table.name() == "table"
                && let Some(part) = table.part
                && let Ok(Some((id, names))) = tables::table_names(parts.bytes(part))
            {
                references.tables.insert(id, names);
            }
        }
    }

    let styles = parts.target(main, "styles").map(|part| parts.bytes(part));
    let fonts = styles.map_or_else(|| Ok(Vec::new()), styles::fonts)?;
    let texts = parts.target(main, "sharedStrings");
    let strings = SharedStrings::read(texts.map(|part| parts.bytes(part)), &fonts)?;
    let later_formats = styles.map_or_else(|| Ok(Vec::new()), styles::later_formats)?;
    let mut outcomes = Vec::new();
    outcomes.resize_with(parts.count(), || Outcome::Kept);
    let caches = pivots::pivots(&parts, main, &workbook, &mut outcomes, &mut report);

    let mut has_metadata = false;
    if let Some(part) = parts.target(main, "sheetMetadata") {
        let bytes = metadata::metadata(parts.bytes(part)).ok().flatten();
        outcomes[part] = match (bytes, companion_type("sheetMetadata")) {
            (Some(bytes), Some(content_type)) => {
                has_metadata = true;
                Outcome::Replaced {
                    content_type,
                    bytes,
                }
            }
            _ => {
                report.leave_out("what cells are besides their values, such as dynamic arrays");
                Outcome::LeftOut
            }
        };
    }
    let mut shared = Shared {
        references: &references,
        strings,
        fonts,
        later_formats,
        has_metadata,
        missing_tables: BTreeSet::new(),
        report,
    };
    let mut has_macros = parts.target(main, "vbaProject").is_some();
    for (index, listed) in workbook.sheets.iter().enumerate() {
        let relationship = relationship(&listed.relationship);
        let found = relationship.and_then(|relationship| {
            Some((SheetKind::named(relationship.name())?, relationship.part?))
        });
        let (kind, part) = found.ok_or_else(|| damaged("one of its sheets is missing"))?;
        has_macros |= matches!(kind, SheetKind::Macro | SheetKind::InternationalMacro);
        let sheet = Sheet {
            kind,
            name: &listed.name,
        };
        shared.missing_tables.clear();
        for relationship in parts.of(part) {
            let (name, Some(table)) = (relationship.name(), relationship.part) else {
                continue;
            };
            let Some(content_type) = companion_type(name).filter(|_| name == "table") else {
                continue;
            };
            outcomes[table] = match tables::table(parts.bytes(table), index, &mut shared) {
                Ok(bytes) => Outcome::Replaced {
                    content_type,
                    bytes,
                },
                Err(_) => {
                    let what = format!("the table {}", parts.name(table));
                    shared.report.leave_out(what);
                    shared.missing_tables.insert(relationship.id.clone());
                    Outcome::LeftOut
                }
            };
        }
        let bytes = parts.bytes(part);
        let bytes = if kind == SheetKind::Chart {
            chartsheet::chartsheet(bytes, sheet.name, &mut shared.report)?
        } else {
            worksheet::worksheet(bytes, &sheet, index, &mut shared)?
        };
        outcomes[part] = Outcome::Replaced {
            content_type: kind.content_type(),
            bytes,
        };
    }
    let Shared {
        strings,
        fonts,
        mut report,
        ..
    } = shared;

    let sources = std::iter::once(&parts.root[..]);
    let sources = sources.chain((0..parts.count()).map(|part| parts.of(part)));
    for relationship in sources.flatten() {
        let (name, Some(part)) = (relationship.name(), relationship.part) else {
            continue;
        };
        if !matches!(outcomes[part], Outcome::Kept) || part == main || !has_records(package, part) {
            continue;
        }
        let bytes = parts.bytes(part);
        let translated = match name {
            // These help to find cells, and are made again when Excel saves.
            "calcChain" | "xlBinaryIndex" => {
                outcomes[part] = Outcome::LeftOut;
                continue;
            }
            "styles" => Some(styles::styles(bytes, &mut report)?),
            // The texts are written at the end.
            "sharedStrings" => Some(Vec::new()),
            "externalLink" => Some(externals::external_link(bytes, &mut report)?),
            "comments" => comments::comments(bytes, &fonts).ok(),
            "connections" => connections::connections(bytes, &mut report).ok(),
            "queryTable" => connections::query_table(bytes, &mut report).ok(),
            // They belong to a cache that could not be translated.
            "pivotCacheDefinition" | "pivotCacheRecords" | "pivotTable" => {
                report.leave_out(PIVOT_TABLES);
                outcomes[part] = Outcome::LeftOut;
                continue;
            }
            _ => None,
        };
        outcomes[part] = match (translated, companion_type(name)) {
            (Some(bytes), Some(content_type)) => Outcome::Replaced {
                content_type,
                bytes,
            },
            _ => {
                report.leave_out(format!("the part {}", parts.name(part)));
                Outcome::LeftOut
            }
        };
    }
    outcomes[main] = Outcome::Replaced {
        content_type: if has_macros {
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
        } else {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
        },
        bytes: workbook.write(&references, &caches, &mut report)?,
    };
    let new_texts = match (texts, companion_type("sharedStrings")) {
        (Some(part), Some(content_type)) => {
            outcomes[part] = Outcome::Replaced {
                content_type,
                bytes: strings.into_part(),
            };
            None
        }
        (None, Some(content_type)) if strings.count() > 0 => {
            Some((content_type, strings.into_part()))
        }
        _ => None,
    };
    Ok(Converted {
        package: parts.finish(outcomes, main, new_texts)?,
        left_out: report.left_out,
    })
}
