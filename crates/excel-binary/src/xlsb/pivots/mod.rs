//! Pivot tables, and the caches with the data that they show.
//!
//! The records of these parts follow the elements of the XML format one by one. A cache that
//! cannot be read is left out with all tables that show it, whose cells stay as they are. So are
//! those of servers for multidimensional data: their hierarchies and sets are not translated.

mod areas;
mod cache;
mod table;

use super::package::{Outcome, Parts};
use super::workbook::Workbook;
use super::{PIVOT_TABLES, Report, companion_type};
use crate::records::damaged;
use office_common::OmResult;
use std::collections::{BTreeMap, BTreeSet};

/// Records of later versions that only tell which version wrote or needs something, and how fields
/// begin that are added to a table.
fn is_known_later(kind: u16) -> bool {
    use super::kind::{END_PCD14, END_SX_VIEW14};
    matches!(
        kind,
        END_PCD14 | END_SX_VIEW14 | 1064 | 1065 | 2135 | 5000 | 5001 | 5109..=5141
    )
}

fn replaced(relationship: &str, bytes: Vec<u8>) -> OmResult<Outcome> {
    let content_type = companion_type(relationship);
    let content_type = content_type.ok_or_else(|| damaged("a part has no type"))?;
    Ok(Outcome::Replaced {
        content_type,
        bytes,
    })
}

/// Translates a cache and its records.
fn cache(
    parts: &Parts<'_>,
    part: usize,
    is_1904: bool,
    report: &mut Report,
) -> OmResult<Vec<(usize, Outcome)>> {
    let (definition, columns) = cache::definition(parts.bytes(part), is_1904, report)?;
    let mut outcomes = vec![(part, replaced("pivotCacheDefinition", definition)?)];
    if let Some(records) = parts.target(part, "pivotCacheRecords") {
        let bytes = cache::cache_records(parts.bytes(records), &columns)?;
        outcomes.push((records, replaced("pivotCacheRecords", bytes)?));
    }
    Ok(outcomes)
}

/// Translates all pivot tables of the sheets and their caches, and gives the relationships of the
/// workbook to those caches that it has now.
pub(super) fn pivots(
    parts: &Parts<'_>,
    main: usize,
    workbook: &Workbook<'_>,
    outcomes: &mut [Outcome],
    report: &mut Report,
) -> BTreeSet<String> {
    let mut kept = BTreeSet::new();
    let mut caches = BTreeMap::new();
    for (number, id) in &workbook.caches {
        let mut relationships = parts.of(main).iter();
        let relationship = relationships.find(|relationship| relationship.id == *id);
        let Some(part) = relationship.and_then(|relationship| relationship.part) else {
            report.leave_out(PIVOT_TABLES);
            continue;
        };
        if let Ok(translated) = cache(parts, part, workbook.is_1904, report) {
            for (part, outcome) in translated {
                outcomes[part] = outcome;
            }
            kept.insert(id.clone());
            caches.insert(*number, part);
        }
    }
    for sheet in &workbook.sheets {
        let mut relationships = parts.of(main).iter();
        let sheet = relationships.find(|relationship| relationship.id == sheet.relationship);
        let Some(sheet) = sheet.and_then(|sheet| sheet.part) else {
            continue;
        };
        for relationship in parts.of(sheet) {
            let (Some(part), "pivotTable") = (relationship.part, relationship.name()) else {
                continue;
            };
            let bytes = parts.bytes(part);
            // The part and the number in it must lead to the same cache.
            let cache = parts.target(part, "pivotCacheDefinition");
            let is_known = table::cache_number(bytes)
                .is_ok_and(|number| cache.is_some() && caches.get(&number).copied() == cache);
            if is_known
                && let Ok(bytes) = table::table(bytes, report)
                && let Ok(outcome) = replaced("pivotTable", bytes)
            {
                outcomes[part] = outcome;
            }
        }
    }
    kept
}
