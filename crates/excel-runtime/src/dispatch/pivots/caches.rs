//! `PivotCaches` and `PivotCache`.

use super::super::arguments::{integer_arg, no_arguments, number, position, refused};
use super::{PivotPart, index_of, not_found};
use crate::{ExcelRuntime, RuntimeObjectKind};
use excel_model::PivotSource;
use office_common::{OmError, OmResult, OmValue, WorkbookHandle, sheet_name_needs_quotes};

/// `XlPivotTableSourceType`.
fn source_type(source: &PivotSource) -> i32 {
    match source {
        PivotSource::External => 2,
        PivotSource::Consolidation => 3,
        PivotSource::Scenario => 4,
        _ => 1,
    }
}

/// The name of a sheet as references have it.
fn sheet_text(name: &str) -> String {
    if sheet_name_needs_quotes(name) {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_string()
    }
}

/// `xlMissingItemsDefault`.
pub(super) const XL_MISSING_ITEMS_DEFAULT: i32 = -1;

/// The most items without data that a cache can keep.
const LARGEST_MISSING_ITEMS_LIMIT: i32 = 1_048_576;

/// A value for `MissingItemsLimit`, `None` for the one that leaves it to Excel.
pub(super) fn missing_items_limit(value: &OmValue, label: &str) -> OmResult<Option<u32>> {
    let limit = integer_arg(value, label)?;
    if !(XL_MISSING_ITEMS_DEFAULT..=LARGEST_MISSING_ITEMS_LIMIT).contains(&limit) {
        return Err(refused(label, "is out of range"));
    }
    Ok(u32::try_from(limit).ok())
}

impl ExcelRuntime {
    /// The parts of the caches in the order that the workbook lists them in.
    pub(super) fn pivot_cache_uris(&self, workbook: WorkbookHandle) -> OmResult<Vec<String>> {
        let parts = self
            .runtime_workbook(workbook)?
            .loaded
            .pivot_cache_parts()?;
        Ok(parts.into_iter().map(|(_, part)| part).collect())
    }

    /// The place of a cache among those of the workbook, if it is still there.
    pub(super) fn ensure_pivot_cache(
        &self,
        workbook: WorkbookHandle,
        part_uri: &str,
    ) -> OmResult<usize> {
        let parts = self.pivot_cache_uris(workbook)?;
        let place = parts.iter().position(|part| part == part_uri);
        place.ok_or_else(|| not_found("the pivot cache does not exist any more"))
    }

    pub(super) fn pivot_cache_item(
        &mut self,
        workbook: WorkbookHandle,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let index = index_of(args, "PivotCaches.Item")?;
        let parts = self.pivot_cache_uris(workbook)?;
        let part = &parts[position(index, "PivotCaches.Item Index", parts.len())?];
        Ok(self.pivot_object(workbook, PivotPart::Cache(part.as_str().into())))
    }

    pub(super) fn pivot_caches_member(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Item" | "_Default" => self.pivot_cache_item(workbook, args),
            "Create" | "Add" => self.new_pivot_cache(workbook, member, args),
            "Count" => {
                no_arguments("PivotCaches.Count", args)?;
                Ok(number(self.pivot_cache_uris(workbook)?.len() as u32))
            }
            "Parent" => {
                no_arguments("PivotCaches.Parent", args)?;
                let kind = RuntimeObjectKind::Workbook { workbook };
                Ok(OmValue::Object(self.register_object(kind)))
            }
            _ => Err(OmError::unsupported(format!(
                "PivotCaches.{member} is not implemented"
            ))),
        }
    }

    pub(super) fn pivot_cache_member(
        &mut self,
        workbook: WorkbookHandle,
        part_uri: &str,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotCache.{member}");
        no_arguments(&label, args)?;
        let place = self.ensure_pivot_cache(workbook, part_uri)?;
        if member == "Parent" {
            let kind = RuntimeObjectKind::Workbook { workbook };
            return Ok(OmValue::Object(self.register_object(kind)));
        }
        if member == "Refresh" {
            self.refresh_pivot_cache(workbook, part_uri)?;
            return Ok(OmValue::Empty);
        }
        let runtime = self.runtime_workbook(workbook)?;
        let cache = runtime.pivot_cache(part_uri)?;
        Ok(match member {
            "Index" => number(place as u32 + 1),
            "RecordCount" => number(cache.record_count.unwrap_or(0)),
            "SourceType" => number(source_type(&cache.source)),
            "SourceData" => {
                let source = runtime.loaded.current_pivot_source(part_uri)?;
                OmValue::Text(self.pivot_source_text(&source)?)
            }
            "RefreshDate" => match cache.refreshed_date {
                Some(date) => number(date),
                None => return Err(OmError::invalid_state(format!("{label} is not known"))),
            },
            "RefreshName" => super::text_or_empty(cache.refreshed_by.as_ref()),
            "RefreshOnFileOpen" => OmValue::Bool(cache.refresh_on_load),
            "EnableRefresh" => OmValue::Bool(cache.enable_refresh),
            "SaveData" => OmValue::Bool(cache.save_data),
            "MissingItemsLimit" => match cache.missing_items_limit {
                Some(limit) => number(limit),
                None => number(XL_MISSING_ITEMS_DEFAULT),
            },
            "OLAP" => {
                let mut fields = cache.fields.iter();
                let has_hierarchies = fields.any(|field| field.name.starts_with('['));
                OmValue::Bool(cache.source == PivotSource::External && has_hierarchies)
            }
            _ => {
                return Err(OmError::unsupported(format!("{label} is not implemented")));
            }
        })
    }

    /// The source of a pivot cache as `SourceData` gives it: a name, or a reference in R1C1
    /// notation.
    pub(super) fn pivot_source_text(&self, source: &PivotSource) -> OmResult<String> {
        match source {
            PivotSource::Name { name, sheet: None } => Ok(name.clone()),
            PivotSource::Name {
                name,
                sheet: Some(sheet),
            } => Ok(format!("{}!{name}", sheet_text(sheet))),
            PivotSource::Cells { sheet, reference } => {
                let rect = crate::calc::parse_rect_a1(reference)?;
                let (first, last) = (
                    format!("R{}C{}", rect.row_first, rect.col_first),
                    format!("R{}C{}", rect.row_last, rect.col_last),
                );
                Ok(format!("{}!{first}:{last}", sheet_text(sheet)))
            }
            _ => Err(OmError::unsupported(
                "the source of a pivot cache is only given for cells of the same workbook",
            )),
        }
    }
}
