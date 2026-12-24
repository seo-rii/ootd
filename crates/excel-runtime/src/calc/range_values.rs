//! The stored values of a range, read once per calculation cycle.
//!
//! Workbooks repeat conditional sums and lookups over the same range in thousands of cells, often
//! over whole columns. The first reader keeps the range's nonblank values, and an index by value
//! when it looks for equal ones, for every later formula of the cycle.

use super::*;
use std::cell::OnceCell;
use std::collections::HashMap;
use std::rc::Rc;

/// Kept ranges are dropped together once they hold this many values.
const MAX_KEPT_VALUES: usize = 1 << 22;

pub(super) type RangeKey = (SheetId, u32, u32, u32, u32);

/// The ranges one calculation cycle has read.
#[derive(Debug, Default)]
pub(super) struct RangeCache {
    ranges: HashMap<RangeKey, Rc<RangeValues>>,
    kept_values: usize,
}

impl RangeCache {
    fn insert(&mut self, key: RangeKey, values: &Rc<RangeValues>) {
        if self.kept_values + values.len() > MAX_KEPT_VALUES {
            self.clear();
        }
        self.kept_values += values.len();
        self.ranges.insert(key, Rc::clone(values));
    }

    pub(super) fn clear(&mut self) {
        self.ranges.clear();
        self.kept_values = 0;
    }
}

/// A cell value as lookups for equal values see it: text without case, and text that reads as a
/// number as that number.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(super) enum ValueKey {
    Number(u64),
    Text(String),
    Bool(bool),
    Error(String),
}

impl ValueKey {
    pub(super) fn number(value: f64) -> Self {
        // Both zeros are equal.
        Self::Number(if value == 0.0 { 0 } else { value.to_bits() })
    }

    /// The key of a cell value, or `None` for a blank.
    pub(super) fn of(value: &CellValue, context: &CalcContext) -> Option<Self> {
        Some(match value {
            CellValue::Blank => return None,
            CellValue::Number(number) => Self::number(*number),
            CellValue::Bool(value) => Self::Bool(*value),
            CellValue::Error(error) => Self::Error(error.as_lexical_str().to_string()),
            CellValue::Text(_) | CellValue::IsoDateTime(_) | CellValue::RichText(_) => {
                let text = value.as_text().unwrap_or_default();
                match numeric_text(text, context) {
                    Some(number) => Self::number(number),
                    None => Self::Text(text.to_lowercase()),
                }
            }
        })
    }

    /// The key of a cell value whose text stays text, or `None` for a blank.
    pub(super) fn exact(value: &CellValue) -> Option<Self> {
        Some(match value {
            CellValue::Blank => return None,
            CellValue::Number(number) => Self::number(*number),
            CellValue::Bool(value) => Self::Bool(*value),
            CellValue::Error(error) => Self::Error(error.as_lexical_str().to_string()),
            CellValue::Text(_) | CellValue::IsoDateTime(_) | CellValue::RichText(_) => {
                Self::Text(value.as_text().unwrap_or_default().to_lowercase())
            }
        })
    }
}

/// The number that text such as `5`, `5%`, or `1/31/2024` reads as.
pub(super) fn numeric_text(text: &str, context: &CalcContext) -> Option<f64> {
    if text.len() > 64 || !text.bytes().any(|byte| byte.is_ascii_digit()) {
        return None;
    }
    formula_value_text(context.date_system(), context.locale(), text).ok()
}

/// The nonblank values of a range in row order, with their offsets from its first cell.
#[derive(Debug)]
pub(super) struct RangeValues {
    offsets: Vec<u64>,
    values: Vec<CellValue>,
    index: OnceCell<HashMap<ValueKey, Vec<u32>>>,
}

impl RangeValues {
    /// The values of a computed array.
    pub(super) fn from_values(values: impl IntoIterator<Item = CellValue>) -> Self {
        let (offsets, values) = values
            .into_iter()
            .enumerate()
            .filter(|(_, value)| !matches!(value, CellValue::Blank))
            .map(|(offset, value)| (offset as u64, value))
            .unzip();
        Self {
            offsets,
            values,
            index: OnceCell::new(),
        }
    }

    /// The offsets and values from an offset on, in row order.
    pub(super) fn iter_from(&self, offset: u64) -> impl Iterator<Item = (u64, &CellValue)> {
        let start = self.offsets.partition_point(|stored| *stored < offset);
        self.offsets[start..]
            .iter()
            .copied()
            .zip(self.values[start..].iter())
    }

    pub(super) fn len(&self) -> usize {
        self.offsets.len()
    }

    /// The offsets and values, in row order.
    pub(super) fn iter(&self) -> impl Iterator<Item = (u64, &CellValue)> {
        self.offsets.iter().copied().zip(self.values.iter())
    }

    pub(super) fn entry(&self, position: u32) -> (u64, &CellValue) {
        (
            self.offsets[position as usize],
            &self.values[position as usize],
        )
    }

    /// The value at an offset, or `None` for a blank cell.
    pub(super) fn get(&self, offset: u64) -> Option<&CellValue> {
        let position = self.offsets.binary_search(&offset).ok()?;
        self.values.get(position)
    }

    /// The positions of the values equal to `key`, in row order.
    pub(super) fn equal_to(&self, key: &ValueKey, context: &CalcContext) -> &[u32] {
        self.index
            .get_or_init(|| {
                let mut index = HashMap::<ValueKey, Vec<u32>>::new();
                for (position, value) in self.values.iter().enumerate() {
                    if let Some(key) = ValueKey::of(value, context) {
                        index.entry(key).or_default().push(position as u32);
                    }
                }
                index
            })
            .get(key)
            .map_or(&[], Vec::as_slice)
    }
}

impl FormulaEvaluator<'_> {
    /// The nonblank values of a range. An error in a cell is its value here; only a circular
    /// reference fails the read.
    pub(super) fn range_values(
        &mut self,
        sheet_id: SheetId,
        rect: Rect,
    ) -> Result<Rc<RangeValues>, FormulaEvalError> {
        let key = (
            sheet_id,
            rect.row_first,
            rect.col_first,
            rect.row_last,
            rect.col_last,
        );
        if let Some(values) = self.context.ranges().borrow().ranges.get(&key) {
            return Ok(Rc::clone(values));
        }
        let worksheet = self
            .state
            .formula_sheet_data(sheet_id)
            .ok_or(FormulaEvalError::Ref)?;
        let columns = rect.col_first..=rect.col_last;
        let height = rect.height() as usize;
        // Rows are read one by one unless walking every cell of the rows in between is less work.
        let stored: Vec<(u32, u32)> = if height.saturating_mul(8) < worksheet.cells.len() {
            (rect.row_first..=rect.row_last)
                .flat_map(|row| {
                    worksheet
                        .cells
                        .range((row, rect.col_first)..=(row, rect.col_last))
                })
                .map(|(coordinates, _)| *coordinates)
                .collect()
        } else {
            worksheet
                .cells
                .range((rect.row_first, rect.col_first)..=(rect.row_last, rect.col_last))
                .map(|(coordinates, _)| *coordinates)
                .filter(|(_, col)| columns.contains(col))
                .collect()
        };
        let width = u64::from(rect.width());
        let mut offsets = Vec::with_capacity(stored.len());
        let mut values = Vec::with_capacity(stored.len());
        for (row, col) in stored {
            let value = match self.cell_value_or_blank(sheet_id, row, col) {
                Ok(CellValue::Blank) => continue,
                Ok(value) => value,
                Err(FormulaEvalError::Circular) => return Err(FormulaEvalError::Circular),
                Err(error) => error.into_cell_value().ok_or(error)?,
            };
            offsets.push(u64::from(row - rect.row_first) * width + u64::from(col - rect.col_first));
            values.push(value);
        }
        let values = Rc::new(RangeValues {
            offsets,
            values,
            index: OnceCell::new(),
        });
        // Iterative calculation reads values that change within the cycle, and a formula that is
        // set aside may have read values that are not final.
        if !self.context.iterative() && !self.walk.is_set_aside() {
            self.context.ranges().borrow_mut().insert(key, &values);
        }
        Ok(values)
    }
}
