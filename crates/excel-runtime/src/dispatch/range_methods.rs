use super::super::{
    BTreeMap, BTreeSet, CellError, CellShiftDirection, CellValue, EXCEL_MAX_COLUMN_INDEX,
    EXCEL_MAX_ROW_INDEX, ExcelRuntime, FormulaSource, OmError, OmErrorCode, OmResult, OmValue,
    Ordering, RangeArea, RangeProjection, RangeRef, RangeSet, Rect, RegexBuilder, RuntimeClipboard,
    RuntimeFindState, RuntimeObjectKind, SheetScope, WorkbookCalculationState, WorkbookHandle,
    WorksheetData, XL_COPY, XL_CUT, XL_DOWN, XL_FIND_LOOK_IN_FORMULAS, XL_FIND_LOOK_IN_VALUES,
    XL_GUESS, XL_LOOK_AT_PART, XL_LOOK_AT_WHOLE, XL_NO, XL_PASTE_ALL, XL_PASTE_ALL_EXCEPT_BORDERS,
    XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS, XL_PASTE_ALL_USING_SOURCE_THEME,
    XL_PASTE_COLUMN_WIDTHS, XL_PASTE_COMMENTS, XL_PASTE_FORMATS, XL_PASTE_FORMULAS,
    XL_PASTE_FORMULAS_AND_NUMBER_FORMATS, XL_PASTE_SPECIAL_OPERATION_ADD,
    XL_PASTE_SPECIAL_OPERATION_DIVIDE, XL_PASTE_SPECIAL_OPERATION_MULTIPLY,
    XL_PASTE_SPECIAL_OPERATION_NONE, XL_PASTE_SPECIAL_OPERATION_SUBTRACT, XL_PASTE_VALIDATION,
    XL_PASTE_VALUES, XL_PASTE_VALUES_AND_NUMBER_FORMATS, XL_PINYIN, XL_SEARCH_BY_COLUMNS,
    XL_SEARCH_BY_ROWS, XL_SEARCH_NEXT, XL_SEARCH_PREVIOUS, XL_SHIFT_DOWN, XL_SHIFT_TO_LEFT,
    XL_SHIFT_TO_RIGHT, XL_SHIFT_UP, XL_SORT_ASCENDING, XL_SORT_COLUMNS, XL_SORT_DESCENDING,
    XL_SORT_LABELS, XL_SORT_NORMAL, XL_SORT_ROWS, XL_SORT_TEXT_AS_NUMBERS, XL_SORT_VALUES,
    XL_STROKE, XL_TO_LEFT, XL_TO_RIGHT, XL_UP, XL_YES, coerce_optional_bool_arg,
    coerce_positive_index, coerce_u32_arg, find_cell_value_text, om_value_is_omitted,
    parse_rect_a1, shift_formula_a1_references, validate_copy_picture_args,
};

impl ExcelRuntime {
    pub(crate) fn dispatch_invoke_range(
        &mut self,
        workbook: WorkbookHandle,
        range: RangeSet,
        projection: RangeProjection,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if matches!(member, "Find" | "FindNext" | "FindPrevious") {
            self.focus_member_supported("Range", member, false)?;
            let (sheet_id, rects) = Self::range_set_single_sheet_rects(&range)?;
            match member {
                "Find" => {
                    if args.is_empty() || args.len() > 9 {
                        return Err(OmError::invalid_argument(
                            "Range.Find expects What and optional After, LookIn, LookAt, SearchOrder, SearchDirection, MatchCase, MatchByte, and SearchFormat arguments",
                        ));
                    }
                    let default_after = (rects[0].row_first, rects[0].col_first);
                    let after_cell = self.coerce_range_find_after_cell(
                        workbook,
                        &range,
                        args.get(1),
                        default_after,
                        "Range.Find",
                    )?;
                    let look_in = Self::coerce_range_find_enum(
                        args.get(2),
                        XL_FIND_LOOK_IN_VALUES,
                        "Range.Find LookIn",
                        &[XL_FIND_LOOK_IN_FORMULAS, XL_FIND_LOOK_IN_VALUES],
                    )?;
                    let look_at = Self::coerce_range_find_enum(
                        args.get(3),
                        XL_LOOK_AT_PART,
                        "Range.Find LookAt",
                        &[XL_LOOK_AT_WHOLE, XL_LOOK_AT_PART],
                    )?;
                    let search_order = Self::coerce_range_find_enum(
                        args.get(4),
                        XL_SEARCH_BY_ROWS,
                        "Range.Find SearchOrder",
                        &[XL_SEARCH_BY_ROWS, XL_SEARCH_BY_COLUMNS],
                    )?;
                    let search_direction = Self::coerce_range_find_enum(
                        args.get(5),
                        XL_SEARCH_NEXT,
                        "Range.Find SearchDirection",
                        &[XL_SEARCH_NEXT, XL_SEARCH_PREVIOUS],
                    )?;
                    let match_case = args
                        .get(6)
                        .map(|value| coerce_optional_bool_arg(value, false, "Range.Find MatchCase"))
                        .transpose()?
                        .unwrap_or(false);
                    let _match_byte = args
                        .get(7)
                        .map(|value| coerce_optional_bool_arg(value, false, "Range.Find MatchByte"))
                        .transpose()?
                        .unwrap_or(false);
                    let search_format = args
                        .get(8)
                        .map(|value| {
                            coerce_optional_bool_arg(value, false, "Range.Find SearchFormat")
                        })
                        .transpose()?
                        .unwrap_or(false);
                    if search_format {
                        return Err(OmError::unsupported(
                            "Range.Find SearchFormat is not implemented",
                        ));
                    }

                    let mut find_state = RuntimeFindState {
                        workbook,
                        range: range.clone(),
                        what: Self::coerce_range_scalar_text(&args[0], "Range.Find What")?,
                        look_in,
                        look_at,
                        search_order,
                        match_case,
                        last_match: None,
                    };
                    let found_cell = self.find_range_cell(
                        workbook,
                        &range,
                        after_cell,
                        &find_state,
                        search_direction,
                    )?;
                    find_state.last_match = found_cell;
                    self.find_state = Some(find_state);
                    return Ok(found_cell
                        .map(|(row, col)| {
                            OmValue::Object(
                                self.register_range_handle(
                                    workbook,
                                    sheet_id,
                                    Rect::single_cell(row, col),
                                )
                                .0,
                            )
                        })
                        .unwrap_or(OmValue::Empty));
                }
                "FindNext" | "FindPrevious" => {
                    if args.len() > 1 {
                        return Err(OmError::invalid_argument(format!(
                            "Range.{member} accepts at most one After argument"
                        )));
                    }
                    let mut find_state = self.find_state.clone().ok_or_else(|| {
                        OmError::invalid_state(format!(
                            "Range.{member} requires a prior Range.Find call"
                        ))
                    })?;
                    if find_state.workbook != workbook || find_state.range != range {
                        return Err(OmError::invalid_state(format!(
                            "Range.{member} requires the same range as the prior Range.Find call"
                        )));
                    }
                    let after_cell = self.coerce_range_find_after_cell(
                        workbook,
                        &range,
                        args.first(),
                        find_state
                            .last_match
                            .unwrap_or((rects[0].row_first, rects[0].col_first)),
                        &format!("Range.{member}"),
                    )?;
                    let search_direction = if member == "FindNext" {
                        XL_SEARCH_NEXT
                    } else {
                        XL_SEARCH_PREVIOUS
                    };
                    let found_cell = self.find_range_cell(
                        workbook,
                        &range,
                        after_cell,
                        &find_state,
                        search_direction,
                    )?;
                    find_state.last_match = found_cell;
                    self.find_state = Some(find_state);
                    return Ok(found_cell
                        .map(|(row, col)| {
                            OmValue::Object(
                                self.register_range_handle(
                                    workbook,
                                    sheet_id,
                                    Rect::single_cell(row, col),
                                )
                                .0,
                            )
                        })
                        .unwrap_or(OmValue::Empty));
                }
                _ => unreachable!("member was matched before dispatch"),
            }
        }

        if member == "Replace" {
            self.focus_member_supported("Range", member, false)?;
            if args.len() < 2 || args.len() > 8 {
                return Err(OmError::invalid_argument(
                    "Range.Replace expects What, Replacement, and optional LookAt, SearchOrder, MatchCase, MatchByte, SearchFormat, and ReplaceFormat arguments",
                ));
            }
            let what = Self::coerce_range_scalar_text(&args[0], "Range.Replace What")?;
            let replacement =
                Self::coerce_range_scalar_text(&args[1], "Range.Replace Replacement")?;
            let look_at = Self::coerce_range_find_enum(
                args.get(2),
                XL_LOOK_AT_PART,
                "Range.Replace LookAt",
                &[XL_LOOK_AT_WHOLE, XL_LOOK_AT_PART],
            )?;
            let _search_order = Self::coerce_range_find_enum(
                args.get(3),
                XL_SEARCH_BY_ROWS,
                "Range.Replace SearchOrder",
                &[XL_SEARCH_BY_ROWS, XL_SEARCH_BY_COLUMNS],
            )?;
            let match_case = args
                .get(4)
                .map(|value| coerce_optional_bool_arg(value, false, "Range.Replace MatchCase"))
                .transpose()?
                .unwrap_or(false);
            let _match_byte = args
                .get(5)
                .map(|value| coerce_optional_bool_arg(value, false, "Range.Replace MatchByte"))
                .transpose()?
                .unwrap_or(false);
            let search_format = args
                .get(6)
                .map(|value| coerce_optional_bool_arg(value, false, "Range.Replace SearchFormat"))
                .transpose()?
                .unwrap_or(false);
            let replace_format = args
                .get(7)
                .map(|value| coerce_optional_bool_arg(value, false, "Range.Replace ReplaceFormat"))
                .transpose()?
                .unwrap_or(false);
            if search_format || replace_format {
                return Err(OmError::unsupported(
                    "Range.Replace SearchFormat and ReplaceFormat are not implemented",
                ));
            }

            let part_regex = if look_at == XL_LOOK_AT_PART && !what.is_empty() {
                Some(
                    RegexBuilder::new(&regex::escape(&what))
                        .case_insensitive(!match_case)
                        .build()
                        .map_err(|error| {
                            OmError::invalid_argument(format!(
                                "Range.Replace pattern is invalid: {error}"
                            ))
                        })?,
                )
            } else {
                None
            };
            let replace_candidate = |candidate: &str| -> Option<String> {
                if what.is_empty() {
                    return candidate.is_empty().then(|| replacement.clone());
                }
                if look_at == XL_LOOK_AT_WHOLE {
                    let matched = if match_case {
                        candidate == what
                    } else {
                        candidate.to_lowercase() == what.to_lowercase()
                    };
                    return matched.then(|| replacement.clone());
                }
                let regex = part_regex
                    .as_ref()
                    .expect("part regex should exist for non-empty partial replace");
                if !regex.is_match(candidate) {
                    return None;
                }
                Some(
                    regex
                        .replace_all(candidate, |_: &regex::Captures<'_>| replacement.as_str())
                        .into_owned(),
                )
            };

            let (sheet_id, rects) = Self::range_set_single_sheet_rects(&range)?;
            let replacements = {
                let runtime = self.runtime_workbook(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let worksheet = runtime.loaded.state.worksheet_data_for_sheet(sheet_id)?;
                let mut replacements = BTreeMap::new();
                for rect in rects {
                    for row in rect.row_first..=rect.row_last {
                        for col in rect.col_first..=rect.col_last {
                            let key = (row, col);
                            let next_cell = match worksheet.cells.get(&key) {
                                Some(cell) => {
                                    let candidate = if let Some(formula) = cell.formula.as_ref() {
                                        format!("={}", formula.text)
                                    } else {
                                        find_cell_value_text(&cell.value)
                                    };
                                    let Some(next_text) = replace_candidate(&candidate) else {
                                        continue;
                                    };
                                    let mut next_cell = cell.clone();
                                    if let Some(next_formula) = next_text.strip_prefix('=') {
                                        if cell
                                            .formula
                                            .as_ref()
                                            .is_some_and(|formula| formula.text == next_formula)
                                        {
                                            continue;
                                        }
                                        let is_r1c1 = cell
                                            .formula
                                            .as_ref()
                                            .is_some_and(|formula| formula.is_r1c1);
                                        next_cell.value = CellValue::Blank;
                                        next_cell.formula = Some(FormulaSource {
                                            text: next_formula.to_string(),
                                            is_r1c1,
                                        });
                                    } else {
                                        next_cell.value = if next_text.is_empty() {
                                            CellValue::Blank
                                        } else {
                                            CellValue::Text(next_text)
                                        };
                                        next_cell.formula = None;
                                    }
                                    (!(matches!(next_cell.value, CellValue::Blank)
                                        && next_cell.formula.is_none()
                                        && next_cell.style_id.is_none()))
                                    .then_some(next_cell)
                                }
                                None => {
                                    let Some(next_text) = replace_candidate("") else {
                                        continue;
                                    };
                                    if next_text.is_empty() {
                                        continue;
                                    }
                                    Some(excel_model::CellData {
                                        value: CellValue::Text(next_text),
                                        formula: None,
                                        style_id: None,
                                    })
                                }
                            };
                            if worksheet.cells.get(&key) != next_cell.as_ref() {
                                replacements.insert(key, next_cell);
                            }
                        }
                    }
                }
                replacements
            };
            let replaced_any = {
                let runtime = self.runtime_workbook_mut(workbook)?;
                let replaced_any = runtime
                    .loaded
                    .state
                    .replace_cells_with_change(sheet_id, replacements)?;
                if replaced_any {
                    runtime.mark_semantic_dirty();
                }
                replaced_any
            };
            if replaced_any {
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
            }
            return Ok(OmValue::Bool(replaced_any));
        }

        if matches!(member, "FillDown" | "FillRight" | "FillUp" | "FillLeft") {
            if !args.is_empty() {
                return Err(OmError::invalid_argument(format!(
                    "Range.{member} does not accept arguments"
                )));
            }
            let (sheet_id, rects) = Self::range_set_single_sheet_rects(&range)?;
            let (source_keys, replacements) = {
                let runtime = self.runtime_workbook(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let original_cells = &runtime
                    .loaded
                    .state
                    .worksheet_data_for_sheet(sheet_id)?
                    .cells;
                let mut staged_cells: BTreeMap<(u32, u32), Option<excel_model::CellData>> =
                    BTreeMap::new();
                let mut source_keys = BTreeSet::new();
                for rect in rects {
                    match member {
                        "FillDown" => {
                            let mut source_cells = Vec::with_capacity(rect.width() as usize);
                            for col in rect.col_first..=rect.col_last {
                                let key = (rect.row_first, col);
                                source_keys.insert(key);
                                source_cells.push(
                                    staged_cells
                                        .get(&key)
                                        .cloned()
                                        .unwrap_or_else(|| original_cells.get(&key).cloned()),
                                );
                            }
                            if rect.height() > 1 {
                                for row in (rect.row_first + 1)..=rect.row_last {
                                    for (index, col) in (rect.col_first..=rect.col_last).enumerate()
                                    {
                                        let key = (row, col);
                                        let next_cell = match source_cells[index].clone() {
                                            Some(mut cell) => {
                                                if let Some(formula) = cell.formula.as_mut()
                                                    && !formula.is_r1c1
                                                {
                                                    formula.text = shift_formula_a1_references(
                                                        &formula.text,
                                                        i64::from(row) - i64::from(rect.row_first),
                                                        0,
                                                    );
                                                }
                                                Some(cell)
                                            }
                                            None => staged_cells
                                                .get(&key)
                                                .cloned()
                                                .unwrap_or_else(|| {
                                                    original_cells.get(&key).cloned()
                                                })
                                                .and_then(|existing| {
                                                    existing.style_id.map(|_| {
                                                        let mut cell = existing;
                                                        cell.value = CellValue::Blank;
                                                        cell.formula = None;
                                                        cell
                                                    })
                                                }),
                                        };
                                        staged_cells.insert(key, next_cell);
                                    }
                                }
                            }
                        }
                        "FillRight" => {
                            let mut source_cells = Vec::with_capacity(rect.height() as usize);
                            for row in rect.row_first..=rect.row_last {
                                let key = (row, rect.col_first);
                                source_keys.insert(key);
                                source_cells.push(
                                    staged_cells
                                        .get(&key)
                                        .cloned()
                                        .unwrap_or_else(|| original_cells.get(&key).cloned()),
                                );
                            }
                            if rect.width() > 1 {
                                for (index, row) in (rect.row_first..=rect.row_last).enumerate() {
                                    for col in (rect.col_first + 1)..=rect.col_last {
                                        let key = (row, col);
                                        let next_cell = match source_cells[index].clone() {
                                            Some(mut cell) => {
                                                if let Some(formula) = cell.formula.as_mut()
                                                    && !formula.is_r1c1
                                                {
                                                    formula.text = shift_formula_a1_references(
                                                        &formula.text,
                                                        0,
                                                        i64::from(col) - i64::from(rect.col_first),
                                                    );
                                                }
                                                Some(cell)
                                            }
                                            None => staged_cells
                                                .get(&key)
                                                .cloned()
                                                .unwrap_or_else(|| {
                                                    original_cells.get(&key).cloned()
                                                })
                                                .and_then(|existing| {
                                                    existing.style_id.map(|_| {
                                                        let mut cell = existing;
                                                        cell.value = CellValue::Blank;
                                                        cell.formula = None;
                                                        cell
                                                    })
                                                }),
                                        };
                                        staged_cells.insert(key, next_cell);
                                    }
                                }
                            }
                        }
                        "FillUp" => {
                            let mut source_cells = Vec::with_capacity(rect.width() as usize);
                            for col in rect.col_first..=rect.col_last {
                                let key = (rect.row_last, col);
                                source_keys.insert(key);
                                source_cells.push(
                                    staged_cells
                                        .get(&key)
                                        .cloned()
                                        .unwrap_or_else(|| original_cells.get(&key).cloned()),
                                );
                            }
                            if rect.height() > 1 {
                                for row in rect.row_first..rect.row_last {
                                    for (index, col) in (rect.col_first..=rect.col_last).enumerate()
                                    {
                                        let key = (row, col);
                                        let next_cell = match source_cells[index].clone() {
                                            Some(mut cell) => {
                                                if let Some(formula) = cell.formula.as_mut()
                                                    && !formula.is_r1c1
                                                {
                                                    formula.text = shift_formula_a1_references(
                                                        &formula.text,
                                                        i64::from(row) - i64::from(rect.row_last),
                                                        0,
                                                    );
                                                }
                                                Some(cell)
                                            }
                                            None => staged_cells
                                                .get(&key)
                                                .cloned()
                                                .unwrap_or_else(|| {
                                                    original_cells.get(&key).cloned()
                                                })
                                                .and_then(|existing| {
                                                    existing.style_id.map(|_| {
                                                        let mut cell = existing;
                                                        cell.value = CellValue::Blank;
                                                        cell.formula = None;
                                                        cell
                                                    })
                                                }),
                                        };
                                        staged_cells.insert(key, next_cell);
                                    }
                                }
                            }
                        }
                        "FillLeft" => {
                            let mut source_cells = Vec::with_capacity(rect.height() as usize);
                            for row in rect.row_first..=rect.row_last {
                                let key = (row, rect.col_last);
                                source_keys.insert(key);
                                source_cells.push(
                                    staged_cells
                                        .get(&key)
                                        .cloned()
                                        .unwrap_or_else(|| original_cells.get(&key).cloned()),
                                );
                            }
                            if rect.width() > 1 {
                                for (index, row) in (rect.row_first..=rect.row_last).enumerate() {
                                    for col in rect.col_first..rect.col_last {
                                        let key = (row, col);
                                        let next_cell = match source_cells[index].clone() {
                                            Some(mut cell) => {
                                                if let Some(formula) = cell.formula.as_mut()
                                                    && !formula.is_r1c1
                                                {
                                                    formula.text = shift_formula_a1_references(
                                                        &formula.text,
                                                        0,
                                                        i64::from(col) - i64::from(rect.col_last),
                                                    );
                                                }
                                                Some(cell)
                                            }
                                            None => staged_cells
                                                .get(&key)
                                                .cloned()
                                                .unwrap_or_else(|| {
                                                    original_cells.get(&key).cloned()
                                                })
                                                .and_then(|existing| {
                                                    existing.style_id.map(|_| {
                                                        let mut cell = existing;
                                                        cell.value = CellValue::Blank;
                                                        cell.formula = None;
                                                        cell
                                                    })
                                                }),
                                        };
                                        staged_cells.insert(key, next_cell);
                                    }
                                }
                            }
                        }
                        _ => unreachable!("Range fill member should be recognized"),
                    }
                }
                (source_keys, staged_cells)
            };
            {
                let runtime = self.runtime_workbook_mut(workbook)?;
                let changed = runtime.loaded.state.fill_cells_with_change(
                    sheet_id,
                    source_keys,
                    replacements,
                )?;
                if changed {
                    runtime.mark_semantic_dirty();
                }
            }
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;
            return Ok(OmValue::Empty);
        }

        if range.areas().len() != 1 {
            self.focus_member_supported("Range", member, false)?;
            match member {
                "Item" => {
                    let [index] = args else {
                        return Err(OmError::invalid_argument(
                            "Range.Item expects a single index for multi-area ranges",
                        ));
                    };
                    let index = coerce_u32_arg(index, "Range.Item index")?;
                    if index == 0 {
                        return Err(OmError::invalid_argument(
                            "Range.Item index is out of bounds",
                        ));
                    }
                    match projection {
                        RangeProjection::Rows | RangeProjection::Columns => {
                            let (sheet_id, rect) = Self::range_set_first_area(&range)?;
                            let item_rect = match projection {
                                RangeProjection::Rows => {
                                    if index > rect.height() {
                                        return Err(OmError::invalid_argument(
                                            "Range.Item row index is out of bounds",
                                        ));
                                    }
                                    Rect {
                                        row_first: rect.row_first + index - 1,
                                        row_last: rect.row_first + index - 1,
                                        col_first: rect.col_first,
                                        col_last: rect.col_last,
                                    }
                                }
                                RangeProjection::Columns => {
                                    if index > rect.width() {
                                        return Err(OmError::invalid_argument(
                                            "Range.Item column index is out of bounds",
                                        ));
                                    }
                                    Rect {
                                        row_first: rect.row_first,
                                        row_last: rect.row_last,
                                        col_first: rect.col_first + index - 1,
                                        col_last: rect.col_first + index - 1,
                                    }
                                }
                                RangeProjection::Cells => {
                                    unreachable!("cells projection is handled by the outer match")
                                }
                            };
                            return Ok(OmValue::Object(
                                self.register_range_handle(workbook, sheet_id, item_rect).0,
                            ));
                        }
                        RangeProjection::Cells => {
                            let mut zero_based = u64::from(index - 1);
                            for area in range.areas() {
                                let SheetScope::Single(sheet_id) = area.scope else {
                                    return Err(OmError::unsupported(
                                        "3D range handles are not supported by this operation yet",
                                    ));
                                };
                                let area_cell_count = area.checked_cell_count()?;
                                if zero_based < area_cell_count {
                                    let row_offset =
                                        (zero_based / u64::from(area.rect.width())) as u32;
                                    let col_offset =
                                        (zero_based % u64::from(area.rect.width())) as u32;
                                    return Ok(OmValue::Object(
                                        self.register_range_handle(
                                            workbook,
                                            sheet_id,
                                            Rect::single_cell(
                                                area.rect.row_first + row_offset,
                                                area.rect.col_first + col_offset,
                                            ),
                                        )
                                        .0,
                                    ));
                                }
                                zero_based -= area_cell_count;
                            }
                        }
                    }
                    return Err(OmError::invalid_argument(
                        "Range.Item index is out of bounds",
                    ));
                }
                "Calculate" => {
                    if !args.is_empty() {
                        return Err(OmError::invalid_argument(
                            "Range.Calculate does not accept arguments",
                        ));
                    }
                    let (sheet_id, rects) = Self::range_set_single_sheet_rects(&range)?;
                    for rect in rects {
                        self.calculate_sheet_formulas(workbook, sheet_id, Some(rect))?;
                    }
                    self.record_calculation_snapshot(
                        workbook,
                        WorkbookCalculationState::PartiallyCalculated,
                    )?;
                    return Ok(OmValue::Empty);
                }
                "Select" => {
                    if !args.is_empty() {
                        return Err(OmError::invalid_argument(
                            "Range.Select does not accept arguments",
                        ));
                    }
                    self.set_range_selection(workbook, range, "Range.Select")?;
                    return Ok(OmValue::Empty);
                }
                "CopyPicture" => {
                    validate_copy_picture_args(args, 2, "Range.CopyPicture")?;
                    self.set_headless_copy_mode();
                    return Ok(OmValue::Empty);
                }
                "Offset" => {
                    let coerce_offset = |value: &OmValue, label: &str| -> OmResult<i32> {
                        match value {
                            OmValue::Missing | OmValue::Empty | OmValue::Null => Ok(0),
                            OmValue::Number(number) => {
                                if !number.is_finite()
                                    || number.fract() != 0.0
                                    || *number < i32::MIN as f64
                                    || *number > i32::MAX as f64
                                {
                                    return Err(OmError::invalid_argument(format!(
                                        "{label} must be a whole number"
                                    )));
                                }
                                Ok(*number as i32)
                            }
                            _ => Err(OmError::type_mismatch(format!(
                                "{label} must be numeric when provided"
                            ))),
                        }
                    };
                    let translate_axis =
                        |value: u32, offset: i32, max: u32, label: &str| -> OmResult<u32> {
                            let translated = i64::from(value) + i64::from(offset);
                            if !(1..=i64::from(max)).contains(&translated) {
                                return Err(OmError::invalid_argument(format!(
                                    "{label} moves the range outside worksheet bounds"
                                )));
                            }
                            Ok(translated as u32)
                        };

                    let (row_offset, column_offset) = match args {
                        [] => (0, 0),
                        [row_offset] => (coerce_offset(row_offset, "Range.Offset row offset")?, 0),
                        [row_offset, column_offset] => (
                            coerce_offset(row_offset, "Range.Offset row offset")?,
                            coerce_offset(column_offset, "Range.Offset column offset")?,
                        ),
                        _ => {
                            return Err(OmError::invalid_argument(
                                "Range.Offset expects optional row and column offsets",
                            ));
                        }
                    };
                    let mut areas = Vec::with_capacity(range.len());
                    for area in range.areas() {
                        if matches!(area.scope, SheetScope::Multi3D { .. }) {
                            return Err(OmError::unsupported(
                                "3D range handles are not supported by this operation yet",
                            ));
                        }
                        areas.push(RangeArea::new(
                            area.scope,
                            Rect {
                                row_first: translate_axis(
                                    area.rect.row_first,
                                    row_offset,
                                    EXCEL_MAX_ROW_INDEX,
                                    "Range.Offset row offset",
                                )?,
                                row_last: translate_axis(
                                    area.rect.row_last,
                                    row_offset,
                                    EXCEL_MAX_ROW_INDEX,
                                    "Range.Offset row offset",
                                )?,
                                col_first: translate_axis(
                                    area.rect.col_first,
                                    column_offset,
                                    EXCEL_MAX_COLUMN_INDEX,
                                    "Range.Offset column offset",
                                )?,
                                col_last: translate_axis(
                                    area.rect.col_last,
                                    column_offset,
                                    EXCEL_MAX_COLUMN_INDEX,
                                    "Range.Offset column offset",
                                )?,
                            },
                        )?);
                    }
                    let handle = self.register_projected_range_set_handle(
                        workbook,
                        RangeSet::new(range.workbook_id(), areas)?,
                        projection,
                    );
                    return Ok(OmValue::Object(handle.0));
                }
                "Resize" => {
                    let coerce_size =
                        |value: &OmValue, default: u32, label: &str| -> OmResult<u32> {
                            match value {
                                OmValue::Missing | OmValue::Empty | OmValue::Null => Ok(default),
                                OmValue::Number(number) => coerce_positive_index(*number, label),
                                _ => Err(OmError::type_mismatch(format!(
                                    "{label} must be numeric when provided"
                                ))),
                            }
                        };

                    let mut areas = Vec::with_capacity(range.len());
                    for area in range.areas() {
                        if matches!(area.scope, SheetScope::Multi3D { .. }) {
                            return Err(OmError::unsupported(
                                "3D range handles are not supported by this operation yet",
                            ));
                        }
                        let (row_size, column_size) = match args {
                            [] => (area.rect.height(), area.rect.width()),
                            [row_size] => (
                                coerce_size(row_size, area.rect.height(), "Range.Resize row size")?,
                                area.rect.width(),
                            ),
                            [row_size, column_size] => (
                                coerce_size(row_size, area.rect.height(), "Range.Resize row size")?,
                                coerce_size(
                                    column_size,
                                    area.rect.width(),
                                    "Range.Resize column size",
                                )?,
                            ),
                            _ => {
                                return Err(OmError::invalid_argument(
                                    "Range.Resize expects optional row and column sizes",
                                ));
                            }
                        };
                        let row_last =
                            area.rect
                                .row_first
                                .checked_add(row_size - 1)
                                .ok_or_else(|| {
                                    OmError::invalid_argument(
                                        "Range.Resize row size overflows worksheet bounds",
                                    )
                                })?;
                        if row_last > EXCEL_MAX_ROW_INDEX {
                            return Err(OmError::invalid_argument(
                                "Range.Resize row size overflows worksheet bounds",
                            ));
                        }
                        let col_last = area
                            .rect
                            .col_first
                            .checked_add(column_size - 1)
                            .ok_or_else(|| {
                                OmError::invalid_argument(
                                    "Range.Resize column size overflows worksheet bounds",
                                )
                            })?;
                        if col_last > EXCEL_MAX_COLUMN_INDEX {
                            return Err(OmError::invalid_argument(
                                "Range.Resize column size overflows worksheet bounds",
                            ));
                        }
                        areas.push(RangeArea::new(
                            area.scope,
                            Rect {
                                row_first: area.rect.row_first,
                                row_last,
                                col_first: area.rect.col_first,
                                col_last,
                            },
                        )?);
                    }
                    let handle = self.register_projected_range_set_handle(
                        workbook,
                        RangeSet::new(range.workbook_id(), areas)?,
                        projection,
                    );
                    return Ok(OmValue::Object(handle.0));
                }
                "End" => {
                    let (sheet_id, rect) = Self::range_set_first_area(&range)?;
                    let handle =
                        self.register_projected_range_handle(workbook, sheet_id, rect, projection);
                    return self.dispatch_invoke(handle.0, member, args);
                }
                "ClearContents" => {
                    if !args.is_empty() {
                        return Err(OmError::invalid_argument(
                            "Range.ClearContents does not accept arguments",
                        ));
                    }
                    let range_ref = RangeRef::try_from(&range)?;
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    if runtime
                        .loaded
                        .state
                        .clear_range_contents_with_change(&range_ref)?
                    {
                        runtime.mark_semantic_dirty();
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                "Clear" => {
                    if !args.is_empty() {
                        return Err(OmError::invalid_argument(
                            "Range.Clear does not accept arguments",
                        ));
                    }
                    let range_ref = RangeRef::try_from(&range)?;
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    if runtime.loaded.state.clear_range_with_change(&range_ref)? {
                        runtime.mark_semantic_dirty();
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                "ClearFormats" => {
                    if !args.is_empty() {
                        return Err(OmError::invalid_argument(
                            "Range.ClearFormats does not accept arguments",
                        ));
                    }
                    let range_ref = RangeRef::try_from(&range)?;
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    if runtime
                        .loaded
                        .state
                        .clear_range_formats_with_change(&range_ref)?
                    {
                        runtime.mark_semantic_dirty();
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                _ => {}
            }
        }
        if matches!(member, "Copy" | "Cut") {
            let destination = match args {
                [] | [OmValue::Missing] | [OmValue::Empty] | [OmValue::Null] => None,
                [OmValue::Object(destination)] => Some(*destination),
                [_] => {
                    return Err(OmError::type_mismatch(format!(
                        "Range.{member} Destination expects a Range object"
                    )));
                }
                _ => {
                    return Err(OmError::invalid_argument(format!(
                        "Range.{member} accepts at most one Destination argument"
                    )));
                }
            };

            if destination.is_none() {
                let mode = if member == "Copy" { XL_COPY } else { XL_CUT };
                self.cut_copy_mode = Some(mode);
                self.clipboard = Some(RuntimeClipboard {
                    mode,
                    workbook,
                    range: range.clone(),
                });
                return Ok(OmValue::Empty);
            }
            if range.areas().len() != 1 {
                return Err(OmError::unsupported(format!(
                    "Range.{member} with a Destination requires a single-area source range for cell materialization"
                )));
            }
        }
        let (sheet_id, rect) = Self::range_set_single_area(&range)?;
        self.focus_member_supported("Range", member, false)?;
        match member {
            "Item" => {
                let item_rect = match args {
                    [index] => {
                        let index = coerce_u32_arg(index, "Range.Item index")?;
                        if index == 0 {
                            return Err(OmError::invalid_argument(
                                "Range.Item index is out of bounds",
                            ));
                        }
                        match projection {
                            RangeProjection::Rows => {
                                if index > rect.height() {
                                    return Err(OmError::invalid_argument(
                                        "Range.Item row index is out of bounds",
                                    ));
                                }
                                Rect {
                                    row_first: rect.row_first + index - 1,
                                    row_last: rect.row_first + index - 1,
                                    col_first: rect.col_first,
                                    col_last: rect.col_last,
                                }
                            }
                            RangeProjection::Columns => {
                                if index > rect.width() {
                                    return Err(OmError::invalid_argument(
                                        "Range.Item column index is out of bounds",
                                    ));
                                }
                                Rect {
                                    row_first: rect.row_first,
                                    row_last: rect.row_last,
                                    col_first: rect.col_first + index - 1,
                                    col_last: rect.col_first + index - 1,
                                }
                            }
                            RangeProjection::Cells => {
                                let cell_count = rect.checked_cell_count()?;
                                if u64::from(index) > cell_count {
                                    return Err(OmError::invalid_argument(
                                        "Range.Item index is out of bounds",
                                    ));
                                }
                                let zero_based = u64::from(index - 1);
                                let row_offset = (zero_based / u64::from(rect.width())) as u32;
                                let col_offset = (zero_based % u64::from(rect.width())) as u32;
                                Rect::single_cell(
                                    rect.row_first + row_offset,
                                    rect.col_first + col_offset,
                                )
                            }
                        }
                    }
                    [row_index, column_index] => {
                        let row_index = coerce_u32_arg(row_index, "Range.Item row index")?;
                        let column_index = coerce_u32_arg(column_index, "Range.Item column index")?;
                        if row_index == 0 {
                            return Err(OmError::invalid_argument(
                                "Range.Item row index is out of bounds",
                            ));
                        }
                        if column_index == 0 {
                            return Err(OmError::invalid_argument(
                                "Range.Item column index is out of bounds",
                            ));
                        }
                        if row_index > rect.height() {
                            return Err(OmError::invalid_argument(
                                "Range.Item row index is out of bounds",
                            ));
                        }
                        if column_index > rect.width() {
                            return Err(OmError::invalid_argument(
                                "Range.Item column index is out of bounds",
                            ));
                        }
                        Rect::single_cell(
                            rect.row_first + row_index - 1,
                            rect.col_first + column_index - 1,
                        )
                    }
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Item expects an index and optional column index",
                        ));
                    }
                };
                Ok(OmValue::Object(
                    self.register_range_handle(workbook, sheet_id, item_rect).0,
                ))
            }
            "Offset" => {
                let coerce_offset = |value: &OmValue, label: &str| -> OmResult<i32> {
                    match value {
                        OmValue::Missing | OmValue::Empty | OmValue::Null => Ok(0),
                        OmValue::Number(number) => {
                            if !number.is_finite()
                                || number.fract() != 0.0
                                || *number < i32::MIN as f64
                                || *number > i32::MAX as f64
                            {
                                return Err(OmError::invalid_argument(format!(
                                    "{label} must be a whole number"
                                )));
                            }
                            Ok(*number as i32)
                        }
                        _ => Err(OmError::type_mismatch(format!(
                            "{label} must be numeric when provided"
                        ))),
                    }
                };
                let translate_axis =
                    |value: u32, offset: i32, max: u32, label: &str| -> OmResult<u32> {
                        let translated = i64::from(value) + i64::from(offset);
                        if !(1..=i64::from(max)).contains(&translated) {
                            return Err(OmError::invalid_argument(format!(
                                "{label} moves the range outside worksheet bounds"
                            )));
                        }
                        Ok(translated as u32)
                    };

                let (row_offset, column_offset) = match args {
                    [] => (0, 0),
                    [row_offset] => (coerce_offset(row_offset, "Range.Offset row offset")?, 0),
                    [row_offset, column_offset] => (
                        coerce_offset(row_offset, "Range.Offset row offset")?,
                        coerce_offset(column_offset, "Range.Offset column offset")?,
                    ),
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Offset expects optional row and column offsets",
                        ));
                    }
                };
                let offset_rect = Rect {
                    row_first: translate_axis(
                        rect.row_first,
                        row_offset,
                        EXCEL_MAX_ROW_INDEX,
                        "Range.Offset row offset",
                    )?,
                    row_last: translate_axis(
                        rect.row_last,
                        row_offset,
                        EXCEL_MAX_ROW_INDEX,
                        "Range.Offset row offset",
                    )?,
                    col_first: translate_axis(
                        rect.col_first,
                        column_offset,
                        EXCEL_MAX_COLUMN_INDEX,
                        "Range.Offset column offset",
                    )?,
                    col_last: translate_axis(
                        rect.col_last,
                        column_offset,
                        EXCEL_MAX_COLUMN_INDEX,
                        "Range.Offset column offset",
                    )?,
                };
                Ok(OmValue::Object(
                    self.register_projected_range_handle(
                        workbook,
                        sheet_id,
                        offset_rect,
                        projection,
                    )
                    .0,
                ))
            }
            "Resize" => {
                let coerce_size = |value: &OmValue, default: u32, label: &str| -> OmResult<u32> {
                    match value {
                        OmValue::Missing | OmValue::Empty | OmValue::Null => Ok(default),
                        OmValue::Number(number) => coerce_positive_index(*number, label),
                        _ => Err(OmError::type_mismatch(format!(
                            "{label} must be numeric when provided"
                        ))),
                    }
                };

                let (row_size, column_size) = match args {
                    [] => (rect.height(), rect.width()),
                    [row_size] => (
                        coerce_size(row_size, rect.height(), "Range.Resize row size")?,
                        rect.width(),
                    ),
                    [row_size, column_size] => (
                        coerce_size(row_size, rect.height(), "Range.Resize row size")?,
                        coerce_size(column_size, rect.width(), "Range.Resize column size")?,
                    ),
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Resize expects optional row and column sizes",
                        ));
                    }
                };
                let row_last = rect.row_first.checked_add(row_size - 1).ok_or_else(|| {
                    OmError::invalid_argument("Range.Resize row size overflows worksheet bounds")
                })?;
                if row_last > EXCEL_MAX_ROW_INDEX {
                    return Err(OmError::invalid_argument(
                        "Range.Resize row size overflows worksheet bounds",
                    ));
                }
                let col_last = rect.col_first.checked_add(column_size - 1).ok_or_else(|| {
                    OmError::invalid_argument("Range.Resize column size overflows worksheet bounds")
                })?;
                if col_last > EXCEL_MAX_COLUMN_INDEX {
                    return Err(OmError::invalid_argument(
                        "Range.Resize column size overflows worksheet bounds",
                    ));
                }
                let resized_rect = Rect {
                    row_first: rect.row_first,
                    row_last,
                    col_first: rect.col_first,
                    col_last,
                };
                Ok(OmValue::Object(
                    self.register_projected_range_handle(
                        workbook,
                        sheet_id,
                        resized_rect,
                        projection,
                    )
                    .0,
                ))
            }
            "End" => {
                let [direction] = args else {
                    return Err(OmError::invalid_argument(
                        "Range.End expects a single XlDirection argument",
                    ));
                };
                let OmValue::Number(direction) = direction else {
                    return Err(OmError::type_mismatch(
                        "Range.End Direction expects a numeric XlDirection value",
                    ));
                };
                if !direction.is_finite()
                    || direction.fract() != 0.0
                    || *direction < i32::MIN as f64
                    || *direction > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Range.End Direction expects an integral XlDirection value",
                    ));
                }
                let (row_delta, col_delta, row_limit, col_limit) = match *direction as i32 {
                    XL_DOWN => (1i32, 0i32, EXCEL_MAX_ROW_INDEX, rect.col_first),
                    XL_UP => (-1, 0, 1, rect.col_first),
                    XL_TO_RIGHT => (0, 1, rect.row_first, EXCEL_MAX_COLUMN_INDEX),
                    XL_TO_LEFT => (0, -1, rect.row_first, 1),
                    other => {
                        return Err(OmError::unsupported(format!(
                            "Range.End Direction {other} is not implemented"
                        )));
                    }
                };
                let (row, col) = {
                    let worksheet = self
                        .runtime_workbook(workbook)?
                        .loaded
                        .state
                        .worksheet_data_for_sheet(sheet_id)?;
                    let has_content = |row: u32, col: u32| {
                        worksheet.cells.get(&(row, col)).is_some_and(|cell| {
                            cell.formula.is_some() || !matches!(cell.value, CellValue::Blank)
                        })
                    };
                    let start_has_content = has_content(rect.row_first, rect.col_first);
                    let mut row = rect.row_first;
                    let mut col = rect.col_first;

                    loop {
                        if (row_delta > 0 && row == row_limit)
                            || (row_delta < 0 && row == row_limit)
                            || (col_delta > 0 && col == col_limit)
                            || (col_delta < 0 && col == col_limit)
                        {
                            break;
                        }
                        let next_row = if row_delta == 0 {
                            row
                        } else {
                            (i64::from(row) + i64::from(row_delta)) as u32
                        };
                        let next_col = if col_delta == 0 {
                            col
                        } else {
                            (i64::from(col) + i64::from(col_delta)) as u32
                        };
                        let next_has_content = has_content(next_row, next_col);
                        if start_has_content && !next_has_content {
                            break;
                        }
                        row = next_row;
                        col = next_col;
                        if !start_has_content && next_has_content {
                            break;
                        }
                    }
                    (row, col)
                };

                Ok(OmValue::Object(
                    self.register_range_handle(workbook, sheet_id, Rect::single_cell(row, col))
                        .0,
                ))
            }
            "Sort" => {
                if args.len() > 15 {
                    return Err(OmError::invalid_argument(
                        "Range.Sort accepts at most Key1, Order1, Key2, Type, Order2, Key3, Order3, Header, OrderCustom, MatchCase, Orientation, SortMethod, DataOption1, DataOption2, and DataOption3 arguments",
                    ));
                }
                let order1 = Self::coerce_range_find_enum(
                    args.get(1),
                    XL_SORT_ASCENDING,
                    "Range.Sort Order1",
                    &[XL_SORT_ASCENDING, XL_SORT_DESCENDING],
                )?;
                let _sort_type = Self::coerce_range_find_enum(
                    args.get(3),
                    XL_SORT_VALUES,
                    "Range.Sort Type",
                    &[XL_SORT_VALUES, XL_SORT_LABELS],
                )?;
                let header = Self::coerce_range_find_enum(
                    args.get(7),
                    XL_NO,
                    "Range.Sort Header",
                    &[XL_YES, XL_NO, XL_GUESS],
                )?;
                match args.get(8) {
                    None => {}
                    Some(value) if om_value_is_omitted(value) => {}
                    Some(OmValue::Number(order_custom)) => {
                        if !order_custom.is_finite()
                            || order_custom.fract() != 0.0
                            || *order_custom < i32::MIN as f64
                            || *order_custom > i32::MAX as f64
                        {
                            return Err(OmError::invalid_argument(
                                "Range.Sort OrderCustom expects an integral custom list offset",
                            ));
                        }
                        if *order_custom as i32 != 1 {
                            return Err(OmError::unsupported(
                                "Range.Sort OrderCustom custom list offsets other than 1 are not implemented",
                            ));
                        }
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Range.Sort OrderCustom expects a numeric custom list offset when provided",
                        ));
                    }
                }
                let match_case = args
                    .get(9)
                    .map(|value| coerce_optional_bool_arg(value, false, "Range.Sort MatchCase"))
                    .transpose()?
                    .unwrap_or(false);
                let orientation = Self::coerce_range_find_enum(
                    args.get(10),
                    XL_SORT_ROWS,
                    "Range.Sort Orientation",
                    &[XL_SORT_COLUMNS, XL_SORT_ROWS],
                )?;
                let _sort_method = Self::coerce_range_find_enum(
                    args.get(11),
                    XL_PINYIN,
                    "Range.Sort SortMethod",
                    &[XL_PINYIN, XL_STROKE],
                )?;

                let parse_key_rect = |value: Option<&OmValue>,
                                      label: &str|
                 -> OmResult<Option<Rect>> {
                    match value {
                        None => Ok(None),
                        Some(value) if om_value_is_omitted(value) => Ok(None),
                        Some(OmValue::Object(handle)) => {
                            let RuntimeObjectKind::Range {
                                workbook: key_workbook,
                                range: key_range,
                                ..
                            } = self.runtime_object(*handle)?
                            else {
                                return Err(OmError::type_mismatch(format!(
                                    "Range.Sort {label} expects a Range object or A1 reference"
                                )));
                            };
                            if key_range.areas().len() != 1 {
                                return Err(OmError::unsupported(format!(
                                    "Range.Sort {label} requires a single-area key range"
                                )));
                            }
                            let (key_sheet_id, key_rect) = Self::range_set_single_area(&key_range)?;
                            if key_workbook != workbook || key_sheet_id != sheet_id {
                                return Err(OmError::invalid_argument(format!(
                                    "Range.Sort {label} must belong to the sorted worksheet"
                                )));
                            }
                            Ok(Some(key_rect))
                        }
                        Some(OmValue::Text(reference)) => {
                            Ok(Some(parse_rect_a1(reference).map_err(|_| {
                                OmError::invalid_argument(format!(
                                    "Range.Sort {label} text must be an A1 range reference"
                                ))
                            })?))
                        }
                        Some(_) => Err(OmError::type_mismatch(format!(
                            "Range.Sort {label} expects a Range object or A1 reference"
                        ))),
                    }
                };
                let key1_rect = parse_key_rect(args.first(), "Key1")?;
                let key2_rect = parse_key_rect(args.get(2), "Key2")?;
                let data_option1 = Self::coerce_range_find_enum(
                    args.get(12),
                    XL_SORT_NORMAL,
                    "Range.Sort DataOption1",
                    &[XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS],
                )?;
                let order2 = if key2_rect.is_some() {
                    Self::coerce_range_find_enum(
                        args.get(4),
                        XL_SORT_ASCENDING,
                        "Range.Sort Order2",
                        &[XL_SORT_ASCENDING, XL_SORT_DESCENDING],
                    )?
                } else {
                    if args.get(4).is_some_and(|value| !om_value_is_omitted(value)) {
                        return Err(OmError::invalid_argument("Range.Sort Order2 requires Key2"));
                    }
                    XL_SORT_ASCENDING
                };
                let data_option2 = if key2_rect.is_some() {
                    Self::coerce_range_find_enum(
                        args.get(13),
                        XL_SORT_NORMAL,
                        "Range.Sort DataOption2",
                        &[XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS],
                    )?
                } else {
                    if args
                        .get(13)
                        .is_some_and(|value| !om_value_is_omitted(value))
                    {
                        return Err(OmError::invalid_argument(
                            "Range.Sort DataOption2 requires Key2",
                        ));
                    }
                    XL_SORT_NORMAL
                };
                let key3_rect = parse_key_rect(args.get(5), "Key3")?;
                let order3 = if key3_rect.is_some() {
                    Self::coerce_range_find_enum(
                        args.get(6),
                        XL_SORT_ASCENDING,
                        "Range.Sort Order3",
                        &[XL_SORT_ASCENDING, XL_SORT_DESCENDING],
                    )?
                } else {
                    if args.get(6).is_some_and(|value| !om_value_is_omitted(value)) {
                        return Err(OmError::invalid_argument("Range.Sort Order3 requires Key3"));
                    }
                    XL_SORT_ASCENDING
                };
                let data_option3 = if key3_rect.is_some() {
                    Self::coerce_range_find_enum(
                        args.get(14),
                        XL_SORT_NORMAL,
                        "Range.Sort DataOption3",
                        &[XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS],
                    )?
                } else {
                    if args
                        .get(14)
                        .is_some_and(|value| !om_value_is_omitted(value))
                    {
                        return Err(OmError::invalid_argument(
                            "Range.Sort DataOption3 requires Key3",
                        ));
                    }
                    XL_SORT_NORMAL
                };
                let key_rects = [
                    (key1_rect, order1, data_option1, "Key1"),
                    (key2_rect, order2, data_option2, "Key2"),
                    (key3_rect, order3, data_option3, "Key3"),
                ];

                let source_cells = {
                    let runtime = self.runtime_workbook(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    runtime
                        .loaded
                        .state
                        .worksheet_data_for_sheet(sheet_id)?
                        .cells
                        .clone()
                };
                let compare_cells = |left: Option<&excel_model::CellData>,
                                     right: Option<&excel_model::CellData>,
                                     order: i32,
                                     data_option: i32|
                 -> Ordering {
                    let left_value = left.map(|cell| &cell.value).unwrap_or(&CellValue::Blank);
                    let right_value = right.map(|cell| &cell.value).unwrap_or(&CellValue::Blank);
                    let left_blank = matches!(left_value, CellValue::Blank);
                    let right_blank = matches!(right_value, CellValue::Blank);
                    if left_blank && right_blank {
                        return Ordering::Equal;
                    }
                    if left_blank {
                        return Ordering::Greater;
                    }
                    if right_blank {
                        return Ordering::Less;
                    }
                    let value_rank = |value: &CellValue| -> i32 {
                        match value {
                            CellValue::Number(_) => 0,
                            CellValue::Text(_)
                            | CellValue::IsoDateTime(_)
                            | CellValue::RichText(_) => 1,
                            CellValue::Bool(_) => 2,
                            CellValue::Error(_) => 3,
                            CellValue::Blank => 4,
                        }
                    };
                    let error_rank = |error: &CellError| -> i32 {
                        match error {
                            CellError::Null => 0,
                            CellError::Div0 => 1,
                            CellError::Value => 2,
                            CellError::Ref => 3,
                            CellError::Name => 4,
                            CellError::Num => 5,
                            CellError::NA => 6,
                            CellError::GettingData => 7,
                            CellError::Spill => 8,
                            CellError::Calc => 9,
                            CellError::Field => 10,
                            CellError::Blocked => 11,
                            CellError::Busy => 12,
                            CellError::Connect => 13,
                            CellError::Python => 14,
                            CellError::Timeout => 15,
                            CellError::Unknown | CellError::UnknownLexical(_) => 16,
                        }
                    };
                    let numeric_sort_value = |value: &CellValue| -> Option<f64> {
                        match value {
                            CellValue::Number(number) => Some(*number),
                            CellValue::Text(text) if data_option == XL_SORT_TEXT_AS_NUMBERS => {
                                text.trim().parse::<f64>().ok()
                            }
                            CellValue::RichText(text) if data_option == XL_SORT_TEXT_AS_NUMBERS => {
                                text.as_str().trim().parse::<f64>().ok()
                            }
                            _ => None,
                        }
                    };
                    if data_option == XL_SORT_TEXT_AS_NUMBERS {
                        match (
                            numeric_sort_value(left_value),
                            numeric_sort_value(right_value),
                        ) {
                            (Some(left), Some(right)) => {
                                let mut ordering =
                                    left.partial_cmp(&right).unwrap_or(Ordering::Equal);
                                if order == XL_SORT_DESCENDING {
                                    ordering = ordering.reverse();
                                }
                                return ordering;
                            }
                            (Some(_), None) => return Ordering::Less,
                            (None, Some(_)) => return Ordering::Greater,
                            (None, None) => {}
                        }
                    }
                    let mut ordering = if let (Some(left), Some(right)) =
                        (left_value.as_text(), right_value.as_text())
                    {
                        if match_case {
                            left.cmp(right)
                        } else {
                            left.to_lowercase().cmp(&right.to_lowercase())
                        }
                    } else {
                        match (left_value, right_value) {
                            (CellValue::Number(left), CellValue::Number(right)) => {
                                left.partial_cmp(right).unwrap_or(Ordering::Equal)
                            }
                            (CellValue::Bool(left), CellValue::Bool(right)) => left.cmp(right),
                            (CellValue::Error(left), CellValue::Error(right)) => {
                                error_rank(left).cmp(&error_rank(right))
                            }
                            _ => {
                                let adjusted_rank = |value: &CellValue| -> i32 {
                                    if numeric_sort_value(value).is_some() {
                                        0
                                    } else {
                                        value_rank(value)
                                    }
                                };
                                adjusted_rank(left_value).cmp(&adjusted_rank(right_value))
                            }
                        }
                    };
                    if order == XL_SORT_DESCENDING {
                        ordering = ordering.reverse();
                    }
                    ordering
                };
                let cell_contains_text = |row: u32, col: u32| -> bool {
                    source_cells.get(&(row, col)).is_some_and(|cell| {
                                matches!(&cell.value, CellValue::Text(text) if !text.trim().is_empty())
                                    || matches!(&cell.value, CellValue::RichText(text) if !text.as_str().trim().is_empty())
                            })
                };
                let cell_contains_non_text_data = |row: u32, col: u32| -> bool {
                    source_cells.get(&(row, col)).is_some_and(|cell| {
                        matches!(
                            cell.value,
                            CellValue::Number(_) | CellValue::Bool(_) | CellValue::Error(_)
                        )
                    })
                };
                let guess_row_header = || -> bool {
                    if rect.row_first >= rect.row_last {
                        return false;
                    }
                    let header_has_text = (rect.col_first..=rect.col_last)
                        .any(|col| cell_contains_text(rect.row_first, col));
                    let body_has_non_text_data = (rect.row_first + 1..=rect.row_last).any(|row| {
                        (rect.col_first..=rect.col_last)
                            .any(|col| cell_contains_non_text_data(row, col))
                    });
                    header_has_text && body_has_non_text_data
                };
                let guess_column_header = || -> bool {
                    if rect.col_first >= rect.col_last {
                        return false;
                    }
                    let header_has_text = (rect.row_first..=rect.row_last)
                        .any(|row| cell_contains_text(row, rect.col_first));
                    let body_has_non_text_data = (rect.col_first + 1..=rect.col_last).any(|col| {
                        (rect.row_first..=rect.row_last)
                            .any(|row| cell_contains_non_text_data(row, col))
                    });
                    header_has_text && body_has_non_text_data
                };

                let replacements = if orientation == XL_SORT_ROWS {
                    let row_first =
                        if header == XL_YES || (header == XL_GUESS && guess_row_header()) {
                            rect.row_first.saturating_add(1)
                        } else {
                            rect.row_first
                        };
                    if row_first >= rect.row_last {
                        return Ok(OmValue::Empty);
                    }
                    let mut key_columns = Vec::new();
                    for (key_rect, order, data_option, label) in key_rects {
                        let key_col = match key_rect {
                            Some(key_rect) => {
                                if key_rect.width() != 1 {
                                    return Err(OmError::invalid_argument(format!(
                                        "Range.Sort {label} must be a single column for row sorting"
                                    )));
                                }
                                if key_rect.col_first < rect.col_first
                                    || key_rect.col_first > rect.col_last
                                    || key_rect.row_last < rect.row_first
                                    || key_rect.row_first > rect.row_last
                                {
                                    return Err(OmError::invalid_argument(format!(
                                        "Range.Sort {label} must intersect the sorted range"
                                    )));
                                }
                                key_rect.col_first
                            }
                            None if label == "Key1" => rect.col_first,
                            None => continue,
                        };
                        key_columns.push((key_col, order, data_option));
                    }
                    let mut sorted_rows = (row_first..=rect.row_last).collect::<Vec<_>>();
                    sorted_rows.sort_by(|left, right| {
                        for (key_col, order, data_option) in &key_columns {
                            let ordering = compare_cells(
                                source_cells.get(&(*left, *key_col)),
                                source_cells.get(&(*right, *key_col)),
                                *order,
                                *data_option,
                            );
                            if ordering != Ordering::Equal {
                                return ordering;
                            }
                        }
                        left.cmp(right)
                    });
                    let mut replacements = BTreeMap::new();
                    for (offset, source_row) in sorted_rows.iter().enumerate() {
                        let destination_row = row_first + offset as u32;
                        for col in rect.col_first..=rect.col_last {
                            let destination_key = (destination_row, col);
                            let next_cell = source_cells.get(&(*source_row, col)).cloned();
                            if source_cells.get(&destination_key) != next_cell.as_ref() {
                                replacements.insert(destination_key, next_cell);
                            }
                        }
                    }
                    replacements
                } else {
                    let col_first =
                        if header == XL_YES || (header == XL_GUESS && guess_column_header()) {
                            rect.col_first.saturating_add(1)
                        } else {
                            rect.col_first
                        };
                    if col_first >= rect.col_last {
                        return Ok(OmValue::Empty);
                    }
                    let mut key_rows = Vec::new();
                    for (key_rect, order, data_option, label) in key_rects {
                        let key_row = match key_rect {
                            Some(key_rect) => {
                                if key_rect.height() != 1 {
                                    return Err(OmError::invalid_argument(format!(
                                        "Range.Sort {label} must be a single row for column sorting"
                                    )));
                                }
                                if key_rect.row_first < rect.row_first
                                    || key_rect.row_first > rect.row_last
                                    || key_rect.col_last < rect.col_first
                                    || key_rect.col_first > rect.col_last
                                {
                                    return Err(OmError::invalid_argument(format!(
                                        "Range.Sort {label} must intersect the sorted range"
                                    )));
                                }
                                key_rect.row_first
                            }
                            None if label == "Key1" => rect.row_first,
                            None => continue,
                        };
                        key_rows.push((key_row, order, data_option));
                    }
                    let mut sorted_cols = (col_first..=rect.col_last).collect::<Vec<_>>();
                    sorted_cols.sort_by(|left, right| {
                        for (key_row, order, data_option) in &key_rows {
                            let ordering = compare_cells(
                                source_cells.get(&(*key_row, *left)),
                                source_cells.get(&(*key_row, *right)),
                                *order,
                                *data_option,
                            );
                            if ordering != Ordering::Equal {
                                return ordering;
                            }
                        }
                        left.cmp(right)
                    });
                    let mut replacements = BTreeMap::new();
                    for (offset, source_col) in sorted_cols.iter().enumerate() {
                        let destination_col = col_first + offset as u32;
                        for row in rect.row_first..=rect.row_last {
                            let destination_key = (row, destination_col);
                            let next_cell = source_cells.get(&(row, *source_col)).cloned();
                            if source_cells.get(&destination_key) != next_cell.as_ref() {
                                replacements.insert(destination_key, next_cell);
                            }
                        }
                    }
                    replacements
                };
                let changed = {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    let changed = runtime
                        .loaded
                        .state
                        .rearrange_cells_with_change(sheet_id, replacements)?;
                    if changed {
                        runtime.mark_semantic_dirty();
                    }
                    changed
                };
                if changed {
                    self.find_state = None;
                }
                Ok(OmValue::Empty)
            }
            "Delete" => {
                let shift = match args {
                    [] | [OmValue::Missing] | [OmValue::Empty] | [OmValue::Null] => {
                        if rect.row_first == 1
                            && rect.row_last == EXCEL_MAX_ROW_INDEX
                            && (rect.col_first != 1 || rect.col_last != EXCEL_MAX_COLUMN_INDEX)
                        {
                            XL_SHIFT_TO_LEFT
                        } else {
                            XL_SHIFT_UP
                        }
                    }
                    [OmValue::Number(shift)] => {
                        if !shift.is_finite()
                            || shift.fract() != 0.0
                            || *shift < i32::MIN as f64
                            || *shift > i32::MAX as f64
                        {
                            return Err(OmError::invalid_argument(
                                "Range.Delete Shift expects an integral XlDeleteShiftDirection value",
                            ));
                        }
                        *shift as i32
                    }
                    [_] => {
                        return Err(OmError::type_mismatch(
                            "Range.Delete Shift expects a numeric XlDeleteShiftDirection value when provided",
                        ));
                    }
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Delete accepts at most one Shift argument",
                        ));
                    }
                };
                let changed = {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let direction = match shift {
                        XL_SHIFT_UP => CellShiftDirection::Up,
                        XL_SHIFT_TO_LEFT => CellShiftDirection::Left,
                        other => {
                            return Err(OmError::unsupported(format!(
                                "Range.Delete Shift {other} is not implemented"
                            )));
                        }
                    };
                    // Refuse, before the model changes, an edit whose recorded shift the
                    // worksheet snapshot (hyperlinks, comment anchors) cannot follow.
                    if let (Some(shift), Some(parts)) = (
                        runtime.loaded.state.structural_shift_for(rect, direction),
                        runtime.loaded.worksheet_support_parts.get(&sheet_id),
                    ) {
                        let mut parts = parts.clone();
                        for &recorded in &runtime
                            .loaded
                            .state
                            .worksheet_data_for_sheet(sheet_id)?
                            .structural_shifts
                        {
                            parts.apply_structural_shift(recorded)?;
                        }
                        parts.apply_structural_shift(shift)?;
                    }
                    let changed = runtime
                        .loaded
                        .state
                        .shift_cells_with_change(sheet_id, rect, direction)?;
                    if changed {
                        runtime.mark_semantic_dirty();
                    }
                    changed
                };
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Insert" => {
                let shift = match args {
                    [] | [OmValue::Missing] | [OmValue::Empty] | [OmValue::Null] => {
                        if rect.row_first == 1
                            && rect.row_last == EXCEL_MAX_ROW_INDEX
                            && (rect.col_first != 1 || rect.col_last != EXCEL_MAX_COLUMN_INDEX)
                        {
                            XL_SHIFT_TO_RIGHT
                        } else {
                            XL_SHIFT_DOWN
                        }
                    }
                    [OmValue::Number(shift)] => {
                        if !shift.is_finite()
                            || shift.fract() != 0.0
                            || *shift < i32::MIN as f64
                            || *shift > i32::MAX as f64
                        {
                            return Err(OmError::invalid_argument(
                                "Range.Insert Shift expects an integral XlInsertShiftDirection value",
                            ));
                        }
                        *shift as i32
                    }
                    [_] => {
                        return Err(OmError::type_mismatch(
                            "Range.Insert Shift expects a numeric XlInsertShiftDirection value when provided",
                        ));
                    }
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Insert accepts at most one Shift argument",
                        ));
                    }
                };
                let changed = {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let direction = match shift {
                        XL_SHIFT_DOWN => CellShiftDirection::Down,
                        XL_SHIFT_TO_RIGHT => CellShiftDirection::Right,
                        other => {
                            return Err(OmError::unsupported(format!(
                                "Range.Insert Shift {other} is not implemented"
                            )));
                        }
                    };
                    // Refuse, before the model changes, an edit whose recorded shift the
                    // worksheet snapshot (hyperlinks, comment anchors) cannot follow.
                    if let (Some(shift), Some(parts)) = (
                        runtime.loaded.state.structural_shift_for(rect, direction),
                        runtime.loaded.worksheet_support_parts.get(&sheet_id),
                    ) {
                        let mut parts = parts.clone();
                        for &recorded in &runtime
                            .loaded
                            .state
                            .worksheet_data_for_sheet(sheet_id)?
                            .structural_shifts
                        {
                            parts.apply_structural_shift(recorded)?;
                        }
                        parts.apply_structural_shift(shift)?;
                    }
                    let changed = runtime
                        .loaded
                        .state
                        .shift_cells_with_change(sheet_id, rect, direction)?;
                    if changed {
                        runtime.mark_semantic_dirty();
                    }
                    changed
                };
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Copy" => {
                let destination = match args {
                    [] | [OmValue::Missing] | [OmValue::Empty] | [OmValue::Null] => None,
                    [OmValue::Object(destination)] => Some(*destination),
                    [_] => {
                        return Err(OmError::type_mismatch(
                            "Range.Copy Destination expects a Range object",
                        ));
                    }
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Copy accepts at most one Destination argument",
                        ));
                    }
                };

                let Some(destination) = destination else {
                    self.cut_copy_mode = Some(XL_COPY);
                    self.clipboard = Some(RuntimeClipboard {
                        mode: XL_COPY,
                        workbook,
                        range: range.clone(),
                    });
                    return Ok(OmValue::Empty);
                };

                let RuntimeObjectKind::Range {
                    workbook: destination_workbook,
                    range: destination_range,
                    ..
                } = self.runtime_object(destination)?
                else {
                    return Err(OmError::type_mismatch(
                        "Range.Copy Destination expects a Range object",
                    ));
                };
                if destination_range.areas().len() != 1 {
                    return Err(OmError::unsupported(
                        "Range.Copy Destination requires a single-area range for cell materialization",
                    ));
                }
                let (destination_sheet_id, destination_rect) =
                    Self::range_set_single_area(&destination_range)?;

                let target_rect = if destination_rect.height() == 1 && destination_rect.width() == 1
                {
                    let row_last = destination_rect
                        .row_first
                        .checked_add(rect.height() - 1)
                        .ok_or_else(|| {
                            OmError::invalid_argument(
                                "Range.Copy Destination overflows worksheet rows",
                            )
                        })?;
                    let col_last = destination_rect
                        .col_first
                        .checked_add(rect.width() - 1)
                        .ok_or_else(|| {
                            OmError::invalid_argument(
                                "Range.Copy Destination overflows worksheet columns",
                            )
                        })?;
                    if row_last > EXCEL_MAX_ROW_INDEX {
                        return Err(OmError::invalid_argument(
                            "Range.Copy Destination overflows worksheet rows",
                        ));
                    }
                    if col_last > EXCEL_MAX_COLUMN_INDEX {
                        return Err(OmError::invalid_argument(
                            "Range.Copy Destination overflows worksheet columns",
                        ));
                    }
                    Rect {
                        row_first: destination_rect.row_first,
                        row_last,
                        col_first: destination_rect.col_first,
                        col_last,
                    }
                } else {
                    if destination_rect.height() != rect.height()
                        || destination_rect.width() != rect.width()
                    {
                        return Err(OmError::invalid_argument(
                            "Range.Copy Destination must be a single cell or match the source range size",
                        ));
                    }
                    destination_rect
                };

                let source_cells = {
                    let state = &self.runtime_workbook(workbook)?.loaded.state;
                    let source_worksheet = state.worksheet_data_for_sheet(sheet_id)?;
                    let mut cells =
                        Vec::with_capacity(excel_model::checked_materialized_cell_count(&[rect])?);
                    let mut source_keys = BTreeSet::new();
                    for row in rect.row_first..=rect.row_last {
                        for col in rect.col_first..=rect.col_last {
                            source_keys.insert((row, col));
                            cells.push(source_worksheet.cells.get(&(row, col)).cloned());
                        }
                    }
                    state.validate_copy_source_cells(sheet_id, &source_keys)?;
                    cells
                };

                let replacements = {
                    let runtime = self.runtime_workbook(destination_workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let destination_worksheet = runtime
                        .loaded
                        .state
                        .worksheet_data_for_sheet(destination_sheet_id)?;
                    let mut replacements = BTreeMap::new();
                    let mut index = 0usize;
                    for row in target_rect.row_first..=target_rect.row_last {
                        for col in target_rect.col_first..=target_rect.col_last {
                            let source_row = rect.row_first + (row - target_rect.row_first);
                            let source_col = rect.col_first + (col - target_rect.col_first);
                            let mut next_cell = source_cells[index].clone();
                            index += 1;
                            if let Some(cell) = next_cell.as_mut()
                                && let Some(formula) = cell.formula.as_mut()
                                && !formula.is_r1c1
                            {
                                formula.text = shift_formula_a1_references(
                                    &formula.text,
                                    i64::from(row) - i64::from(source_row),
                                    i64::from(col) - i64::from(source_col),
                                );
                            }
                            let replacement = match next_cell {
                                Some(cell) => Some(cell),
                                None => destination_worksheet
                                    .cells
                                    .get(&(row, col))
                                    .cloned()
                                    .and_then(|existing| {
                                        existing.style_id.map(|_| {
                                            let mut cell = existing;
                                            cell.value = CellValue::Blank;
                                            cell.formula = None;
                                            cell
                                        })
                                    }),
                            };
                            replacements.insert((row, col), replacement);
                        }
                    }
                    replacements
                };
                {
                    let runtime = self.runtime_workbook_mut(destination_workbook)?;
                    if runtime
                        .loaded
                        .state
                        .copy_cells_with_change(destination_sheet_id, replacements)?
                    {
                        runtime.mark_semantic_dirty();
                    }
                }
                self.cut_copy_mode = None;
                self.clipboard = None;
                self.find_state = None;
                Ok(OmValue::Empty)
            }
            "CopyPicture" => {
                validate_copy_picture_args(args, 2, "Range.CopyPicture")?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "Cut" => {
                let destination = match args {
                    [] | [OmValue::Missing] | [OmValue::Empty] | [OmValue::Null] => None,
                    [OmValue::Object(destination)] => Some(*destination),
                    [_] => {
                        return Err(OmError::type_mismatch(
                            "Range.Cut Destination expects a Range object",
                        ));
                    }
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Cut accepts at most one Destination argument",
                        ));
                    }
                };

                let Some(destination) = destination else {
                    self.cut_copy_mode = Some(XL_CUT);
                    self.clipboard = Some(RuntimeClipboard {
                        mode: XL_CUT,
                        workbook,
                        range: range.clone(),
                    });
                    return Ok(OmValue::Empty);
                };

                let RuntimeObjectKind::Range {
                    workbook: destination_workbook,
                    range: destination_range,
                    ..
                } = self.runtime_object(destination)?
                else {
                    return Err(OmError::type_mismatch(
                        "Range.Cut Destination expects a Range object",
                    ));
                };
                if destination_range.areas().len() != 1 {
                    return Err(OmError::unsupported(
                        "Range.Cut Destination requires a single-area range for cell materialization",
                    ));
                }
                let (destination_sheet_id, destination_rect) =
                    Self::range_set_single_area(&destination_range)?;

                let target_rect = if destination_rect.height() == 1 && destination_rect.width() == 1
                {
                    let row_last = destination_rect
                        .row_first
                        .checked_add(rect.height() - 1)
                        .ok_or_else(|| {
                            OmError::invalid_argument(
                                "Range.Cut Destination overflows worksheet rows",
                            )
                        })?;
                    let col_last = destination_rect
                        .col_first
                        .checked_add(rect.width() - 1)
                        .ok_or_else(|| {
                            OmError::invalid_argument(
                                "Range.Cut Destination overflows worksheet columns",
                            )
                        })?;
                    if row_last > EXCEL_MAX_ROW_INDEX {
                        return Err(OmError::invalid_argument(
                            "Range.Cut Destination overflows worksheet rows",
                        ));
                    }
                    if col_last > EXCEL_MAX_COLUMN_INDEX {
                        return Err(OmError::invalid_argument(
                            "Range.Cut Destination overflows worksheet columns",
                        ));
                    }
                    Rect {
                        row_first: destination_rect.row_first,
                        row_last,
                        col_first: destination_rect.col_first,
                        col_last,
                    }
                } else {
                    if destination_rect.height() != rect.height()
                        || destination_rect.width() != rect.width()
                    {
                        return Err(OmError::invalid_argument(
                            "Range.Cut Destination must be a single cell or match the source range size",
                        ));
                    }
                    destination_rect
                };

                if self.runtime_workbook(workbook)?.read_only
                    || self.runtime_workbook(destination_workbook)?.read_only
                {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }

                let (source_cells, source_replacements) = {
                    let state = &self.runtime_workbook(workbook)?.loaded.state;
                    let source_worksheet = state.worksheet_data_for_sheet(sheet_id)?;
                    let mut cells =
                        Vec::with_capacity(excel_model::checked_materialized_cell_count(&[rect])?);
                    let mut keys = BTreeSet::new();
                    let mut replacements = BTreeMap::new();
                    for row in rect.row_first..=rect.row_last {
                        for col in rect.col_first..=rect.col_last {
                            let key = (row, col);
                            let source_cell = source_worksheet.cells.get(&key).cloned();
                            let cleared_cell = source_cell.clone().and_then(|mut existing| {
                                existing.style_id.map(|_| {
                                    existing.value = CellValue::Blank;
                                    existing.formula = None;
                                    existing
                                })
                            });
                            cells.push(source_cell);
                            keys.insert(key);
                            replacements.insert(key, cleared_cell);
                        }
                    }
                    state.validate_cut_source_cells(sheet_id, &keys)?;
                    (cells, replacements)
                };

                let (destination_replacements, target_keys) = {
                    let state = &self.runtime_workbook(destination_workbook)?.loaded.state;
                    let destination_worksheet =
                        state.worksheet_data_for_sheet(destination_sheet_id)?;
                    let mut replacements = BTreeMap::new();
                    let mut keys = BTreeSet::new();
                    let mut index = 0usize;
                    for row in target_rect.row_first..=target_rect.row_last {
                        for col in target_rect.col_first..=target_rect.col_last {
                            let key = (row, col);
                            let replacement = match source_cells[index].clone() {
                                Some(cell) => Some(cell),
                                None => destination_worksheet.cells.get(&key).cloned().and_then(
                                    |mut existing| {
                                        existing.style_id.map(|_| {
                                            existing.value = CellValue::Blank;
                                            existing.formula = None;
                                            existing
                                        })
                                    },
                                ),
                            };
                            index += 1;
                            keys.insert(key);
                            replacements.insert(key, replacement);
                        }
                    }
                    (replacements, keys)
                };

                if destination_workbook == workbook {
                    let mut prepared_state = self.runtime_workbook(workbook)?.loaded.state.clone();
                    let changed = if destination_sheet_id == sheet_id {
                        let mut replacements = source_replacements;
                        for target_key in &target_keys {
                            replacements.remove(target_key);
                        }
                        replacements.extend(destination_replacements);
                        prepared_state.cut_cells_with_change(sheet_id, replacements)?
                    } else {
                        let destination_changed = prepared_state.cut_cells_with_change(
                            destination_sheet_id,
                            destination_replacements,
                        )?;
                        let source_changed =
                            prepared_state.cut_cells_with_change(sheet_id, source_replacements)?;
                        destination_changed || source_changed
                    };

                    let runtime = self
                        .workbooks
                        .get_mut(&workbook.0.0)
                        .expect("validated workbook must remain registered");
                    runtime.loaded.state = prepared_state;
                    if changed {
                        runtime.mark_semantic_dirty();
                    }
                } else {
                    let mut prepared_destination_state = self
                        .runtime_workbook(destination_workbook)?
                        .loaded
                        .state
                        .clone();
                    let destination_changed = prepared_destination_state
                        .cut_cells_with_change(destination_sheet_id, destination_replacements)?;
                    let mut prepared_source_state =
                        self.runtime_workbook(workbook)?.loaded.state.clone();
                    let source_changed = prepared_source_state
                        .cut_cells_with_change(sheet_id, source_replacements)?;

                    {
                        let destination_runtime = self
                            .workbooks
                            .get_mut(&destination_workbook.0.0)
                            .expect("validated destination workbook must remain registered");
                        destination_runtime.loaded.state = prepared_destination_state;
                        if destination_changed {
                            destination_runtime.mark_semantic_dirty();
                        }
                    }
                    {
                        let source_runtime = self
                            .workbooks
                            .get_mut(&workbook.0.0)
                            .expect("validated source workbook must remain registered");
                        source_runtime.loaded.state = prepared_source_state;
                        if source_changed {
                            source_runtime.mark_semantic_dirty();
                        }
                    }
                }
                self.cut_copy_mode = None;
                self.clipboard = None;
                self.find_state = None;
                Ok(OmValue::Empty)
            }
            "PasteSpecial" => {
                if args.len() > 4 {
                    return Err(OmError::invalid_argument(
                        "Range.PasteSpecial accepts at most Paste, Operation, SkipBlanks, and Transpose arguments",
                    ));
                }
                let paste_type = match args.first() {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => XL_PASTE_ALL,
                    Some(OmValue::Number(paste_type)) => {
                        if !paste_type.is_finite()
                            || paste_type.fract() != 0.0
                            || *paste_type < i32::MIN as f64
                            || *paste_type > i32::MAX as f64
                        {
                            return Err(OmError::invalid_argument(
                                "Range.PasteSpecial Paste expects an integral XlPasteType value",
                            ));
                        }
                        let paste_type = *paste_type as i32;
                        match paste_type {
                            XL_PASTE_ALL
                            | XL_PASTE_ALL_EXCEPT_BORDERS
                            | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                            | XL_PASTE_ALL_USING_SOURCE_THEME
                            | XL_PASTE_VALUES
                            | XL_PASTE_FORMULAS
                            | XL_PASTE_FORMATS
                            | XL_PASTE_VALUES_AND_NUMBER_FORMATS
                            | XL_PASTE_FORMULAS_AND_NUMBER_FORMATS => paste_type,
                            XL_PASTE_COLUMN_WIDTHS | XL_PASTE_COMMENTS | XL_PASTE_VALIDATION => {
                                let paste_name = match paste_type {
                                    XL_PASTE_COLUMN_WIDTHS => "xlPasteColumnWidths",
                                    XL_PASTE_COMMENTS => "xlPasteComments",
                                    XL_PASTE_VALIDATION => "xlPasteValidation",
                                    _ => {
                                        unreachable!("metadata-only paste type match is exhaustive")
                                    }
                                };
                                return Err(OmError::unsupported(format!(
                                    "Range.PasteSpecial Paste {paste_name} is not implemented",
                                )));
                            }
                            other => {
                                return Err(OmError::unsupported(format!(
                                    "Range.PasteSpecial Paste {other} is not implemented",
                                )));
                            }
                        }
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Range.PasteSpecial Paste expects a numeric XlPasteType value when provided",
                        ));
                    }
                };
                let paste_type_is_all_like = matches!(
                    paste_type,
                    XL_PASTE_ALL
                        | XL_PASTE_ALL_EXCEPT_BORDERS
                        | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                        | XL_PASTE_ALL_USING_SOURCE_THEME
                );
                let operation = match args.get(1) {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => {
                        XL_PASTE_SPECIAL_OPERATION_NONE
                    }
                    Some(OmValue::Number(operation)) => {
                        if !operation.is_finite()
                            || operation.fract() != 0.0
                            || *operation < i32::MIN as f64
                            || *operation > i32::MAX as f64
                        {
                            return Err(OmError::invalid_argument(
                                "Range.PasteSpecial Operation expects an integral XlPasteSpecialOperation value",
                            ));
                        }
                        match *operation as i32 {
                            XL_PASTE_SPECIAL_OPERATION_NONE
                            | XL_PASTE_SPECIAL_OPERATION_ADD
                            | XL_PASTE_SPECIAL_OPERATION_SUBTRACT
                            | XL_PASTE_SPECIAL_OPERATION_MULTIPLY
                            | XL_PASTE_SPECIAL_OPERATION_DIVIDE => *operation as i32,
                            other => {
                                return Err(OmError::unsupported(format!(
                                    "Range.PasteSpecial Operation {other} is not implemented",
                                )));
                            }
                        }
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Range.PasteSpecial Operation expects a numeric XlPasteSpecialOperation value when provided",
                        ));
                    }
                };
                if operation != XL_PASTE_SPECIAL_OPERATION_NONE
                    && !matches!(
                        paste_type,
                        XL_PASTE_ALL
                            | XL_PASTE_ALL_EXCEPT_BORDERS
                            | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                            | XL_PASTE_ALL_USING_SOURCE_THEME
                            | XL_PASTE_VALUES
                            | XL_PASTE_VALUES_AND_NUMBER_FORMATS
                    )
                {
                    return Err(OmError::unsupported(
                        "Range.PasteSpecial Operation currently supports all-like, xlPasteValues, and xlPasteValuesAndNumberFormats paste types",
                    ));
                }
                let skip_blanks = match args.get(2) {
                    None => false,
                    Some(value) => {
                        coerce_optional_bool_arg(value, false, "Range.PasteSpecial SkipBlanks")?
                    }
                };
                let transpose = match args.get(3) {
                    None => false,
                    Some(value) => {
                        coerce_optional_bool_arg(value, false, "Range.PasteSpecial Transpose")?
                    }
                };
                let clipboard = self.clipboard.clone().ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        "Range.PasteSpecial requires an active copy or cut range",
                    )
                })?;
                if !matches!(clipboard.mode, XL_COPY | XL_CUT) {
                    return Err(OmError::invalid_state(
                        "Range.PasteSpecial clipboard mode is invalid",
                    ));
                }
                if clipboard.range.areas().len() != 1 {
                    return Err(OmError::unsupported(
                        "Range.PasteSpecial requires a single-area clipboard range for cell paste materialization",
                    ));
                }
                let (clipboard_sheet_id, clipboard_rect) =
                    Self::range_set_single_area(&clipboard.range)?;
                if paste_type_is_all_like
                    && operation == XL_PASTE_SPECIAL_OPERATION_NONE
                    && !skip_blanks
                    && !transpose
                {
                    let next_object_handle = self.next_object_handle;
                    let source = self.register_range_handle(
                        clipboard.workbook,
                        clipboard_sheet_id,
                        clipboard_rect,
                    );
                    let destination = self.register_range_handle(workbook, sheet_id, rect);
                    let result = if clipboard.mode == XL_COPY {
                        self.dispatch_invoke(source.0, "Copy", &[OmValue::Object(destination.0)])
                    } else {
                        self.dispatch_invoke(source.0, "Cut", &[OmValue::Object(destination.0)])
                    };
                    self.objects.remove(&source.0.0);
                    self.objects.remove(&destination.0.0);
                    self.next_object_handle = next_object_handle;
                    return result;
                }

                if self.runtime_workbook(workbook)?.read_only
                    || (clipboard.mode == XL_CUT
                        && self.runtime_workbook(clipboard.workbook)?.read_only)
                {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }

                let (source_cells, source_keys, source_replacements) = {
                    let state = &self.runtime_workbook(clipboard.workbook)?.loaded.state;
                    let source_worksheet = state.worksheet_data_for_sheet(clipboard_sheet_id)?;
                    let mut cells =
                        Vec::with_capacity(excel_model::checked_materialized_cell_count(&[
                            clipboard_rect,
                        ])?);
                    let mut keys = BTreeSet::new();
                    let mut replacements = BTreeMap::new();
                    for row in clipboard_rect.row_first..=clipboard_rect.row_last {
                        for col in clipboard_rect.col_first..=clipboard_rect.col_last {
                            let key = (row, col);
                            let source_cell = source_worksheet.cells.get(&key).cloned();
                            keys.insert(key);
                            if clipboard.mode == XL_CUT {
                                let replacement = match source_cell.as_ref() {
                                    Some(cell) if cell.style_id.is_some() => {
                                        let mut cell = cell.clone();
                                        cell.value = CellValue::Blank;
                                        cell.formula = None;
                                        Some(cell)
                                    }
                                    Some(_) | None => None,
                                };
                                replacements.insert(key, replacement);
                            }
                            cells.push(source_cell);
                        }
                    }
                    (cells, keys, replacements)
                };
                let source_state = &self.runtime_workbook(clipboard.workbook)?.loaded.state;
                if clipboard.mode == XL_COPY {
                    source_state.validate_copy_source_cells(clipboard_sheet_id, &source_keys)?;
                } else {
                    source_state.validate_cut_source_cells(clipboard_sheet_id, &source_keys)?;
                }
                let source_height = clipboard_rect.height();
                let source_width = clipboard_rect.width();
                let paste_height = if transpose {
                    source_width
                } else {
                    source_height
                };
                let paste_width = if transpose {
                    source_height
                } else {
                    source_width
                };
                let target_rect = if rect.height() == 1 && rect.width() == 1 {
                    let row_last =
                        rect.row_first
                            .checked_add(paste_height - 1)
                            .ok_or_else(|| {
                                OmError::invalid_argument(
                                    "Range.PasteSpecial destination overflows worksheet rows",
                                )
                            })?;
                    let col_last =
                        rect.col_first.checked_add(paste_width - 1).ok_or_else(|| {
                            OmError::invalid_argument(
                                "Range.PasteSpecial destination overflows worksheet columns",
                            )
                        })?;
                    if row_last > EXCEL_MAX_ROW_INDEX {
                        return Err(OmError::invalid_argument(
                            "Range.PasteSpecial destination overflows worksheet rows",
                        ));
                    }
                    if col_last > EXCEL_MAX_COLUMN_INDEX {
                        return Err(OmError::invalid_argument(
                            "Range.PasteSpecial destination overflows worksheet columns",
                        ));
                    }
                    Rect {
                        row_first: rect.row_first,
                        row_last,
                        col_first: rect.col_first,
                        col_last,
                    }
                } else {
                    if rect.height() != paste_height || rect.width() != paste_width {
                        return Err(OmError::invalid_argument(
                            "Range.PasteSpecial destination must be a single cell or match the clipboard range size",
                        ));
                    }
                    rect
                };

                let destination_state = &self.runtime_workbook(workbook)?.loaded.state;
                let destination_worksheet = destination_state.worksheet_data_for_sheet(sheet_id)?;
                let plan_paste = |destination_worksheet: &WorksheetData| -> OmResult<
                    BTreeMap<(u32, u32), Option<excel_model::CellData>>,
                > {
                    let mut replacements = BTreeMap::new();
                    for row in target_rect.row_first..=target_rect.row_last {
                        for col in target_rect.col_first..=target_rect.col_last {
                            let key = (row, col);
                            let row_offset = row - target_rect.row_first;
                            let col_offset = col - target_rect.col_first;
                            let source_row_offset = if transpose { col_offset } else { row_offset };
                            let source_col_offset = if transpose { row_offset } else { col_offset };
                            let source_row = clipboard_rect.row_first + source_row_offset;
                            let source_col = clipboard_rect.col_first + source_col_offset;
                            let source_index = u64::from(source_row_offset)
                                .checked_mul(u64::from(source_width))
                                .and_then(|index| index.checked_add(u64::from(source_col_offset)))
                                .and_then(|index| usize::try_from(index).ok())
                                .ok_or_else(|| {
                                    OmError::invalid_argument(
                                        "Range.PasteSpecial source index overflows platform limits",
                                    )
                                })?;
                            let source_cell = source_cells
                                .get(source_index)
                                .ok_or_else(|| {
                                    OmError::invalid_state(
                                        "Range.PasteSpecial source snapshot is incomplete",
                                    )
                                })?
                                .as_ref();
                            let source_is_blank = match paste_type {
                                XL_PASTE_ALL
                                | XL_PASTE_ALL_EXCEPT_BORDERS
                                | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                                | XL_PASTE_ALL_USING_SOURCE_THEME => {
                                    source_cell.is_none_or(|cell| {
                                        cell.value == CellValue::Blank
                                            && cell.formula.is_none()
                                            && cell.style_id.is_none()
                                    })
                                }
                                XL_PASTE_VALUES
                                | XL_PASTE_FORMULAS
                                | XL_PASTE_VALUES_AND_NUMBER_FORMATS
                                | XL_PASTE_FORMULAS_AND_NUMBER_FORMATS => {
                                    source_cell.is_none_or(|cell| {
                                        cell.value == CellValue::Blank && cell.formula.is_none()
                                    })
                                }
                                XL_PASTE_FORMATS => {
                                    source_cell.is_none_or(|cell| cell.style_id.is_none())
                                }
                                _ => {
                                    unreachable!("unsupported paste type was rejected")
                                }
                            };
                            if skip_blanks && source_is_blank {
                                continue;
                            }
                            let existing = destination_worksheet.cells.get(&key).cloned();
                            let mut next_cell = existing.clone().unwrap_or(excel_model::CellData {
                                value: CellValue::Blank,
                                formula: None,
                                style_id: None,
                            });
                            match paste_type {
                                XL_PASTE_ALL
                                | XL_PASTE_ALL_EXCEPT_BORDERS
                                | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                                | XL_PASTE_ALL_USING_SOURCE_THEME
                                | XL_PASTE_VALUES
                                | XL_PASTE_VALUES_AND_NUMBER_FORMATS => {
                                    if operation == XL_PASTE_SPECIAL_OPERATION_NONE {
                                        if paste_type_is_all_like {
                                            next_cell = source_cell.cloned().unwrap_or(
                                                excel_model::CellData {
                                                    value: CellValue::Blank,
                                                    formula: None,
                                                    style_id: None,
                                                },
                                            );
                                            if clipboard.mode == XL_COPY {
                                                if let Some(formula) = next_cell.formula.as_mut() {
                                                    if !formula.is_r1c1 {
                                                        formula.text = shift_formula_a1_references(
                                                            &formula.text,
                                                            i64::from(row) - i64::from(source_row),
                                                            i64::from(col) - i64::from(source_col),
                                                        );
                                                    }
                                                }
                                            }
                                        } else {
                                            next_cell.value = source_cell
                                                .map(|cell| cell.value.clone())
                                                .unwrap_or(CellValue::Blank);
                                            next_cell.formula = None;
                                            if paste_type == XL_PASTE_VALUES_AND_NUMBER_FORMATS {
                                                next_cell.style_id =
                                                    source_cell.and_then(|cell| cell.style_id);
                                            }
                                        }
                                    } else {
                                        let source_value = source_cell
                                            .map(|cell| cell.value.clone())
                                            .unwrap_or(CellValue::Blank);
                                        let CellValue::Number(destination_value) = next_cell.value
                                        else {
                                            return Err(OmError::type_mismatch(
                                                "Range.PasteSpecial Operation requires numeric destination values",
                                            ));
                                        };
                                        let CellValue::Number(source_value) = source_value else {
                                            return Err(OmError::type_mismatch(
                                                "Range.PasteSpecial Operation requires numeric source values",
                                            ));
                                        };
                                        let result = match operation {
                                            XL_PASTE_SPECIAL_OPERATION_ADD => {
                                                destination_value + source_value
                                            }
                                            XL_PASTE_SPECIAL_OPERATION_SUBTRACT => {
                                                destination_value - source_value
                                            }
                                            XL_PASTE_SPECIAL_OPERATION_MULTIPLY => {
                                                destination_value * source_value
                                            }
                                            XL_PASTE_SPECIAL_OPERATION_DIVIDE => {
                                                if source_value == 0.0 {
                                                    return Err(OmError::invalid_argument(
                                                        "Range.PasteSpecial Operation cannot divide by zero",
                                                    ));
                                                }
                                                destination_value / source_value
                                            }
                                            _ => unreachable!("unsupported operation was rejected"),
                                        };
                                        next_cell.value =
                                                        CellValue::try_number(result).map_err(|_| {
                                                            OmError::invalid_argument(
                                                                "Range.PasteSpecial Operation result must be finite",
                                                            )
                                                        })?;
                                        next_cell.formula = None;
                                        if matches!(
                                            paste_type,
                                            XL_PASTE_ALL
                                                | XL_PASTE_ALL_EXCEPT_BORDERS
                                                | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                                                | XL_PASTE_ALL_USING_SOURCE_THEME
                                                | XL_PASTE_VALUES_AND_NUMBER_FORMATS
                                        ) {
                                            next_cell.style_id =
                                                source_cell.and_then(|cell| cell.style_id);
                                        }
                                    }
                                }
                                XL_PASTE_FORMULAS | XL_PASTE_FORMULAS_AND_NUMBER_FORMATS => {
                                    next_cell.value = source_cell
                                        .map(|cell| cell.value.clone())
                                        .unwrap_or(CellValue::Blank);
                                    next_cell.formula =
                                        source_cell.and_then(|cell| cell.formula.clone());
                                    if clipboard.mode == XL_COPY {
                                        if let Some(formula) = next_cell.formula.as_mut() {
                                            if !formula.is_r1c1 {
                                                formula.text = shift_formula_a1_references(
                                                    &formula.text,
                                                    i64::from(row) - i64::from(source_row),
                                                    i64::from(col) - i64::from(source_col),
                                                );
                                            }
                                        }
                                    }
                                    if paste_type == XL_PASTE_FORMULAS_AND_NUMBER_FORMATS {
                                        next_cell.style_id =
                                            source_cell.and_then(|cell| cell.style_id);
                                    }
                                }
                                XL_PASTE_FORMATS => {
                                    next_cell.style_id = source_cell.and_then(|cell| cell.style_id);
                                }
                                _ => {
                                    unreachable!("unsupported paste type was rejected")
                                }
                            }
                            let replacement = if matches!(next_cell.value, CellValue::Blank)
                                && next_cell.formula.is_none()
                                && next_cell.style_id.is_none()
                            {
                                None
                            } else {
                                Some(next_cell)
                            };
                            replacements.insert(key, replacement);
                        }
                    }
                    Ok(replacements)
                };
                let destination_replacements = plan_paste(destination_worksheet)?;
                if clipboard.mode == XL_COPY {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime
                        .loaded
                        .state
                        .copy_cells_with_change(sheet_id, destination_replacements)?
                    {
                        runtime.mark_semantic_dirty();
                    }
                } else if workbook == clipboard.workbook {
                    let mut prepared_state = self.runtime_workbook(workbook)?.loaded.state.clone();
                    let changed = if sheet_id == clipboard_sheet_id {
                        let mut replacements = source_replacements;
                        replacements.retain(|(row, col), _| {
                            !(target_rect.row_first..=target_rect.row_last).contains(row)
                                || !(target_rect.col_first..=target_rect.col_last).contains(col)
                        });
                        replacements.extend(destination_replacements);
                        prepared_state.cut_cells_with_change(sheet_id, replacements)?
                    } else {
                        let mut changed = prepared_state
                            .cut_cells_with_change(sheet_id, destination_replacements)?;
                        changed |= prepared_state
                            .cut_cells_with_change(clipboard_sheet_id, source_replacements)?;
                        changed
                    };
                    let runtime = self
                        .workbooks
                        .get_mut(&workbook.0.0)
                        .expect("validated workbook must remain registered");
                    runtime.loaded.state = prepared_state;
                    if changed {
                        runtime.mark_semantic_dirty();
                    }
                } else {
                    let mut prepared_destination_state =
                        self.runtime_workbook(workbook)?.loaded.state.clone();
                    let destination_changed = prepared_destination_state
                        .cut_cells_with_change(sheet_id, destination_replacements)?;
                    let mut prepared_source_state = self
                        .runtime_workbook(clipboard.workbook)?
                        .loaded
                        .state
                        .clone();
                    let source_changed = prepared_source_state
                        .cut_cells_with_change(clipboard_sheet_id, source_replacements)?;

                    {
                        let destination_runtime = self
                            .workbooks
                            .get_mut(&workbook.0.0)
                            .expect("validated destination workbook must remain registered");
                        destination_runtime.loaded.state = prepared_destination_state;
                        if destination_changed {
                            destination_runtime.mark_semantic_dirty();
                        }
                    }
                    {
                        let source_runtime = self
                            .workbooks
                            .get_mut(&clipboard.workbook.0.0)
                            .expect("validated source workbook must remain registered");
                        source_runtime.loaded.state = prepared_source_state;
                        if source_changed {
                            source_runtime.mark_semantic_dirty();
                        }
                    }
                }

                self.cut_copy_mode = None;
                self.clipboard = None;
                self.find_state = None;
                Ok(OmValue::Empty)
            }
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Range.Select does not accept arguments",
                    ));
                }
                self.set_selection(workbook, sheet_id, rect);
                Ok(OmValue::Empty)
            }
            "Calculate" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Range.Calculate does not accept arguments",
                    ));
                }
                self.calculate_sheet_formulas(workbook, sheet_id, Some(rect))?;
                self.record_calculation_snapshot(
                    workbook,
                    WorkbookCalculationState::PartiallyCalculated,
                )?;
                Ok(OmValue::Empty)
            }
            "ClearContents" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Range.ClearContents does not accept arguments",
                    ));
                }
                let range = self.range_ref(workbook, sheet_id, rect)?;
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if runtime
                    .loaded
                    .state
                    .clear_range_contents_with_change(&range)?
                {
                    runtime.mark_semantic_dirty();
                }
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            "Clear" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Range.Clear does not accept arguments",
                    ));
                }
                let range = self.range_ref(workbook, sheet_id, rect)?;
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if runtime.loaded.state.clear_range_with_change(&range)? {
                    runtime.mark_semantic_dirty();
                }
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            "ClearFormats" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Range.ClearFormats does not accept arguments",
                    ));
                }
                let range = self.range_ref(workbook, sheet_id, rect)?;
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if runtime
                    .loaded
                    .state
                    .clear_range_formats_with_change(&range)?
                {
                    runtime.mark_semantic_dirty();
                }
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "Range.{member} is not implemented as a method"
            ))),
        }
    }
}
