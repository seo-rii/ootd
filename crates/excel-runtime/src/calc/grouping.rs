//! `GROUPBY` and `PIVOTBY`: values that are aggregated by the groups of other columns.
//!
//! What Microsoft's pages leave open is as published pictures of worksheets show it. Where none
//! was found, the functions are unsupported, and a cell keeps the value that its file stored.

use super::aggregate_functions::modes;
use super::range_values::ValueKey;
use super::*;

/// The name of a grand total, without and with subtotals.
const TOTAL: &str = "Total";
const GRAND_TOTAL: &str = "Grand Total";

/// One function of a call and what its results are headed by.
struct Aggregation {
    function: FormulaValueProbe,
    label: Option<String>,
}

/// The functions of a call. They are side by side, or `stacked` below each other.
struct Aggregations {
    functions: Vec<Aggregation>,
    has_labels: bool,
    stacked: bool,
}

/// What the headers of the source are for.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Headers {
    None,
    Shown,
}

/// How the groups along one side of the result are to be ordered and totalled.
#[derive(Default)]
struct AxisOptions {
    /// How many levels have totals, the grand total being the first. Below zero, they come before
    /// what they total.
    total_depth: i64,
    sort_order: Vec<i64>,
    is_table: bool,
}

/// A row or column of the result: the groups from `first` to `last` have the first `depth` keys
/// in common.
struct Line {
    depth: usize,
    first: usize,
    last: usize,
}

/// The groups along one side of the result.
struct Axis {
    fields: usize,
    /// The keys of the groups, in the order of the result.
    groups: Vec<Vec<CellValue>>,
    /// For each number of leading keys, the first and the last group that each group shares them
    /// with.
    spans: Vec<Vec<(usize, usize)>>,
    /// The group of each row of the source.
    group_of_row: Vec<usize>,
    lines: Vec<Line>,
    total: &'static str,
}

impl Axis {
    /// The only column of a result without column fields.
    fn single(rows: usize) -> Self {
        Self {
            fields: 0,
            groups: vec![Vec::new()],
            spans: vec![vec![(0, 0)]],
            group_of_row: vec![0; rows],
            lines: vec![Line {
                depth: 0,
                first: 0,
                last: 0,
            }],
            total: TOTAL,
        }
    }

    /// Puts totals between the groups.
    fn lay_out(&mut self, total_depth: i64) {
        let depth = total_depth.unsigned_abs() as usize;
        self.total = if depth > 1 { GRAND_TOTAL } else { TOTAL };
        self.spans = (0..=self.fields)
            .map(|depth| spans_of(&self.groups, depth))
            .collect();
        for group in 0..self.groups.len() {
            let total = |depth: usize| {
                let (first, last) = self.spans[depth][group];
                Line { depth, first, last }
            };
            if total_depth < 0 {
                let totals = (0..depth).map(total);
                self.lines.extend(totals.filter(|line| line.first == group));
            }
            self.lines.push(Line {
                depth: self.fields,
                first: group,
                last: group,
            });
            if total_depth > 0 {
                let totals = (0..depth).rev().map(total);
                self.lines.extend(totals.filter(|line| line.last == group));
            }
        }
    }

    /// What a row or column is headed by, one text or value for each field.
    fn label(&self, line: &Line) -> Vec<CellValue> {
        (0..self.fields)
            .map(|field| match field {
                0 if line.depth == 0 => CellValue::Text(self.total.to_string()),
                field if field < line.depth => self.groups[line.first][field].clone(),
                _ => empty_text(),
            })
            .collect()
    }

    /// The groups one level above those of a line, or all of them for a grand total.
    fn parent(&self, line: &Line) -> (usize, usize) {
        self.spans[line.depth.saturating_sub(1)][line.first]
    }
}

/// The first and the last of the groups around each group that have the same first keys.
fn spans_of(groups: &[Vec<CellValue>], depth: usize) -> Vec<(usize, usize)> {
    let key = |group: &Vec<CellValue>| {
        group[..depth]
            .iter()
            .map(ValueKey::exact)
            .collect::<Vec<_>>()
    };
    let mut spans = Vec::with_capacity(groups.len());
    for same in groups.chunk_by(|left, right| key(left) == key(right)) {
        let first = spans.len();
        spans.resize(first + same.len(), (first, first + same.len() - 1));
    }
    spans
}

fn empty_text() -> CellValue {
    CellValue::Text(String::new())
}

fn is_omitted(argument: Option<&FormulaValueProbe>) -> bool {
    matches!(argument, None | Some(FormulaValueProbe::Omitted))
}

/// The rows of a table with these positions.
fn rows_of(table: &FormulaArrayResult, rows: &[usize]) -> FormulaArrayResult {
    FormulaArrayResult {
        rows: rows.len(),
        cols: table.cols,
        values: rows
            .iter()
            .flat_map(|row| &table.values[row * table.cols..(row + 1) * table.cols])
            .cloned()
            .collect(),
    }
}

/// The rows of the source for each pair of groups.
struct Source {
    values: FormulaArrayResult,
    rows: HashMap<(usize, usize), Vec<usize>>,
}

impl Source {
    fn new(values: FormulaArrayResult, row_axis: &Axis, col_axis: &Axis) -> Self {
        let mut rows = HashMap::<_, Vec<usize>>::new();
        let groups = row_axis.group_of_row.iter().zip(&col_axis.group_of_row);
        for (row, (row_group, col_group)) in groups.enumerate() {
            rows.entry((*row_group, *col_group)).or_default().push(row);
        }
        Self { values, rows }
    }

    /// The values of a column in groups that lie together, in the order of the source.
    fn values(&self, column: usize, rows: (usize, usize), cols: (usize, usize)) -> Vec<CellValue> {
        let groups = (rows.1 - rows.0 + 1).saturating_mul(cols.1 - cols.0 + 1);
        let within = |(row, col): &(usize, usize)| {
            (rows.0..=rows.1).contains(row) && (cols.0..=cols.1).contains(col)
        };
        let mut positions = Vec::new();
        if groups <= self.rows.len() {
            for row in rows.0..=rows.1 {
                for col in cols.0..=cols.1 {
                    positions.extend(self.rows.get(&(row, col)).into_iter().flatten().copied());
                }
            }
        } else {
            let found = self.rows.iter().filter(|(groups, _)| within(groups));
            positions.extend(found.flat_map(|(_, rows)| rows).copied());
        }
        positions.sort_unstable();
        positions
            .into_iter()
            .map(|row| self.values.at(row, column).clone())
            .collect()
    }
}

fn column_of(values: Vec<CellValue>) -> FormulaValueProbe {
    FormulaValueProbe::Array(FormulaArrayResult {
        rows: values.len(),
        cols: 1,
        values,
    })
}

impl FormulaParser<'_, '_, '_> {
    /// `GROUPBY` or `PIVOTBY`, whose `(` is consumed.
    pub(super) fn parse_grouping_function(
        &mut self,
        pivots: bool,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let function = if pivots { 3 } else { 2 };
        let spans = self.call_arguments(self.index)?.spans;
        let Some(span) = spans.get(function).filter(|span| !span.is_empty()) else {
            return Err(FormulaEvalError::Unsupported);
        };
        let text = self.input[span.clone()].to_string();
        let arguments = self.parse_grouping_arguments(function)?;
        let aggregations = self.aggregations(&text, arguments[function].clone())?;
        if is_omitted(arguments.first()) || is_omitted(arguments.get(function - 1)) {
            return Err(FormulaEvalError::Unsupported);
        }
        let table = |index: usize| formula_array_operand(arguments[index].clone());
        let (row_fields, values) = (table(0)?, table(function - 1)?);
        let col_fields = match pivots && !is_omitted(arguments.get(1)) {
            true => Some(table(1)?),
            false => None,
        };
        if values.rows != row_fields.rows
            || col_fields
                .as_ref()
                .is_some_and(|cols| cols.rows != values.rows)
        {
            return Err(FormulaEvalError::Value);
        }

        let options = &arguments[function + 1..];
        let row_options = self.axis_options(options.get(1), options.get(2))?;
        let (col_options, filter, last) = if pivots {
            (
                self.axis_options(options.get(3), options.get(4))?,
                options.get(5),
                options.get(6),
            )
        } else {
            (AxisOptions::default(), options.get(3), options.get(4))
        };
        let last = self.whole_number(last, 0)?;
        let row_options = AxisOptions {
            is_table: !pivots && last == 1,
            ..row_options
        };
        if last < 0 || last > if pivots { 4 } else { 1 } {
            return Err(FormulaEvalError::Value);
        }

        let has_headers = headers_are_there(&values);
        let mode = match options.first() {
            None | Some(FormulaValueProbe::Omitted) => None,
            mode => Some(self.whole_number(mode, 0)?),
        };
        let first_row = match mode {
            Some(0 | 2) => 0,
            Some(1 | 3) => 1,
            None => usize::from(has_headers),
            Some(_) => return Err(FormulaEvalError::Value),
        };
        let functions_are_columns = aggregations.has_labels && !aggregations.stacked;
        let col_levels = col_fields.as_ref().map_or(0, |cols| cols.cols)
            + usize::from(functions_are_columns && col_fields.is_some());
        let headers = match mode {
            Some(2 | 3) => Headers::Shown,
            // They are shown over several levels of columns. What several levels of rows alone
            // do is told in different ways.
            None if has_headers && col_levels > 1 => Headers::Shown,
            None if has_headers
                && !pivots
                && (row_fields.cols > 1 || aggregations.functions.len() > 1) =>
            {
                return Err(FormulaEvalError::Unsupported);
            }
            _ => Headers::None,
        };
        let names = |table: &FormulaArrayResult, kind: &str| match mode {
            Some(2) => (1..=table.cols)
                .map(|index| CellValue::Text(format!("{kind} {index}")))
                .collect(),
            _ => table.values[..table.cols].to_vec(),
        };

        let kept = self.kept_rows(filter, first_row, values.rows)?;
        if kept.is_empty() {
            return Err(FormulaEvalError::Unsupported);
        }
        let kept_values = rows_of(&values, &kept);
        let row_axis = self.axis(
            &rows_of(&row_fields, &kept),
            &kept_values,
            &aggregations,
            &row_options,
        )?;
        let col_axis = match &col_fields {
            Some(cols) => {
                let cols = rows_of(cols, &kept);
                self.axis(&cols, &kept_values, &aggregations, &col_options)?
            }
            None => Axis::single(kept.len()),
        };
        // No picture was found of these.
        let total_rows = row_axis.lines.len() > row_axis.groups.len();
        let shows_headers = headers == Headers::Shown;
        if aggregations.stacked && (shows_headers || total_rows)
            || aggregations.functions.len() > 1 && values.cols > 1
            || shows_headers && col_axis.fields > 1
            || shows_headers && col_axis.fields > 0 && mode == Some(2)
        {
            return Err(FormulaEvalError::Unsupported);
        }

        let source = Source::new(kept_values, &row_axis, &col_axis);
        let label_cols = row_axis.fields + usize::from(aggregations.stacked);
        let functions_across = if aggregations.stacked {
            1
        } else {
            aggregations.functions.len()
        };
        let functions_down = aggregations.functions.len() / functions_across;
        let across = functions_across * values.cols;
        let cols = label_cols + col_axis.lines.len() * across;
        let mut cells = Vec::new();
        let mut header = |cell: &dyn Fn(&Line, usize, usize) -> CellValue,
                          names: Vec<CellValue>| {
            cells.extend(names);
            for line in &col_axis.lines {
                for function in 0..functions_across {
                    for value in 0..values.cols {
                        cells.push(cell(line, function, value));
                    }
                }
            }
        };
        let blank_names = || vec![empty_text(); label_cols];
        if shows_headers && let Some(col_fields) = &col_fields {
            let name = names(col_fields, "")[0].clone();
            let first = col_axis.lines.first().map(|line| (line.depth, line.first));
            header(
                &|line, function, value| {
                    let is_first = Some((line.depth, line.first)) == first;
                    if is_first && function == 0 && value == 0 {
                        name.clone()
                    } else {
                        empty_text()
                    }
                },
                blank_names(),
            );
        }
        for field in 0..col_axis.fields {
            header(
                &|line, _, _| col_axis.label(line)[field].clone(),
                blank_names(),
            );
        }
        if functions_are_columns {
            let mut labels = Vec::with_capacity(functions_across);
            for aggregation in &aggregations.functions {
                let label = aggregation.label.clone();
                labels.push(label.ok_or(FormulaEvalError::Unsupported)?);
            }
            header(
                &|_, function, _| CellValue::Text(labels[function].clone()),
                blank_names(),
            );
        }
        if shows_headers {
            let value_names = names(&values, "Value");
            header(
                &|_, _, value| value_names[value].clone(),
                names(&row_fields, "Row Field"),
            );
        }

        let header_rows = cells.len() / cols;
        let rows = header_rows + row_axis.lines.len() * functions_down;
        check_array_size(rows, cols)?;
        let all_rows = (0, row_axis.groups.len() - 1);
        let all_cols = (0, col_axis.groups.len() - 1);
        for row_line in &row_axis.lines {
            let in_rows = (row_line.first, row_line.last);
            for down in 0..functions_down {
                cells.extend(row_axis.label(row_line));
                if aggregations.stacked {
                    let label = aggregations.functions[down].label.clone();
                    cells.push(CellValue::Text(label.ok_or(FormulaEvalError::Unsupported)?));
                }
                for col_line in &col_axis.lines {
                    let in_cols = (col_line.first, col_line.last);
                    let (rows_of_all, cols_of_all) = match last {
                        _ if !pivots => (all_rows, all_cols),
                        0 => (all_rows, in_cols),
                        1 => (in_rows, all_cols),
                        2 => (all_rows, all_cols),
                        3 => (in_rows, col_axis.parent(col_line)),
                        _ => (row_axis.parent(row_line), in_cols),
                    };
                    for function in 0..functions_across {
                        let function = &aggregations.functions[function + down].function;
                        for column in 0..values.cols {
                            let group = source.values(column, in_rows, in_cols);
                            if group.is_empty() {
                                cells.push(empty_text());
                                continue;
                            }
                            let mut given = vec![column_of(group)];
                            if takes_total(function) {
                                let all = source.values(column, rows_of_all, cols_of_all);
                                given.push(column_of(all));
                            }
                            cells.push(self.lambda_element(function, given)?);
                        }
                    }
                }
            }
        }
        Ok(FormulaValueProbe::Array(FormulaArrayResult {
            rows,
            cols,
            values: cells,
        }))
    }

    /// The arguments of a call. The functions are left to `aggregations` if they are stacked.
    fn parse_grouping_arguments(
        &mut self,
        function: usize,
    ) -> Result<Vec<FormulaValueProbe>, FormulaEvalError> {
        let call = self.call_arguments(self.index)?;
        let mut arguments = Vec::with_capacity(call.spans.len());
        let arrays = std::mem::replace(&mut self.evaluator.range_operands_are_arrays, true);
        for (index, span) in call.spans.iter().enumerate() {
            let is_left_out =
                index == function && stacked_arguments(&self.input[span.clone()]).is_some();
            if span.is_empty() || is_left_out {
                arguments.push(FormulaValueProbe::Omitted);
                continue;
            }
            self.index = span.start;
            let value = self.parse_value_probe_argument();
            self.skip_whitespace();
            if value.is_err() || self.index != span.end {
                self.evaluator.range_operands_are_arrays = arrays;
                value?;
                return Err(FormulaEvalError::Unsupported);
            }
            arguments.extend(value);
        }
        self.evaluator.range_operands_are_arrays = arrays;
        self.index = call.end;
        for argument in &arguments {
            if let FormulaValueProbe::Error(error) = argument {
                return Err(*error);
            }
        }
        Ok(arguments)
    }

    /// The functions of a call: one, or several in `HSTACK` or `VSTACK`, which can have a row of
    /// labels below them.
    fn aggregations(
        &mut self,
        text: &str,
        argument: FormulaValueProbe,
    ) -> Result<Aggregations, FormulaEvalError> {
        let Some((is_vertical, items)) = stacked_arguments(text) else {
            return match argument {
                function @ FormulaValueProbe::Lambda { .. } => Ok(Aggregations {
                    functions: vec![Aggregation {
                        function,
                        label: None,
                    }],
                    has_labels: false,
                    stacked: false,
                }),
                _ => Err(FormulaEvalError::Value),
            };
        };
        // Functions side by side above their labels.
        if is_vertical
            && let [functions, labels] = items.as_slice()
            && let Some(labels) = self.stacked_labels(labels)?
        {
            let items = match stacked_arguments(functions) {
                Some((false, items)) => items,
                Some((true, _)) => return Err(FormulaEvalError::Unsupported),
                None => vec![*functions],
            };
            if items.len() != labels.len() {
                return Err(FormulaEvalError::Value);
            }
            let functions = items
                .into_iter()
                .zip(labels)
                .map(|(item, label)| {
                    Ok(Aggregation {
                        function: self.stacked_function(item)?.function,
                        label: Some(label),
                    })
                })
                .collect::<Result<_, FormulaEvalError>>()?;
            return Ok(Aggregations {
                functions,
                has_labels: true,
                stacked: false,
            });
        }
        let functions = items
            .into_iter()
            .map(|item| self.stacked_function(item))
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Aggregations {
            has_labels: functions.len() > 1,
            stacked: is_vertical && functions.len() > 1,
            functions,
        })
    }

    /// The texts of a row of labels, or nothing if there are functions.
    fn stacked_labels(&mut self, text: &str) -> Result<Option<Vec<String>>, FormulaEvalError> {
        let mut labels = Vec::new();
        let items = match stacked_arguments(text) {
            Some((false, items)) => items,
            Some((true, _)) => return Ok(None),
            None => vec![text],
        };
        for item in items {
            match self.value_of_text(item)? {
                FormulaValueProbe::Lambda { .. } => return Ok(None),
                value => {
                    for value in formula_array_operand(value)?.values {
                        let text = value.as_text().ok_or(FormulaEvalError::Unsupported)?;
                        labels.push(text.to_string());
                    }
                }
            }
        }
        Ok(Some(labels))
    }

    fn stacked_function(&mut self, text: &str) -> Result<Aggregation, FormulaEvalError> {
        match self.value_of_text(text)? {
            FormulaValueProbe::Lambda { parameters, body } => {
                let label = function_name_of(&parameters, &body).map(str::to_uppercase);
                let function = FormulaValueProbe::Lambda { parameters, body };
                Ok(Aggregation { function, label })
            }
            _ => Err(FormulaEvalError::Unsupported),
        }
    }

    /// The value of a part of this formula.
    fn value_of_text(&mut self, text: &str) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut parser = FormulaParser::new(
            text,
            &mut *self.evaluator,
            self.sheet_id,
            self.current_position,
        );
        parser.bindings = self.bindings.clone();
        let value = parser.parse_value_probe_formula()?;
        Ok(match value {
            FormulaValueProbe::Error(FormulaEvalError::Name) => {
                function_by_name(text).unwrap_or(value)
            }
            value => value,
        })
    }

    /// `MODE.MULT`, whose `(` is consumed: the numbers that occur most often, below each other.
    pub(super) fn parse_modes(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let modes = modes(&self.parse_aggregate_values(true)?);
        if modes.is_empty() {
            return Err(FormulaEvalError::NA);
        }
        Ok(column_of(
            modes.into_iter().map(CellValue::Number).collect(),
        ))
    }

    fn whole_number(
        &self,
        argument: Option<&FormulaValueProbe>,
        default: i64,
    ) -> Result<i64, FormulaEvalError> {
        match argument {
            None | Some(FormulaValueProbe::Omitted) => Ok(default),
            Some(value) => formula_integer_argument(self.typed_number(value.clone())?),
        }
    }

    fn axis_options(
        &self,
        total_depth: Option<&FormulaValueProbe>,
        sort_order: Option<&FormulaValueProbe>,
    ) -> Result<AxisOptions, FormulaEvalError> {
        let mut order = Vec::new();
        if let Some(sort_order) = sort_order {
            for number in self.numbers(sort_order)? {
                order.push(formula_integer_argument(number)?);
            }
        }
        Ok(AxisOptions {
            total_depth: self.whole_number(total_depth, 1)?,
            sort_order: order,
            is_table: false,
        })
    }

    /// The rows of the source that a filter keeps.
    fn kept_rows(
        &self,
        filter: Option<&FormulaValueProbe>,
        first: usize,
        rows: usize,
    ) -> Result<Vec<usize>, FormulaEvalError> {
        let filter = match filter {
            None | Some(FormulaValueProbe::Omitted) => return Ok((first..rows).collect()),
            Some(filter) => formula_array_operand(filter.clone())?,
        };
        if filter.cols != 1 || filter.rows != rows {
            return Err(FormulaEvalError::Value);
        }
        let mut kept = Vec::new();
        for (row, value) in filter.values.into_iter().enumerate().skip(first) {
            if self.typed_condition(formula_value_probe_from_cell_value(value))? {
                kept.push(row);
            }
        }
        Ok(kept)
    }

    /// The groups of the rows of `fields`, in their order and with their totals.
    fn axis(
        &mut self,
        fields: &FormulaArrayResult,
        values: &FormulaArrayResult,
        aggregations: &Aggregations,
        options: &AxisOptions,
    ) -> Result<Axis, FormulaEvalError> {
        let has_no_key = |value: &CellValue| match value {
            CellValue::Blank | CellValue::Error(_) => true,
            value => value.as_text().is_some_and(str::is_empty),
        };
        // It is not known how empty groups are named and where they come.
        if fields.values.iter().any(has_no_key) {
            return Err(FormulaEvalError::Unsupported);
        }
        let depth = options.total_depth.unsigned_abs() as usize;
        if depth > fields.cols {
            return Err(FormulaEvalError::Value);
        }
        if options.is_table && depth > 1 {
            return Err(FormulaEvalError::Unsupported);
        }

        let mut positions = HashMap::new();
        let mut groups = Vec::new();
        let mut group_of_row = Vec::with_capacity(fields.rows);
        for keys in fields.values.chunks(fields.cols) {
            let key = keys.iter().map(ValueKey::exact).collect::<Vec<_>>();
            let group = *positions.entry(key).or_insert_with(|| {
                groups.push(keys.to_vec());
                groups.len() - 1
            });
            group_of_row.push(group);
        }

        let mut descends = vec![false; fields.cols];
        let mut by_value = None;
        let mut first_fields = Vec::new();
        for order in &options.sort_order {
            let index = order.unsigned_abs() as usize;
            let columns = fields.cols + values.cols * aggregations.functions.len();
            if index == 0 || index > columns {
                return Err(FormulaEvalError::Value);
            }
            if index <= fields.cols {
                descends[index - 1] = *order < 0;
                first_fields.push(index - 1);
            } else if options.sort_order.len() > 1 {
                return Err(FormulaEvalError::Unsupported);
            } else if fields.cols > 2 && !options.is_table {
                // It is not known what the groups in the middle follow.
                return Err(FormulaEvalError::Unsupported);
            } else {
                by_value = Some((index - fields.cols - 1, *order < 0));
            }
        }
        let key_of = |field: usize| {
            let key = groups.iter().map(|group| group[field].clone()).collect();
            (key, descends[field])
        };
        let mut keys = Vec::new();
        // Without a hierarchy, what was asked for comes before the order of the fields.
        if options.is_table {
            keys.extend(first_fields.iter().map(|field| key_of(*field)));
        }
        keys.extend((0..fields.cols).map(key_of));
        if let Some((column, descends)) = by_value {
            let mut rows_of_group = vec![Vec::new(); groups.len()];
            for (row, group) in group_of_row.iter().enumerate() {
                rows_of_group[*group].push(row);
            }
            let function = &aggregations.functions[column / values.cols].function;
            let column = column % values.cols;
            let pick = |rows: &[usize]| {
                let cells = rows.iter().map(|row| values.at(*row, column).clone());
                column_of(cells.collect())
            };
            let all = (0..values.rows).collect::<Vec<_>>();
            let mut results = Vec::with_capacity(groups.len());
            for rows in &rows_of_group {
                let mut given = vec![pick(rows)];
                if takes_total(function) {
                    given.push(pick(&all));
                }
                results.push(self.lambda_element(function, given)?);
            }
            // Within a hierarchy only the innermost groups follow their values.
            let place = if options.is_table { 0 } else { fields.cols - 1 };
            keys.insert(place, (results, descends));
        }
        let order = sorted_positions(groups.len(), &keys);
        let mut place_of_group = vec![0; groups.len()];
        for (place, group) in order.iter().enumerate() {
            place_of_group[*group] = place;
        }
        let mut axis = Axis {
            fields: fields.cols,
            groups: order.iter().map(|group| groups[*group].clone()).collect(),
            group_of_row: group_of_row
                .into_iter()
                .map(|group| place_of_group[group])
                .collect(),
            spans: Vec::new(),
            lines: Vec::new(),
            total: TOTAL,
        };
        axis.lay_out(options.total_depth);
        Ok(axis)
    }
}

/// Whether a source has headers when the formula does not say so: its first value is text, and the
/// second is a number.
fn headers_are_there(values: &FormulaArrayResult) -> bool {
    values.rows > 1
        && values.at(0, 0).as_text().is_some()
        && matches!(values.at(1, 0), CellValue::Number(_))
}

/// Whether a function wants the values of the total that a group belongs to.
fn takes_total(function: &FormulaValueProbe) -> bool {
    match function {
        FormulaValueProbe::Lambda { parameters, body } => {
            parameters.len() > 1
                || function_name_of(parameters, body)
                    .is_some_and(|name| name.eq_ignore_ascii_case("PERCENTOF"))
        }
        _ => false,
    }
}

/// The arguments of `HSTACK(…)`, or of `VSTACK(…)` with `true`, if this is one.
fn stacked_arguments(text: &str) -> Option<(bool, Vec<&str>)> {
    let text = text.trim();
    let (name, rest) = text.split_once('(')?;
    let is_vertical = match name.trim().to_ascii_uppercase().as_str() {
        "HSTACK" => false,
        "VSTACK" => true,
        _ => return None,
    };
    let inner = rest.strip_suffix(')')?;
    let mut arguments = Vec::new();
    let (mut depth, mut start, mut quote) = (0_usize, 0, None);
    for (index, ch) in inner.char_indices() {
        match (quote, ch) {
            (Some(open), ch) if ch == open => quote = None,
            (Some(_), _) => {}
            (None, '"' | '\'') => quote = Some(ch),
            (None, '(' | '{' | '[') => depth += 1,
            (None, ')' | '}' | ']') => depth = depth.checked_sub(1)?,
            (None, ',') if depth == 0 => {
                arguments.push(inner[start..index].trim());
                start = index + 1;
            }
            _ => {}
        }
    }
    arguments.push(inner[start..].trim());
    Some((is_vertical, arguments))
}
