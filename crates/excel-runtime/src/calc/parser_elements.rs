//! Functions of single values applied to arrays.
//!
//! `LEN(A1:A5)` inside an array expression is five lengths, and `VLOOKUP({"a","b"},…)` is two
//! lookups. An argument that takes one value but holds an array calculates the function once for
//! each element, broadcast across every such argument.

use super::*;
use std::ops::Range;

/// Marks an element of an evaluated argument in the text of a call. The private-use characters
/// `U+E000` onwards stand for the call's arguments in order.
const ELEMENT_MARK: u32 = 0xE000;
const ELEMENT_MARKS: usize = 0x100;

/// The largest array a call returns.
const MAX_ELEMENT_RESULTS: usize = 1 << 22;

/// The arguments of a function that take one value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum ElementArguments {
    All,
    At(&'static [usize]),
}

impl ElementArguments {
    fn includes(self, index: usize) -> bool {
        match self {
            Self::All => true,
            Self::At(indexes) => indexes.contains(&index),
        }
    }

    /// The arguments of `name`, in upper case, that take one value, or `None` for a function
    /// that takes only ranges and arrays or evaluates its own arguments.
    pub(super) fn of(name: &str) -> Option<Self> {
        Some(match name {
            "ABS" | "ACCRINTM" | "ACOS" | "ACOSH" | "ACOT" | "ACOTH" | "ADDRESS" | "AMORDEGRC"
            | "AMORLINC" | "ARABIC" | "ASC" | "ASIN" | "ASINH" | "ATAN" | "ATAN2" | "ATANH"
            | "BAHTTEXT" | "BASE" | "BESSELI" | "BESSELJ" | "BESSELK" | "BESSELY" | "BETA.DIST"
            | "BETA.INV" | "BETADIST" | "BETAINV" | "BIN2DEC" | "BIN2HEX" | "BIN2OCT"
            | "BINOM.DIST" | "BINOM.DIST.RANGE" | "BINOM.INV" | "BINOMDIST" | "BITAND"
            | "BITLSHIFT" | "BITOR" | "BITRSHIFT" | "BITXOR" | "CEILING" | "CEILING.MATH"
            | "CEILING.PRECISE" | "CHAR" | "CHIDIST" | "CHIINV" | "CHISQ.DIST"
            | "CHISQ.DIST.RT" | "CHISQ.INV" | "CHISQ.INV.RT" | "CLEAN" | "CODE" | "COMBIN"
            | "COMBINA" | "COMPLEX" | "CONFIDENCE" | "CONFIDENCE.NORM" | "CONFIDENCE.T"
            | "CONVERT" | "COS" | "COSH" | "COT" | "COTH" | "CRITBINOM" | "CSC" | "CSCH"
            | "CUMIPMT" | "CUMPRINC" | "DATE" | "DATEDIF" | "DATEVALUE" | "DAY" | "DAYS"
            | "DAYS360" | "DB" | "DBCS" | "DDB" | "DEC2BIN" | "DEC2HEX" | "DEC2OCT" | "DECIMAL"
            | "DEGREES" | "DELTA" | "DOLLAR" | "DOLLARDE" | "DOLLARFR" | "EDATE" | "EFFECT"
            | "ENCODEURL" | "EOMONTH" | "ERF" | "ERF.PRECISE" | "ERFC" | "ERFC.PRECISE"
            | "ERROR.TYPE" | "EVEN" | "EXACT" | "EXP" | "EXPON.DIST" | "EXPONDIST" | "F.DIST"
            | "F.DIST.RT" | "F.INV" | "F.INV.RT" | "FACT" | "FACTDOUBLE" | "FDIST" | "FIND"
            | "FINDB" | "FINV" | "FISHER" | "FISHERINV" | "FIXED" | "FLOOR" | "FLOOR.MATH"
            | "FLOOR.PRECISE" | "FV" | "GAMMA" | "GAMMA.DIST" | "GAMMA.INV" | "GAMMADIST"
            | "GAMMAINV" | "GAMMALN" | "GAMMALN.PRECISE" | "GAUSS" | "GESTEP" | "HEX2BIN"
            | "HEX2DEC" | "HEX2OCT" | "HOUR" | "HYPERLINK" | "HYPGEOM.DIST" | "HYPGEOMDIST"
            | "IFERROR" | "IFNA" | "IFS" | "IMABS" | "IMAGINARY" | "IMARGUMENT" | "IMCONJUGATE"
            | "IMCOS" | "IMCOSH" | "IMCOT" | "IMCSC" | "IMCSCH" | "IMDIV" | "IMEXP" | "IMLN"
            | "IMLOG10" | "IMLOG2" | "IMPOWER" | "IMREAL" | "IMSEC" | "IMSECH" | "IMSIN"
            | "IMSINH" | "IMSQRT" | "IMSUB" | "IMTAN" | "INT" | "IPMT" | "ISBLANK" | "ISERR"
            | "ISERROR" | "ISEVEN" | "ISLOGICAL" | "ISNA" | "ISNONTEXT" | "ISNUMBER"
            | "ISO.CEILING" | "ISODD" | "ISOWEEKNUM" | "ISPMT" | "ISTEXT" | "JIS" | "LEFT"
            | "LEFTB" | "LEN" | "LENB" | "LN" | "LOG" | "LOG10" | "LOGINV" | "LOGNORM.DIST"
            | "LOGNORM.INV" | "LOGNORMDIST" | "LOWER" | "MID" | "MIDB" | "MINUTE" | "MOD"
            | "MONTH" | "MROUND" | "N" | "NEGBINOM.DIST" | "NEGBINOMDIST" | "NOMINAL"
            | "NORM.DIST" | "NORM.INV" | "NORM.S.DIST" | "NORM.S.INV" | "NORMDIST" | "NORMINV"
            | "NORMSDIST" | "NORMSINV" | "NOT" | "NPER" | "NUMBERVALUE" | "OCT2BIN" | "OCT2DEC"
            | "OCT2HEX" | "ODD" | "PDURATION" | "PERMUT" | "PERMUTATIONA" | "PHI" | "PMT"
            | "POISSON" | "POISSON.DIST" | "POWER" | "PPMT" | "PROPER" | "PV" | "QUOTIENT"
            | "RADIANS" | "RANDBETWEEN" | "RATE" | "REGEXEXTRACT" | "REGEXREPLACE"
            | "REGEXTEST" | "REPLACE" | "REPLACEB" | "REPT" | "RIGHT" | "RIGHTB" | "ROMAN"
            | "ROUND" | "ROUNDDOWN" | "ROUNDUP" | "RRI" | "SEARCH" | "SEARCHB" | "SEC" | "SECH"
            | "SECOND" | "SIGN" | "SIN" | "SINH" | "SLN" | "SQRT" | "SQRTPI" | "STANDARDIZE"
            | "SUBSTITUTE" | "SWITCH" | "SYD" | "T" | "T.DIST" | "T.DIST.2T" | "T.DIST.RT"
            | "T.INV" | "T.INV.2T" | "TAN" | "TANH" | "TDIST" | "TEXT" | "TEXTAFTER"
            | "TEXTBEFORE" | "TIME" | "TIMEVALUE" | "TINV" | "TRIM" | "TRUNC" | "UNICHAR"
            | "UNICODE" | "UPPER" | "VALUE" | "VALUETOTEXT" | "VDB" | "WEEKDAY" | "WEEKNUM"
            | "WEIBULL" | "WEIBULL.DIST" | "YEAR" | "YEARFRAC" => Self::All,
            "INDEX" => Self::At(&[1, 2, 3]),
            "OFFSET" => Self::At(&[1, 2, 3, 4]),
            "INDIRECT" | "MATCH" | "XMATCH" | "LOOKUP" | "XLOOKUP" => Self::At(&[0]),
            "VLOOKUP" | "HLOOKUP" => Self::At(&[0, 2]),
            "LARGE" | "SMALL" | "PERCENTILE" | "PERCENTILE.EXC" | "PERCENTILE.INC"
            | "PERCENTRANK" | "PERCENTRANK.EXC" | "PERCENTRANK.INC" | "QUARTILE"
            | "QUARTILE.EXC" | "QUARTILE.INC" => Self::At(&[1]),
            "RANK" | "RANK.AVG" | "RANK.EQ" => Self::At(&[0]),
            "NETWORKDAYS" | "NETWORKDAYS.INTL" | "WORKDAY" | "WORKDAY.INTL" => Self::At(&[0, 1]),
            _ => return None,
        })
    }
}

/// The single-value arguments of the functions that take a reference an array of offsets or names
/// can make many of: `SUBTOTAL(3,OFFSET(A1,ROW(1:9),0))` counts nine cells one by one, and
/// `SUMIF(INDIRECT(B1:B3&"!A:A"),"x")` sums over three sheets.
fn reference_array_elements(name: &str) -> Option<ElementArguments> {
    Some(match name {
        "SUBTOTAL" | "N" | "T" => ElementArguments::At(&[0]),
        "COUNTIF" | "SUMIF" | "AVERAGEIF" => ElementArguments::At(&[1]),
        "COUNTIFS" => ElementArguments::At(&[1, 3, 5, 7, 9, 11, 13, 15]),
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => {
            ElementArguments::At(&[2, 4, 6, 8, 10, 12, 14, 16])
        }
        _ => return None,
    })
}

/// The arguments of a call, as spans of its text without surrounding white space.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct CallArguments {
    pub(super) spans: Vec<Range<usize>>,
    /// The index just past the closing `)`.
    pub(super) end: usize,
}

/// The value of an array of one element, which stands for that element wherever a function takes
/// a single value.
pub(super) fn formula_first_element(value: FormulaValueProbe) -> FormulaValueProbe {
    match value {
        FormulaValueProbe::Array(array) => array.values.into_iter().next().map_or(
            FormulaValueProbe::Blank,
            formula_value_probe_from_cell_value,
        ),
        value => value,
    }
}

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    /// Splits the call whose arguments start at `start` at its own commas.
    pub(super) fn call_arguments(&self, start: usize) -> Result<CallArguments, FormulaEvalError> {
        let bytes = self.input.as_bytes();
        let trimmed = |from: usize, to: usize| {
            let text = &self.input[from..to];
            let from = from + (text.len() - text.trim_start().len());
            from..from + text.trim().len()
        };
        let mut spans = Vec::new();
        let mut depth = 0_usize;
        let mut argument = start;
        let mut index = start;
        while index < bytes.len() {
            match bytes[index] {
                quote @ (b'"' | b'\'') => {
                    index += 1;
                    while index < bytes.len() {
                        if bytes[index] == quote {
                            if bytes.get(index + 1) == Some(&quote) {
                                index += 1;
                            } else {
                                break;
                            }
                        }
                        index += 1;
                    }
                }
                b'(' | b'[' | b'{' => depth += 1,
                b')' if depth == 0 => {
                    let last = trimmed(argument, index);
                    if !(spans.is_empty() && last.is_empty()) {
                        spans.push(last);
                    }
                    return Ok(CallArguments {
                        spans,
                        end: index + 1,
                    });
                }
                b')' | b']' | b'}' => depth = depth.saturating_sub(1),
                b',' if depth == 0 => {
                    spans.push(trimmed(argument, index));
                    argument = index + 1;
                }
                _ => {}
            }
            index += 1;
        }
        Err(FormulaEvalError::Unsupported)
    }

    /// Moves past an argument without evaluating it.
    pub(super) fn skip_argument(&mut self) -> Result<(), FormulaEvalError> {
        let arguments = self.call_arguments(self.index)?;
        self.index = arguments
            .spans
            .first()
            .map_or(arguments.end - 1, |argument| argument.end);
        self.skip_whitespace();
        Ok(())
    }

    /// The element an argument mark stands for.
    pub(super) fn consume_element_mark(&mut self) -> Option<FormulaValueProbe> {
        let mark = self.peek_char()?;
        let index = u32::from(mark).checked_sub(ELEMENT_MARK)? as usize;
        let element = self.elements.get(index)?.clone();
        self.index += mark.len_utf8();
        Some(element)
    }

    /// Whether the text of an argument is a reference or a call that returns one.
    pub(super) fn span_reads_as_reference(&self, span: &Range<usize>) -> bool {
        let text = &self.input[span.clone()];
        if let Some(open) = text.find('(')
            && is_reference_function_name(text[..open].trim_end())
        {
            return true;
        }
        let unquoted = match text.rfind("'!") {
            Some(quote) if text.starts_with('\'') => &text[quote + 2..],
            _ => text,
        };
        unquoted
            .chars()
            .next()
            .is_some_and(|ch| is_formula_name_start(ch) || matches!(ch, '$' | '[' | '('))
            && unquoted
                .chars()
                .all(|ch| is_formula_name_char(ch) || "$:![]#(), ".contains(ch))
            && !unquoted[1..].contains('(')
            && !unquoted.eq_ignore_ascii_case("TRUE")
            && !unquoted.eq_ignore_ascii_case("FALSE")
    }

    /// The function of a call that is a whole argument and makes its reference from values.
    fn reference_call(&self, span: &Range<usize>) -> Option<(&'static str, usize)> {
        let text = &self.input[span.clone()];
        let open = text.find('(')?;
        let name = ["OFFSET", "INDIRECT"]
            .into_iter()
            .find(|name| text[..open].trim_end().eq_ignore_ascii_case(name))?;
        let start = span.start + open + 1;
        let end = self.call_arguments(start).ok()?.end;
        (end == span.end).then_some((name, start))
    }

    /// The arguments of `name` that take one value because of a reference made from an array.
    pub(super) fn reference_elements(
        &self,
        name: &str,
        arguments_start: usize,
    ) -> Option<ElementArguments> {
        let elements = reference_array_elements(name)?;
        self.call_arguments(arguments_start)
            .ok()?
            .spans
            .iter()
            .any(|span| self.reference_call(span).is_some())
            .then_some(elements)
    }

    /// Whether an argument in this text can hold an array although ranges read as single cells.
    fn text_can_hold_array(&self, text: &str) -> bool {
        text.contains('{')
            || formula_calls_any(text, &ARRAY_FUNCTION_NAMES)
            || self
                .bindings
                .iter()
                .any(|(_, value)| matches!(value, FormulaValueProbe::Array(_)))
            || self
                .elements
                .iter()
                .any(|value| matches!(value, FormulaValueProbe::Array(_)))
    }

    /// Evaluates the arguments of `name` that take one value and calculates it once per element
    /// when any of them is an array. Returns `None`, with nothing evaluated, when no argument can
    /// be one.
    pub(super) fn parse_element_call(
        &mut self,
        name: &str,
        elements: ElementArguments,
        arguments_start: usize,
    ) -> Result<Option<FormulaValueProbe>, FormulaEvalError> {
        let arguments = self.call_arguments(arguments_start)?;
        let ranges_are_arrays = self.evaluator.range_operands_are_arrays;
        if arguments.spans.len() > ELEMENT_MARKS
            || (!ranges_are_arrays
                && !self.text_can_hold_array(&self.input[arguments_start..arguments.end]))
        {
            return Ok(None);
        }
        let expands_references = self.reference_elements(name, arguments_start).is_some();
        let mut text = String::with_capacity(arguments.end - arguments_start);
        let mut values = Vec::with_capacity(arguments.spans.len());
        // The arguments of a reference that takes arrays are arguments of the call itself.
        let mut pending = Vec::new();
        for (index, span) in arguments.spans.iter().enumerate() {
            let separator = if index > 0 { "," } else { "" };
            if let Some((reference_name, start)) =
                self.reference_call(span).filter(|_| expands_references)
            {
                let elements =
                    ElementArguments::of(reference_name).ok_or(FormulaEvalError::Unsupported)?;
                let inner = self.call_arguments(start)?.spans;
                let count = inner.len();
                for (index, span) in inner.into_iter().enumerate() {
                    let before = if index == 0 {
                        format!("{separator}{reference_name}(")
                    } else {
                        ",".to_string()
                    };
                    let after = if index + 1 == count { ")" } else { "" };
                    pending.push((before, span, elements.includes(index), after));
                }
            } else {
                let takes_element = elements.includes(index);
                pending.push((separator.to_string(), span.clone(), takes_element, ""));
            }
        }
        if pending.len() > ELEMENT_MARKS {
            return Ok(None);
        }
        let mut varies = Vec::with_capacity(pending.len());
        for (index, (before, span, takes_element, after)) in pending.iter().enumerate() {
            let takes_element = *takes_element;
            text.push_str(before);
            varies.push(takes_element);
            // The criteria functions read their other arguments themselves.
            if span.is_empty()
                || (!takes_element
                    && (reference_array_elements(name).is_some()
                        || self.span_reads_as_reference(span)))
            {
                text.push_str(&self.input[span.clone()]);
                text.push_str(after);
                values.push(FormulaValueProbe::Omitted);
                continue;
            }
            self.index = span.start;
            let value = if matches!(name, "N" | "T")
                && let Some(reference) = self.parse_reference_set_before_boundary(&[')'])?
            {
                // `N` and `T` read the first cell of a range.
                let (sheet_id, rect) = reference.single_area()?;
                self.evaluator
                    .lookup_result_at(sheet_id, rect.row_first, rect.col_first)?
            } else {
                self.evaluator.range_operands_are_arrays |=
                    !takes_element && takes_array_arguments(name);
                let value = self.parse_value_probe_argument();
                self.evaluator.range_operands_are_arrays = ranges_are_arrays;
                value?
            };
            self.skip_whitespace();
            if self.index != span.end {
                return Err(FormulaEvalError::Unsupported);
            }
            text.push(
                char::from_u32(ELEMENT_MARK + index as u32).ok_or(FormulaEvalError::Unsupported)?,
            );
            text.push_str(after);
            values.push(value);
        }
        text.push(')');
        self.index = arguments.end;

        let varies = |index: usize, value: &FormulaValueProbe| {
            varies[index] && matches!(value, FormulaValueProbe::Array(_))
        };
        let shape = values
            .iter()
            .enumerate()
            .filter(|(index, value)| varies(*index, value))
            .map(|(_, value)| formula_value_shape(value))
            .reduce(|left, right| (left.0.max(right.0), left.1.max(right.1)));
        let mut parser = FormulaParser::new(
            &text,
            &mut *self.evaluator,
            self.sheet_id,
            self.current_position,
        );
        parser.bindings = self.bindings.clone();
        let Some((rows, cols)) = shape else {
            parser.elements = values;
            return parser.parse_typed_function(name).map(Some);
        };
        if rows.saturating_mul(cols) > MAX_ELEMENT_RESULTS {
            return Err(FormulaEvalError::Unsupported);
        }
        parser.elements = values
            .iter()
            .enumerate()
            .map(|(index, value)| {
                if varies(index, value) {
                    FormulaValueProbe::Omitted
                } else {
                    value.clone()
                }
            })
            .collect();
        let varying = values
            .iter()
            .enumerate()
            .filter(|(index, value)| varies(*index, value))
            .map(|(index, value)| (index, value))
            .collect::<Vec<_>>();
        let mut results: Vec<CellValue> = Vec::with_capacity(rows * cols);
        for row in 0..rows {
            for col in 0..cols {
                let mut repeats = !results.is_empty();
                for (index, value) in &varying {
                    let element = formula_value_element(value, row, col);
                    repeats &= parser.elements[*index] == element;
                    parser.elements[*index] = element;
                }
                // Long blank tails and repeated keys need no second calculation.
                if repeats && let Some(previous) = results.last() {
                    let previous = previous.clone();
                    results.push(previous);
                    continue;
                }
                parser.index = 0;
                let result = match parser.parse_typed_function(name) {
                    Ok(value) => formula_first_element(value),
                    Err(FormulaEvalError::Unsupported) => {
                        return Err(FormulaEvalError::Unsupported);
                    }
                    Err(error) => FormulaValueProbe::Error(error),
                };
                results.push(
                    formula_cell_value_from_probe(result)
                        .unwrap_or(CellValue::Error(CellError::Value)),
                );
            }
        }
        Ok(Some(FormulaValueProbe::Array(FormulaArrayResult {
            rows,
            cols,
            values: results,
        })))
    }
}
