//! Exact, approximate, wildcard, and binary lookup matching.

use super::range_values::{RangeValues, ValueKey};
use super::*;
use std::rc::Rc;

/// The values a lookup searches: one row or column of a range or array.
#[derive(Debug, Clone)]
pub(super) struct LookupVector {
    len: usize,
    values: Rc<RangeValues>,
}

impl LookupVector {
    pub(super) fn new(len: usize, values: Rc<RangeValues>) -> Self {
        Self { len, values }
    }

    /// The position of a value `MATCH`, `VLOOKUP`, `HLOOKUP`, or `LOOKUP` looks for.
    pub(super) fn position(
        &self,
        lookup_value: &FormulaValueProbe,
        mode: FormulaLookupMode,
        context: &CalcContext,
    ) -> Result<usize, FormulaEvalError> {
        // A blank lookup value is 0.
        let lookup_value = &match lookup_value {
            FormulaValueProbe::Blank => FormulaValueProbe::Number(0.0),
            value => searchable(value)?.clone(),
        };
        match mode {
            FormulaLookupMode::Exact => match lookup_value {
                FormulaValueProbe::Text(pattern) if pattern.contains(['*', '?', '~']) => {
                    self.wildcard_position(pattern, false)
                }
                value => self.equal_position(value, false, context),
            },
            FormulaLookupMode::ApproxAscending => self.last_not_above(lookup_value),
            FormulaLookupMode::ApproxDescending => self
                .ordered(lookup_value)
                .take_while(|(_, ordering)| ordering.is_ge())
                .last()
                .map(|(position, _)| position),
        }
        .ok_or(FormulaEvalError::NA)
    }

    /// The position of a value `XLOOKUP` or `XMATCH` looks for.
    pub(super) fn extended_position(
        &self,
        lookup_value: &FormulaValueProbe,
        mode: FormulaXLookupMatchMode,
        search_mode: FormulaXLookupSearchMode,
        context: &CalcContext,
    ) -> Result<usize, FormulaEvalError> {
        let lookup_value = searchable(lookup_value)?;
        let reverse = match search_mode {
            FormulaXLookupSearchMode::Forward => false,
            FormulaXLookupSearchMode::Reverse => true,
            FormulaXLookupSearchMode::BinaryAscending => {
                return self.binary_position(lookup_value, mode, true);
            }
            FormulaXLookupSearchMode::BinaryDescending => {
                return self.binary_position(lookup_value, mode, false);
            }
        };
        if let (FormulaXLookupMatchMode::Wildcard, FormulaValueProbe::Text(pattern)) =
            (mode, lookup_value)
        {
            return self
                .wildcard_position(pattern, reverse)
                .ok_or(FormulaEvalError::NA);
        }
        if let Some(position) = self.equal_position(lookup_value, reverse, context) {
            return Ok(position);
        }
        let wanted = match mode {
            FormulaXLookupMatchMode::ExactOrNextSmaller => Ordering::Less,
            FormulaXLookupMatchMode::ExactOrNextLarger => Ordering::Greater,
            FormulaXLookupMatchMode::Exact | FormulaXLookupMatchMode::Wildcard => {
                return Err(FormulaEvalError::NA);
            }
        };
        let mut best = None::<(usize, FormulaValueProbe)>;
        for (offset, value) in self.values.iter() {
            let value = formula_value_probe_from_cell_value(value.clone());
            if formula_value_probe_ordering(&value, lookup_value) != Some(wanted) {
                continue;
            }
            let nearer = best.as_ref().is_none_or(|(_, best)| {
                match formula_value_probe_ordering(&value, best) {
                    Some(Ordering::Equal) => reverse,
                    Some(ordering) => ordering == wanted.reverse(),
                    None => false,
                }
            });
            if nearer {
                best = Some((offset as usize, value));
            }
        }
        best.map(|(position, _)| position)
            .ok_or(FormulaEvalError::NA)
    }

    /// The first or last value equal to the lookup value. A blank finds a blank cell.
    fn equal_position(
        &self,
        lookup_value: &FormulaValueProbe,
        last: bool,
        context: &CalcContext,
    ) -> Option<usize> {
        if matches!(lookup_value, FormulaValueProbe::Blank) {
            let is_blank = |position: &usize| self.values.get(*position as u64).is_none();
            return if last {
                (0..self.len).rev().find(is_blank)
            } else {
                (0..self.len).find(is_blank)
            };
        }
        let key = ValueKey::of(
            &formula_cell_value_from_probe(lookup_value.clone())?,
            context,
        )?;
        // Text that reads as a number shares that number's key but does not equal it.
        let mut equal = self
            .values
            .equal_to(&key, context)
            .iter()
            .map(|position| self.values.entry(*position))
            .filter(|(_, value)| {
                formula_value_probe_ordering(
                    &formula_value_probe_from_cell_value((*value).clone()),
                    lookup_value,
                ) == Some(Ordering::Equal)
            })
            .map(|(offset, _)| offset as usize);
        if last { equal.last() } else { equal.next() }
    }

    fn wildcard_position(&self, pattern: &str, last: bool) -> Option<usize> {
        let tokens = formula_wildcard_tokens(pattern, true);
        let mut matches = self
            .values
            .iter()
            .filter(|(_, value)| {
                value.as_text().is_some_and(|text| {
                    formula_wildcard_tokens_match(
                        &tokens,
                        &formula_wildcard_chars(text, true),
                        false,
                    )
                })
            })
            .map(|(offset, _)| offset as usize);
        if last { matches.last() } else { matches.next() }
    }

    /// The positions of values with their order against the lookup value, where numbers come
    /// before text and text before logicals.
    fn ordered<'v>(
        &'v self,
        lookup_value: &'v FormulaValueProbe,
    ) -> impl Iterator<Item = (usize, Ordering)> + 'v {
        self.values.iter().filter_map(|(offset, value)| {
            let value = formula_value_probe_from_cell_value(value.clone());
            formula_value_probe_ordering(&value, lookup_value)
                .or_else(|| {
                    let rank = |value: &FormulaValueProbe| match value {
                        FormulaValueProbe::Number(_) | FormulaValueProbe::Blank => Some(0),
                        FormulaValueProbe::Text(_) => Some(1),
                        FormulaValueProbe::Bool(_) => Some(2),
                        _ => None,
                    };
                    Some(rank(&value)?.cmp(&rank(lookup_value)?))
                })
                .map(|ordering| (offset as usize, ordering))
        })
    }

    /// The last value not above the lookup value by the binary search Excel makes, which reads
    /// past blanks, errors, and values of other types. From an equal value it walks to the last
    /// of the equal ones that follow.
    fn last_not_above(&self, lookup_value: &FormulaValueProbe) -> Option<usize> {
        let ordered_from = |first: usize, end: usize| {
            self.values
                .iter_from(first as u64)
                .take_while(move |(offset, _)| (*offset as usize) < end)
                .filter_map(|(offset, value)| {
                    let value = formula_value_probe_from_cell_value(value.clone());
                    formula_value_probe_ordering(&value, lookup_value)
                        .map(|ordering| (offset as usize, ordering))
                })
        };
        let mut low = 0;
        let mut high = self.len;
        let mut best = None;
        while low < high {
            let middle = low + (high - 1 - low) / 2;
            match ordered_from(middle, high).next() {
                Some((position, Ordering::Equal)) => {
                    return ordered_from(position, high)
                        .take_while(|(_, ordering)| ordering.is_eq())
                        .last()
                        .map(|(position, _)| position);
                }
                Some((position, Ordering::Less)) => {
                    best = Some(position);
                    low = position + 1;
                }
                _ => high = middle,
            }
        }
        best
    }

    /// The position a binary `XLOOKUP` search finds in values sorted in the given direction.
    fn binary_position(
        &self,
        lookup_value: &FormulaValueProbe,
        mode: FormulaXLookupMatchMode,
        ascending: bool,
    ) -> Result<usize, FormulaEvalError> {
        if matches!(mode, FormulaXLookupMatchMode::Wildcard) {
            return Err(FormulaEvalError::Value);
        }
        let comparable = self.ordered(lookup_value).collect::<Vec<_>>();
        let before = if ascending {
            Ordering::Less
        } else {
            Ordering::Greater
        };
        let position = comparable.partition_point(|(_, ordering)| *ordering == before);
        let at = comparable.get(position).copied();
        if let Some((offset, Ordering::Equal)) = at {
            return Ok(offset);
        }
        let previous = position
            .checked_sub(1)
            .and_then(|position| comparable.get(position))
            .copied();
        match (mode, ascending) {
            (FormulaXLookupMatchMode::ExactOrNextSmaller, true)
            | (FormulaXLookupMatchMode::ExactOrNextLarger, false) => previous,
            (FormulaXLookupMatchMode::ExactOrNextSmaller, false)
            | (FormulaXLookupMatchMode::ExactOrNextLarger, true) => at,
            _ => None,
        }
        .map(|(offset, _)| offset)
        .ok_or(FormulaEvalError::NA)
    }
}

/// A lookup value that can equal a cell: an error is the result of the lookup.
fn searchable(value: &FormulaValueProbe) -> Result<&FormulaValueProbe, FormulaEvalError> {
    match value {
        FormulaValueProbe::Error(error) => Err(*error),
        FormulaValueProbe::Array(_) => Err(FormulaEvalError::Unsupported),
        FormulaValueProbe::Lambda { .. } => Err(FormulaEvalError::Value),
        FormulaValueProbe::Omitted => Ok(&FormulaValueProbe::Blank),
        value => Ok(value),
    }
}

/// The order of two values of one type, or `None` for values of different types, blanks, and
/// errors, which lookups pass over.
pub(super) fn formula_value_probe_ordering(
    left: &FormulaValueProbe,
    right: &FormulaValueProbe,
) -> Option<Ordering> {
    match (left, right) {
        (FormulaValueProbe::Bool(left), FormulaValueProbe::Bool(right)) => Some(left.cmp(right)),
        (FormulaValueProbe::Number(left), FormulaValueProbe::Number(right)) => {
            left.partial_cmp(right)
        }
        (FormulaValueProbe::Text(left), FormulaValueProbe::Text(right)) => {
            Some(left.to_lowercase().cmp(&right.to_lowercase()))
        }
        _ => None,
    }
}

pub(super) fn formula_wildcard_find(
    pattern: &str,
    value: &str,
    start: usize,
    case_insensitive: bool,
) -> Option<usize> {
    let tokens = formula_wildcard_tokens(pattern, case_insensitive);
    let chars = formula_wildcard_chars(value, case_insensitive);
    for index in start.saturating_sub(1)..=chars.len() {
        if formula_wildcard_tokens_match(tokens.as_slice(), &chars[index..], true) {
            return Some(index + 1);
        }
    }
    None
}

/// Whether a whole text fits a pattern with `*`, `?`, and `~`.
pub(crate) fn text_fits(text: &str, pattern: &str) -> bool {
    let tokens = formula_wildcard_tokens(&pattern.to_lowercase(), true);
    let text = formula_wildcard_chars(&text.to_lowercase(), true);
    formula_wildcard_tokens_match(&tokens, &text, false)
}

pub(super) fn formula_wildcard_tokens(
    pattern: &str,
    case_insensitive: bool,
) -> Vec<FormulaWildcardToken> {
    let mut tokens = Vec::new();
    let mut chars = pattern.chars();
    while let Some(ch) = chars.next() {
        match ch {
            '*' => tokens.push(FormulaWildcardToken::AnySequence),
            '?' => tokens.push(FormulaWildcardToken::AnyChar),
            '~' => {
                let literal = chars.next().unwrap_or('~');
                tokens.push(FormulaWildcardToken::Literal(formula_wildcard_char(
                    literal,
                    case_insensitive,
                )));
            }
            literal => tokens.push(FormulaWildcardToken::Literal(formula_wildcard_char(
                literal,
                case_insensitive,
            ))),
        }
    }
    tokens
}

pub(super) fn formula_wildcard_chars(value: &str, case_insensitive: bool) -> Vec<char> {
    value
        .chars()
        .map(|ch| formula_wildcard_char(ch, case_insensitive))
        .collect()
}

pub(super) fn formula_wildcard_char(ch: char, case_insensitive: bool) -> char {
    if case_insensitive {
        ch.to_ascii_lowercase()
    } else {
        ch
    }
}

pub(super) fn formula_wildcard_tokens_match(
    tokens: &[FormulaWildcardToken],
    chars: &[char],
    accept_prefix: bool,
) -> bool {
    fn matches_from(
        tokens: &[FormulaWildcardToken],
        chars: &[char],
        accept_prefix: bool,
        token_index: usize,
        char_index: usize,
        memo: &mut [Vec<Option<bool>>],
    ) -> bool {
        if let Some(value) = memo[token_index][char_index] {
            return value;
        }
        let matched = if token_index == tokens.len() {
            accept_prefix || char_index == chars.len()
        } else {
            match tokens[token_index] {
                FormulaWildcardToken::Literal(expected) => {
                    char_index < chars.len()
                        && chars[char_index] == expected
                        && matches_from(
                            tokens,
                            chars,
                            accept_prefix,
                            token_index + 1,
                            char_index + 1,
                            memo,
                        )
                }
                FormulaWildcardToken::AnyChar => {
                    char_index < chars.len()
                        && matches_from(
                            tokens,
                            chars,
                            accept_prefix,
                            token_index + 1,
                            char_index + 1,
                            memo,
                        )
                }
                FormulaWildcardToken::AnySequence => {
                    matches_from(
                        tokens,
                        chars,
                        accept_prefix,
                        token_index + 1,
                        char_index,
                        memo,
                    ) || (char_index < chars.len()
                        && matches_from(
                            tokens,
                            chars,
                            accept_prefix,
                            token_index,
                            char_index + 1,
                            memo,
                        ))
                }
            }
        };
        memo[token_index][char_index] = Some(matched);
        matched
    }

    let mut memo = vec![vec![None; chars.len() + 1]; tokens.len() + 1];
    matches_from(tokens, chars, accept_prefix, 0, 0, &mut memo)
}
