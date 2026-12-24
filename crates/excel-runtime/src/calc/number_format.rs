//! Number format codes, as `TEXT` applies them: sections and conditions, digit placeholders,
//! scaling, percentages, exponents, fractions, dates, elapsed times, and text sections.

use super::format_languages::{Calendar, Language, Numerals, Tag, era_of_day};
use super::*;

#[derive(Debug, Clone, PartialEq)]
enum Token {
    Literal(String),
    /// A digit placeholder: `0`, `#`, or `?`.
    Digit(char),
    Point,
    Comma,
    Percent,
    /// `E+`, `E-`, `e+`, or `e-`: the letter and whether a positive exponent shows its sign.
    Exponent(char, bool),
    /// `/` before denominator placeholders.
    Slash,
    /// `/` and a fixed denominator.
    FixedDenominator(u64, usize),
    Text,
    General,
    Year(usize),
    BuddhistYear(usize),
    /// `g`: the name of the era.
    Era(usize),
    /// `e` where years count from the start of an era.
    EraYear(usize),
    /// `aaa`: the day of the week in an East Asian language.
    LocalWeekday(usize),
    MonthOrMinute(usize),
    Day(usize),
    Hour(usize),
    Second(usize),
    /// The digits of a second's fraction: `.00`.
    SecondFraction(usize),
    AmPm(String),
    ElapsedHours(usize),
    ElapsedMinutes(usize),
    ElapsedSeconds(usize),
}

impl Token {
    fn is_date_or_time(&self) -> bool {
        matches!(
            self,
            Self::Year(_)
                | Self::BuddhistYear(_)
                | Self::Era(_)
                | Self::EraYear(_)
                | Self::LocalWeekday(_)
                | Self::MonthOrMinute(_)
                | Self::Day(_)
                | Self::Hour(_)
                | Self::Second(_)
                | Self::AmPm(_)
                | Self::ElapsedHours(_)
                | Self::ElapsedMinutes(_)
                | Self::ElapsedSeconds(_)
        )
    }
}

#[derive(Debug, Default)]
struct Section {
    condition: Option<(FormulaComparisonOperator, f64)>,
    tokens: Vec<Token>,
    /// The language that `[$-…]` names.
    tag: Option<Tag>,
    /// The number of `[DBNum…]`.
    db_num: Option<u8>,
    /// Whether the code means something that no source shows, such as the calendar of `b2`.
    is_unclear: bool,
}

impl Section {
    fn is_date_or_time(&self) -> bool {
        self.tokens.iter().any(Token::is_date_or_time)
    }

    fn is_text(&self) -> bool {
        self.tokens.contains(&Token::Text)
    }

    /// The language of the tag, unless it is the system's.
    fn tag_language(&self) -> Option<Language> {
        match self.tag {
            Some(Tag::Language { language, .. }) => language,
            _ => None,
        }
    }
}

/// The language and the numerals that a section shows its value in.
struct Speech {
    /// For the names of months, days, and halves of the day.
    names: Language,
    /// For the day of the week that `aaa` shows.
    weekdays: Language,
    /// For the names and years of eras.
    eras: Language,
    calendar: Calendar,
    numerals: Option<Numerals>,
    first_year_has_a_name: bool,
    /// Whether to show something readable where no source says what Excel shows.
    is_plain: bool,
}

impl Speech {
    /// Without a tag, names are English in every language that the runtime can have.
    const PLAIN: Self = Self {
        names: Language::English,
        weekdays: Language::English,
        eras: Language::English,
        calendar: Calendar::Gregorian,
        numerals: None,
        first_year_has_a_name: false,
        is_plain: true,
    };

    fn of(section: &Section, locale: RuntimeLocale) -> Result<Self, FormulaEvalError> {
        if section.is_unclear {
            return Err(FormulaEvalError::Unsupported);
        }
        let system = Language::from(locale.language);
        let tagged = section.tag_language();
        let local = tagged.unwrap_or(system);
        let (calendar, digits, first_year_has_a_name) = match section.tag {
            Some(Tag::Language {
                calendar,
                numerals,
                first_year_has_a_name,
                ..
            }) => (calendar, numerals, first_year_has_a_name),
            _ => (Calendar::Gregorian, 0, false),
        };
        let numerals = match section.db_num {
            Some(number) => Numerals::of_db_num(number, local),
            None => Numerals::of_tag(digits).ok_or(FormulaEvalError::Unsupported)?,
        };
        Ok(Self {
            names: tagged.unwrap_or(Language::English),
            weekdays: if local.is_east_asian() { local } else { system },
            eras: local,
            calendar,
            numerals,
            first_year_has_a_name,
            is_plain: false,
        })
    }

    /// A number of a date or a time, with at least `width` digits.
    fn part(&self, value: i64, width: usize) -> Result<String, FormulaEvalError> {
        match self.numerals {
            Some(numerals) => numerals
                .date_part(value, width)
                .ok_or(FormulaEvalError::Unsupported),
            None => Ok(format!("{value:0width$}")),
        }
    }

    /// A number whose digits stand for themselves, such as a year with four of them.
    fn digits(&self, text: String) -> Result<String, FormulaEvalError> {
        match self.numerals {
            Some(numerals) => numerals.digits(&text).ok_or(FormulaEvalError::Unsupported),
            None => Ok(text),
        }
    }

    /// The same where East Asian languages may spell the number out instead.
    fn script_digits(&self, text: String) -> Result<String, FormulaEvalError> {
        match self.numerals {
            Some(Numerals::EastAsian(..)) => Err(FormulaEvalError::Unsupported),
            _ => self.digits(text),
        }
    }
}

/// Whether a bracketed code only changes the color or the digit shapes, which text does not show.
fn is_display_modifier(code: &str) -> bool {
    let code = code.to_ascii_lowercase();
    matches!(
        code.as_str(),
        "black" | "blue" | "cyan" | "green" | "magenta" | "red" | "white" | "yellow"
    ) || code
        .strip_prefix("color")
        .is_some_and(|index| index.trim().parse::<u8>().is_ok())
        || code.starts_with("natnum")
}

fn parse_condition(code: &str) -> Option<(FormulaComparisonOperator, f64)> {
    let operators = [
        ("<=", FormulaComparisonOperator::LessThanOrEqual),
        (">=", FormulaComparisonOperator::GreaterThanOrEqual),
        ("<>", FormulaComparisonOperator::NotEqual),
        ("<", FormulaComparisonOperator::LessThan),
        (">", FormulaComparisonOperator::GreaterThan),
        ("=", FormulaComparisonOperator::Equal),
    ];
    let (rest, operator) = operators
        .into_iter()
        .find_map(|(prefix, operator)| Some((code.strip_prefix(prefix)?, operator)))?;
    Some((operator, rest.trim().parse().ok()?))
}

/// Splits a format code into its sections, or `None` when Excel would refuse the code.
fn read_sections(format: &str, locale: RuntimeLocale) -> Option<Vec<Section>> {
    let chars = format.chars().collect::<Vec<_>>();
    let mut sections = vec![Section::default()];
    let mut index = 0usize;
    let starts_with = |index: usize, text: &str| {
        let mut position = index;
        text.chars().all(|expected| {
            let matches = chars
                .get(position)
                .is_some_and(|ch| ch.eq_ignore_ascii_case(&expected));
            position += 1;
            matches
        })
    };
    let run = |index: usize| {
        let first = chars[index].to_ascii_lowercase();
        chars[index..]
            .iter()
            .take_while(|ch| ch.to_ascii_lowercase() == first)
            .count()
    };
    while index < chars.len() {
        let ch = chars[index];
        let section = sections.last_mut()?;
        let mut literal = |text: &str| match section.tokens.last_mut() {
            Some(Token::Literal(last)) => last.push_str(text),
            _ => section.tokens.push(Token::Literal(text.to_string())),
        };
        match ch {
            ';' => {
                index += 1;
                if sections.len() == 4 {
                    return None;
                }
                sections.push(Section::default());
            }
            '"' => {
                let end = chars[index + 1..].iter().position(|ch| *ch == '"')? + index + 1;
                literal(&chars[index + 1..end].iter().collect::<String>());
                index = end + 1;
            }
            '\\' => {
                literal(&chars.get(index + 1)?.to_string());
                index += 2;
            }
            // `_x` leaves the width of `x`, which text shows as a space.
            '_' => {
                chars.get(index + 1)?;
                literal(" ");
                index += 2;
            }
            // `*x` fills the cell, which text has no width for.
            '*' => {
                chars.get(index + 1)?;
                index += 2;
            }
            '[' => {
                let end = chars[index..].iter().position(|ch| *ch == ']')? + index;
                let code = chars[index + 1..end].iter().collect::<String>();
                index = end + 1;
                if let Some(currency) = code.strip_prefix('$') {
                    let (symbol, language) = currency.split_once('-').unwrap_or((currency, ""));
                    literal(symbol);
                    section.tag = Tag::parse(language).or(section.tag);
                    continue;
                }
                let lower = code.to_ascii_lowercase();
                if let Some(number) = lower.strip_prefix("dbnum") {
                    section.db_num = number
                        .parse()
                        .ok()
                        .filter(|number| (1..=4).contains(number));
                    continue;
                }
                let count = lower.len();
                let elapsed = |unit: char| count > 0 && lower.chars().all(|ch| ch == unit);
                if elapsed('h') {
                    section.tokens.push(Token::ElapsedHours(count));
                } else if elapsed('m') {
                    section.tokens.push(Token::ElapsedMinutes(count));
                } else if elapsed('s') {
                    section.tokens.push(Token::ElapsedSeconds(count));
                } else if code.starts_with(['<', '>', '=']) {
                    section.condition = Some(parse_condition(&code)?);
                } else if !is_display_modifier(&code) {
                    return None;
                }
            }
            '0' | '#' | '?' => {
                section.tokens.push(Token::Digit(ch));
                index += 1;
            }
            '%' => {
                section.tokens.push(Token::Percent);
                index += 1;
            }
            '@' => {
                section.tokens.push(Token::Text);
                index += 1;
            }
            '/' => {
                let denominator = chars[index + 1..]
                    .iter()
                    .skip_while(|ch| **ch == ' ')
                    .take_while(|ch| ch.is_ascii_digit())
                    .collect::<String>();
                let spaces = chars[index + 1..]
                    .iter()
                    .take_while(|ch| **ch == ' ')
                    .count();
                index += 1;
                match denominator.parse::<u64>() {
                    Ok(fixed) if fixed > 0 && spaces == 0 => {
                        section
                            .tokens
                            .push(Token::FixedDenominator(fixed, denominator.len()));
                        index += denominator.len();
                    }
                    _ => section.tokens.push(Token::Slash),
                }
            }
            _ if ch == locale.decimal_separator => {
                let zeros = chars[index + 1..]
                    .iter()
                    .take_while(|ch| **ch == '0')
                    .count();
                index += 1;
                let after_seconds = matches!(
                    section.tokens.last(),
                    Some(Token::Second(_) | Token::ElapsedSeconds(_))
                );
                if after_seconds && zeros > 0 {
                    section.tokens.push(Token::SecondFraction(zeros));
                    index += zeros;
                } else {
                    section.tokens.push(Token::Point);
                }
            }
            _ if ch == locale.group_separator => {
                section.tokens.push(Token::Comma);
                index += 1;
            }
            'e' | 'E' if matches!(chars.get(index + 1), Some('+' | '-')) => {
                section
                    .tokens
                    .push(Token::Exponent(ch, chars[index + 1] == '+'));
                index += 2;
            }
            _ if starts_with(index, "General") => {
                section.tokens.push(Token::General);
                index += "General".len();
            }
            // `General` as East Asian versions spell it in the text of `TEXT`.
            'G' if GENERALS.iter().any(|(_, code)| starts_with(index, code)) => {
                let (language, code) =
                    GENERALS.iter().find(|(_, code)| starts_with(index, code))?;
                section.tokens.push(Token::General);
                section.is_unclear |= *language != locale.language;
                index += code.chars().count();
            }
            _ if ["AM/PM", "A/P", CHINESE_DAY_HALVES]
                .iter()
                .any(|code| starts_with(index, code)) =>
            {
                let length = if starts_with(index, "A/P") { 3 } else { 5 };
                section
                    .tokens
                    .push(Token::AmPm(chars[index..index + length].iter().collect()));
                index += length;
            }
            _ if ch.is_ascii_alphabetic() => {
                let count = run(index);
                // `b1` and `b2` name a calendar: the Gregorian one and that of the Hijra.
                if let ("b" | "B", 1, Some(calendar @ ('1' | '2'))) =
                    (ch.to_string().as_str(), count, chars.get(index + 1))
                {
                    section.is_unclear |= *calendar == '2';
                    index += 2;
                    continue;
                }
                section.tokens.push(match ch.to_ascii_lowercase() {
                    'y' => Token::Year(count),
                    'e' => Token::EraYear(count),
                    'g' => Token::Era(count),
                    'a' if count > 2 => Token::LocalWeekday(count),
                    'b' => Token::BuddhistYear(count),
                    'm' => Token::MonthOrMinute(count),
                    'd' => Token::Day(count),
                    'h' => Token::Hour(count),
                    's' => Token::Second(count),
                    _ => return None,
                });
                index += count;
            }
            _ => {
                literal(&ch.to_string());
                index += 1;
            }
        }
    }
    Some(sections)
}

/// The sections of a format code, as an Excel in a language reads them.
fn parse_sections(format: &str, locale: RuntimeLocale) -> Option<Vec<Section>> {
    let mut sections = read_sections(format, locale)?;
    settle(&mut sections, locale)?;
    Some(sections)
}

fn settle(sections: &mut [Section], locale: RuntimeLocale) -> Option<()> {
    let has_tags = sections
        .iter()
        .any(|section| section.tag_language().is_some());
    let is_american = locale.language == RuntimeLanguage::English
        && locale.date_order == RuntimeDateOrder::MonthDayYear;
    for section in sections {
        settle_eras(section, has_tags, locale);
        // Any code after these tags is what the author's system showed.
        let code = match section.tag {
            Some(Tag::SystemDate) if is_american => "dddd\", \"mmmm d\", \"yyyy",
            Some(Tag::SystemTime) if is_american => "h:mm:ss AM/PM",
            _ => continue,
        };
        section.tokens = read_sections(code, locale)?.pop()?.tokens;
    }
    Some(())
}

/// How East Asian versions spell `General`.
const GENERALS: [(RuntimeLanguage, &str); 3] = [
    (RuntimeLanguage::Korean, "G/표준"),
    (RuntimeLanguage::Japanese, "G/標準"),
    (RuntimeLanguage::SimplifiedChinese, "G/通用格式"),
];

/// `AM/PM` as Chinese versions spell it.
const CHINESE_DAY_HALVES: &str = "上午/下午";

/// Reads `g` and `e` in the language of a section: where years do not count from eras, `g` shows
/// nothing, `e` is `yyyy`, and `ee` is `yy`.
fn settle_eras(section: &mut Section, has_tags: bool, locale: RuntimeLocale) {
    let is_code_of_era = |token: &Token| matches!(token, Token::Era(_) | Token::EraYear(_));
    if !section.tokens.iter().any(is_code_of_era) {
        return;
    }
    let tagged = section.tag_language();
    // No source shows whether the tag of one section is also that of the others.
    section.is_unclear |= has_tags && tagged.is_none();
    let language = tagged.unwrap_or(locale.language.into());
    if matches!(language, Language::Japanese | Language::TraditionalChinese) {
        return;
    }
    for token in &mut section.tokens {
        match token {
            Token::Era(_) => *token = Token::Literal(String::new()),
            Token::EraYear(count) => *token = Token::Year(if *count == 2 { 2 } else { 4 }),
            _ => {}
        }
    }
}

/// A non-negative number as its fifteen significant decimal digits, `0.d1d2d3… × 10^exponent`.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Decimal {
    digits: Vec<u8>,
    exponent: i32,
}

impl Decimal {
    fn new(value: f64) -> Self {
        let text = format!("{:.14e}", value.abs());
        let (mantissa, exponent) = text.split_once('e').unwrap_or((text.as_str(), "0"));
        let mut digits = mantissa
            .bytes()
            .filter(u8::is_ascii_digit)
            .map(|digit| digit - b'0')
            .collect::<Vec<_>>();
        while digits.last() == Some(&0) {
            digits.pop();
        }
        let exponent = if digits.is_empty() {
            0
        } else {
            exponent.parse::<i32>().unwrap_or(0) + 1
        };
        Self { digits, exponent }
    }

    fn is_zero(&self) -> bool {
        self.digits.is_empty()
    }

    /// Rounds half up to `places` digits after the decimal point.
    fn round(&mut self, places: i32) {
        let kept = self.exponent + places;
        if kept < 0 {
            self.digits.clear();
        } else if (kept as usize) < self.digits.len() {
            let round_up = self.digits[kept as usize] >= 5;
            self.digits.truncate(kept as usize);
            if round_up {
                let mut position = self.digits.len();
                loop {
                    if position == 0 {
                        self.digits.insert(0, 1);
                        self.exponent += 1;
                        break;
                    }
                    position -= 1;
                    if self.digits[position] == 9 {
                        self.digits[position] = 0;
                    } else {
                        self.digits[position] += 1;
                        break;
                    }
                }
            }
        }
        while self.digits.last() == Some(&0) {
            self.digits.pop();
        }
        if self.digits.is_empty() {
            self.exponent = 0;
        }
    }

    /// The digit at a decimal position: 0 is the units digit, 1 the tens digit, -1 the tenths.
    fn digit(&self, position: i32) -> u8 {
        usize::try_from(self.exponent - 1 - position)
            .ok()
            .and_then(|index| self.digits.get(index).copied())
            .unwrap_or(0)
    }

    fn integer_length(&self) -> usize {
        usize::try_from(self.exponent).unwrap_or(0)
    }
}

/// A number in fifteen significant digits, as text concatenation shows it: plain digits up to
/// twenty characters and an exponent beyond that.
pub(super) fn general_number_text(value: f64) -> String {
    let mut decimal = Decimal::new(value);
    let count = decimal.digits.len() as i32;
    let length = if decimal.exponent <= 0 {
        2 - decimal.exponent + count
    } else {
        decimal.exponent - 1
    };
    let text = if length > 20 {
        exponent_text(&mut decimal, count - 1)
    } else {
        plain_text(&decimal)
    };
    if value < 0.0 && !decimal.is_zero() {
        format!("-{text}")
    } else {
        text
    }
}

fn plain_text(decimal: &Decimal) -> String {
    let mut text = String::new();
    for position in (0..decimal.integer_length().max(1) as i32).rev() {
        text.push(char::from(b'0' + decimal.digit(position)));
    }
    let places = decimal.digits.len() as i32 - decimal.exponent;
    if places > 0 && !decimal.is_zero() {
        text.push('.');
        for place in 1..=places {
            text.push(char::from(b'0' + decimal.digit(-place)));
        }
    }
    text
}

fn exponent_text(decimal: &mut Decimal, places: i32) -> String {
    let mut exponent = decimal.exponent - 1;
    decimal.exponent = 1;
    decimal.round(places);
    if decimal.exponent > 1 {
        decimal.exponent = 1;
        exponent += 1;
    }
    let sign = if exponent < 0 { '-' } else { '+' };
    format!("{}E{sign}{:02}", plain_text(decimal), exponent.abs())
}

/// A number under the `General` format, which shows at most eleven characters.
fn general_format_text(value: f64) -> String {
    let mut decimal = Decimal::new(value);
    let magnitude = decimal.exponent - 1;
    let fits = decimal.digits.len() as i32 - decimal.exponent <= 9;
    if decimal.is_zero() || ((-9..11).contains(&magnitude) && fits) {
        let places = if magnitude >= 10 {
            0
        } else {
            9 - magnitude.max(0)
        };
        decimal.round(places);
        return plain_text(&decimal);
    }
    if (-4..11).contains(&magnitude) {
        decimal.round(if magnitude >= 10 {
            0
        } else {
            9 - magnitude.max(0)
        });
        return plain_text(&decimal);
    }
    exponent_text(&mut decimal, 5)
}

/// Text built from right to left.
#[derive(Default)]
struct Reversed(Vec<char>);

impl Reversed {
    fn push_str(&mut self, text: &str) {
        self.0.extend(text.chars().rev());
    }

    fn finish(self) -> String {
        self.0.into_iter().rev().collect()
    }
}

/// Lays an integer's digits out over the placeholders of `tokens`, right to left. Digits beyond
/// the placeholders show at the first one, or at the end when there is none.
fn integer_text(tokens: &[Token], decimal: &Decimal, grouping: Option<char>) -> String {
    let placeholders = tokens
        .iter()
        .filter(|token| matches!(token, Token::Digit(_)))
        .count();
    let length = decimal.integer_length();
    let mut output = Reversed::default();
    let mut position = 0usize;
    let push_digit = |output: &mut Reversed, position: &mut usize, ch: char| {
        if let Some(separator) = grouping
            && *position > 0
            && position.is_multiple_of(3)
        {
            output.0.push(if ch == ' ' { ' ' } else { separator });
        }
        output.0.push(ch);
        *position += 1;
    };
    let digit_at = |position: usize| char::from(b'0' + decimal.digit(position as i32));
    if placeholders == 0 {
        while position < length {
            let digit = digit_at(position);
            push_digit(&mut output, &mut position, digit);
        }
    }
    let mut remaining = placeholders;
    for token in tokens.iter().rev() {
        match token {
            Token::Digit(placeholder) => {
                remaining -= 1;
                if position < length {
                    let digit = digit_at(position);
                    push_digit(&mut output, &mut position, digit);
                } else {
                    match placeholder {
                        '0' => push_digit(&mut output, &mut position, '0'),
                        '?' => push_digit(&mut output, &mut position, ' '),
                        _ => {}
                    }
                }
                while remaining == 0 && position < length {
                    let digit = digit_at(position);
                    push_digit(&mut output, &mut position, digit);
                }
            }
            Token::Literal(text) => output.push_str(text),
            Token::Percent => output.0.push('%'),
            // A comma before every placeholder is only a comma.
            Token::Comma if remaining == 0 && placeholders > 0 => output.0.push(','),
            _ => {}
        }
    }
    output.finish()
}

/// Lays the digits after the decimal point out over their placeholders.
fn fraction_digits_text(tokens: &[Token], decimal: &Decimal) -> String {
    let places = decimal.digits.len() as i32 - decimal.exponent;
    let mut output = String::new();
    let mut place = 0i32;
    for token in tokens {
        match token {
            Token::Digit(placeholder) => {
                place += 1;
                if place <= places {
                    output.push(char::from(b'0' + decimal.digit(-place)));
                } else {
                    match placeholder {
                        '0' => output.push('0'),
                        '?' => output.push(' '),
                        _ => {}
                    }
                }
            }
            Token::Literal(text) => output.push_str(text),
            Token::Percent => output.push('%'),
            Token::Point => output.push('.'),
            _ => {}
        }
    }
    output
}

fn digit_count(tokens: &[Token]) -> usize {
    tokens
        .iter()
        .filter(|token| matches!(token, Token::Digit(_)))
        .count()
}

/// Formats the magnitude of a number with a section's digit placeholders.
fn number_text(section: &Section, value: f64, locale: RuntimeLocale) -> String {
    let tokens = section.tokens.as_slice();
    let exponent_index = tokens
        .iter()
        .position(|token| matches!(token, Token::Exponent(..)));
    let mantissa = &tokens[..exponent_index.unwrap_or(tokens.len())];
    let point_index = mantissa.iter().position(|token| *token == Token::Point);
    let integer = &mantissa[..point_index.unwrap_or(mantissa.len())];
    let fraction = point_index.map_or(&[][..], |index| &mantissa[index + 1..]);

    let mut decimal = Decimal::new(value);
    let percents = tokens
        .iter()
        .filter(|token| **token == Token::Percent)
        .count() as i32;
    let is_digit = |token: &Token| matches!(token, Token::Digit(_));
    let last_digit = integer.iter().rposition(is_digit);
    let first_digit = integer.iter().position(is_digit);
    let mut grouping = false;
    let mut thousands = 0i32;
    for (index, token) in integer.iter().enumerate() {
        if *token == Token::Comma {
            if first_digit.is_some_and(|first| first < index)
                && last_digit.is_some_and(|last| index < last)
            {
                grouping = true;
            } else if first_digit.is_some_and(|first| first < index) {
                thousands += 1;
            }
        }
    }
    thousands += fraction
        .iter()
        .filter(|token| **token == Token::Comma)
        .count() as i32;
    if !decimal.is_zero() {
        // An exponent already scales the number, so `%` and trailing commas do not.
        if exponent_index.is_none() {
            decimal.exponent += 2 * percents - 3 * thousands;
        }
    }

    let places = digit_count(fraction) as i32;
    let mut exponent = 0i32;
    if exponent_index.is_some() && !decimal.is_zero() {
        // The exponent is a multiple of the number of integer placeholders: `##0.0E+0`.
        let width = digit_count(integer) as i32;
        let step = width.max(1);
        exponent = if width == 0 {
            decimal.exponent
        } else {
            (decimal.exponent - 1).div_euclid(step) * step
        };
        decimal.exponent -= exponent;
        decimal.round(places);
        if decimal.exponent > width {
            decimal.exponent -= step;
            exponent += step;
        }
    } else {
        decimal.round(places);
    }

    let grouping = grouping.then_some(locale.group_separator);
    let mut output = if exponent_index.is_some() && decimal.is_zero() {
        // Zero in exponent form shows every integer placeholder: `##0.0E+0` is `000.0E+0`.
        integer_text(&all_zeros(integer), &decimal, grouping)
    } else {
        integer_text(integer, &decimal, grouping)
    };
    if point_index.is_some() {
        output.push(locale.decimal_separator);
        output.push_str(&fraction_digits_text(fraction, &decimal));
    }
    if let Some(index) = exponent_index
        && let Token::Exponent(marker, signed) = tokens[index]
    {
        output.push(marker);
        let digits = &tokens[index + 1..];
        let first = digits.iter().position(is_digit).unwrap_or(0);
        output.push_str(&integer_text(&digits[..first], &Decimal::new(0.0), None));
        if exponent < 0 {
            output.push('-');
        } else if signed {
            output.push('+');
        }
        let magnitude = Decimal::new(f64::from(exponent));
        output.push_str(&if exponent == 0 {
            integer_text(&with_last_zero(&digits[first..]), &magnitude, None)
        } else {
            integer_text(&digits[first..], &magnitude, None)
        });
    }
    output
}

/// The tokens with every digit placeholder as `0`.
fn all_zeros(tokens: &[Token]) -> Vec<Token> {
    tokens
        .iter()
        .map(|token| match token {
            Token::Digit(_) => Token::Digit('0'),
            token => token.clone(),
        })
        .collect()
}

/// The closest fraction with a denominator up to `limit`.
fn closest_fraction(value: f64, limit: u64) -> (u64, u64) {
    let mut best = (value.round(), 1u64);
    let mut best_error = (value - best.0).abs();
    if limit <= 9_999 {
        for denominator in 2..=limit {
            let numerator = (value * denominator as f64).round();
            let error = (value - numerator / denominator as f64).abs();
            if error < best_error - 1e-15 {
                best = (numerator, denominator);
                best_error = error;
            }
        }
        return (best.0 as u64, best.1);
    }
    // Continued fractions for wide denominators.
    let (mut previous, mut current) = ((0u64, 1u64), (1u64, 0u64));
    let mut rest = value;
    for _ in 0..32 {
        let whole = rest.floor();
        if whole > 1e15 {
            break;
        }
        let next = (
            (whole as u64)
                .saturating_mul(current.0)
                .saturating_add(previous.0),
            (whole as u64)
                .saturating_mul(current.1)
                .saturating_add(previous.1),
        );
        if next.1 > limit {
            break;
        }
        (previous, current) = (current, next);
        let remainder = rest - whole;
        if remainder < 1e-12 {
            break;
        }
        rest = remainder.recip();
    }
    if current.1 == 0 {
        (best.0 as u64, 1)
    } else {
        current
    }
}

/// The tokens with their last digit placeholder as `0`, so that zero shows.
fn with_last_zero(tokens: &[Token]) -> Vec<Token> {
    let mut tokens = tokens.to_vec();
    if let Some(token) = tokens
        .iter_mut()
        .rev()
        .find(|token| matches!(token, Token::Digit(_)))
    {
        *token = Token::Digit('0');
    }
    tokens
}

/// Formats the magnitude of a number as a fraction, `# ?/?` or `?/8`, or returns nothing when the
/// section has no numerator and denominator around its `/`.
fn fraction_text(section: &Section, value: f64, locale: RuntimeLocale) -> Option<String> {
    let tokens = section.tokens.as_slice();
    let is_digit = |token: &Token| matches!(token, Token::Digit(_));
    let is_padded = |tokens: &[Token]| tokens.contains(&Token::Digit('?'));
    let slash = tokens
        .iter()
        .position(|token| matches!(token, Token::Slash | Token::FixedDenominator(..)))?;
    // The numerator is the last run of placeholders before the slash; the placeholders before it
    // hold the whole number.
    let numerator_last = tokens[..slash].iter().rposition(is_digit)?;
    let numerator_first = tokens[..numerator_last]
        .iter()
        .rposition(|token| !is_digit(token))
        .map_or(0, |index| index + 1);
    let numerator_tokens = &tokens[numerator_first..=numerator_last];
    let whole_last = tokens[..numerator_first].iter().rposition(is_digit);
    let whole_tokens = whole_last.map_or(&[][..], |last| &tokens[..=last]);
    let separator = &tokens[whole_last.map_or(0, |last| last + 1)..numerator_first];
    let (fixed, denominator_first, denominator_end) = match tokens[slash] {
        Token::FixedDenominator(fixed, _) => (Some(fixed), slash + 1, slash + 1),
        _ => {
            let first = slash + 1 + tokens[slash + 1..].iter().position(is_digit)?;
            let length = tokens[first..]
                .iter()
                .take_while(|token| is_digit(token))
                .count();
            (None, first, first + length)
        }
    };
    let denominator_tokens = &tokens[denominator_first..denominator_end];

    let mut whole = if whole_last.is_some() {
        value.floor()
    } else {
        0.0
    };
    let part = value - whole;
    let (mut numerator, mut denominator) = match fixed {
        Some(fixed) => ((part * fixed as f64).round() as u64, fixed),
        None => closest_fraction(part, 10u64.pow(denominator_tokens.len().min(9) as u32) - 1),
    };
    if whole_last.is_some() && numerator == denominator {
        whole += 1.0;
        numerator = 0;
        if fixed.is_none() {
            denominator = 1;
        }
    }

    let literals = |tokens: &[Token]| fraction_digits_text(tokens, &Decimal::new(0.0));
    let numerator_text = if numerator == 0 {
        integer_text(&with_last_zero(numerator_tokens), &Decimal::new(0.0), None)
    } else {
        integer_text(numerator_tokens, &Decimal::new(numerator as f64), None)
    };
    let denominator_text = match fixed {
        Some(fixed) => fixed.to_string(),
        None => {
            let text = denominator.to_string();
            let missing = denominator_tokens.len().saturating_sub(text.len());
            let zeros = denominator_tokens[..missing]
                .iter()
                .filter(|token| **token == Token::Digit('0'))
                .count();
            let spaces = denominator_tokens[..missing]
                .iter()
                .filter(|token| **token == Token::Digit('?'))
                .count();
            format!("{}{text}{}", "0".repeat(zeros), " ".repeat(spaces))
        }
    };
    let fraction = format!(
        "{numerator_text}{}/{}{denominator_text}",
        literals(&tokens[numerator_last + 1..slash]),
        literals(&tokens[slash + 1..denominator_first]),
    );
    let separator_text = literals(separator);
    let padded = is_padded(whole_tokens) || is_padded(numerator_tokens);

    let mut output = String::new();
    let whole_number = Decimal::new(whole);
    let grouping = whole_tokens
        .contains(&Token::Comma)
        .then_some(locale.group_separator);
    let shows_zero_numerator = numerator_tokens.contains(&Token::Digit('0'));
    if whole_last.is_some() && numerator == 0 && !shows_zero_numerator {
        output.push_str(&if whole_number.is_zero() {
            integer_text(&with_last_zero(whole_tokens), &whole_number, grouping)
        } else {
            integer_text(whole_tokens, &whole_number, grouping)
        });
        // The fraction leaves its width only where `?` asks for it.
        if padded || is_padded(denominator_tokens) || fixed.is_some() {
            let width = separator_text.chars().count()
                + numerator_tokens.len()
                + (fraction.chars().count() - numerator_text.chars().count());
            output.push_str(&" ".repeat(width));
        }
    } else {
        let hides_whole = whole_number.is_zero()
            && match whole_last.map(|last| &tokens[last]) {
                Some(Token::Digit('0')) => false,
                Some(Token::Digit('?')) => numerator != 0,
                Some(_) => true,
                None => false,
            };
        if whole_number.is_zero() && !hides_whole && whole_last.is_some() {
            output.push_str(&integer_text(
                &with_last_zero(whole_tokens),
                &whole_number,
                grouping,
            ));
        } else {
            output.push_str(&integer_text(whole_tokens, &whole_number, grouping));
        }
        if !hides_whole {
            output.push_str(&separator_text);
        } else if padded {
            output.push_str(&" ".repeat(separator_text.chars().count()));
        }
        output.push_str(&fraction);
    }
    output.push_str(&literals(&tokens[denominator_end..]));
    Some(output)
}

/// Whether each `m` code shows minutes: the ones right after an hour or right before a second.
fn minute_tokens(tokens: &[Token]) -> Vec<bool> {
    let has_am_pm = tokens.iter().any(|token| matches!(token, Token::AmPm(_)));
    let codes = tokens
        .iter()
        .enumerate()
        .filter(|(_, token)| token.is_date_or_time())
        .collect::<Vec<_>>();
    let mut minutes = vec![false; tokens.len()];
    for (position, (index, token)) in codes.iter().enumerate() {
        if !matches!(token, Token::MonthOrMinute(_)) {
            continue;
        }
        let previous = position.checked_sub(1).map(|position| codes[position].1);
        let next = codes.get(position + 1).map(|(_, token)| *token);
        let is_date = |token: Option<&Token>| {
            matches!(
                token,
                Some(Token::Year(_) | Token::EraYear(_) | Token::Day(_))
            )
        };
        minutes[*index] = matches!(
            previous,
            Some(Token::Hour(_) | Token::ElapsedHours(_) | Token::Second(_))
        ) || matches!(
            next,
            Some(Token::Second(_) | Token::ElapsedSeconds(_) | Token::Hour(_))
        ) && !is_date(previous)
            || (has_am_pm && !is_date(previous) && !is_date(next));
    }
    minutes
}

fn date_time_text(
    section: &Section,
    value: f64,
    date_system: DateSystem,
    locale: RuntimeLocale,
    speech: &Speech,
) -> Result<String, FormulaEvalError> {
    let tokens = section.tokens.as_slice();
    if value < 0.0 || value >= 2_958_466.0 {
        return Err(FormulaEvalError::Value);
    }
    let places = tokens
        .iter()
        .filter_map(|token| match token {
            Token::SecondFraction(places) => Some((*places).min(3)),
            _ => None,
        })
        .max()
        .unwrap_or(0) as u32;
    let shows_seconds = tokens
        .iter()
        .any(|token| matches!(token, Token::Second(_) | Token::ElapsedSeconds(_)));
    // Seconds round to the shown precision; minutes and hours do not round.
    let ticks_per_second = 10i64.pow(if shows_seconds { places } else { 3 });
    let ticks = (value * 86_400.0 * ticks_per_second as f64).round() as i64;
    let total_seconds = ticks.div_euclid(ticks_per_second);
    let second_ticks = ticks.rem_euclid(ticks_per_second);
    let day_serial = total_seconds.div_euclid(86_400);
    let second_of_day = total_seconds.rem_euclid(86_400);
    let (hour, minute, second) = (
        second_of_day / 3_600,
        second_of_day / 60 % 60,
        second_of_day % 60,
    );
    let minutes = minute_tokens(tokens);
    let serial_1900 = date_system.serial_1900(day_serial);
    let needs_date = tokens.iter().enumerate().any(|(index, token)| match token {
        Token::Year(_)
        | Token::BuddhistYear(_)
        | Token::Era(_)
        | Token::EraYear(_)
        | Token::Day(_) => true,
        Token::MonthOrMinute(_) => !minutes[index],
        _ => false,
    });
    let (year, month, day) = if !needs_date || serial_1900 == 0 {
        // Serial 0 shows as January 0, 1900.
        (1900, 1, 0)
    } else {
        formula_ymd_from_serial(serial_1900 as f64).map_err(|_| FormulaEvalError::Value)?
    };
    let weekday = (serial_1900 - 1).rem_euclid(7) as usize;
    let unknown = FormulaEvalError::Unsupported;
    // The numbers of a year, a month, and a day in a calendar that is not known.
    let calendar_is_unknown = |token: &Token| {
        matches!(speech.calendar, Calendar::Unknown)
            && matches!(
                token,
                Token::Year(_) | Token::MonthOrMinute(_) | Token::Day(1..=2)
            )
    };
    let has_am_pm = tokens.iter().any(|token| matches!(token, Token::AmPm(_)));
    let padded = |value: i64, width: usize| format!("{value:0width$}");
    // An elapsed code makes every other code of its unit show the elapsed total too.
    let elapsed_hours = tokens
        .iter()
        .any(|token| matches!(token, Token::ElapsedHours(_)));
    let elapsed_seconds = tokens
        .iter()
        .any(|token| matches!(token, Token::ElapsedSeconds(_)));

    let mut output = String::new();
    for (index, token) in tokens.iter().enumerate() {
        if !minutes[index] && calendar_is_unknown(token) {
            return Err(unknown);
        }
        match token {
            Token::Literal(text) => output.push_str(text),
            Token::Digit(ch) => output.push(*ch),
            Token::Point => output.push('.'),
            Token::Comma => output.push(','),
            Token::Percent => output.push('%'),
            Token::Slash => output.push('/'),
            Token::FixedDenominator(value, _) => output.push_str(&format!("/{value}")),
            Token::Text | Token::General => output.push_str(&general_format_text(value)),
            Token::Exponent(..) => return Err(FormulaEvalError::Value),
            Token::Year(count) | Token::BuddhistYear(count) => {
                let year = match (token, speech.calendar) {
                    (Token::BuddhistYear(_), _) | (_, Calendar::Buddhist) => year + 543,
                    (_, Calendar::Gregorian) => year,
                    _ => return Err(unknown),
                };
                output.push_str(&if *count > 2 {
                    speech.digits(padded(year, 4))?
                } else {
                    speech.script_digits(padded(year % 100, 2))?
                });
            }
            Token::Era(count) => {
                let era = era_of_day(speech.eras, (year, month, day), *count);
                output.push_str(era.ok_or(unknown)?.0);
            }
            Token::EraYear(count) => {
                let is_japanese = speech.eras == Language::Japanese;
                let era_year = match era_of_day(speech.eras, (year, month, day), 1) {
                    Some((_, era_year)) => era_year,
                    // Years before the Republic of China are Gregorian, unless they name an era.
                    None if !tokens.iter().any(|token| matches!(token, Token::Era(_))) => year,
                    None => return Err(unknown),
                };
                let year_follows = matches!(
                    tokens.get(index + 1),
                    Some(Token::Literal(text)) if text.starts_with('年')
                );
                if era_year == 1 && speech.first_year_has_a_name && is_japanese && year_follows {
                    output.push('元');
                } else {
                    let width = if is_japanese { (*count).min(2) } else { 1 };
                    output.push_str(&speech.script_digits(padded(era_year, width))?);
                }
            }
            Token::MonthOrMinute(count) if minutes[index] => {
                output.push_str(&speech.part(minute, (*count).min(2))?);
            }
            Token::MonthOrMinute(count) => match count {
                1 | 2 => output.push_str(&speech.part(i64::from(month), *count)?),
                _ => output.push_str(&speech.names.month(month, *count).ok_or(unknown)?),
            },
            Token::Day(count) => match count {
                1 | 2 => output.push_str(&speech.part(i64::from(day), *count)?),
                _ => {
                    let name = speech.names.weekday(weekday, *count == 3);
                    output.push_str(&name.ok_or(unknown)?);
                }
            },
            Token::LocalWeekday(count) => {
                let name = match speech.weekdays {
                    // No source shows what an English Excel makes of `aaa`.
                    Language::English if speech.is_plain => {
                        Language::English.weekday(weekday, *count == 3)
                    }
                    language => language.local_weekday(weekday, *count == 3),
                };
                output.push_str(&name.ok_or(unknown)?);
            }
            Token::Hour(count) if elapsed_hours => {
                output.push_str(&speech.script_digits(padded(total_seconds / 3_600, *count))?);
            }
            Token::Second(count) if elapsed_seconds => {
                output.push_str(&speech.script_digits(padded(total_seconds, *count))?);
            }
            Token::Hour(count) => {
                let hour = match (has_am_pm, hour % 12) {
                    (false, _) => hour,
                    (true, 0) => 12,
                    (true, hour) => hour,
                };
                output.push_str(&speech.part(hour, (*count).min(2))?);
            }
            Token::Second(count) => output.push_str(&speech.part(second, (*count).min(2))?),
            Token::SecondFraction(count) => {
                output.push(locale.decimal_separator);
                let mut fraction = format!("{second_ticks:0width$}", width = places as usize);
                fraction.extend(std::iter::repeat_n(
                    '0',
                    count.saturating_sub(fraction.len()),
                ));
                fraction.truncate(*count);
                output.push_str(&speech.script_digits(fraction)?);
            }
            Token::AmPm(code) => {
                // `am/pm` shows capitals; only `a/p` keeps its case.
                let (am, pm) = match code.split_once('/') {
                    Some((am, pm)) if am.len() == 1 || code == CHINESE_DAY_HALVES => (am, pm),
                    _ => speech.names.day_halves().ok_or(unknown)?,
                };
                output.push_str(if hour < 12 { am } else { pm });
            }
            Token::ElapsedHours(count) => {
                output.push_str(&speech.script_digits(padded(total_seconds / 3_600, *count))?);
            }
            Token::ElapsedMinutes(count) => {
                output.push_str(&speech.script_digits(padded(total_seconds / 60, *count))?);
            }
            Token::ElapsedSeconds(count) => {
                output.push_str(&speech.script_digits(padded(total_seconds, *count))?);
            }
        }
    }
    Ok(output)
}

fn text_section_text(section: &Section, text: &str) -> String {
    section
        .tokens
        .iter()
        .map(|token| match token {
            Token::Text | Token::General => text,
            Token::Literal(literal) => literal,
            _ => "",
        })
        .collect()
}

fn plain_number_text(section: &Section, value: f64, locale: RuntimeLocale) -> String {
    match fraction_text(section, value.abs(), locale) {
        Some(text) => text,
        None if digit_count(&section.tokens) > 0 => number_text(section, value, locale),
        None => fraction_digits_text(&section.tokens, &Decimal::new(0.0)),
    }
}

/// A number's text in the digits of a script. Arabic and Persian have separators of their own,
/// which no source shows here.
fn with_separators_known(speech: &Speech, text: String) -> Result<String, FormulaEvalError> {
    if matches!(
        speech.numerals,
        Some(Numerals::Script('\u{660}' | '\u{6f0}'))
    ) && text.contains(['.', ','])
    {
        return Err(FormulaEvalError::Unsupported);
    }
    speech.digits(text)
}

/// The text of a section whose digits are not Western. Literal digits stay as they are.
fn number_text_in_numerals(
    section: &Section,
    value: f64,
    locale: RuntimeLocale,
    speech: &Speech,
) -> Result<String, FormulaEvalError> {
    /// The first of ten private characters that stand for literal digits.
    const LITERAL_ZERO: u32 = 0xe000;
    let is_other_than_digits = |token: &Token| {
        matches!(
            token,
            Token::Exponent(..) | Token::Slash | Token::FixedDenominator(..)
        )
    };
    if matches!(speech.numerals, Some(Numerals::EastAsian(..)))
        && section.tokens.iter().any(is_other_than_digits)
    {
        return Err(FormulaEvalError::Unsupported);
    }
    let hide = |ch: char| {
        ch.to_digit(10)
            .and_then(|digit| char::from_u32(LITERAL_ZERO + digit))
            .unwrap_or(ch)
    };
    let hidden = Section {
        tokens: section
            .tokens
            .iter()
            .map(|token| match token {
                Token::Literal(text) => Token::Literal(text.chars().map(hide).collect()),
                token => token.clone(),
            })
            .collect(),
        ..Section::default()
    };
    let text = with_separators_known(speech, plain_number_text(&hidden, value, locale))?;
    let show = |ch: char| {
        (ch as u32)
            .checked_sub(LITERAL_ZERO)
            .and_then(|digit| char::from_digit(digit, 10))
            .unwrap_or(ch)
    };
    Ok(text.chars().map(show).collect())
}

/// Formats a number with a section, writing a minus sign when `negative`.
fn section_text(
    section: &Section,
    value: f64,
    negative: bool,
    date_system: DateSystem,
    locale: RuntimeLocale,
    speech: &Speech,
) -> Result<String, FormulaEvalError> {
    let general =
        |value: f64| general_format_text(value).replace('.', &locale.decimal_separator.to_string());
    let text = if section.is_date_or_time() {
        date_time_text(section, value, date_system, locale, speech)?
    } else if section
        .tokens
        .iter()
        .any(|token| matches!(token, Token::General | Token::Text))
    {
        let text = match speech.numerals {
            Some(numerals @ Numerals::EastAsian(..)) => {
                let is_whole = value.fract() == 0.0 && value < 1e12;
                is_whole
                    .then(|| numerals.spell(value as u64))
                    .flatten()
                    .ok_or(FormulaEvalError::Unsupported)?
            }
            _ => with_separators_known(speech, general(value))?,
        };
        text_section_text(section, &text)
    } else if speech.numerals.is_some() {
        number_text_in_numerals(section, value, locale, speech)?
    } else {
        plain_number_text(section, value, locale)
    };
    Ok(if negative { format!("-{text}") } else { text })
}

/// Whether a section is the one for negative numbers, which writes its own sign.
fn is_for_negatives(sections: &[Section], index: usize) -> bool {
    use FormulaComparisonOperator as Is;
    match sections[index].condition {
        Some((operator, limit)) => {
            limit == 0.0 && matches!(operator, Is::LessThan | Is::LessThanOrEqual)
        }
        None => {
            index == 1
                && sections[0].condition.is_none_or(|(operator, limit)| {
                    limit == 0.0 && matches!(operator, Is::GreaterThan | Is::GreaterThanOrEqual)
                })
        }
    }
}

/// Whether a format code can be read.
pub(super) fn is_number_format(format: &str, locale: RuntimeLocale) -> bool {
    parse_sections(format, locale).is_some()
}

/// Whether a format code shows numbers as dates or times.
pub(super) fn is_date_format(format: &str, locale: RuntimeLocale) -> bool {
    let sections = parse_sections(format, locale).unwrap_or_default();
    sections.first().is_some_and(Section::is_date_or_time)
}

/// `TEXT(value, format)`. `Unsupported` where no source says what Excel shows.
pub(super) fn formula_format_text(
    value: &FormulaValueProbe,
    format: &str,
    date_system: DateSystem,
    locale: RuntimeLocale,
) -> Result<String, FormulaEvalError> {
    let sections = parse_sections(format, locale).ok_or(FormulaEvalError::Value)?;
    sections_text(value, &sections, date_system, locale, false)
}

/// What a cell with a number format shows: where no source says what Excel shows, the same with
/// English names and Western digits.
pub(super) fn shown_text(
    value: &FormulaValueProbe,
    format: &str,
    date_system: DateSystem,
    locale: RuntimeLocale,
) -> Result<String, FormulaEvalError> {
    match formula_format_text(value, format, date_system, locale) {
        Err(FormulaEvalError::Unsupported) => {}
        text => return text,
    }
    let locale = RuntimeLocale {
        language: RuntimeLanguage::English,
        ..locale
    };
    let mut sections = read_sections(format, locale).ok_or(FormulaEvalError::Value)?;
    for section in &mut sections {
        section.tag = None;
    }
    settle(&mut sections, locale).ok_or(FormulaEvalError::Value)?;
    sections_text(value, &sections, date_system, locale, true)
}

fn sections_text(
    value: &FormulaValueProbe,
    sections: &[Section],
    date_system: DateSystem,
    locale: RuntimeLocale,
    is_plain: bool,
) -> Result<String, FormulaEvalError> {
    let text_section = match sections.len() {
        4 => sections.last(),
        _ => sections.last().filter(|section| section.is_text()),
    };
    let number = match value {
        FormulaValueProbe::Number(number) => *number,
        FormulaValueProbe::Blank => 0.0,
        FormulaValueProbe::Error(error) => return Err(*error),
        value => {
            let text = formula_text_from_value_probe(value.clone())?;
            return Ok(match text_section {
                Some(section) => text_section_text(section, &text),
                None => text,
            });
        }
    };
    if !number.is_finite() {
        return Err(FormulaEvalError::Value);
    }
    let count = if sections.len() > 1 && (sections.len() == 4 || text_section.is_some()) {
        sections.len() - 1
    } else {
        sections.len()
    };
    let numeric = &sections[..count];
    let matches = |section: &Section, default: bool| match section.condition {
        Some((operator, limit)) => number
            .partial_cmp(&limit)
            .is_some_and(|ordering| operator.holds(ordering)),
        None => default,
    };
    let selected = match numeric {
        [only] => matches(only, true).then_some(0),
        [first, second] => {
            if matches(first, number >= 0.0) {
                Some(0)
            } else {
                matches(second, true).then_some(1)
            }
        }
        [first, second, ..] => {
            if matches(first, number > 0.0) {
                Some(0)
            } else if matches(second, number < 0.0) {
                Some(1)
            } else {
                Some(2)
            }
        }
        [] => None,
    };
    let Some(selected) = selected else {
        let text = general_format_text(number);
        return Ok(if number < 0.0 {
            format!("-{text}")
        } else {
            text
        });
    };
    let section = &numeric[selected];
    let negative = number < 0.0 && !is_for_negatives(numeric, selected);
    // Only the 1904 date system has negative dates and times.
    if section.is_date_or_time() && number < 0.0 && date_system == DateSystem::Excel1900 {
        return Err(FormulaEvalError::Value);
    }
    let speech = if is_plain {
        Speech::PLAIN
    } else {
        Speech::of(section, locale)?
    };
    section_text(
        section,
        number.abs(),
        negative,
        date_system,
        locale,
        &speech,
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    fn text(value: impl Into<Value>, format: &str, date_system: DateSystem) -> String {
        formula_format_text(
            &value.into().0,
            format,
            date_system,
            RuntimeLocale::default(),
        )
        .unwrap_or_else(|error| format!("{error:?}"))
    }

    struct Value(FormulaValueProbe);

    impl From<f64> for Value {
        fn from(value: f64) -> Self {
            Self(FormulaValueProbe::Number(value))
        }
    }

    impl From<&str> for Value {
        fn from(value: &str) -> Self {
            Self(FormulaValueProbe::Text(value.to_string()))
        }
    }

    fn check(cases: &[(f64, &str, &str)], date_system: DateSystem) {
        let failures = cases
            .iter()
            .filter_map(|&(value, format, expected)| {
                let actual = text(value, format, date_system);
                (actual != expected)
                    .then(|| format!("{value} {format:?}: expected {expected:?}, got {actual:?}"))
            })
            .collect::<Vec<_>>();
        assert!(failures.is_empty(), "{failures:#?}");
    }

    #[test]
    fn numbers_fill_their_placeholders() {
        check(
            &[
                (1234.5, "0", "1235"),
                (1234.5, "0.00", "1234.50"),
                (1234.5, "#,##0.00", "1,234.50"),
                (0.5, "#.##", ".5"),
                (0.5, "?.??", " .5 "),
                (7.0, "000", "007"),
                (-7.0, "000", "-007"),
                (1234567.0, "#,##0,", "1,235"),
                (1234567.0, "0.0,,", "1.2"),
                (0.125, "0%", "13%"),
                (0.125, "0.0%", "12.5%"),
                (5551234.0, "000-0000", "555-1234"),
                (2.5, "$0.00\\x\" kg\"", "$2.50x kg"),
                // Halves round away from zero in the 15 digits Excel keeps.
                (1.005, "0.00", "1.01"),
                (-0.001, "0.00", "-0.00"),
            ],
            DateSystem::Excel1900,
        );
    }

    #[test]
    fn exponents_and_fractions_follow_their_placeholders() {
        check(
            &[
                (12345.0, "0.00E+00", "1.23E+04"),
                (12345.0, "0.00E-00", "1.23E04"),
                (0.00012345, "0.00E-00", "1.23E-04"),
                (12345.0, "##0.0E+0", "12.3E+3"),
                (0.0, "0.0E+0", "0.0E+0"),
                (2.75, "# ?/?", "2 3/4"),
                (2.75, "# ??/??", "2  3/4 "),
                (0.75, "0/8", "6/8"),
                (3.0, "# ?/?", "3    "),
                (0.3333, "?/?", "1/3"),
            ],
            DateSystem::Excel1900,
        );
    }

    #[test]
    fn sections_select_by_sign_and_condition() {
        check(
            &[
                (5.0, "0;(0);\"zero\"", "5"),
                (-5.0, "0;(0);\"zero\"", "(5)"),
                (0.0, "0;(0);\"zero\"", "zero"),
                (150.0, "[>100]\"big\";[<0]\"neg\";0", "big"),
                (-20.0, "[<-10]0\" low\";0", "-20 low"),
                (-0.05, "[Blue][>0]0.0%;[Red][<0]-0.0%;0.0%", "-5.0%"),
                (-5.0, "[<0]\"\";0%", ""),
                (-5.0, "[>=0]0;(0)", "(5)"),
                (-5.0, "[>100]0;[>50]0.0;0", "-5"),
                (50.0, "[>100]\"big\";[<0]\"neg\";0", "50"),
                (5.0, "[Red]0.0", "5.0"),
                (5.0, ";;", ""),
            ],
            DateSystem::Excel1900,
        );
        assert_eq!(
            text("abc", "0;0;0;\"<\"@\">\"", DateSystem::Excel1900),
            "<abc>"
        );
        assert_eq!(text("abc", "0.00", DateSystem::Excel1900), "abc");
    }

    #[test]
    fn dates_and_elapsed_times_spell_their_parts() {
        check(
            &[
                (45_000.0, "yyyy-mm-dd", "2023-03-15"),
                (45_000.0, "d/m/yy", "15/3/23"),
                (45_000.0, "dddd, mmmm d", "Wednesday, March 15"),
                (45_000.0, "ddd mmm", "Wed Mar"),
                (45_000.0, "mmmmm", "M"),
                (45_000.75, "h:mm AM/PM", "6:00 PM"),
                (45_000.75, "hh:mm:ss", "18:00:00"),
                (45_000.25, "h:mm a/p", "6:00 a"),
                (1.5, "[h]:mm", "36:00"),
                (1.5, "[mm]:ss", "2160:00"),
                (0.5 / 86_400.0, "s.0", "0.5"),
                (60.0, "yyyy-mm-dd", "1900-02-29"),
            ],
            DateSystem::Excel1900,
        );
        // Only the 1904 date system shows a negative time.
        check(&[(-0.5, "h:mm", "-12:00")], DateSystem::Excel1904);
    }

    #[test]
    fn general_numbers_fit_their_width() {
        check(
            &[
                (1.0, "General", "1"),
                (-1.5, "General", "-1.5"),
                (1.0 / 3.0, "General", "0.333333333"),
                (123_456_789_012.0, "General", "1.23457E+11"),
                (0.000_01, "General", "0.00001"),
            ],
            DateSystem::Excel1900,
        );
        for (value, expected) in [
            (0.1 + 0.2, "0.3"),
            (1.0 / 3.0, "0.333333333333333"),
            (123_456_789_012_345.0, "123456789012345"),
            (1e20, "100000000000000000000"),
            (1e21, "1E+21"),
        ] {
            assert_eq!(general_number_text(value), expected);
        }
    }
}
