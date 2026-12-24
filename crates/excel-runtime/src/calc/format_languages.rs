//! What number formats say in other languages: language tags such as `[$-411]` and `[$-ja-JP]`,
//! the names of months, days, and halves of the day, the years of eras, and the numerals of
//! `[DBNum1]`.
//!
//! `None` stands for what no source shows, so that `TEXT` leaves its stored value alone.

use crate::RuntimeLanguage;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Language {
    English,
    Korean,
    Japanese,
    SimplifiedChinese,
    TraditionalChinese,
    German,
    French,
    Spanish,
    Italian,
    Portuguese,
    Dutch,
    Swedish,
    Danish,
    Other,
}

impl From<RuntimeLanguage> for Language {
    fn from(language: RuntimeLanguage) -> Self {
        match language {
            RuntimeLanguage::English => Self::English,
            RuntimeLanguage::Korean => Self::Korean,
            RuntimeLanguage::Japanese => Self::Japanese,
            RuntimeLanguage::SimplifiedChinese => Self::SimplifiedChinese,
            RuntimeLanguage::TraditionalChinese => Self::TraditionalChinese,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Calendar {
    Gregorian,
    /// The eras of Japan.
    Eras,
    /// Years counted from the Buddha: 543 more.
    Buddhist,
    Unknown,
}

/// What the text after the `-` of a `[$…]` code says.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Tag {
    /// `[$-F800]`: the long date of the system.
    SystemDate,
    /// `[$-F400]`: the time of the system.
    SystemTime,
    Language {
        /// `None` for the system's.
        language: Option<Language>,
        calendar: Calendar,
        /// The number of the digits, 0 or 1 for Western ones.
        numerals: u8,
        /// Whether the first year of an era is `元`.
        first_year_has_a_name: bool,
    },
}

/// The language of a Windows language number. Regions whose names differ are other languages.
fn language_of_number(number: u16) -> Language {
    match number {
        0x412 => Language::Korean,
        0x411 => Language::Japanese,
        0x804 => Language::SimplifiedChinese,
        0x404 => Language::TraditionalChinese,
        0x407 | 0x807 => Language::German,
        0x416 | 0x816 => Language::Portuguese,
        _ => match number & 0x3ff {
            0x09 => Language::English,
            0x0c => Language::French,
            0x0a => Language::Spanish,
            0x10 => Language::Italian,
            0x13 => Language::Dutch,
            0x1d => Language::Swedish,
            0x06 => Language::Danish,
            _ => Language::Other,
        },
    }
}

fn language_of_name(name: &str) -> Language {
    let mut parts = name.split('-');
    let language = parts.next().unwrap_or_default();
    let region = parts.next().unwrap_or_default();
    match (language, region) {
        ("en", _) => Language::English,
        ("ko", _) => Language::Korean,
        ("ja", _) => Language::Japanese,
        ("zh", "cn") => Language::SimplifiedChinese,
        ("zh", "tw") => Language::TraditionalChinese,
        ("de", "de" | "ch") => Language::German,
        ("fr", _) => Language::French,
        ("es", _) => Language::Spanish,
        ("it", _) => Language::Italian,
        ("pt", _) => Language::Portuguese,
        ("nl", _) => Language::Dutch,
        ("sv", _) => Language::Swedish,
        ("da", _) => Language::Danish,
        _ => Language::Other,
    }
}

impl Tag {
    /// Reads the text after the `-`: digits, calendar, and language as hexadecimal numbers, or the
    /// name of a language.
    pub(super) fn parse(text: &str) -> Option<Self> {
        let text = text.trim().to_ascii_lowercase();
        if text.is_empty() {
            return None;
        }
        if let Ok(number) = u32::from_str_radix(&text, 16) {
            let [numerals, calendar, ..] = number.to_be_bytes();
            return Some(match number {
                0xf800 => Self::SystemDate,
                0xf400 => Self::SystemTime,
                _ => Self::Language {
                    language: match number as u16 {
                        0 => None,
                        number => Some(language_of_number(number)),
                    },
                    calendar: match calendar {
                        0..=2 => Calendar::Gregorian,
                        3 => Calendar::Eras,
                        7 => Calendar::Buddhist,
                        _ => Calendar::Unknown,
                    },
                    numerals,
                    first_year_has_a_name: false,
                },
            });
        }
        Some(match text.as_str() {
            "x-sysdate" => Self::SystemDate,
            "x-systime" => Self::SystemTime,
            name => {
                let plain = name.strip_suffix("-x-gannen");
                Self::Language {
                    language: Some(match plain.unwrap_or(name) {
                        // What stands after a comma or an extension has no source.
                        name if name.contains(',') || name.contains("-x-") => Language::Other,
                        name => language_of_name(name),
                    }),
                    calendar: Calendar::Gregorian,
                    numerals: 0,
                    first_year_has_a_name: plain.is_some(),
                }
            }
        })
    }
}

const ENGLISH_MONTHS: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];
const ENGLISH_DAYS: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];
const KOREAN_DAYS: [&str; 7] = ["일", "월", "화", "수", "목", "금", "토"];
const JAPANESE_DAYS: [&str; 7] = ["日", "月", "火", "水", "木", "金", "土"];
const CHINESE_DAYS: [&str; 7] = ["日", "一", "二", "三", "四", "五", "六"];
const CHINESE_MONTHS: [&str; 12] = [
    "一月",
    "二月",
    "三月",
    "四月",
    "五月",
    "六月",
    "七月",
    "八月",
    "九月",
    "十月",
    "十一月",
    "十二月",
];

/// The names of months and of the days from Sunday on.
type Names = ([&'static str; 12], [&'static str; 7]);

const GERMAN: Names = (
    [
        "Januar",
        "Februar",
        "März",
        "April",
        "Mai",
        "Juni",
        "Juli",
        "August",
        "September",
        "Oktober",
        "November",
        "Dezember",
    ],
    [
        "Sonntag",
        "Montag",
        "Dienstag",
        "Mittwoch",
        "Donnerstag",
        "Freitag",
        "Samstag",
    ],
);
const FRENCH: Names = (
    [
        "janvier",
        "février",
        "mars",
        "avril",
        "mai",
        "juin",
        "juillet",
        "août",
        "septembre",
        "octobre",
        "novembre",
        "décembre",
    ],
    [
        "dimanche", "lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi",
    ],
);
const SPANISH: Names = (
    [
        "enero",
        "febrero",
        "marzo",
        "abril",
        "mayo",
        "junio",
        "julio",
        "agosto",
        "septiembre",
        "octubre",
        "noviembre",
        "diciembre",
    ],
    [
        "domingo",
        "lunes",
        "martes",
        "miércoles",
        "jueves",
        "viernes",
        "sábado",
    ],
);
const ITALIAN: Names = (
    [
        "gennaio",
        "febbraio",
        "marzo",
        "aprile",
        "maggio",
        "giugno",
        "luglio",
        "agosto",
        "settembre",
        "ottobre",
        "novembre",
        "dicembre",
    ],
    [
        "domenica",
        "lunedì",
        "martedì",
        "mercoledì",
        "giovedì",
        "venerdì",
        "sabato",
    ],
);
const PORTUGUESE: Names = (
    [
        "janeiro",
        "fevereiro",
        "março",
        "abril",
        "maio",
        "junho",
        "julho",
        "agosto",
        "setembro",
        "outubro",
        "novembro",
        "dezembro",
    ],
    [
        "domingo",
        "segunda-feira",
        "terça-feira",
        "quarta-feira",
        "quinta-feira",
        "sexta-feira",
        "sábado",
    ],
);
const DUTCH: Names = (
    [
        "januari",
        "februari",
        "maart",
        "april",
        "mei",
        "juni",
        "juli",
        "augustus",
        "september",
        "oktober",
        "november",
        "december",
    ],
    [
        "zondag",
        "maandag",
        "dinsdag",
        "woensdag",
        "donderdag",
        "vrijdag",
        "zaterdag",
    ],
);
const SWEDISH: Names = (
    [
        "januari",
        "februari",
        "mars",
        "april",
        "maj",
        "juni",
        "juli",
        "augusti",
        "september",
        "oktober",
        "november",
        "december",
    ],
    [
        "söndag", "måndag", "tisdag", "onsdag", "torsdag", "fredag", "lördag",
    ],
);
const DANISH: Names = (
    [
        "januar",
        "februar",
        "marts",
        "april",
        "maj",
        "juni",
        "juli",
        "august",
        "september",
        "oktober",
        "november",
        "december",
    ],
    [
        "søndag", "mandag", "tirsdag", "onsdag", "torsdag", "fredag", "lørdag",
    ],
);

fn first_letters(name: &str, count: usize) -> String {
    name.chars().take(count).collect()
}

impl Language {
    fn latin_names(self) -> Option<&'static Names> {
        Some(match self {
            Self::German => &GERMAN,
            Self::French => &FRENCH,
            Self::Spanish => &SPANISH,
            Self::Italian => &ITALIAN,
            Self::Portuguese => &PORTUGUESE,
            Self::Dutch => &DUTCH,
            Self::Swedish => &SWEDISH,
            Self::Danish => &DANISH,
            _ => return None,
        })
    }

    pub(super) fn is_east_asian(self) -> bool {
        matches!(
            self,
            Self::Korean | Self::Japanese | Self::SimplifiedChinese | Self::TraditionalChinese
        )
    }

    /// The name of a month, 1 for January, as `count` letters `m` show it.
    pub(super) fn month(self, month: u32, count: usize) -> Option<String> {
        let index = month.checked_sub(1)? as usize;
        match (self, count) {
            (Self::English, 3) => Some(first_letters(ENGLISH_MONTHS[index], 3)),
            (Self::English, 5) => Some(first_letters(ENGLISH_MONTHS[index], 1)),
            (Self::English, _) => Some(ENGLISH_MONTHS[index].to_string()),
            // Whether March is `Mrz` or `Mär` depends on the version of Windows.
            (Self::German, 3) => (month != 3).then(|| first_letters(GERMAN.0[index], 3)),
            (Self::German, 5) => Some(first_letters(GERMAN.0[index], 1)),
            (Self::SimplifiedChinese | Self::TraditionalChinese, 3) => Some(format!("{month}月")),
            (_, 3 | 5) => None,
            (Self::Korean, _) => Some(format!("{month}월")),
            (Self::Japanese, _) => Some(format!("{month}月")),
            (Self::SimplifiedChinese | Self::TraditionalChinese, _) => {
                Some(CHINESE_MONTHS[index].to_string())
            }
            _ => Some(self.latin_names()?.0[index].to_string()),
        }
    }

    /// The name of a day of the week, 0 for Sunday, as `ddd` or `dddd` show it.
    pub(super) fn weekday(self, day: usize, is_short: bool) -> Option<String> {
        Some(match (self, is_short) {
            (Self::English, true) => first_letters(ENGLISH_DAYS[day], 3),
            (Self::English, false) => ENGLISH_DAYS[day].to_string(),
            (Self::Korean, true) => KOREAN_DAYS[day].to_string(),
            (Self::Korean, false) => format!("{}요일", KOREAN_DAYS[day]),
            (Self::Japanese, true) => JAPANESE_DAYS[day].to_string(),
            (Self::Japanese, false) => format!("{}曜日", JAPANESE_DAYS[day]),
            (Self::SimplifiedChinese, true) => format!("周{}", CHINESE_DAYS[day]),
            (Self::TraditionalChinese, true) => format!("週{}", CHINESE_DAYS[day]),
            (Self::SimplifiedChinese | Self::TraditionalChinese, false) => {
                format!("星期{}", CHINESE_DAYS[day])
            }
            (Self::German, true) => first_letters(GERMAN.1[day], 2),
            (_, true) => return None,
            (_, false) => self.latin_names()?.1[day].to_string(),
        })
    }

    /// The name of a day of the week as `aaa` or `aaaa` show it.
    pub(super) fn local_weekday(self, day: usize, is_short: bool) -> Option<String> {
        match (self, is_short) {
            // Chinese has two short names, and no source says which one `aaa` shows.
            (Self::SimplifiedChinese | Self::TraditionalChinese, true) => None,
            _ if self.is_east_asian() => self.weekday(day, is_short),
            _ => None,
        }
    }

    /// The names of the halves of the day.
    pub(super) fn day_halves(self) -> Option<(&'static str, &'static str)> {
        match self {
            Self::English => Some(("AM", "PM")),
            Self::Korean => Some(("오전", "오후")),
            Self::Japanese => Some(("午前", "午後")),
            Self::SimplifiedChinese | Self::TraditionalChinese => Some(("上午", "下午")),
            _ => None,
        }
    }

    /// The code of the format with a number that East Asian Excels read in their own way, as the
    /// standard lists them (ISO/IEC 29500-1, 18.8.30).
    pub(super) fn built_in_format(self, number: u64) -> Option<&'static str> {
        const TAIWAN_DATE: &str = "[$-404]e/m/d";
        const TAIWAN_LONG_DATE: &str = "[$-404]e\"年\"m\"月\"d\"日\"";
        const TAIWAN_TIME: &str = "上午/下午hh\"時\"mm\"分\"";
        const TAIWAN_LONG_TIME: &str = "上午/下午hh\"時\"mm\"分\"ss\"秒\"";
        const CHINA_MONTH: &str = "yyyy\"年\"m\"月\"";
        const CHINA_DAY: &str = "m\"月\"d\"日\"";
        const CHINA_TIME: &str = "上午/下午h\"时\"mm\"分\"";
        const CHINA_LONG_TIME: &str = "上午/下午h\"时\"mm\"分\"ss\"秒\"";
        const JAPAN_DATE: &str = "[$-411]ge.m.d";
        const JAPAN_LONG_DATE: &str = "[$-411]ggge\"年\"m\"月\"d\"日\"";
        const KOREA_DATE: &str = "yyyy\"年\" mm\"月\" dd\"日\"";
        Some(match (self, number) {
            (Self::TraditionalChinese, 27 | 36 | 50 | 57) => TAIWAN_DATE,
            (Self::TraditionalChinese, 28 | 29 | 51 | 54 | 58) => TAIWAN_LONG_DATE,
            (Self::TraditionalChinese, 32) => "hh\"時\"mm\"分\"",
            (Self::TraditionalChinese, 33) => "hh\"時\"mm\"分\"ss\"秒\"",
            (Self::TraditionalChinese, 34 | 52 | 55) => TAIWAN_TIME,
            (Self::TraditionalChinese, 35 | 53 | 56) => TAIWAN_LONG_TIME,
            (Self::SimplifiedChinese, 27 | 36 | 50 | 52 | 57) => CHINA_MONTH,
            (Self::SimplifiedChinese, 28 | 29 | 51 | 53 | 54 | 58) => CHINA_DAY,
            (Self::SimplifiedChinese, 30) => "m-d-yy",
            (Self::SimplifiedChinese, 32) => "h\"时\"mm\"分\"",
            (Self::SimplifiedChinese, 33) => "h\"时\"mm\"分\"ss\"秒\"",
            (Self::SimplifiedChinese, 34 | 55) => CHINA_TIME,
            (Self::SimplifiedChinese, 35 | 56) => CHINA_LONG_TIME,
            (Self::Japanese, 27 | 36 | 50 | 57) => JAPAN_DATE,
            (Self::Japanese, 28 | 29 | 51 | 54 | 58) => JAPAN_LONG_DATE,
            (Self::Japanese, 32) => "h\"時\"mm\"分\"",
            (Self::Japanese, 33) => "h\"時\"mm\"分\"ss\"秒\"",
            (Self::Japanese, 34 | 52 | 55) => CHINA_MONTH,
            (Self::Japanese, 35 | 53 | 56) => CHINA_DAY,
            (Self::Korean, 27 | 36 | 50 | 57) => KOREA_DATE,
            (Self::Korean, 28 | 29 | 51 | 54 | 58) => "mm-dd",
            (Self::Korean, 30) => "mm-dd-yy",
            (Self::Korean, 31) => "yyyy\"년\" mm\"월\" dd\"일\"",
            (Self::Korean, 32) => "h\"시\" mm\"분\"",
            (Self::Korean, 33) => "h\"시\" mm\"분\" ss\"초\"",
            (Self::Korean, 34 | 35 | 52 | 53 | 55 | 56) => "yyyy-mm-dd",
            (Self::TraditionalChinese | Self::Japanese, 30) => "m/d/yy",
            (_, 31) if self.is_east_asian() => "yyyy\"年\"m\"月\"d\"日\"",
            _ => return None,
        })
    }
}

/// A year, a month, and a day.
pub(super) type Day = (i64, u32, u32);

/// The eras of Japan: the first day, then what `g`, `gg`, and `ggg` show.
const ERAS: [(Day, [&str; 3]); 5] = [
    ((2019, 5, 1), ["R", "令", "令和"]),
    ((1989, 1, 8), ["H", "平", "平成"]),
    ((1926, 12, 25), ["S", "昭", "昭和"]),
    ((1912, 7, 30), ["T", "大", "大正"]),
    ((1868, 1, 1), ["M", "明", "明治"]),
];

/// The name of an era and the year in it that a day falls into.
pub(super) fn era_of_day(
    language: Language,
    day: Day,
    name_length: usize,
) -> Option<(&'static str, i64)> {
    match language {
        Language::Japanese => {
            let (first, names) = ERAS.iter().find(|(first, _)| *first <= day)?;
            Some((names[name_length.clamp(1, 3) - 1], day.0 - first.0 + 1))
        }
        Language::TraditionalChinese if day.0 >= 1912 => Some((
            if name_length < 3 {
                "民國"
            } else {
                "中華民國"
            },
            day.0 - 1911,
        )),
        _ => None,
    }
}

/// How `[DBNum…]` or the digits of a language tag write numbers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Numerals {
    /// The ten digits of another script, from the one for zero on.
    Script(char),
    /// The characters of `[DBNum1]` to `[DBNum4]` in an East Asian language.
    EastAsian(Language, u8),
}

/// The characters of ten, a hundred, a thousand, ten thousand, and a hundred million.
type Units = [char; 5];

impl Numerals {
    /// The numerals that the first byte of a language tag names. `None` when no source shows them.
    pub(super) fn of_tag(number: u8) -> Option<Option<Self>> {
        let script = |zero: u32| char::from_u32(zero).map(Self::Script);
        Some(match number {
            0 | 1 => None,
            0x02 => script(0x0660),
            0x03 => script(0x06f0),
            0x04 => script(0x0966),
            0x05 => script(0x09e6),
            0x06 => script(0x0a66),
            0x07 => script(0x0ae6),
            0x0a => script(0x0c66),
            0x0b => script(0x0ce6),
            0x0d => script(0x0e50),
            0x0e => script(0x0ed0),
            0x0f => script(0x0f20),
            0x12 => script(0x17e0),
            0x1b..=0x1d => Some(Self::EastAsian(Language::Japanese, number - 0x1a)),
            0x1e..=0x20 => Some(Self::EastAsian(Language::SimplifiedChinese, number - 0x1d)),
            0x21..=0x23 => Some(Self::EastAsian(Language::TraditionalChinese, number - 0x20)),
            0x24..=0x27 => Some(Self::EastAsian(Language::Korean, number - 0x23)),
            _ => return None,
        })
    }

    /// The numerals of `[DBNum…]`, which languages without Chinese characters do not have.
    pub(super) fn of_db_num(number: u8, language: Language) -> Option<Self> {
        let is_known = language.is_east_asian() && (number < 4 || language == Language::Korean);
        is_known.then_some(Self::EastAsian(language, number))
    }

    pub(super) fn digit(self, digit: char) -> Option<char> {
        let value = digit.to_digit(10)?;
        let (language, number) = match self {
            Self::Script(zero) => return char::from_u32(zero as u32 + value),
            Self::EastAsian(_, 3) => return char::from_u32(0xff10 + value),
            Self::EastAsian(language, number) => (language, number),
        };
        let digits = match (language, number) {
            (Language::Korean, 1) => "?一二三四五六七八九",
            (Language::Korean, 2) => "零壹貳參四伍六七八九",
            (Language::Korean, _) => "영일이삼사오육칠팔구",
            (Language::Japanese, 1) => "?一二三四五六七八九",
            (Language::Japanese, _) => "?壱弐参四伍六七八九",
            (Language::SimplifiedChinese, 2) => "零壹贰叁肆伍陆柒捌玖",
            (Language::TraditionalChinese, 2) => "零壹貳參肆伍陸柒捌玖",
            _ => "○一二三四五六七八九",
        };
        digits.chars().nth(value as usize).filter(|ch| *ch != '?')
    }

    fn units(self) -> Option<Units> {
        let Self::EastAsian(language, number) = self else {
            return None;
        };
        Some(match (language, number) {
            (Language::Korean, 1) => ['十', '百', '千', '万', '億'],
            (Language::Korean, 2) => ['拾', '佰', '阡', '萬', '億'],
            // Sources disagree on the units between the digits of `[DBNum3]`.
            (Language::Korean, 3) => return None,
            (Language::Korean, _) => ['십', '백', '천', '만', '억'],
            (Language::Japanese, 2) => ['拾', '百', '阡', '萬', '億'],
            (Language::Japanese, _) => ['十', '百', '千', '万', '億'],
            (Language::SimplifiedChinese, 2) => ['拾', '佰', '仟', '万', '亿'],
            (Language::SimplifiedChinese, _) => ['十', '百', '千', '万', '亿'],
            (_, 2) => ['拾', '佰', '仟', '萬', '億'],
            _ => ['十', '百', '千', '萬', '億'],
        })
    }

    /// A whole number spelled out, as `General` shows it: `一十二萬三千`.
    pub(super) fn spell(self, value: u64) -> Option<String> {
        let units = self.units()?;
        let Self::EastAsian(language, number) = self else {
            return None;
        };
        if value == 0 || value >= 1_000_000_000_000 {
            return None;
        }
        let digits = value.to_string();
        let is_chinese = !matches!(language, Language::Korean | Language::Japanese);
        // Chinese and the formal Korean numerals read the zeros between other digits, in a way that
        // no source shows.
        let reads_zeros = is_chinese || (language == Language::Korean && number == 2);
        if reads_zeros && digits.trim_end_matches('0').contains('0') {
            return None;
        }
        let leaves_ones_out = language == Language::Japanese && number != 2;
        let mut text = String::new();
        let mut group_has_digits = false;
        for (index, digit) in digits.chars().enumerate() {
            let place = digits.len() - 1 - index;
            if digit != '0' {
                group_has_digits = true;
                match place % 4 {
                    0 => text.push(self.digit(digit)?),
                    unit => {
                        if digit != '1' || !leaves_ones_out {
                            text.push(self.digit(digit)?);
                        } else if unit == 3 && place > 3 {
                            // `一千万` or `千万`: no source shows it.
                            return None;
                        }
                        text.push(units[unit - 1]);
                    }
                }
            }
            if place.is_multiple_of(4) {
                if group_has_digits && place > 0 {
                    text.push(units[2 + place / 4]);
                }
                group_has_digits = false;
            }
        }
        Some(text)
    }

    /// A month, a day, or a part of the time, as its code in a date shows it: `十二`.
    pub(super) fn date_part(self, value: i64, width: usize) -> Option<String> {
        let digits = format!("{value:0width$}");
        let Self::EastAsian(_, number) = self else {
            return digits.chars().map(|ch| self.digit(ch)).collect();
        };
        if digits.len() == 1 {
            return digits.chars().map(|ch| self.digit(ch)).collect();
        }
        // No source shows a zero before the digit, or two digits of full width.
        if digits.len() != 2 || value < 10 || number == 3 {
            return None;
        }
        let ten = self.units()?[0];
        let mut text = String::new();
        if value >= 20 || number == 2 {
            text.push(self.digit(digits.chars().next()?)?);
        }
        text.push(ten);
        if value % 10 != 0 {
            text.push(self.digit(digits.chars().nth(1)?)?);
        }
        Some(text)
    }

    /// Every Western digit of a text in these numerals: `一二三,四五六`.
    pub(super) fn digits(self, text: &str) -> Option<String> {
        text.chars()
            .map(|ch| {
                if ch.is_ascii_digit() {
                    self.digit(ch)
                } else {
                    Some(ch)
                }
            })
            .collect()
    }
}
