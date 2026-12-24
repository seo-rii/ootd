//! What number formats show in other languages. The samples of Japanese, Chinese, and German Excel
//! are those that Digital Advantage printed for Excel 2016 (atmarkit.itmedia.co.jp,
//! "Tech TIPS", 14 November 2019), and those of Korean dates are Oppadu Excel's.

use super::number_format::{formula_format_text, shown_text};
use super::*;

/// 21 January 2019, a Monday, at 13:45.
const MONDAY: f64 = 43_486.0 + 13.75 / 24.0;
/// 24 December 2019, a Tuesday.
const CHRISTMAS_EVE: f64 = 43_823.0;

const UNKNOWN: &str = "Unsupported";

fn locale(language: RuntimeLanguage) -> RuntimeLocale {
    RuntimeLocale {
        language,
        ..RuntimeLocale::default()
    }
}

fn check(language: RuntimeLanguage, cases: &[(f64, &str, &str)]) {
    let failures = cases
        .iter()
        .filter_map(|&(value, format, expected)| {
            let actual = formula_format_text(
                &FormulaValueProbe::Number(value),
                format,
                DateSystem::Excel1900,
                locale(language),
            )
            .unwrap_or_else(|error| format!("{error:?}"));
            (actual != expected)
                .then(|| format!("{value} {format:?}: expected {expected:?}, got {actual:?}"))
        })
        .collect::<Vec<_>>();
    assert!(failures.is_empty(), "{failures:#?}");
}

#[test]
fn a_tag_names_months_days_and_halves_of_the_day_in_its_language() {
    check(
        RuntimeLanguage::English,
        &[
            (MONDAY, "AM/PM h:m", "PM 1:45"),
            (MONDAY, "[$-ja-JP]AM/PM h:m", "午後 1:45"),
            (MONDAY, "[$-411]MM/dd(dddd)", "01/21(月曜日)"),
            (MONDAY, "[$-en-US]MMMM/dd(dddd)", "January/21(Monday)"),
            (MONDAY, "[$-ja-JP]MMMM/dd(dddd)", "1月/21(月曜日)"),
            (MONDAY, "[$-zh-TW]MMMM/dd(dddd)", "一月/21(星期一)"),
            (MONDAY, "[$-de-DE]MMMM/dd(dddd)", "Januar/21(Montag)"),
            (MONDAY, "[$-404]MMMM/dd(dddd)", "一月/21(星期一)"),
            (
                MONDAY,
                "[$-412]mmmm d dddd AM/PM h:mm;@",
                "1월 21 월요일 오후 1:45",
            ),
            (MONDAY, "[$-804]AM/PM h:mm", "下午 1:45"),
            (MONDAY, "上午/下午h\"时\"mm\"分\"", "下午1时45分"),
            (MONDAY, "[$-407]ddd, d. mmm yyyy", "Mo, 21. Jan 2019"),
            (MONDAY, "[$-40C]dddd d mmmm yyyy", "lundi 21 janvier 2019"),
            (
                MONDAY,
                "[$-C09]dddd, d mmmm yyyy;@",
                "Monday, 21 January 2019",
            ),
            (MONDAY, "[$-1010409]d mmm", "21 Jan"),
            // What the sources do not show.
            (MONDAY, "[$-411]mmm", UNKNOWN),
            (MONDAY, "[$-40C]mmm", UNKNOWN),
            (MONDAY, "[$-40C]h:mm AM/PM", UNKNOWN),
            (MONDAY, "[$-FC19]d mmmm yyyy", UNKNOWN),
            (43_525.0, "[$-407]mmm", UNKNOWN),
            (MONDAY, "[$-C07]mmmm", UNKNOWN),
            // Numbers need no language.
            (MONDAY, "[$-FC19]dd.mm.yyyy", "21.01.2019"),
            (1234.5, "[$€-40C]#,##0.00", "€1,234.50"),
        ],
    );
}

#[test]
fn the_language_of_excel_decides_what_codes_of_east_asia_show() {
    let codes = "yyyy-mm-dd aaa aaaa ddd";
    check(
        RuntimeLanguage::Korean,
        &[
            (MONDAY, codes, "2019-01-21 월 월요일 Mon"),
            (MONDAY, "mmmm d AM/PM", "January 21 PM"),
            (2019.0, "[DBNum4]G/표준", "이천일십구"),
            (12.0, "[DBNum4]General", "일십이"),
            (2019.0, "[DBNum1]G/표준", "二千一十九"),
            (24.0, "[DBNum1]G/표준", "二十四"),
            (MONDAY, "ggge", "2019"),
        ],
    );
    check(
        RuntimeLanguage::Japanese,
        &[
            (MONDAY, "MM/dd(aaaa)", "01/21(月曜日)"),
            (MONDAY, "[$-en-US]MM/dd(aaaa)", "01/21(月曜日)"),
            (MONDAY, "MM/dd(dddd)", "01/21(Monday)"),
            (MONDAY, "gge.mm.dd", "平31.01.21"),
            (1.0, "[DBNum1]G/표준", UNKNOWN),
        ],
    );
    check(
        RuntimeLanguage::SimplifiedChinese,
        &[
            (MONDAY, "aaaa", "星期一"),
            (MONDAY, "aaa", UNKNOWN),
            (123.0, "[DBNum2]G/通用格式", "壹佰贰拾叁"),
        ],
    );
    check(
        RuntimeLanguage::English,
        &[
            (MONDAY, codes, UNKNOWN),
            (MONDAY, "[$-411]yyyy(aaa)", "2019(月)"),
            (12.0, "[DBNum1]General", "12"),
            (MONDAY, "e ee", "2019 19"),
        ],
    );
}

#[test]
fn numerals_spell_general_numbers_and_replace_placeholders() {
    check(
        RuntimeLanguage::English,
        &[
            (
                123_456.0,
                "[$-ja-JP][DBNum1]General",
                "十二万三千四百五十六",
            ),
            (
                123_456.0,
                "[$-ja-JP][DBNum2]General",
                "壱拾弐萬参阡四百伍拾六",
            ),
            (
                123_456.0,
                "[$-ja-JP][DBNum3]General",
                "十２万３千４百５十６",
            ),
            (
                123_456.0,
                "[$-411][DBNum1]\"金\"#,##0\"円\"",
                "金一二三,四五六円",
            ),
            (
                123_456.0,
                "[$-411][DBNum2]\"金\"#,##0\"円\"",
                "金壱弐参,四伍六円",
            ),
            (
                123_456.0,
                "[$-411][DBNum3]\"No. 1 \"#,##0",
                "No. 1 １２３,４５６",
            ),
            (123_456.0, "[$-en-US][DBNum1]General", "123456"),
            (
                123_456.0,
                "[$-zh-TW][DBNum1]General",
                "一十二萬三千四百五十六",
            ),
            (
                123_456.0,
                "[$-zh-TW][DBNum2]General",
                "壹拾貳萬參仟肆佰伍拾陸",
            ),
            (
                123_456.0,
                "[$-zh-TW][DBNum3]General",
                "１十２萬３千４百５十６",
            ),
            (1024.0, "[$-411][DBNum1]General", "千二十四"),
            (1024.0, "[$-411][DBNum2]General", "壱阡弐拾四"),
            (123.0, "[DBNum2][$-804]General", "壹佰贰拾叁"),
            (-120.0, "[DBNum1][$-804]General", "-一百二十"),
            (100_000_000.0, "[DBNum1][$-804]General", "一亿"),
            (
                123_456_789.0,
                "[DBNum4][$-412]General",
                "일억이천삼백사십오만육천칠백팔십구",
            ),
            (
                123_456_789.0,
                "[DBNum2][$-412]General",
                "壹億貳阡參佰四拾伍萬六阡七佰八拾九",
            ),
            (25.0, "[$-D000000]0", "๒๕"),
            (25.0, "[$-3000401]0", "۲۵"),
            // What the sources do not show.
            (1024.0, "[DBNum1][$-804]General", UNKNOWN),
            (101.0, "[DBNum2][$-412]General", UNKNOWN),
            (10_000_000.0, "[$-411][DBNum1]General", UNKNOWN),
            (0.0, "[DBNum1][$-804]General", UNKNOWN),
            (1.5, "[DBNum1][$-804]General", UNKNOWN),
            (1e12, "[DBNum1][$-804]General", UNKNOWN),
            (10.0, "[$-411][DBNum1]0", UNKNOWN),
            (0.5, "[$-3000401]0.0", UNKNOWN),
        ],
    );
}

#[test]
fn numerals_spell_dates() {
    check(
        RuntimeLanguage::English,
        &[
            (
                CHRISTMAS_EVE,
                "[$-1E000404]yyyy年 mm月 dd日",
                "二○一九年 十二月 二十四日",
            ),
            (
                CHRISTMAS_EVE,
                "[$-27000412]yyyy년 mm월 dd일",
                "이영일구년 십이월 이십사일",
            ),
            (
                CHRISTMAS_EVE,
                "[$-25000412]yyyy年 mm月 dd日",
                "貳零壹九年 壹拾貳月 貳拾四日",
            ),
            (
                45_000.0,
                "[DBNum1][$-804]yyyy\"年\"m\"月\"d\"日\"",
                "二○二三年三月十五日",
            ),
            (45_005.0, "[DBNum1][$-804]m\"月\"d\"日\"", "三月二十日"),
            // What the sources do not show.
            (45_000.0, "[DBNum1][$-804]mm\"月\"", UNKNOWN),
            (45_000.0, "[DBNum3][$-804]d\"日\"", UNKNOWN),
            // The calendar of the moon.
            (CHRISTMAS_EVE, "[$-1E0E0404]yyyy年 mm月 dd日", UNKNOWN),
        ],
    );
}

#[test]
fn eras_count_years() {
    let short = "[$-411]ge.m.d";
    let long = "[$-411]ggge\"年\"m\"月\"d\"日\"";
    let gannen = "[$-ja-JP-x-gannen]ggge\"年\"m\"月\"d\"日\"";
    check(
        RuntimeLanguage::English,
        &[
            (43_585.0, short, "H31.4.30"),
            (43_586.0, short, "R1.5.1"),
            (43_586.0, long, "令和1年5月1日"),
            (43_586.0, gannen, "令和元年5月1日"),
            (44_000.0, gannen, "令和2年6月18日"),
            (32_515.0, short, "S64.1.7"),
            (32_516.0, long, "平成1年1月8日"),
            (9_855.0, short, "T15.12.24"),
            (9_856.0, short, "S1.12.25"),
            (4_594.0, short, "M45.7.29"),
            (4_595.0, "[$-411]gggee", "大正01"),
            (45_000.0, "[$-404]e/m/d", "112/3/15"),
            (45_000.0, "[$-404]ggge\"年\"", "中華民國112年"),
            (45_000.0, "[$-404]gge", "民國112"),
            (1_000.0, "[$-404]e/m/d", "1902/9/26"),
            (1_000.0, "[$-404]ggge", UNKNOWN),
            (45_000.0, "b1yyyy", "2023"),
            (45_000.0, "b2yyyy", UNKNOWN),
            (45_000.0, "[$-107041E]d/m/yyyy", "15/3/2566"),
            (45_000.0, "[$-1030411]yyyy", UNKNOWN),
            (45_000.0, "[>1][$-411]ggge;ggge", "令和5"),
            (0.0, "[>1][$-411]ggge;ggge", UNKNOWN),
        ],
    );
}

#[test]
fn the_dates_of_the_system_replace_the_code_after_them() {
    check(
        RuntimeLanguage::English,
        &[
            (
                43_525.0,
                "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy",
                "Friday, March 1, 2019",
            ),
            (
                MONDAY,
                "[$-x-sysdate]dd\\ mmmm\\ yyyy",
                "Monday, January 21, 2019",
            ),
            (MONDAY, "[$-F400]h:mm", "1:45:00 PM"),
        ],
    );
    let british = RuntimeLocale {
        date_order: RuntimeDateOrder::DayMonthYear,
        ..RuntimeLocale::default()
    };
    let text = formula_format_text(
        &FormulaValueProbe::Number(MONDAY),
        "[$-F800]dd\\ mmmm\\ yyyy",
        DateSystem::Excel1900,
        british,
    );
    assert_eq!(text, Ok("21 January 2019".to_string()));
}

#[test]
fn cells_show_english_where_no_source_says_what_excel_shows() {
    let shown = |value: f64, format: &str| {
        shown_text(
            &FormulaValueProbe::Number(value),
            format,
            DateSystem::Excel1900,
            RuntimeLocale::default(),
        )
        .unwrap()
    };
    assert_eq!(shown(MONDAY, "[$-411]d mmm(dddd)"), "21 Jan(Monday)");
    assert_eq!(shown(MONDAY, "[$-411]d(dddd)"), "21(月曜日)");
    assert_eq!(shown(MONDAY, "yyyy-mm-dd(aaa)"), "2019-01-21(Mon)");
    assert_eq!(shown(1024.0, "[DBNum1][$-804]General"), "1024");
    assert_eq!(shown(MONDAY, "b2yyyy"), "2019");
}
