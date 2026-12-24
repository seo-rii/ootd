//! Bonds and other securities, day counts, and cash flows, with values that Excel gives.

use super::formula_checks::{check_formulas, error, number, text};
use super::*;

#[test]
fn year_fractions_with_actual_days_take_the_length_of_the_year_from_the_dates() {
    // Values that Excel stored.
    let cases = [
        (
            "=YEARFRAC(DATE(2004,12,31),DATE(2005,1,1),1)",
            number(0.002_739_726_027_397_260_3),
        ),
        (
            "=YEARFRAC(DATE(2005,1,1),DATE(2004,12,31),1)",
            number(0.002_739_726_027_397_260_3),
        ),
        (
            "=YEARFRAC(DATE(2004,1,1),DATE(2004,1,2),1)",
            number(0.002_732_240_437_158_47),
        ),
        (
            "=YEARFRAC(DATE(2003,12,30),DATE(2004,12,31),1)",
            number(1.004_103_967_168_262_6),
        ),
        (
            "=YEARFRAC(DATE(2004,12,30),DATE(2005,12,31),1)",
            number(1.001_367_989_056_087_6),
        ),
        (
            "=YEARFRAC(DATE(2005,12,30),DATE(2006,12,31),1)",
            number(1.002_739_726_027_397_4),
        ),
        (
            "=YEARFRAC(DATE(2004,12,30),DATE(2006,12,31),1)",
            number(2.000_912_408_759_124_4),
        ),
        (
            "=YEARFRAC(DATE(2006,12,30),DATE(2008,12,31),1)",
            number(2.003_649_635_036_496_5),
        ),
        (
            "=YEARFRAC(DATE(2004,12,30),DATE(2007,12,31),1)",
            number(3.000_684_462_696_783_2),
        ),
        (
            "=YEARFRAC(DATE(2008,12,30),DATE(2012,12,31),1)",
            number(4.001_094_690_749_864),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn other_year_fractions_count_the_days_from_the_earlier_date() {
    let cases = [
        (
            "=ROUND(YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),0),8)",
            number(0.580_555_56),
        ),
        (
            "=ROUND(YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1),8)",
            number(0.576_502_73),
        ),
        (
            "=ROUND(YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3),8)",
            number(0.578_082_19),
        ),
        ("=YEARFRAC(DATE(2024,1,1),DATE(2023,1,1),0)", number(1.0)),
        ("=YEARFRAC(DATE(2023,2,28),DATE(2024,2,29),0)", number(1.0)),
        (
            "=YEARFRAC(DATE(2023,2,28),DATE(2023,3,31),0)",
            number(31.0 / 360.0),
        ),
        (
            "=YEARFRAC(DATE(2023,1,15),DATE(2023,3,31),0)",
            number(0.211_111_111_111_111_1),
        ),
        (
            "=YEARFRAC(DATE(2023,1,15),DATE(2023,3,31),4)",
            number(0.208_333_333_333_333_34),
        ),
        (
            "=YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),2)",
            number(0.502_777_777_777_777_8),
        ),
        ("=YEARFRAC(Y1,366,3)", number(1.002_739_726_027_397_4)),
        ("=YEARFRAC(-1,366)", error(CellError::Num)),
        ("=YEARFRAC(1,366,5)", error(CellError::Num)),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn days360_starts_at_the_30th_from_the_end_of_any_month() {
    let cases = [
        ("=DAYS360(DATE(1993,2,28),DATE(1993,3,1))", number(1.0)),
        ("=DAYS360(DATE(1996,2,29),DATE(1996,3,1))", number(1.0)),
        ("=DAYS360(DATE(1993,2,28),DATE(1993,2,28))", number(-2.0)),
        ("=DAYS360(DATE(1993,2,28),DATE(1993,3,1),TRUE)", number(3.0)),
        ("=DAYS360(DATE(1996,2,29),DATE(1996,3,1),TRUE)", number(2.0)),
        ("=DAYS360(DATE(2011,1,30),DATE(2011,2,1))", number(1.0)),
        ("=DAYS360(DATE(2011,1,1),DATE(2011,12,31))", number(360.0)),
        ("=DAYS360(DATE(2011,1,1),DATE(2011,2,1))", number(30.0)),
        ("=DAYS360(DATE(2018,2,28),DATE(2018,3,31))", number(30.0)),
        ("=DAYS360(DATE(1999,2,2),DATE(2000,3,31))", number(419.0)),
        ("=DAYS360(DATE(2000,3,31),DATE(1999,2,2))", number(-418.0)),
        ("=DAYS360(DATE(2009,7,4),DATE(2009,1,26))", number(-158.0)),
        ("=DAYS360(Y1,31)", number(31.0)),
        ("=DAYS360(0,-1)", error(CellError::Num)),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn coupon_dates_are_counted_back_from_the_maturity() {
    let cases = [
        (
            "=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)",
            number(71.0),
        ),
        (
            "=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)",
            number(181.0),
        ),
        (
            "=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)",
            number(110.0),
        ),
        (
            "=COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)",
            number(40_678.0),
        ),
        (
            "=COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)",
            number(40_497.0),
        ),
        (
            "=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2)",
            number(180.0),
        ),
        (
            "=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,3)",
            number(182.5),
        ),
        (
            "=COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)",
            number(4.0),
        ),
        (
            "=COUPPCD(DATE(2010,11,15),DATE(2011,11,15),2)",
            number(40_497.0),
        ),
        (
            "=COUPNCD(DATE(2010,11,15),DATE(2011,11,15),2)",
            number(40_678.0),
        ),
        (
            "=COUPNCD(DATE(2023,1,31),DATE(2024,8,31),2)-DATE(2023,2,28)",
            number(0.0),
        ),
        (
            "=COUPNCD(DATE(2024,1,31),DATE(2024,8,31),2)-DATE(2024,2,29)",
            number(0.0),
        ),
        (
            "=COUPNCD(DATE(2023,7,1),DATE(2025,2,28),2)-DATE(2023,8,31)",
            number(0.0),
        ),
        (
            "=COUPPCD(DATE(2023,7,1),DATE(2025,2,28),2)-DATE(2023,2,28)",
            number(0.0),
        ),
        (
            "=COUPNUM(DATE(2011,11,15),DATE(2011,11,15),2)",
            error(CellError::Num),
        ),
        (
            "=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),3)",
            error(CellError::Num),
        ),
        (
            "=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),2,-1)",
            error(CellError::Num),
        ),
        ("=COUPNUM(\"abc\",40000,2)", error(CellError::Value)),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn a_blank_date_is_day_zero() {
    // Values that Excel stored for blank cells, but for the last one.
    let cases = [
        ("=COUPDAYSNC(Y1,40782,2,0)", number(57.0)),
        ("=COUPDAYBS(Y1,40782,2,0)", number(0.0)),
        ("=COUPPCD(Y1,40782,2,0)", number(0.0)),
        ("=COUPDAYS(Y1,40782,2,0)", number(180.0)),
        (
            "=PRICEMAT(DATE(2008,2,22),DATE(2008,4,13),Y1,0.13,0.22,0)",
            number(56.271_352_118_240_66),
        ),
        ("=RECEIVED(Y1,39583,1000000,0.06,2)", error(CellError::Num)),
        ("=RECEIVED(Y1,Y2,1000000,0.06,2)", error(CellError::Num)),
        ("=ACCRINTM(-1,39583,0.1,1000)", error(CellError::Value)),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn bonds_with_regular_coupons() {
    let cases = [
        (
            "=ROUND(PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0),8)",
            number(94.634_361_62),
        ),
        (
            "=ROUND(YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0),7)",
            number(0.065),
        ),
        (
            "=ROUND(PRICE(DATE(1990,6,1),DATE(1995,12,31),2%,1.5%,100,4,1),9)",
            number(102.671_274_947),
        ),
        (
            "=ROUND(PRICE(DATE(1990,6,1),DATE(1995,12,31),3%,5%,1000,1,3),9)",
            number(775.822_460_005),
        ),
        (
            "=YIELD(DATE(1990,6,1),DATE(1995,12,31),2%,PRICE(DATE(1990,6,1),DATE(1995,12,31),2%,1.5%,100,4,1),100,4,1)",
            number(0.015),
        ),
        (
            "=PRICE(DATE(2020,3,1),DATE(2020,5,15),0.06,0.04,100,2,0)",
            number(100.393_350_966_130_34),
        ),
        (
            "=YIELD(DATE(2020,3,1),DATE(2020,5,15),0.06,PRICE(DATE(2020,3,1),DATE(2020,5,15),0.06,0.04,100,2,0),100,2,0)",
            number(0.04),
        ),
        (
            "=ROUND(DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1),9)",
            number(10.919_145_282),
        ),
        (
            "=ROUND(MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1),12)",
            number(5.735_669_813_918_84),
        ),
        (
            "=ROUND(MDURATION(DATE(2004,5,31),DATE(2004,6,1),0.08,0.09,2,4),9)",
            number(0.002_658_161),
        ),
        (
            "=PRICE(DATE(2017,11,15),DATE(2008,2,15),0.0575,0.065,100,2,0)",
            error(CellError::Num),
        ),
        (
            "=PRICE(DATE(2008,2,15),DATE(2017,11,15),-0.1,0.065,100,2,0)",
            error(CellError::Num),
        ),
        (
            "=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.1,-0.065,100,2,0)",
            error(CellError::Num),
        ),
        (
            "=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.1,0.065,0,2,0)",
            error(CellError::Num),
        ),
        (
            "=YIELD(DATE(2008,2,15),DATE(2017,11,15),0.0575,0,100,2,0)",
            error(CellError::Num),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn bonds_with_an_odd_first_period() {
    // The first two are the examples of Microsoft, and Excel gives the others.
    let cases = [
        (
            "=ROUND(ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1),6)",
            number(113.597_717),
        ),
        (
            "=ROUND(ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0),9)",
            number(0.077_245_542),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),10%,5%,100,2),9)",
            number(123.959_071_625),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,5%,1000,1,1),9)",
            number(790.113_232_219),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,3.5%,1000,1,3),9)",
            number(855.173_129_165),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),10%,5%,100,4,0),9)",
            number(124.051_999_184),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,5%,1000,2,1),9)",
            number(787.959_637_188),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,5%,1000,4,1),8)",
            number(786.814_617_9),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,3.5%,1000,4,2),9)",
            number(853.464_549_056),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,3.5%,1000,2,3),8)",
            number(854.112_498_43),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,3.5%,1000,1,2),9)",
            number(825.983_477_953),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,10,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,3.5%,1000,2,0),7)",
            number(847.146_597_8),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,10,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),6%,3.5%,1000,2,2),6)",
            number(846.948_685),
        ),
        (
            "=ROUND(ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),15%,3.5%,1000,1,4),7)",
            number(900.123_277_8),
        ),
        (
            "=ROUND(ODDFYIELD(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),10%,124,100,2),9)",
            number(0.049_925_968),
        ),
        (
            "=ODDFYIELD(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),10%,ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),10%,5%,100,4,1),100,4,1)",
            number(0.05),
        ),
        (
            "=ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,6,1),DATE(1990,12,31),0.1,0.05,100,2)",
            error(CellError::Num),
        ),
        (
            "=ODDFPRICE(DATE(1991,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),0.1,0.05,100,2)",
            error(CellError::Num),
        ),
        (
            "=ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),-1%,5%,100,2)",
            error(CellError::Num),
        ),
        (
            "=ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),1%,-5%,100,2)",
            error(CellError::Num),
        ),
        (
            "=ODDFPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),1%,5%,100,3)",
            error(CellError::Num),
        ),
        (
            "=ODDFYIELD(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),DATE(1990,12,31),1%,0,100,2)",
            error(CellError::Num),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn bonds_with_an_odd_last_period() {
    // The first two are the examples of Microsoft, and Excel gives the others.
    let cases = [
        (
            "=ROUND(ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0),8)",
            number(99.878_286_01),
        ),
        (
            "=ROUND(ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0),10)",
            number(0.045_192_235_6),
        ),
        (
            "=ROUND(ODDLPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),3%,5%,100,2),9)",
            number(90.991_042_345),
        ),
        (
            "=ROUND(ODDLPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),2%,1.5%,100,2,1),9)",
            number(102.510_143_853),
        ),
        (
            "=ROUND(ODDLPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),2%,1.5%,100,4,2),9)",
            number(102.509_884_509),
        ),
        (
            "=ROUND(ODDLPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),3%,5%,1000,2,3),9)",
            number(794.671_729_071),
        ),
        (
            "=ROUND(ODDLPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),2%,1.5%,1000,1,4),9)",
            number(932.992_137_337),
        ),
        (
            "=ROUND(ODDLYIELD(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),2%,103,100,2,1),11)",
            number(0.014_083_797_19),
        ),
        (
            "=ODDLYIELD(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),2%,ODDLPRICE(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),2%,1.5%,100,2),100,2)",
            number(0.015),
        ),
        (
            "=ODDLPRICE(DATE(1990,1,1),DATE(1995,12,31),DATE(1990,1,1),0.1,0.05,100,2)",
            error(CellError::Num),
        ),
        (
            "=ODDLYIELD(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),1%,0,100,2)",
            error(CellError::Num),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn accrued_interest_adds_the_coupon_periods() {
    let cases = [
        (
            "=ROUND(ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0),6)",
            number(16.666_667),
        ),
        (
            "=ROUND(ACCRINT(DATE(2008,3,5),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,FALSE),6)",
            number(15.555_556),
        ),
        (
            "=ROUND(ACCRINT(DATE(2008,4,5),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,TRUE),6)",
            number(7.222_222),
        ),
        (
            "=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,10,1),0.1,1000,2,0)",
            number(75.0),
        ),
        (
            "=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,10,1),0.1,1000,2,0,FALSE)",
            number(25.0),
        ),
        (
            "=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,10,1),0.1,,2)",
            number(75.0),
        ),
        (
            "=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,10,1),0.1,1000,2,1)",
            number(75.0),
        ),
        (
            "=ROUND(ACCRINT(\"1992-12-01\",\"1993-06-01\",\"1993-07-01\",0.055,100,2,0),6)",
            number(3.208_333),
        ),
        (
            "=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,10,1),0.1,Y1,2)",
            error(CellError::Num),
        ),
        (
            "=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,10,1),0.1,1000,3,0)",
            error(CellError::Num),
        ),
        (
            "=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2020,10,1),0.1,1000,2,5)",
            error(CellError::Num),
        ),
        (
            "=ROUND(ACCRINTM(39539,39614,0.1,1000,3),8)",
            number(20.547_945_21),
        ),
        (
            "=ROUND(ACCRINTM(39539,39614,0.1,,3),8)",
            number(20.547_945_21),
        ),
        ("=ACCRINTM(39539,39614,0.1)", number(20.555_555_555_555_557)),
        ("=ACCRINTM(39614,39539,0.1,1000,3)", error(CellError::Num)),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn securities_without_coupons() {
    let cases = [
        (
            "=ROUND(DISC(DATE(2018,7,1),DATE(2048,1,1),97.975,100,1),9)",
            number(0.000_686_384),
        ),
        (
            "=ROUND(INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2),10)",
            number(0.057_68),
        ),
        (
            "=ROUND(INTRATE(DATE(1995,10,5),DATE(2002,6,8),100000,200000,1),9)",
            number(0.149_815_422),
        ),
        (
            "=ROUND(PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2),8)",
            number(99.795_833_33),
        ),
        (
            "=ROUND(RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2),3)",
            number(1_014_584.654),
        ),
        (
            "=ROUND(YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2),9)",
            number(0.052_822_572),
        ),
        (
            "=ROUND(PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0),8)",
            number(99.984_498_88),
        ),
        (
            "=ROUND(PRICEMAT(DATE(1990,6,1),DATE(1995,12,31),DATE(1990,1,1),6%,5%,1),9)",
            number(103.824_693_325),
        ),
        (
            "=ROUND(YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0),14)",
            number(0.060_954_333_691_538),
        ),
        (
            "=DISC(DATE(2020,1,30),DATE(2020,1,31),99,100,0)",
            error(CellError::Num),
        ),
        (
            "=RECEIVED(DATE(2008,2,15),DATE(2028,5,15),1000000,0.0575,2)",
            error(CellError::Num),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn treasury_bills_last_up_to_a_year() {
    let cases = [
        (
            "=ROUND(TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914),9)",
            number(0.094_151_494),
        ),
        (
            "=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)",
            number(98.45),
        ),
        (
            "=ROUND(TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45),9)",
            number(0.091_416_963),
        ),
        (
            "=TBILLEQ(DATE(2023,1,1),DATE(2024,1,1),0.05)",
            number(0.052_707_099_771_976_74),
        ),
        (
            "=ROUND(TBILLEQ(DATE(1996,1,1),DATE(1996,12,31),5%),7)",
            number(0.052_707_1),
        ),
        (
            "=TBILLPRICE(DATE(2023,1,1),DATE(2024,1,2),0.05)",
            error(CellError::Num),
        ),
        (
            "=TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0)",
            error(CellError::Num),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn degressive_depreciation_ends_with_the_life_of_the_asset() {
    // The first is the example of Microsoft, and Excel gives the others.
    let cases = [
        ("=AMORDEGRC(2400,39679,39813,300,1,0.15,1)", number(776.0)),
        ("=AMORDEGRC(2400,39679,39813,300,0,0.15,1)", number(330.0)),
        ("=AMORDEGRC(2400,39679,39813,300,3,0.15,1)", number(303.0)),
        ("=AMORDEGRC(2400,39679,39813,300,4,0.15,1)", number(190.0)),
        ("=AMORDEGRC(2400,39679,39813,300,5,0.15,1)", number(158.0)),
        ("=AMORDEGRC(2400,39679,39813,300,6,0.15,1)", number(0.0)),
        ("=AMORDEGRC(2400,39679,39813,0,6,0.15,1)", number(158.0)),
        ("=AMORDEGRC(2400,39679,39813,0,7,0.15,1)", number(0.0)),
        ("=AMORDEGRC(2400,39679,39813,300,1,1/2.5,1)", number(937.0)),
        ("=AMORDEGRC(2400,39679,39813,300,1,1/3,1)", number(981.0)),
        ("=AMORDEGRC(2400,39679,39813,300,1,1/4,1)", number(776.0)),
        ("=AMORDEGRC(2400,39679,39813,300,1,1/4.2,1)", number(944.0)),
        ("=AMORDEGRC(2400,39679,39813,300,1,1/4.5,1)", number(893.0)),
        ("=AMORDEGRC(2400,39679,39813,300,1,1/6,1)", number(702.0)),
        (
            "=AMORDEGRC(2400,39679,39813,300,1,1,1)",
            error(CellError::Num),
        ),
        (
            "=AMORDEGRC(2400,39679,39813,300,1,0.5,1)",
            error(CellError::Num),
        ),
        (
            "=AMORDEGRC(2400,39679,39813,300,1,0.15,2)",
            error(CellError::Num),
        ),
        ("=AMORLINC(2400,39679,39813,300,1,0.15,1)", number(360.0)),
        (
            "=ROUND(AMORLINC(1000,DATE(2004,2,1),DATE(2004,12,31),10,0,0.1,1),6)",
            number(91.256_831),
        ),
        (
            "=ROUND(AMORLINC(1000,DATE(2004,2,1),DATE(2004,12,31),10,9,0.1,1),6)",
            number(98.743_169),
        ),
        (
            "=AMORLINC(1000,DATE(2004,2,1),DATE(2004,12,31),10,10,0.1,1)",
            number(0.0),
        ),
        (
            "=AMORLINC(2400,39679,39813,300,1,0.15,2)",
            error(CellError::Num),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn dated_payments() {
    // The first two are the examples of Microsoft, and Excel gives the others.
    let seeds = [
        ("A1", number(-10_000.0)),
        ("A2", number(2750.0)),
        ("A3", number(4250.0)),
        ("A4", number(3250.0)),
        ("A5", number(2750.0)),
        ("B1", number(39_448.0)),
        ("B2", number(39_508.0)),
        ("B3", number(39_751.0)),
        ("B4", number(39_859.0)),
        ("B5", number(39_904.0)),
    ];
    let cases = [
        ("=ROUND(XNPV(0.09,A1:A5,B1:B5),9)", number(2086.647_602_032)),
        ("=ROUND(XIRR(A1:A5,B1:B5,0.1),9)", number(0.373_362_534)),
        ("=ROUND(XIRR(A1:A5,B1:B5,20),9)", number(0.373_362_534)),
        ("=XNPV(0,{-100,110},{43831,44197})", error(CellError::Num)),
        ("=XNPV(0.09,{1,2},{100,99})", error(CellError::Num)),
        ("=XNPV(0.09,{1,\"a\"},{100,101})", error(CellError::Value)),
        ("=XNPV(0.1,{-100},{45000})", number(-100.0)),
        ("=XNPV(0.1,{-100,110},{45000,45000})", number(10.0)),
        (
            "=ROUND(XIRR({-1000,1},{43831,47484}),12)",
            number(-0.498_528_364_98),
        ),
        ("=XIRR({100,100},{43831,44197})", error(CellError::Num)),
        ("=XIRR({-100},{45000})", error(CellError::NA)),
        ("=XIRR({-100,110},{45000,45000})", error(CellError::Num)),
        (
            "=ROUND(XIRR({-100,0,121},{45000,45365,45730}),12)",
            number(0.1),
        ),
        ("=ROUND(XIRR({-100,1},{45000,45365}),12)", number(-0.99)),
        (
            "=ROUND(XIRR({0,-100,110},{45000,45365,45730}),12)",
            number(0.1),
        ),
        ("=XIRR(A1:A5,B1:B4)", error(CellError::Num)),
    ];
    check_formulas(&seeds, &cases);
}

#[test]
fn payments_come_from_any_range_or_array() {
    let seeds = [
        ("A1", number(-100.0)),
        ("A2", text("note")),
        ("A3", number(60.0)),
        ("A5", number(60.0)),
        ("B1", number(-100.0)),
        ("B2", number(-50.0)),
    ];
    let cases = [
        ("=IRR(INDIRECT(\"A1:A5\"))", number(0.130_662_386_291_807_5)),
        ("=IRR((A1,A3:A5))", number(0.130_662_386_291_807_5)),
        ("=IRR({-100,60,60})", number(0.130_662_386_291_807_5)),
        (
            "=NPV(0.1,OFFSET(A1,0,0,5,1))",
            number(-100.0 / 1.1 + 60.0 / 1.21 + 60.0 / 1.331),
        ),
        (
            "=NPV(0.1,{-100,60,60})",
            number(-100.0 / 1.1 + 60.0 / 1.21 + 60.0 / 1.331),
        ),
        ("=NPV(0,A1,1/0,A3)", number(-40.0)),
        ("=MIRR(A1:A5,0.1,0.1)", number(1.26_f64.sqrt() - 1.0)),
        ("=MIRR(B1:B2,0.1,0.1)", number(-1.0)),
        ("=MIRR({1,2},0.1,0.1)", error(CellError::Div0)),
    ];
    check_formulas(&seeds, &cases);
}

#[test]
fn an_argument_left_empty_is_zero() {
    let cases = [
        ("=ROUND(2.6,)", number(3.0)),
        ("=POWER(,2)", number(0.0)),
        ("=MOD(5,)", error(CellError::Div0)),
        ("=LOG(8,)", error(CellError::Num)),
        ("=CEILING.MATH(5.5,)", number(6.0)),
        ("=YEARFRAC(1,366,)", number(1.0)),
    ];
    check_formulas(&[], &cases);
}
