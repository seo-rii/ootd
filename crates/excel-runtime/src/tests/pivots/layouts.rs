//! What pivot tables show, made from the records of their caches.

use super::*;

fn by_region() -> Shape {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![REGION, PRODUCT];
    shape
}

#[test]
fn compact_rows_have_their_subtotals_above_their_items() {
    let mut shape = by_region();
    shape.location = ("A3:B11", 1, 1);
    let shown = "Row Labels|Sum of Units
North|21
Apple|16
Pear|5
South|35
Apple|7
Fig|17
Pear|11
Grand Total|56";
    assert_eq!(shape.shows(), shown);
}

#[test]
fn tabular_rows_have_a_column_for_each_field_and_their_subtotals_below() {
    let mut shape = by_region();
    let tabular = r#"compact="0" outline="0""#;
    shape.options = r#"compact="0" compactData="0""#;
    shape.fields = vec![(0, tabular), (1, tabular)];
    shape.location = ("A3:C11", 1, 2);
    let shown = "Region|Product|Sum of Units
North|Apple|16
|Pear|5
North Total||21
South|Apple|7
|Fig|17
|Pear|11
South Total||35
Grand Total||56";
    assert_eq!(shape.shows(), shown);
}

#[test]
fn fields_on_columns_have_their_names_above_their_items() {
    let mut shape = by_region();
    shape.rows = vec![PRODUCT];
    shape.columns = vec![REGION];
    shape.location = ("A3:D8", 2, 1);
    let shown = "Sum of Units|Column Labels||
Row Labels|North|South|Grand Total
Apple|16|7|23
Fig||17|17
Pear|5|11|16
Grand Total|21|35|56";
    assert_eq!(shape.shows(), shown);
}

#[test]
fn several_data_fields_have_a_column_each() {
    let mut shape = by_region();
    shape.rows = vec![PRODUCT];
    shape.columns = vec![VALUES];
    shape.data = vec![
        ("Units sold", UNITS, ""),
        ("Lines", UNITS, r#"subtotal="count""#),
        ("Highest", UNITS, r#"subtotal="max""#),
        ("Mean price", PRICE, r#"subtotal="average""#),
        ("Spread", UNITS, r#"subtotal="stdDev""#),
    ];
    shape.location = ("A3:F7", 1, 1);
    let shown = "Row Labels|Units sold|Lines|Highest|Mean price|Spread
Apple|23|3|13|2|5.033223
Fig|17|1|17|6|#DIV/0!
Pear|16|2|11|4|4.242641
Grand Total|56|6|17|3.333333|5.278889";
    assert_eq!(shape.shows(), shown);
}

#[test]
fn values_are_shown_as_parts_of_totals() {
    let mut shape = by_region();
    shape.rows = vec![PRODUCT];
    shape.columns = vec![VALUES];
    shape.data = vec![
        ("Part", UNITS, r#"showDataAs="percentOfTotal""#),
        ("So far", UNITS, r#"showDataAs="runTotal" baseField="1""#),
        (
            "To Apple",
            UNITS,
            r#"showDataAs="difference" baseField="1" baseItem="0""#,
        ),
    ];
    shape.location = ("A3:D7", 1, 1);
    let shown = "Row Labels|Part|So far|To Apple
Apple|0.410714|23|
Fig|0.303571|40|-6
Pear|0.285714|56|-7
Grand Total|1||";
    assert_eq!(shape.shows(), shown);
}

#[test]
fn hidden_items_and_pages_do_not_count() {
    let mut shape = by_region();
    shape.rows = vec![PRODUCT];
    shape.pages = vec![(0, Some(1))];
    shape.items = vec![(1, 0, r#"h="1""#)];
    shape.location = ("A3:B6", 1, 1);
    assert_eq!(
        shape.shows(),
        "Row Labels|Sum of Units\nFig|17\nPear|11\nGrand Total|28"
    );
    let (_, (_, _, pages)) = shape.made().expect("layout");
    let texts = pages.iter().map(|page| page.each_ref().map(text_of));
    assert_eq!(texts.collect::<Vec<_>>(), [["Region", "South"]]);
}

#[test]
fn items_are_sorted_by_values_and_only_the_best_are_shown() {
    let mut shape = by_region();
    shape.rows = vec![PRODUCT];
    shape.fields = vec![(1, r#"measureFilter="1""#)];
    shape.filters = r#"<filters count="1"><filter fld="1" type="count" evalOrder="-1" id="1" iMeasureFld="0"><autoFilter ref="A1"><filterColumn colId="0"><top10 val="2" filterVal="2"/></filterColumn></autoFilter></filter></filters>"#.to_string();
    shape.location = ("A3:B6", 1, 1);
    assert_eq!(
        shape.shows(),
        "Row Labels|Sum of Units\nApple|23\nFig|17\nGrand Total|40"
    );
}

#[test]
fn totals_blank_rows_and_captions_are_left_out_where_the_table_says_so() {
    let mut shape = by_region();
    shape.options = r#"rowGrandTotals="0" showHeaders="0""#;
    shape.fields = vec![(0, r#"insertBlankRow="1" subtotalTop="0""#)];
    shape.location = ("A3:B14", 1, 1);
    let shown = "|Sum of Units
North|
Apple|16
Pear|5
North Total|21
|
South|
Apple|7
Fig|17
Pear|11
South Total|35
|";
    assert_eq!(shape.shows(), shown);
}

#[test]
fn numbers_that_are_too_large_become_errors() {
    let mut shape = Shape::new("Region,Units\nNorth,1e308\nNorth,1.7e308\nSouth,2");
    shape.rows = vec![REGION];
    shape.data = vec![("Sum of Units", 1, "")];
    shape.location = ("A3:B6", 1, 1);
    let shown = "Row Labels|Sum of Units\nNorth|#NUM!\nSouth|2\nGrand Total|#NUM!";
    assert_eq!(shape.shows(), shown);
}

#[test]
fn blanks_are_items_too_and_do_not_count() {
    let mut shape = Shape::new("Region,Units\nNorth,1\n,2\nNorth,\nSouth,");
    shape.rows = vec![REGION];
    shape.columns = vec![VALUES];
    shape.data = vec![
        ("Sum of Units", 1, ""),
        ("Count of Units", 1, r#"subtotal="count""#),
    ];
    shape.location = ("A3:C7", 1, 1);
    // The builder sorts the blank item first. Excel has it last.
    let shown = "Row Labels|Sum of Units|Count of Units
(blank)|2|1
North|1|1
South|0|
Grand Total|3|2";
    assert_eq!(shape.shows(), shown);
}
