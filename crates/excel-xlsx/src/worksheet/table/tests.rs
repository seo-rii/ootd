//! Reading and writing table parts without a package around them.

use excel_model::{
    DateGroup, FilterCondition, FilterCriteria, FilterOperator, IconChoice, SortBy, SortCondition,
    Table, TableKind, TotalsCalculation,
};
use office_common::Rect;

use super::{parse_table, write_table};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";

fn parse(xml: &str, namespace: &str) -> Table {
    parse_table(xml.as_bytes(), namespace, "rId1", "xl/tables/table1.xml").expect("table")
}

fn write(xml: &str, table: &Table, namespace: &str) -> String {
    let written = write_table(xml.as_bytes(), table, namespace).expect("write");
    String::from_utf8(written).expect("UTF-8")
}

fn with_filter(content: &str) -> String {
    format!(
        r#"<table xmlns="{MAIN}" id="1" name="T" displayName="T" ref="A1:B9"><autoFilter ref="A1:B9">{content}</autoFilter><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>"#
    )
}

#[test]
fn a_change_leaves_the_rest_of_the_part_as_it_was() {
    for (namespace, prefix) in [(MAIN, ""), (MAIN, "x:"), (STRICT, ""), (STRICT, "x:")] {
        let declaration = if prefix.is_empty() {
            "xmlns"
        } else {
            "xmlns:x"
        };
        let xml = format!(
            r#"<?xml version="1.0"?><!-- kept --><{prefix}table {declaration}="{namespace}" xmlns:n="urn:new" id="3" name="Sales" displayName="Sales" ref="B2:D6" totalsRowCount="1" n:uid="u"><{prefix}autoFilter ref="B2:D5" n:uid="f"><{prefix}filterColumn colId="1"><{prefix}filters><{prefix}filter val="x"/></{prefix}filters></{prefix}filterColumn></{prefix}autoFilter><{prefix}tableColumns count="3"><{prefix}tableColumn id="1" n:uid="c1" name="Item" totalsRowLabel="Total" dataDxfId="4"/><{prefix}tableColumn id="4" name="Net" totalsRowFunction="sum"><{prefix}extLst><{prefix}ext uri="u"/></{prefix}extLst></{prefix}tableColumn><{prefix}tableColumn id="2" name="Gross"><{prefix}calculatedColumnFormula>Sales[[#This Row],[Net]]*2</{prefix}calculatedColumnFormula></{prefix}tableColumn></{prefix}tableColumns><{prefix}tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/><{prefix}extLst><{prefix}ext uri="v"/></{prefix}extLst></{prefix}table>"#
        );
        let table = parse(&xml, namespace);
        assert_eq!((table.id, table.name.as_str()), (3, "Sales"));
        assert_eq!(table.columns[1].totals.calculation, TotalsCalculation::Sum);
        assert_eq!(write(&xml, &table, namespace), xml);

        let mut renamed = table.clone();
        renamed.columns[1].name = "Net & tax".to_string();
        renamed.columns[1].totals.calculation = TotalsCalculation::Average;
        let expected = xml.replace(
            r#"name="Net" totalsRowFunction="sum""#,
            r#"name="Net &amp; tax" totalsRowFunction="average""#,
        );
        assert_eq!(write(&xml, &renamed, namespace), expected);

        let mut shorter = table.clone();
        shorter.range = Rect {
            row_last: 5,
            ..table.range
        };
        shorter.totals_row = false;
        shorter.auto_filter = None;
        let written = write(&xml, &shorter, namespace);
        assert!(written.contains(r#" ref="B2:D5""#), "{written}");
        assert!(!written.contains("totalsRowCount"), "{written}");
        assert!(!written.contains("autoFilter"), "{written}");
        let mut reread = parse(&written, namespace);
        reread.changed = shorter.changed;
        assert_eq!(reread, shorter);
    }
}

#[test]
fn every_kind_of_criteria_can_be_written_anew() {
    let condition = |operator, operand: &str| FilterCondition {
        operator,
        operand: operand.to_string(),
    };
    for (content, criteria) in [
        (
            r#"<filters blank="1"><filter val="a &amp; b"/><dateGroupItem year="2024" month="2" day="29" dateTimeGrouping="day"/></filters>"#,
            FilterCriteria::Values {
                blank: true,
                values: vec!["a & b".to_string()],
                dates: vec![DateGroup {
                    year: 2024,
                    month: Some(2),
                    day: Some(29),
                    hour: None,
                    minute: None,
                    second: None,
                }],
            },
        ),
        (
            r#"<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="5"/><customFilter operator="lessThan" val="9.5"/></customFilters>"#,
            FilterCriteria::Custom {
                first: condition(FilterOperator::GreaterOrEqual, "5"),
                second: Some((condition(FilterOperator::Less, "9.5"), true)),
            },
        ),
        (
            r#"<customFilters><customFilter operator="notEqual" val=" "/></customFilters>"#,
            FilterCriteria::Custom {
                first: condition(FilterOperator::NotEqual, " "),
                second: None,
            },
        ),
        (
            r#"<top10 top="0" percent="1" val="25" filterVal="3.5"/>"#,
            FilterCriteria::Top {
                largest: false,
                percent: true,
                count: 25.0,
                limit: Some(3.5),
            },
        ),
        (
            r#"<dynamicFilter type="aboveAverage" val="4.25"/>"#,
            FilterCriteria::Dynamic {
                kind: "aboveAverage".to_string(),
                low: Some(4.25),
                high: None,
            },
        ),
        (
            r#"<colorFilter dxfId="7" cellColor="0"/>"#,
            FilterCriteria::Color {
                format: Some(7),
                is_font: true,
            },
        ),
        (
            r#"<iconFilter iconSet="3Arrows" iconId="2"/>"#,
            FilterCriteria::Icon(IconChoice {
                set: Some(1),
                place: 2,
            }),
        ),
        (
            r#"<iconFilter iconSet="3Arrows"/>"#,
            FilterCriteria::Icon(IconChoice::NONE),
        ),
        (
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:iconFilter iconSet="5Boxes" iconId="4"/></mc:Choice><mc:Fallback><customFilters><customFilter val=""/></customFilters></mc:Fallback></mc:AlternateContent>"#,
            FilterCriteria::Icon(IconChoice {
                set: Some(20),
                place: 4,
            }),
        ),
    ] {
        let xml = with_filter(&format!(
            r#"<filterColumn colId="1">{content}</filterColumn>"#
        ));
        let mut table = parse(&xml, MAIN);
        let filter = table.auto_filter.as_mut().expect("filter");
        let column = filter.columns.get_mut(&1).expect("column");
        assert_eq!(column.criteria.as_ref(), Some(&criteria), "{content}");
        column.source = None;
        let written = write(&xml, &table, MAIN);
        let mut reread = parse(&written, MAIN);
        let column = reread
            .auto_filter
            .as_mut()
            .and_then(|filter| filter.columns.get_mut(&1))
            .expect("column");
        assert_eq!(column.criteria.as_ref(), Some(&criteria), "{written}");
        assert!(column.shows_button);
    }
}

#[test]
fn sort_orders_are_read_and_written() {
    let xml = with_filter("").replace(
        "<tableColumns",
        r#"<sortState caseSensitive="1" ref="A2:B9"><sortCondition descending="1" ref="B2:B9"/><sortCondition sortBy="cellColor" ref="A2:A9" dxfId="0"/></sortState><tableColumns"#,
    );
    let mut table = parse(&xml, MAIN);
    let sort = table.sort_state.as_mut().expect("sort state");
    assert!(sort.case_sensitive && !sort.sorts_columns);
    assert!(sort.conditions[0].descending);
    assert_eq!(sort.conditions[1].by, SortBy::CellColor(Some(0)));
    sort.conditions.push(SortCondition {
        range: sort.conditions[0].range,
        descending: false,
        by: SortBy::Value,
        custom_list: Some("low,high".to_string()),
    });
    // An icon of Excel 2010 stands next to what other readers take instead.
    sort.conditions.push(SortCondition {
        range: sort.conditions[0].range,
        descending: true,
        by: SortBy::Icon(IconChoice {
            set: Some(18),
            place: 2,
        }),
        custom_list: None,
    });
    let written = write(&xml, &table, MAIN);
    assert!(
        written.contains(
            r#" Requires="x14"><x14:sortCondition descending="1" sortBy="icon" ref="B2:B9" iconSet="3Stars" iconId="2"/></mc:Choice><mc:Fallback><sortCondition descending="1" sortBy="icon" ref="B2:B9"/></mc:Fallback>"#
        ),
        "{written}"
    );
    let mut reread = parse(&written, MAIN);
    reread.changed = table.changed;
    assert_eq!(reread, table);
}

#[test]
fn tables_that_are_filled_from_outside_say_so() {
    let query = with_filter("").replace(
        r#" ref="A1:B9">"#,
        r#" ref="A1:B9" tableType="queryTable">"#,
    );
    assert_eq!(parse(&query, MAIN).kind, TableKind::Query);
    let mapped = with_filter("").replace(
        r#"<tableColumn id="2" name="B"/>"#,
        r#"<tableColumn id="2" uniqueName="B" name="B"><xmlColumnPr mapId="1" xpath="/r/b" xmlDataType="string"/></tableColumn>"#,
    );
    let mapped = mapped.replacen(r#" ref="A1:B9">"#, r#" ref="A1:B9" tableType="xml">"#, 1);
    let mut table = parse(&mapped, MAIN);
    assert_eq!(table.kind, TableKind::Xml);
    table.columns[0].name = "First".to_string();
    let written = write(&mapped, &table, MAIN);
    assert!(written.contains(r#"xpath="/r/b""#), "{written}");
}
