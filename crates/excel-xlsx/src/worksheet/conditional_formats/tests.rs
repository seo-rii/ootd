use super::super::layout_changes::write_layout_changes;
use super::*;
use crate::xml_tree::parse_node_without;
use excel_model::CopyPath;

const OWN: &str = concat!(
    r#"<conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" dxfId="4" priority="3" stopIfTrue="1" operator="notBetween" q="1"><formula>B1</formula><formula>10</formula></cfRule>"#,
    r#"<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="num" val="$C$1"/><color theme="4" tint="-0.25"/></dataBar><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{A}</x14:id></ext></extLst></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting pivot="1" sqref="D1:D5 F1"><cfRule type="top10" dxfId="0" priority="2" percent="1" bottom="1" rank="5"/><cfRule type="new" priority="5" other="x"><formula>D1</formula><kept/></cfRule></conditionalFormatting>"#,
);
const EXTENSIONS: &str = concat!(
    r#"<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>"#,
    r#"<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{A}"><x14:dataBar minLength="0" maxLength="80" gradient="0" direction="rightToLeft"><x14:cfvo type="autoMin"/><x14:cfvo type="num"><xm:f>$C$1</xm:f></x14:cfvo><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>A1:A9</xm:sqref></x14:conditionalFormatting>"#,
    r#"<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="4" id="{B}"><xm:f>Other!A2&gt;1</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>A2:A3</xm:sqref></x14:conditionalFormatting>"#,
    r#"</x14:conditionalFormattings></ext>"#,
);

fn sheet(rules: &str, extensions: &str) -> String {
    let extensions = if extensions.is_empty() {
        String::new()
    } else {
        format!("<extLst>{extensions}</extLst>")
    };
    format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/>{rules}<pageMargins left="1"/>{extensions}</worksheet>"#
    )
}

fn read(xml: &str) -> WorksheetData {
    let root = parse_node_without(xml.as_bytes(), None, b"sheetData").expect("worksheet");
    let rules = read_conditional_formats(&root, xml.as_bytes(), "sheet1.xml").expect("rules");
    let mut worksheet = WorksheetData::default();
    worksheet.structural_owners.conditional_formats = rules;
    worksheet.structural_owners.number_conditional_formats();
    worksheet
}

fn write(xml: &str, worksheet: &WorksheetData) -> String {
    let xml = write_layout_changes(xml.as_bytes().to_vec(), worksheet).expect("write");
    String::from_utf8(xml).expect("UTF-8")
}

/// The rules without the elements that they were read from.
fn told(worksheet: &WorksheetData) -> Vec<ConditionalFormat> {
    let mut rules = worksheet.conditional_formats().to_vec();
    for rule in &mut rules {
        rule.source = None;
        rule.linked_source = None;
        rule.key = 0;
    }
    rules
}

fn rect(row_first: u32, col_first: u32, row_last: u32, col_last: u32) -> Rect {
    Rect {
        row_first,
        row_last,
        col_first,
        col_last,
    }
}

#[test]
fn rules_and_the_parts_of_a_data_bar_are_read_together() {
    let worksheet = read(&sheet(OWN, EXTENSIONS));
    let rules = worksheet.conditional_formats();
    assert_eq!(rules.len(), 5);
    assert_eq!(
        rules[0].kind,
        ConditionKind::CellValue(excel_model::RuleOperator::NotBetween)
    );
    assert_eq!(rules[0].formulas, ["B1", "10"]);
    assert_eq!(rules[0].format, RuleFormat::Stylesheet(4));
    assert!(rules[0].stops);
    let ConditionKind::DataBar(bar) = &rules[1].kind else {
        panic!("{:?}", rules[1].kind);
    };
    assert_eq!(bar.low.kind, ThresholdKind::AutomaticLow);
    assert_eq!(bar.high.value.as_deref(), Some("$C$1"));
    assert_eq!((bar.shortest, bar.longest), (0, 80));
    assert_eq!(bar.color.tint, -0.25);
    let extended = bar.extended.as_ref().expect("extended bar");
    assert_eq!(extended.direction, BarDirection::RightToLeft);
    assert_eq!(extended.negative_color, Some(StyleColor::rgb(0xFF0000)));
    assert!(!extended.gradient && extended.border.is_none());
    assert_eq!(rules[2].ranges, [rect(1, 4, 5, 4), rect(1, 6, 1, 6)]);
    assert!(rules[2].pivot);
    assert_eq!(
        rules[2].kind,
        ConditionKind::Top {
            rank: 5,
            percent: true,
            bottom: true,
        }
    );
    assert_eq!(rules[3].kind, ConditionKind::Unknown);
    assert!(rules[4].extension);
    assert_eq!(
        rules[4].format,
        RuleFormat::Inline(b"<font><b/></font>".to_vec())
    );
}

#[test]
fn a_change_leaves_what_it_does_not_mean_as_it_is() {
    let xml = sheet(OWN, EXTENSIONS);
    let mut worksheet = read(&xml);
    assert_eq!(write(&xml, &worksheet), xml);
    // The third rule becomes the first.
    assert!(worksheet.move_conditional_format(3, 1));
    let expected = xml
        .replace(r#"priority="1""#, r#"priority="_""#)
        .replace(r#"priority="2""#, r#"priority="1""#)
        .replace(r#"priority="_""#, r#"priority="2""#);
    // One declaration does for all blocks of the extension.
    let without_declarations =
        |xml: &str| xml.replace(&format!(" xmlns:xm=\"{XM_NAMESPACE}\""), "");
    assert_eq!(
        without_declarations(&write(&xml, &worksheet)),
        without_declarations(&expected)
    );
    // Every cell but the first ones keeps its rules, whose formulas start from the next cell.
    assert!(worksheet.clear_conditional_formats(&[rect(1, 1, 1, 9)]));
    let written = write(&xml, &worksheet);
    for part in [
        r#"<conditionalFormatting sqref="A2:A9"><cfRule type="cellIs" dxfId="4" priority="3" stopIfTrue="1" operator="notBetween" q="1"><formula>B2</formula>"#,
        r#"<conditionalFormatting pivot="1" sqref="D2:D5">"#,
        r#"<cfRule type="new" priority="5" other="x"><formula>D2</formula><kept/></cfRule>"#,
        r#"</x14:cfRule><xm:sqref>A2:A9</xm:sqref>"#,
        r#"<xm:f>Other!A2&gt;1</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>A2:A3</xm:sqref>"#,
    ] {
        assert!(written.contains(part), "no {part} in {written}");
    }
    assert_eq!(told(&read(&written)), told(&worksheet));
}

#[test]
fn copies_of_a_data_bar_have_names_of_their_own() {
    let xml = sheet(OWN, EXTENSIONS);
    let mut worksheet = read(&xml);
    let copied = worksheet.copied_conditional_formats(&CopyPath::between(
        rect(1, 1, 3, 1),
        rect(1, 9, 3, 9),
        false,
    ));
    // The copy of a bar measures its own cells.
    let bar = copied
        .into_iter()
        .filter(|rule| matches!(rule.kind, ConditionKind::DataBar(_)))
        .map(|mut rule| {
            if let ConditionKind::DataBar(bar) = &mut rule.kind {
                bar.shows_value = false;
            }
            rule
        })
        .collect();
    assert!(worksheet.put_conditional_formats(&[rect(1, 9, 3, 9)], bar));
    let written = write(&xml, &worksheet);
    let name = "{0E1C5D3A-7B42-4F60-9D18-000000000001}";
    assert!(written.contains(&format!("<x14:id>{name}</x14:id>")));
    assert!(written.contains(&format!(
        r#"<x14:cfRule type="dataBar" id="{name}"><x14:dataBar minLength="0" maxLength="80" showValue="0" gradient="0" direction="rightToLeft"><x14:cfvo type="autoMin"/>"#
    )));
    let read_back = read(&written);
    assert_eq!(read_back.conditional_formats().len(), 6);
    let link = |rule: &ConditionalFormat| rule.link.clone();
    let links = read_back.conditional_formats().iter().filter_map(link);
    assert_eq!(links.collect::<Vec<_>>(), ["{A}", name, "{B}"]);
}

#[test]
fn every_kind_of_rule_is_written_as_it_is_read() {
    let threshold = Threshold::new;
    let points = [
        (threshold(ThresholdKind::Lowest, None), 0xFF0000),
        (threshold(ThresholdKind::Percentile, Some("50")), 0xFFFF00),
        (threshold(ThresholdKind::Formula, Some("$A$1*2")), 0x00FF00),
    ];
    let points = points.map(|(threshold, color)| ColorPoint {
        threshold,
        color: StyleColor::rgb(color),
    });
    let bar = |extended| DataBar {
        low: threshold(ThresholdKind::Lowest, None),
        high: threshold(ThresholdKind::Percent, Some("90")),
        color: StyleColor::rgb(0x638EC6),
        shows_value: false,
        shortest: 5,
        longest: 95,
        extended,
    };
    let extended = ExtendedBar {
        gradient: true,
        border: Some(StyleColor::rgb(1)),
        direction: BarDirection::LeftToRight,
        negative_color: None,
        negative_border: Some(StyleColor::rgb(2)),
        axis: BarAxis::Middle,
        axis_color: Some(StyleColor::rgb(3)),
    };
    let icons = |set: u8, icons: Vec<IconChoice>| {
        let mut thresholds = (0..icon_count(set))
            .map(|place| threshold(ThresholdKind::Percent, Some(&(place * 20).to_string())))
            .collect::<Vec<_>>();
        thresholds[1].includes_equal = false;
        ConditionKind::IconSet(IconSet {
            set,
            thresholds,
            shows_value: false,
            reversed: true,
            icons,
        })
    };
    let mut kinds = vec![
        ConditionKind::ColorScale(points.to_vec()),
        ConditionKind::DataBar(Box::new(bar(None))),
        ConditionKind::DataBar(Box::new(bar(Some(extended)))),
        ConditionKind::Average {
            below: true,
            includes_equal: false,
            deviations: 2,
        },
        ConditionKind::Top {
            rank: 3,
            percent: false,
            bottom: false,
        },
    ];
    kinds.extend(SIMPLE.map(|(_, kind)| kind));
    kinds.extend(PERIODS.map(|(_, period)| ConditionKind::Period(period)));
    kinds.extend(TEXT_CONDITIONS.map(|(_, condition)| ConditionKind::Text {
        condition,
        text: "a \"b\" <c> & d".to_string(),
    }));
    kinds.extend((1..=17).map(|set| icons(set, Vec::new())));
    let mut worksheet = WorksheetData::default();
    for (row, kind) in (1..).zip(kinds) {
        let formulas = match &kind {
            ConditionKind::Text { .. } | ConditionKind::Period(_) => vec!["A1<\"&\"".to_string()],
            _ => Vec::new(),
        };
        let rule = ConditionalFormat::new(vec![rect(row, 1, row, 2)], kind, formulas);
        worksheet.add_conditional_format(rule);
    }
    let icon = |set, place| IconChoice { set, place };
    let chosen = vec![icon(None, 0), icon(Some(18), 2), icon(Some(1), 0)];
    for kind in [icons(20, Vec::new()), icons(1, chosen)] {
        let mut rule = ConditionalFormat::new(vec![rect(99, 1, 99, 1)], kind, Vec::new());
        rule.extension = true;
        worksheet.add_conditional_format(rule);
    }
    let xml = sheet("", "");
    let written = write(&xml, &worksheet);
    let read_back = read(&written);
    let without_links = |worksheet: &WorksheetData| {
        let mut rules = told(worksheet);
        for rule in &mut rules {
            rule.link = None;
        }
        rules
    };
    assert_eq!(without_links(&read_back), without_links(&worksheet));
    // Without rules nothing of them is left.
    let mut emptied = read_back;
    assert!(emptied.clear_conditional_formats(&[rect(1, 1, 200, 9)]));
    assert_eq!(write(&written, &emptied), xml);
}
