//! Charts of old workbooks, and sheets that consist of one.

use super::{assert_has, opened, part};
use crate::old_drawings::{
    ON_SHEET, drawn, object, on_sheet, opened_with, place, shape, with_drawing,
};
use crate::old_sample::{OldRecords, OldSample, long, short_text, text, words};
use excel_binary::{Converted, OldWorkbook};

/// The form of a picture frame, which charts stand in.
const FRAME: u16 = 201;

/// The versions that saved a chart, as its first record names them.
const EXCEL_2003: u16 = 0x0306;
const EXCEL_2010: u16 = 0x0506;

const TITLE: u16 = 1;
const VALUE_AXIS: u16 = 2;
const POINTS: u16 = 4;
/// All points of a series.
const WHOLE: u16 = 0xFFFF;

/// Adds a record that others belong to.
fn block(
    records: &mut OldRecords,
    kind: u16,
    data: &[&[u8]],
    inside: impl FnOnce(&mut OldRecords),
) {
    records.add(kind, data).add(0x1033, &[]);
    inside(records);
    records.add(0x1034, &[]);
}

/// The records of a chart that some version saved.
fn chart(version: u16, inside: impl FnOnce(&mut OldRecords), data: &OldRecords) -> OldRecords {
    let mut records = OldRecords::default();
    records.add(0x0809, &[&words(&[0x0600, 0x20, 0, 0, 0, 0, version, 0])]);
    let size = [0, 0, 360 << 16, 240 << 16].map(long).concat();
    block(&mut records, 0x1002, &[&size], inside);
    records.0.extend(&data.0);
    records.add(0x0A, &[]);
    records
}

/// Some cells of a column of the first sheet, or one of them.
fn cells(rows: [u16; 2], column: u16) -> Vec<u8> {
    if rows[0] == rows[1] {
        return [&[0x3A][..], &words(&[0, rows[0], column])].concat();
    }
    [&[0x3B][..], &words(&[0, rows[0], rows[1], column, column])].concat()
}

/// Where the name, the values, or the categories of a series come from.
fn source(records: &mut OldRecords, role: u8, tokens: &[u8]) {
    let size = u16::try_from(tokens.len()).unwrap();
    let kind = if size == 0 { 1 } else { 2 };
    records.add(0x1051, &[&[role, kind], &words(&[0, 0, size]), tokens]);
}

fn series_text(records: &mut OldRecords, content: &str) {
    records.add(0x100D, &[&[0; 2], &short_text(content)]);
}

fn line(records: &mut OldRecords, color: u32, style: u16, weight: u16, flags: u16) {
    records.add(0x1007, &[&long(color), &words(&[style, weight, flags, 8])]);
}

fn area(records: &mut OldRecords, color: u32, pattern: u16, flags: u16) {
    let colors = [long(color), long(0x00FF_FFFF)].concat();
    records.add(0x100A, &[&colors, &words(&[pattern, flags, 8, 9])]);
}

/// A series with a value for each of the two articles.
fn series(records: &mut OldRecords, number: u16, inside: impl FnOnce(&mut OldRecords)) {
    block(records, 0x1003, &[&words(&[3, 1, 2, 2, 1, 0])], |records| {
        source(records, 0, &cells([0, 0], number + 1));
        series_text(records, "Price");
        source(records, 1, &cells([1, 2], number + 1));
        source(records, 2, &cells([1, 2], 0));
        inside(records);
    });
}

/// How a series looks, or one of its points.
fn look(records: &mut OldRecords, point: u16, number: u16, inside: impl FnOnce(&mut OldRecords)) {
    let data = words(&[point, 0, number, 0]);
    block(records, 0x1006, &[&data], inside);
}

/// A text that belongs to something, with the flags that say what it shows.
fn label(
    records: &mut OldRecords,
    link: [u16; 3],
    flags: u16,
    inside: impl FnOnce(&mut OldRecords),
) {
    let color = long(0x0000_00FF);
    let start = [&[2, 2, 1, 0][..], &color, &[0; 16]].concat();
    let data = [&start[..], &words(&[flags, 10, 0, 0])].concat();
    block(records, 0x1025, &[&data], |records| {
        records.add(0x104F, &[&words(&[2, 2]), &[0; 16]]);
        inside(records);
        records.add(0x1027, &[&words(&link)]);
    });
}

fn axis(records: &mut OldRecords, kind: u16, inside: impl FnOnce(&mut OldRecords)) {
    block(records, 0x101D, &[&words(&[kind]), &[0; 16]], inside);
}

/// The marks and the labels of an axis. All labels are upright.
fn tick(records: &mut OldRecords, marks: [u8; 2], labels: u8) {
    let start = [&marks[..], &[labels, 1], &long(0x0033_2211), &[0; 16]].concat();
    records.add(0x101E, &[&start, &words(&[0, 8, 90])]);
}

/// The end of a value axis, with a bit for each value that Excel chooses.
fn range(records: &mut OldRecords, values: [f64; 5], flags: u16) {
    let values = values.map(f64::to_le_bytes).concat();
    records.add(0x101F, &[&values, &words(&[flags])]);
}

fn axes(records: &mut OldRecords, number: u16, inside: impl FnOnce(&mut OldRecords)) {
    block(records, 0x1041, &[&words(&[number]), &[0; 16]], inside);
}

/// Series that are drawn in one way.
fn group(records: &mut OldRecords, number: u16, inside: impl FnOnce(&mut OldRecords)) {
    let data = [&[0; 16][..], &words(&[0, number])].concat();
    block(records, 0x1014, &[&data], inside);
}

/// What the chart keeps of the cells.
fn kept(columns: &[(u16, [f64; 2])]) -> OldRecords {
    let mut records = OldRecords::default();
    records.add(0x1065, &[&words(&[2])]);
    for (series, _) in columns {
        for (point, name) in ["Pen", "Ink"].into_iter().enumerate() {
            let point = u16::try_from(point).unwrap();
            records.add(0x0204, &[&words(&[point, *series, 0]), &text(name)]);
        }
    }
    records.add(0x1065, &[&words(&[1])]);
    for (series, values) in columns {
        for (point, value) in values.iter().enumerate() {
            let point = u16::try_from(point).unwrap();
            records.add(
                0x0203,
                &[&words(&[point, *series, 0]), &value.to_le_bytes()],
            );
        }
    }
    records
}

/// Columns with the prices, and a line on axes of its own with the prices and the taxes.
fn columns_and_line() -> OldRecords {
    let inside = |records: &mut OldRecords| {
        records.add(
            0x0031,
            &[&words(&[240, 2, 8, 400, 0]), &[0; 4], &short_text("Serif")],
        );
        series(records, 0, |records| {
            look(records, WHOLE, 0, |_| {});
            look(records, 1, 0, |records| {
                line(records, 0, 0, 0xFFFF, 1);
                area(records, 0x0000_FF00, 2, 0);
            });
            records.add(0x1045, &[&words(&[0])]);
        });
        series(records, 1, |records| {
            look(records, WHOLE, 1, |records| {
                line(records, 0x00FF_0000, 1, 1, 0);
                let marker = [long(0x0000_00FF), long(0x00FF_FFFF)].concat();
                records.add(0x1009, &[&marker, &words(&[8, 0, 8, 9]), &long(140)]);
            });
            records.add(0x1045, &[&words(&[1])]);
        });
        // What belongs to the first series: a trend, and bars that show 5 percent.
        block(records, 0x1003, &[&words(&[1, 1, 2, 2, 1, 0])], |records| {
            source(records, 0, &[]);
            series_text(records, "Trend");
            records.add(0x104A, &[&words(&[1])]);
            let values = [f64::NAN, 2.0, 0.0].map(f64::to_le_bytes);
            records.add(
                0x104B,
                &[&[0, 1], &values[0], &[1, 0], &values[1], &values[2]],
            );
        });
        block(records, 0x1003, &[&words(&[1, 1, 2, 2, 1, 0])], |records| {
            records.add(0x104A, &[&words(&[1])]);
            let share = 5.0_f64.to_le_bytes();
            records.add(0x105B, &[&[3, 1, 1, 1], &share, &words(&[1])]);
        });
        records.add(0x1044, &[&words(&[2, 1])]);
        records.add(0x1024, &[&words(&[2])]);
        block(records, 0x1025, &[&[0; 32]], |records| {
            records.add(0x1026, &[&words(&[6])]);
        });
        axes(records, 0, |records| {
            axis(records, 0, |records| {
                records.add(0x1020, &[&words(&[1, 1, 1, 1])]);
                tick(records, [2, 0], 3);
                records.add(0x1021, &[&words(&[0])]);
                line(records, 0x0033_2211, 0, 0, 0);
            });
            axis(records, 1, |records| {
                range(records, [0.0, 8.0, 2.0, 0.0, 0.0], 0x19);
                records.add(0x104E, &[&words(&[164])]);
                tick(records, [3, 1], 3);
                records.add(0x1021, &[&words(&[1])]);
                line(records, 0x00C0_C0C0, 2, 0xFFFF, 0);
            });
            label(records, [VALUE_AXIS, 0, 0], 0x11, |records| {
                source(records, 0, &cells([0, 0], 1));
                series_text(records, "Price");
            });
            records.add(0x1035, &[]);
            block(records, 0x1032, &[&words(&[0, 0])], |records| {
                line(records, 0, 5, 0, 0);
                area(records, 0x00CC_FFFF, 1, 0);
            });
            group(records, 0, |records| {
                records.add(0x1017, &[&words(&[0xFFF6, 50, 0])]);
                let place = [2_800, 1_000, 900, 400].map(long).concat();
                let legend = [&place[..], &[7, 1], &words(&[0x10])].concat();
                block(records, 0x1015, &[&legend], |_| {});
            });
        });
        axes(records, 1, |records| {
            axis(records, 0, |records| {
                records.add(0x1020, &[&words(&[1, 1, 1, 1])]);
                records.add(0x1021, &[&words(&[0])]);
                line(records, 0, 5, 0xFFFF, 0);
            });
            axis(records, 1, |records| {
                // The other axis crosses it at its end.
                range(records, [0.0; 5], 0x9F);
            });
            group(records, 1, |records| {
                records.add(0x1018, &[&words(&[0])]);
            });
        });
        label(records, [TITLE, 0, 0], 0, |records| {
            records.add(0x1026, &[&words(&[5])]);
            records.add(0x1050, &[&words(&[2, 0, 5, 4, 6])]);
            source(records, 0, &[]);
            series_text(records, "All <prices>\nin a chart");
        });
        label(records, [POINTS, 0, WHOLE], 4, |_| {});
        label(records, [POINTS, 0, 1], 0x40, |_| {});
    };
    let kept = kept(&[(0, [1.5, 4.0]), (1, [1.65, 4.4])]);
    chart(EXCEL_2003, inside, &kept)
}

fn framed(chart: &OldRecords) -> Vec<(Vec<u8>, OldRecords)> {
    let corners = place([1, 0], [1, 0], [5, 0], [11, 0]);
    let mut about = object(0x05, 1, &[]);
    about.0.extend(&chart.0);
    vec![(shape(FRAME, 1025, ON_SHEET, &[corners]), about)]
}

fn chart_of(converted: &Converted) -> String {
    assert_eq!(converted.left_out, Vec::<String>::new());
    part(converted, "xl/charts/chart1.xml")
}

/// The part of a text from one mark to the next other one.
#[track_caller]
fn between<'a>(xml: &'a str, start: &str, end: &str) -> &'a str {
    let begin = xml
        .find(start)
        .unwrap_or_else(|| panic!("{start} is not in {xml}"));
    let rest = &xml[begin..];
    &rest[..rest.find(end).unwrap()]
}

#[test]
fn charts_have_their_series_with_values_looks_and_labels() {
    let converted = opened_with(&framed(&columns_and_line()));
    let xml = chart_of(&converted);
    let first = between(&xml, "<c:ser>", "</c:ser>");
    for piece in [
        "<c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/>\
         <c:pt idx=\"0\"><c:v>Price</c:v>",
        // The first color for areas, and the pattern of one point.
        r#"<c:spPr><a:solidFill><a:srgbClr val="9999FF"/></a:solidFill><a:ln w="12700">"#,
        "<c:dPt><c:idx val=\"1\"/><c:spPr><a:pattFill prst=\"pct50\"><a:fgClr>\
         <a:srgbClr val=\"00FF00\"/></a:fgClr>",
        // All points but one have a label.
        r#"<c:dLbls><c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl><c:txPr>"#,
        r#"<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>"#,
        r#"<c:trendline><c:name>Trend</c:name>"#,
        "<c:trendlineType val=\"linear\"/><c:forward val=\"2\"/><c:dispRSqr val=\"0\"/>\
         <c:dispEq val=\"1\"/>",
        "<c:errBars><c:errBarType val=\"plus\"/><c:errValType val=\"percentage\"/>\
         <c:noEndCap val=\"0\"/><c:val val=\"5\"/>",
        "<c:cat><c:strRef><c:f>Data!$A$2:$A$3</c:f><c:strCache><c:ptCount val=\"2\"/>\
         <c:pt idx=\"0\"><c:v>Pen</c:v></c:pt><c:pt idx=\"1\"><c:v>Ink</c:v></c:pt>",
        "<c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f><c:numCache>\
         <c:formatCode>General</c:formatCode><c:ptCount val=\"2\"/>\
         <c:pt idx=\"0\"><c:v>1.5</c:v></c:pt><c:pt idx=\"1\"><c:v>4</c:v></c:pt>",
    ] {
        assert_has(first, piece);
    }
    let end = r#"<c:gapWidth val="50"/><c:overlap val="10"/><c:axId val="101"/>"#;
    assert_has(&xml, end);

    let second = between(&xml, "<c:lineChart>", "</c:lineChart>");
    for piece in [
        r#"<c:idx val="1"/><c:order val="1"/>"#,
        "<a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill>\
         <a:prstDash val=\"lgDash\"/>",
        r#"<c:marker><c:symbol val="circle"/><c:size val="7"/>"#,
        r#"<c:marker val="1"/><c:axId val="201"/><c:axId val="202"/>"#,
    ] {
        assert_has(second, piece);
    }
}

#[test]
fn charts_have_their_axes_texts_and_legend() {
    let converted = opened_with(&framed(&columns_and_line()));
    let xml = chart_of(&converted);
    let title = between(&xml, "<c:title>", "</c:title>");
    // Other letters begin within the first line, and the second one is a paragraph.
    assert_has(
        title,
        "<a:t>All </a:t></a:r><a:r><a:rPr sz=\"1200\" b=\"0\" i=\"1\"",
    );
    assert_has(title, "<a:t>&lt;prices&gt;</a:t></a:r></a:p><a:p>");
    assert_has(title, r#"<a:latin typeface="Serif"/>"#);

    let axes = xml
        .split("<c:axId ")
        .filter(|axis| axis.contains("<c:crossAx "));
    let [categories, values, other_categories, other_values] =
        axes.collect::<Vec<_>>().try_into().unwrap();
    // The letters go from the bottom to the top.
    assert_has(categories, r#"<c:delete val="0"/><c:axPos val="b"/>"#);
    assert_has(
        categories,
        r#"<c:txPr><a:bodyPr rot="-5400000" vert="horz"/>"#,
    );
    for piece in [
        r#"<c:scaling><c:orientation val="minMax"/><c:max val="8"/></c:scaling>"#,
        r#"<c:majorGridlines><c:spPr><a:ln w="3175">"#,
        r#"<a:prstDash val="sysDash"/>"#,
        "<c:title><c:tx><c:strRef><c:f>Data!$B$1</c:f>",
        r#"<c:numFmt formatCode="0.00\ &quot;EUR&quot;" sourceLinked="0"/>"#,
        r#"<c:majorTickMark val="cross"/><c:minorTickMark val="in"/>"#,
        r#"<c:crossBetween val="between"/><c:majorUnit val="2"/>"#,
    ] {
        assert_has(values, piece);
    }
    // One without a line and without labels is not to be seen, and it crosses the other one at
    // the end.
    assert_has(other_categories, r#"<c:delete val="1"/>"#);
    assert_has(other_categories, r#"<c:crosses val="max"/>"#);
    assert_has(other_values, r#"<c:delete val="0"/><c:axPos val="r"/>"#);

    let legend = between(&xml, "<c:legend>", "</c:legend>");
    let place = "<c:legendPos val=\"r\"/><c:layout><c:manualLayout><c:xMode val=\"edge\"/>\
                 <c:yMode val=\"edge\"/><c:x val=\"0.7\"/><c:y val=\"0.25\"/></c:manualLayout>";
    assert_has(legend, place);
    // Where nothing is said the letters are those that the chart uses.
    assert_has(legend, r#"<a:defRPr sz="1200" b="0" i="1""#);
    let end = r#"</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="zero"/>"#;
    assert_has(&xml, end);

    let drawing = part(&converted, "xl/drawings/drawing2.xml");
    let frame = "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>\
                 <xdr:cNvPr id=\"2049\" name=\"Chart 1\"/>";
    assert_has(&drawing, frame);
    assert_has(&drawing, r#"<c:chart xmlns:c="#);
}

/// The start of a record that only later versions know.
fn later(records: &mut OldRecords, kind: u16, data: &[&[u8]]) {
    let start = [&words(&[kind, 0])[..], &[0; 8]].concat();
    records.add(kind, &[&start, &data.concat()]);
}

/// How something looks, in the words of the new format.
fn shape_stream(records: &mut OldRecords, context: u16, inside: &str) {
    let xml = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n\
         <c:spPr xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" \
         xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">{inside}</c:spPr>"
    );
    let size = long(u32::try_from(xml.len()).unwrap());
    let start = [&words(&[context, 0])[..], &[0; 4], &size].concat();
    later(records, 0x08A4, &[&start, xml.as_bytes()]);
}

/// What only later versions can say about an element.
fn setting(records: &mut OldRecords, element: u16, token: &[u8]) {
    let size = u32::try_from(token.len() + 4).unwrap();
    later(
        records,
        0x089E,
        &[&long(size), &words(&[0, element]), token, &[0; 4]],
    );
}

/// A line of Excel 2010 with a shape in the chart.
fn later_line() -> OldRecords {
    let inside = |records: &mut OldRecords| {
        series(records, 0, |records| {
            look(records, WHOLE, 0, |records| {
                // Older versions see this, and later ones the next record.
                line(records, 0x0000_00FF, 0, 0, 0);
                area(records, 0, 1, 0);
                records.add(0x1009, &[&[0; 8], &words(&[2, 1, 8, 9]), &long(100)]);
                shape_stream(
                    records,
                    0,
                    "<a:ln w=\"28575\"><a:prstDash val=\"dash\"/></a:ln>",
                );
                shape_stream(records, 1, "");
                setting(
                    records,
                    0x13,
                    &[&[6, 0][..], &words(&[0x22, 0x28])].concat(),
                );
            });
            records.add(0x1045, &[&words(&[0])]);
        });
        // The sheet has a scale of its own.
        records.add(0x1044, &[&words(&[6, 2])]);
        axes(records, 0, |records| {
            for kind in 0..2 {
                axis(records, kind, |_| {});
            }
            group(records, 0, |records| {
                records.add(0x1018, &[&words(&[0])]);
            });
        });
        // The plot area without the labels of the axes, from one corner to the other one.
        let corners = [0.1, 0.2, 0.9, 0.7].map(f64::to_le_bytes).concat();
        let data = [
            &[0; 4][..],
            &words(&[1]),
            &[0; 8],
            &words(&[2; 4]),
            &corners,
        ]
        .concat();
        later(records, 0x08A7, &[&data]);
        label(records, [TITLE, 0, 0], 0, |records| {
            source(records, 0, &[]);
            series_text(records, "A & B");
            let xml = "<c:rich xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" \
                       xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">\
                       <a:bodyPr/><a:p><a:r><a:rPr sz=\"1800\"/><a:t>a</a:t></a:r><a:r>\
                       <a:rPr sz=\"900\"/><a:t>aaaa</a:t></a:r></a:p></c:rich>";
            let size = u32::try_from(xml.len()).unwrap();
            later(records, 0x08A6, &[&[0; 4], &long(size), xml.as_bytes()]);
        });
    };
    let mut around = OldRecords::default();
    setting(
        &mut around,
        2,
        &[&[4, 0][..], &words(&[3]), &long(18)].concat(),
    );
    let corners = place([1_000, 0], [400, 0], [2_000, 0], [800, 0]);
    let arrow = shape(13, 1025, ON_SHEET, &[corners]);
    around.0.extend(drawn(&[(arrow, object(0x02, 1, &[]))]).0);
    around.0.extend(kept(&[(0, [1.5, 4.0])]).0);
    chart(EXCEL_2010, inside, &around)
}

/// A workbook whose second sheet is a chart.
fn with_chart_sheet() -> OldSample {
    let mut sample = OldSample::default();
    let mut sheet = later_line();
    let end = sheet.0.split_off(sheet.0.len() - 4);
    sheet.add(0x14, &[&text("&CA chart")]);
    sheet.add(0x023E, &[&words(&[0x0200, 0, 0, 0, 0])]);
    sheet.add(0xA0, &[&words(&[3, 4])]);
    sheet.0.extend(end);
    sample.sheets[1] = sheet;
    sample
}

#[test]
fn chart_sheets_look_as_later_versions_say() {
    let converted = opened(&with_chart_sheet().file());
    let xml = chart_of(&converted);
    for piece in [
        r#"<c:roundedCorners val="0"/><c:style val="18"/>"#,
        "<a:rPr sz=\"1800\"></a:rPr><a:t>A</a:t></a:r><a:r><a:rPr sz=\"900\"></a:rPr>\
         <a:t> &amp; B</a:t>",
        "<c:manualLayout><c:layoutTarget val=\"inner\"/>",
        r#"<a:ln w="28575"><a:prstDash val="dash">"#,
        r#"<c:marker><c:symbol val="star"/></c:marker>"#,
        r#"<c:dispBlanksAs val="span"/>"#,
        r#"<c:userShapes r:id="rId1"/>"#,
    ] {
        assert_has(&xml, piece);
    }
    // The axes have nothing of their own, and the style of the chart says how they look.
    assert!(
        !between(&xml, "<c:catAx>", "</c:catAx>").contains("<c:spPr>"),
        "{xml}"
    );
    let sheet = part(&converted, "xl/chartsheets/sheet2.xml");
    for piece in [
        r#"<sheetView tabSelected="1" zoomScale="75" workbookViewId="0"/>"#,
        "<oddHeader>&amp;CA chart</oddHeader>",
        r#"<drawing r:id="rId1"/>"#,
    ] {
        assert_has(&sheet, piece);
    }
    let names = converted
        .package
        .parts()
        .iter()
        .map(|part| part.name.as_str());
    let drawings = names.filter(|name| name.starts_with("xl/drawings/drawing"));
    let drawings = drawings
        .map(|name| part(&converted, name))
        .collect::<String>();
    assert_has(&drawings, "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/>");
    let place = "<cdr:relSizeAnchor><cdr:from><cdr:x>0.25</cdr:x><cdr:y>0.1</cdr:y></cdr:from>\
                 <cdr:to><cdr:x>0.5</cdr:x><cdr:y>0.2</cdr:y></cdr:to>";
    assert_has(&drawings, place);
}

/// The oldest versions ignore what is written for later ones, and so does the translation when
/// one of them saved the chart last.
#[test]
fn what_later_versions_said_counts_only_while_it_is_theirs() {
    let mut chart = later_line();
    chart.0[17] = 3;
    let converted = opened_with(&framed(&chart));
    let xml = chart_of(&converted);
    assert!(!xml.contains("<c:style "), "{xml}");
    assert_has(
        &xml,
        r#"<a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="solid"/>"#,
    );
    assert_has(&xml, r#"<c:marker><c:symbol val="diamond"/>"#);
    assert_has(&xml, "<a:t>A &amp; B</a:t>");
}

/// A drawing goes on behind a chart where a shape is too large for one record.
#[test]
fn a_chart_of_a_pivot_table_keeps_its_data_and_loses_its_table() {
    let mut chart = columns_and_line();
    let link = [&words(&[0x0858, 0, 0])[..], &short_text("Sales")].concat();
    let mut records = OldRecords::default();
    records.add(0x0858, &[&link]);
    // After the record that begins the chart.
    chart.0.splice(20..20, records.0);
    let converted = opened_with(&framed(&chart));
    let what = "which pivot tables charts belong to";
    assert_eq!(converted.left_out, [what]);
    let plain = opened_with(&framed(&columns_and_line()));
    let chart = part(&converted, "xl/charts/chart1.xml");
    assert_eq!(chart, chart_of(&plain));
}

#[test]
fn shapes_behind_a_chart_are_not_lost() {
    let mut shapes = framed(&columns_and_line());
    let corners = place([6, 0], [1, 0], [7, 0], [3, 0]);
    shapes.push((shape(3, 1026, ON_SHEET, &[corners]), object(0x03, 2, &[])));
    let mut sheet = drawn(&shapes);
    let last = u16::try_from(shapes[1].0.len()).unwrap();
    let head = [&words(&[0xEC, last])[..], &shapes[1].0].concat();
    let at = sheet
        .0
        .windows(head.len())
        .position(|bytes| bytes == head)
        .unwrap();
    sheet.0[at..at + 2].copy_from_slice(&words(&[0x3C]));
    let mut sample = OldSample::default();
    sample.sheets[1] = on_sheet(&sheet);
    let converted = opened(&sample.file());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let drawing = part(&converted, "xl/drawings/drawing2.xml");
    assert_has(&drawing, "<xdr:graphicFrame ");
    assert_has(&drawing, r#"<a:prstGeom prst="ellipse">"#);
}

#[test]
fn no_cut_or_changed_byte_of_a_chart_makes_the_conversion_panic() {
    let samples = [
        with_drawing(OldSample::default(), &framed(&columns_and_line())),
        with_chart_sheet(),
    ];
    for sample in samples {
        let sheet = &sample.sheets[1].0;
        let convert = |sheet: Vec<u8>| {
            let mut changed = OldSample::default();
            changed.sheets[1] = OldRecords(sheet);
            if let Ok(Some(workbook)) = OldWorkbook::read(&changed.file()) {
                let _ = workbook.convert();
            }
        };
        for position in 0..sheet.len() {
            if position % 7 == 0 {
                convert(sheet[..position].to_vec());
            }
            let mut changed = sheet.clone();
            changed[position] = if position % 2 == 0 { 0x7F } else { 0xFF };
            convert(changed);
        }
    }
}
