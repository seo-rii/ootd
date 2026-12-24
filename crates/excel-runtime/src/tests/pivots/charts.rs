//! Charts that show pivot tables: their series follow the tables.

use super::changes::{DATA, number, text, texts};
use super::refresh::{crossed, with_part};
use super::*;

const CHART: &str = "xl/charts/chart1.xml";

/// The chart of [`crossed`] as Excel writes it, with a colour for each region.
fn crossed_chart() -> String {
    let names = ["North", "South"];
    let series = names.iter().enumerate().map(|(place, name)| {
        let column = ["B", "C"][place];
        format!(
            r#"<c:ser><c:idx val="{place}"/><c:order val="{place}"/><c:tx><c:strRef><c:f>Sheet1!${column}$3:${column}$4</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{name}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:srgbClr val="{}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>Sheet1!$A$5:$A$8</c:f><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!${column}$5:${column}$8</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#,
            ["111111", "222222"][place]
        )
    });
    chart("", &group("barChart", &series.collect::<String>()))
}

/// A group of series with its axes.
fn group(kind: &str, series: &str) -> String {
    let direction = match kind {
        "barChart" => r#"<c:barDir val="col"/>"#,
        _ => "",
    };
    format!(
        r#"<c:{kind}>{direction}<c:grouping val="standard"/><c:varyColors val="0"/>{series}<c:axId val="1"/><c:axId val="2"/></c:{kind}>"#
    )
}

fn chart(formats: &str, groups: &str) -> String {
    format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:pivotSource><c:name>[Book.xlsx]Sheet1!Sales</c:name><c:fmtId val="4"/></c:pivotSource><c:chart>{formats}<c:plotArea><c:layout/>{groups}<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#
    )
}

/// The same workbook with a chart beside the pivot table.
fn with_chart(book: &Book, chart: &str) -> Book {
    let mut package = book.save();
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#;
    let to_chart = relationships("chart", "../charts/chart1.xml");
    let parts = [
        (CHART, chart),
        ("xl/drawings/drawing1.xml", drawing),
        ("xl/drawings/_rels/drawing1.xml.rels", to_chart.as_str()),
    ];
    for (name, content) in parts {
        let part = OpcPart {
            name: name.to_string(),
            content_type: None,
            compression: Default::default(),
            bytes: content.as_bytes().to_vec().into(),
        };
        package.add_part(part).expect("add a part");
    }
    let office = "application/vnd.openxmlformats-officedocument";
    let types = format!(
        r#"<Override PartName="/{CHART}" ContentType="{office}.drawingml.chart+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="{office}.drawing+xml"/></Types>"#
    );
    let to_drawing = format!(
        r#"<Relationship Id="rId9" Type="{OFFICE}/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#
    );
    let sheet = r#"<drawing r:id="rId9"/></worksheet>"#;
    let changes = [
        ("[Content_Types].xml", "</Types>", types.as_str()),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            "</Relationships>",
            to_drawing.as_str(),
        ),
        ("xl/worksheets/sheet1.xml", "</worksheet>", sheet),
    ];
    for (part, old, new) in changes {
        let xml = part_text(&package, part);
        assert!(xml.contains(old), "{part} has no {old}: {xml}");
        let xml = xml.replace(old, new).into_bytes();
        package.replace_part_bytes(part, xml).expect("replace part");
    }
    Book::open(package.to_bytes().expect("bytes"))
}

/// The texts between two others, in all places where they are.
fn between<'t>(text: &'t str, start: &str, end: &str) -> Vec<&'t str> {
    let parts = text.split(start).skip(1);
    parts
        .filter_map(|part| part.split_once(end))
        .map(|part| part.0)
        .collect()
}

/// The series of the chart in a saved workbook, one to a line: the name, the values, the
/// categories, and the colour.
fn series_of(book: &Book) -> String {
    let xml = part_text(&book.save(), CHART);
    let points = |xml: &str| {
        let points = between(xml, "<c:pt idx=\"", "</c:v>");
        let points = points.iter().map(|point| point.replace("\"><c:v>", "="));
        points.collect::<Vec<_>>().join(" ")
    };
    let lines = between(&xml, "<c:ser>", "</c:ser>")
        .into_iter()
        .map(|series| {
            let part = |name: &str| {
                let (start, end) = (format!("<c:{name}>"), format!("</c:{name}>"));
                let part = between(series, &start, &end).first().copied();
                let part = part.unwrap_or_default();
                let count = between(part, "<c:ptCount val=\"", "\"").join("+");
                format!(
                    "{} {count}: {}",
                    between(part, "<c:f>", "</c:f>").join("+"),
                    points(part)
                )
            };
            let colours = between(series, "srgbClr val=\"", "\"").join(" ");
            format!("{}|{}|{}|{colours}", part("tx"), part("cat"), part("val"))
        });
    lines.collect::<Vec<_>>().join("\n")
}

#[test]
fn series_follow_the_columns_of_a_refreshed_table() {
    let mut book = with_chart(&crossed().book(), &crossed_chart());
    book.refresh();
    let categories = "Sheet1!$A$5:$A$8 3: 0=Apple 1=Fig 2=Pear";
    // The totals are among the cells, but no points and no series are for them.
    assert_eq!(
        series_of(&book),
        format!(
            "Sheet1!$B$3:$B$4 1: 0=North|{categories}|Sheet1!$B$5:$B$8 3: 0=16 2=5|111111
Sheet1!$C$3:$C$4 1: 0=South|{categories}|Sheet1!$C$5:$C$8 3: 0=7 1=17 2=11|222222"
        )
    );
    // A new region between the others in the source, which comes last in the table.
    book.put("A2", "West");
    book.put("A3", "West");
    book.refresh();
    let table = "Sum of Units|Column Labels|||
Row Labels|North|South|West|Grand Total
Apple|13|7|3|23
Fig||17||17
Pear||11|5|16
Grand Total|13|35|8|56";
    assert_eq!(book.shown("A3:E8"), table);
    let expected = format!(
        "Sheet1!$B$3:$B$4 1: 0=North|{categories}|Sheet1!$B$5:$B$8 3: 0=13|111111
Sheet1!$C$3:$C$4 1: 0=South|{categories}|Sheet1!$C$5:$C$8 3: 0=7 1=17 2=11|222222
Sheet1!$D$3:$D$4 1: 0=West|{categories}|Sheet1!$D$5:$D$8 3: 0=3 2=5|"
    );
    assert_eq!(series_of(&book), expected);
    book.reopen();
    assert_eq!(series_of(&book), expected);

    // The colours stay with their regions.
    book.put("A5", "East");
    for row in ["A2", "A3", "A6"] {
        book.put(row, "South");
    }
    book.refresh();
    let expected = "Sheet1!$B$3:$B$4 1: 0=South|Sheet1!$A$5:$A$8 3: 0=Apple 1=Fig 2=Pear|Sheet1!$B$5:$B$8 3: 0=23 1=17 2=5|222222
Sheet1!$C$3:$C$4 1: 0=East|Sheet1!$A$5:$A$8 3: 0=Apple 1=Fig 2=Pear|Sheet1!$C$5:$C$8 3: 2=11|";
    assert_eq!(series_of(&book), expected);
}

#[test]
fn rows_of_several_fields_are_categories_with_levels() {
    let mut book = with_chart(&crossed().book(), &crossed_chart());
    let table = book.pivot();
    book.invoke(table, "AddFields", &[texts(&["Region", "Product"])]);
    book.invoke(table, "RowAxisLayout", &[number(1.0)]);
    let shown = "A3:C11
Region|Product|Sum of Units
North|Apple|16
|Pear|5
North Total||21
South|Apple|7
|Fig|17
|Pear|11
South Total||35
Grand Total||56";
    assert_eq!(book.table(), shown);
    let xml = part_text(&book.save(), CHART);
    let expected = r#"<c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$4:$B$11</c:f><c:multiLvlStrCache><c:ptCount val="5"/><c:lvl><c:pt idx="0"><c:v>Apple</c:v></c:pt><c:pt idx="1"><c:v>Pear</c:v></c:pt><c:pt idx="2"><c:v>Apple</c:v></c:pt><c:pt idx="3"><c:v>Fig</c:v></c:pt><c:pt idx="4"><c:v>Pear</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="2"><c:v>South</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>"#;
    let values = "<c:f>Sheet1!$C$4:$C$11</c:f>";
    let name = "<c:f>Sheet1!$C$3</c:f>";
    assert_contains(&xml, &[expected, values, name, "<c:v>Total</c:v>"], &[]);
    assert_eq!(xml.matches("<c:ser>").count(), 1);

    // Without row fields, there is one point for all.
    book.invoke(
        table,
        "AddFields",
        &[OmValue::Missing, texts(&["Region", "Product"])],
    );
    let lines = series_of(&book);
    assert_eq!(lines.lines().count(), 5, "{lines}");
    assert!(lines.contains(": 0=North - Apple|"), "{lines}");
    assert!(lines.contains(" 1: 0=Total|"), "{lines}");

    // Without values, there are no series, and they come back with the values.
    book.invoke(table, "ClearTable", &[]);
    assert_eq!(series_of(&book), "");
    book.invoke(table, "AddFields", &[text("Product")]);
    let units = book.field("PivotFields", "Units");
    book.set(units, "Orientation", number(DATA));
    assert_eq!(
        series_of(&book),
        "Sheet1!$B$3 1: 0=Total|Sheet1!$A$4:$A$7 3: 0=Apple 1=Fig 2=Pear|Sheet1!$B$4:$B$7 3: 0=23 1=17 2=16|"
    );
}

#[test]
fn a_changed_table_takes_its_chart_along() {
    let mut book = with_chart(&crossed().book(), &crossed_chart());
    let table = book.pivot();
    book.set(table, "Name", text("Fruit & more"));
    let xml = part_text(&book.save(), CHART);
    let name = "<c:name>[Book.xlsx]Sheet1!Fruit &amp; more</c:name>";
    assert_contains(&xml, &[name], &[]);
    book.rename("Sheet1", "Fruit");
    book.refresh();
    let xml = part_text(&book.save(), CHART);
    let name = "<c:name>[Book.xlsx]Fruit!Fruit &amp; more</c:name>";
    let values = "<c:f>Fruit!$B$5:$B$8</c:f>";
    assert_contains(&xml, &[name, values, "111111", "222222"], &["Sheet1"]);

    // Rows above the table move it, and the chart knows its cells after that.
    let sheet = book.sheet_named("Fruit");
    let rows = book.cells_of(sheet, "1:2");
    book.call(rows, "Insert").expect("Insert");
    let xml = part_text(&book.save(), CHART);
    assert_contains(&xml, &["<c:f>Fruit!$B$7:$B$10</c:f>"], &[]);
    let region = book.item("Region", "North");
    book.set(region, "Visible", OmValue::Bool(false));
    let mut book = book.reopened();
    let expected = "Fruit!$B$5:$B$6 1: 0=South|Fruit!$A$7:$A$10 3: 0=Apple 1=Fig 2=Pear|Fruit!$B$7:$B$10 3: 0=7 1=17 2=11|222222";
    assert_eq!(series_of(&book), expected);
    book.refresh();
    assert_eq!(series_of(&book), expected);

    // Without its table, it is a chart of cells.
    let sheet = book.sheet_named("Fruit");
    let cells = book.cells_of(sheet, "A5:C10");
    book.call(cells, "Clear").expect("Clear");
    let xml = part_text(&book.save(), CHART);
    assert_contains(&xml, &["<c:f>Fruit!$B$7:$B$10</c:f>"], &["pivotSource"]);
}

#[test]
fn a_refresh_keeps_what_was_done_to_the_chart_before() {
    let mut book = with_chart(&crossed().book(), &crossed_chart());
    let sheet = book.sheet_named("Sheet1");
    let charts = book.object(sheet, "ChartObjects", &[]);
    let frame = book.object(charts, "Item", &[number(1.0)]);
    let chart = book.object(frame, "Chart", &[]);
    book.set(chart, "HasTitle", OmValue::Bool(true));
    let title = book.object(chart, "ChartTitle", &[]);
    book.set(title, "Text", text("Fruit sold"));
    book.put("A2", "West");
    book.refresh();
    let xml = part_text(&book.save(), CHART);
    let expected = ["Fruit sold", "<c:v>West</c:v>", "111111", "222222"];
    assert_contains(&xml, &expected, &[]);
    // The objects show the new series too.
    let series = book.object(chart, "SeriesCollection", &[]);
    assert_eq!(book.text(series, "Count"), "3");
    let third = book.object(series, "Item", &[number(3.0)]);
    assert_eq!(book.text(third, "Name"), "=Sheet1!$D$3:$D$4");
    book.set(title, "Text", text("Fruit bought"));
    let xml = part_text(&book.save(), CHART);
    let expected = ["Fruit bought", "<c:v>West</c:v>", "$D$5:$D$8"];
    assert_contains(&xml, &expected, &["Fruit sold"]);
}

#[test]
fn looks_come_from_the_formats_of_the_table() {
    // The second product has a look of its own, and other values have another one.
    let look = |place: u32, colour: &str| {
        format!(
            r#"<c:pivotFmt><c:idx val="{place}"/><c:spPr><a:solidFill><a:srgbClr val="{colour}"/></a:solidFill></c:spPr><c:marker><c:symbol val="none"/></c:marker></c:pivotFmt>"#
        )
    };
    let looks = format!(
        "<c:pivotFmts>{}{}{}</c:pivotFmts>",
        look(0, "AAAAAA"),
        look(1, "BBBBBB"),
        look(2, "CCCCCC")
    );
    let format = |chart: u32, place: u32, references: &str| {
        format!(
            r#"<chartFormat chart="{chart}" format="{place}" series="1"><pivotArea type="data" outline="0" fieldPosition="0"><references count="2"><reference field="4294967294" count="1" selected="0"><x v="0"/></reference>{references}</references></pivotArea></chartFormat>"#
        )
    };
    let north = r#"<reference field="0" count="1" selected="0"><x v="0"/></reference>"#;
    let south = r#"<reference field="0" count="1" selected="0"><x v="1"/></reference>"#;
    let formats = format!(
        r#"</dataFields><chartFormats count="3">{}{}{}</chartFormats>"#,
        format(4, 0, ""),
        format(4, 1, south),
        // Another chart shows this one so.
        format(5, 2, north),
    );
    let book = crossed().book();
    let book = with_part(&book, TABLE, "</dataFields>", &formats);
    let chart = chart(&looks, &group("lineChart", ""));
    let mut book = with_chart(&book, &chart);
    book.refresh();
    let colours = |book: &Book| {
        let lines = series_of(book);
        let ends = lines
            .lines()
            .map(|line| line.rsplit_once('|').expect("a bar"));
        let ends = ends.map(|(_, colour)| colour.to_string());
        ends.collect::<Vec<_>>()
    };
    assert_eq!(colours(&book), ["AAAAAA", "BBBBBB"]);
    let xml = part_text(&book.save(), CHART);
    let series = between(&xml, "<c:ser>", "</c:ser>");
    let marker = r#"</c:spPr><c:marker><c:symbol val="none"/></c:marker><c:cat>"#;
    assert!(series.iter().all(|series| series.contains(marker)), "{xml}");
    let table = part_text(&book.save(), TABLE);
    assert_contains(&table, &[r#"<chartFormats count="3">"#], &[]);
}

#[test]
fn points_with_their_own_looks_follow_their_items() {
    let point = |place: u32, colour: &str| {
        format!(
            r#"<c:dPt><c:idx val="{place}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="{colour}"/></a:solidFill></c:spPr></c:dPt>"#
        )
    };
    let label = r#"<c:dLbls><c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls>"#;
    let own = crossed_chart();
    let first = r#"<c:invertIfNegative val="0"/><c:cat>"#;
    let with_points = |points: &str| {
        let new = format!(r#"<c:invertIfNegative val="0"/>{points}<c:cat>"#);
        own.replacen(first, &new, 1)
    };
    let points = |book: &Book| {
        let xml = part_text(&book.save(), CHART);
        let points = between(&xml, "<c:dPt>", "</c:dPt>").into_iter();
        let points = points.map(|point| {
            let part = |start| between(point, start, "\"")[0];
            format!("{} {}", part("idx val=\""), part("srgbClr val=\""))
        });
        points.collect::<Vec<_>>()
    };

    // Pear, the last one, has its own colour and no label.
    let one = with_points(&(point(2, "333333") + label));
    let mut book = with_chart(&crossed().book(), &one);
    let fig = book.item("Product", "Fig");
    book.set(fig, "Visible", OmValue::Bool(false));
    assert_eq!(points(&book), ["1 333333"]);
    let xml = part_text(&book.save(), CHART);
    let label = r#"<c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl>"#;
    assert_contains(&xml, &[label], &[]);
    let pear = book.item("Product", "Pear");
    book.set(fig, "Visible", OmValue::Bool(true));
    assert_eq!(points(&book), ["2 333333"]);
    book.set(pear, "Visible", OmValue::Bool(false));
    assert!(points(&book).is_empty());

    // Where all points have their own colours, the colours are for the places.
    let all = [point(0, "333333"), point(1, "444444"), point(2, "555555")];
    let mut book = with_chart(&crossed().book(), &with_points(&all.concat()));
    let fig = book.item("Product", "Fig");
    book.set(fig, "Visible", OmValue::Bool(false));
    assert_eq!(points(&book), ["0 333333", "1 444444"]);
}

#[test]
fn series_stay_in_their_groups() {
    let own = crossed_chart();
    let series = between(&own, "<c:ser>", "</c:ser>");
    let series = series
        .iter()
        .map(|series| format!("<c:ser>{series}</c:ser>"));
    let series = series.collect::<Vec<_>>();
    let line = series[1].replace(r#"<c:invertIfNegative val="0"/>"#, "");
    let groups = group("barChart", &series[0]) + &group("lineChart", &line);
    let mut book = with_chart(&crossed().book(), &chart("", &groups));
    book.put("A2", "West");
    book.refresh();
    let xml = part_text(&book.save(), CHART);
    let names = |kind: &str| {
        let (start, end) = (format!("<c:{kind}>"), format!("</c:{kind}>"));
        let group = between(&xml, &start, &end)[0].to_string();
        let names = between(&group, "<c:tx>", "</c:tx>").into_iter();
        let names = names.map(|name| between(name, "<c:v>", "</c:v>")[0].to_string());
        names.collect::<Vec<_>>()
    };
    assert_eq!(names("barChart"), ["North", "West"]);
    assert_eq!(names("lineChart"), ["South"]);
}

#[test]
fn charts_that_excel_does_not_make_for_pivot_tables_stay_as_they_are() {
    let groups = group("scatterChart", "").replace("grouping", "scatterStyle");
    let mut book = with_chart(&crossed().book(), &chart("", &groups));
    let before = part_text(&book.save(), CHART);
    book.refresh();
    assert_eq!(part_text(&book.save(), CHART), before);
}
