//! What a chart part keeps when a property of the chart changes.

use super::*;

const CHART: &str = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>TITLE<c:autoTitleDeleted val="0"/><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f></c:numRef></c:val></c:ser><c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:title><c:overlay val="0"/></c:title><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart></c:chartSpace>"#;

fn open(title: &str) -> (ExcelRuntime, WorkbookHandle, ObjectHandle) {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_with_embedded_chart_bytes())
        .expect("chart package");
    package
        .replace_part_bytes(
            "xl/charts/chart1.xml",
            CHART.replace("TITLE", title).into_bytes(),
        )
        .expect("replace chart");
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: package.to_bytes().expect("bytes"),
            format_hint: None,
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("open workbook");
    let sheets = expect_object_handle(
        runtime
            .dispatch_get(workbook.0, "Worksheets", &[])
            .expect("Worksheets"),
    );
    let sheet = expect_object_handle(
        runtime
            .dispatch_invoke(sheets, "Item", &[OmValue::Number(1.0)])
            .expect("Worksheets.Item"),
    );
    let chart_objects = expect_object_handle(
        runtime
            .dispatch_get(sheet, "ChartObjects", &[])
            .expect("ChartObjects"),
    );
    let chart_object = expect_object_handle(
        runtime
            .dispatch_invoke(chart_objects, "Item", &[OmValue::Number(1.0)])
            .expect("ChartObjects.Item"),
    );
    let chart = expect_object_handle(
        runtime
            .dispatch_get(chart_object, "Chart", &[])
            .expect("Chart"),
    );
    (runtime, workbook, chart)
}

fn saved_chart(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> String {
    let bytes = runtime
        .save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save workbook");
    let package = OpcPackage::from_bytes(&bytes).expect("saved package");
    String::from_utf8(
        package
            .part("xl/charts/chart1.xml")
            .expect("chart part")
            .bytes
            .to_vec(),
    )
    .expect("utf8")
}

const AUTOMATIC: &str = r#"<c:title><c:overlay val="0"/><c:spPr><a:noFill/></c:spPr></c:title>"#;
const LINKED: &str = r#"<c:title><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales &amp; costs</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/></c:title>"#;
const RUNS: &str = r#"<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr b="1"/><a:t>Sales</a:t></a:r><a:r><a:t> 2026</a:t></a:r></a:p></c:rich></c:tx></c:title>"#;

#[test]
fn a_title_keeps_its_source_when_another_property_changes() {
    for (title, text) in [
        (AUTOMATIC, ""),
        (LINKED, "Sales & costs"),
        (RUNS, "Sales 2026"),
    ] {
        let (mut runtime, workbook, chart) = open(title);
        assert_eq!(
            runtime
                .dispatch_get(chart, "HasTitle", &[])
                .expect("HasTitle"),
            OmValue::Bool(true)
        );
        let chart_title = expect_object_handle(
            runtime
                .dispatch_get(chart, "ChartTitle", &[])
                .expect("ChartTitle"),
        );
        assert_eq!(
            runtime
                .dispatch_get(chart_title, "Text", &[])
                .expect("Text"),
            OmValue::Text(text.to_string())
        );
        runtime
            .dispatch_set(chart, "HasLegend", OmValue::Bool(false), &[])
            .expect("HasLegend");
        let expected = CHART
            .replace("TITLE", title)
            .replace(r#"<c:legend><c:legendPos val="r"/></c:legend>"#, "");
        assert_eq!(saved_chart(&runtime, workbook), expected);
    }
}

#[test]
fn a_new_title_text_replaces_the_automatic_or_linked_one() {
    for (title, expected) in [
        (
            AUTOMATIC,
            "</c:tx><c:overlay val=\"0\"/><c:spPr><a:noFill/></c:spPr></c:title>",
        ),
        (LINKED, "</c:tx><c:overlay val=\"0\"/></c:title>"),
    ] {
        let (mut runtime, workbook, chart) = open(title);
        let chart_title = expect_object_handle(
            runtime
                .dispatch_get(chart, "ChartTitle", &[])
                .expect("ChartTitle"),
        );
        runtime
            .dispatch_set(
                chart_title,
                "Text",
                OmValue::Text("Profit < loss".to_string()),
                &[],
            )
            .expect("Text");
        let saved = saved_chart(&runtime, workbook);
        assert!(saved.contains("<a:t>Profit &lt; loss</a:t>"), "{saved}");
        assert!(saved.contains(expected), "{saved}");
        assert!(!saved.contains("strRef"), "{saved}");
        assert_eq!(saved.matches("<c:tx>").count(), 1, "{saved}");
    }
    let (mut runtime, workbook, chart) = open(AUTOMATIC);
    runtime
        .dispatch_set(chart, "HasTitle", OmValue::Bool(false), &[])
        .expect("HasTitle");
    let saved = saved_chart(&runtime, workbook);
    // The category axis keeps its own.
    assert_eq!(saved.matches("<c:title>").count(), 1, "{saved}");
    assert!(
        saved.contains(r#"<c:chart><c:autoTitleDeleted val="1"/><c:plotArea>"#),
        "{saved}"
    );
}
