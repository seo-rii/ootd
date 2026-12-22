//! What a chart part keeps when its model is written over it: titles whose text did not change,
//! and the element order of the schema, without which Excel repairs or drops the chart.

use super::xml_tree::{Element, parse_root, replace_spans};
use excel_model::ChartModel;
use office_common::OmResult;
use quick_xml::escape::{partial_escape, unescape};
use std::ops::Range;

/// The titles of a source chart part, and the text of each.
pub(crate) struct SourceTitles {
    chart: Option<SourceTitle>,
    axes: Vec<Option<SourceTitle>>,
    /// Whether the chart had a title that the model no longer has.
    removed: bool,
}

struct SourceTitle {
    xml: String,
    text: String,
    /// Where the title's text goes: the `tx` element, or the place for one.
    text_span: Range<usize>,
    prefix: String,
    /// Whether the title has text of its own to replace, which the encoder does in place.
    has_runs: bool,
}

impl SourceTitles {
    /// Takes the titles whose text the model keeps, or that have no text runs to edit, out of the
    /// source and leaves plain ones for the encoder.
    pub(crate) fn detach(xml: &[u8], chart: &ChartModel) -> OmResult<(Vec<u8>, Self)> {
        let root = parse_root(xml, |_| true)?;
        let titles = title_elements(root.as_ref());
        let mut edits = Vec::new();
        let mut detach = |element: Option<&Element>, expected: Option<&str>| {
            let title = SourceTitle::new(xml, element?)?;
            let expected = expected?;
            if title.has_runs && title.text != expected {
                return None;
            }
            edits.push((element?.span.clone(), title.plain(expected).into_bytes()));
            Some(title)
        };
        let source = Self {
            removed: titles.chart.is_some() && chart.title.is_none(),
            chart: detach(
                titles.chart,
                chart.title.as_ref().map(|title| title.text.as_str()),
            ),
            axes: if titles.axes.len() == chart.axes.len() {
                titles
                    .axes
                    .iter()
                    .zip(&chart.axes)
                    .map(|(element, axis)| {
                        detach(
                            *element,
                            axis.title.as_ref().map(|title| title.text.as_str()),
                        )
                    })
                    .collect()
            } else {
                Vec::new()
            },
        };
        Ok((replace_spans(xml, edits), source))
    }

    /// Puts the source titles back, with new text where the model has it.
    pub(crate) fn attach(self, xml: Vec<u8>, chart: &ChartModel) -> OmResult<Vec<u8>> {
        let removed = self.removed;
        let root = parse_root(&xml, |_| true)?;
        let titles = title_elements(root.as_ref());
        let mut edits = Vec::new();
        let mut attach =
            |element: Option<&Element>, source: Option<SourceTitle>, expected: Option<&str>| {
                if let (Some(element), Some(source), Some(expected)) = (element, source, expected) {
                    edits.push((
                        element.span.clone(),
                        source.with_text(expected).into_bytes(),
                    ));
                }
            };
        attach(
            titles.chart,
            self.chart,
            chart.title.as_ref().map(|title| title.text.as_str()),
        );
        if titles.axes.len() == self.axes.len() {
            for ((element, source), axis) in titles.axes.into_iter().zip(self.axes).zip(&chart.axes)
            {
                attach(
                    element,
                    source,
                    axis.title.as_ref().map(|title| title.text.as_str()),
                );
            }
        }
        if removed && let Some(chart) = root.as_ref().and_then(|root| root.child(b"chart")) {
            // Without this, Excel names a chart of one series after the series.
            let prefix = name_prefix(&xml[chart.open.clone()]);
            let deleted = format!(r#"<{prefix}autoTitleDeleted val="1"/>"#).into_bytes();
            edits.push(match chart.child(b"autoTitleDeleted") {
                Some(element) => (element.span.clone(), deleted),
                None => (chart.open.end..chart.open.end, deleted),
            });
        }
        Ok(replace_spans(&xml, edits))
    }
}

impl SourceTitle {
    fn new(xml: &[u8], element: &Element) -> Option<Self> {
        let start = element.span.start;
        let source = std::str::from_utf8(&xml[element.span.clone()]).ok()?;
        let prefix = name_prefix(source.as_bytes());
        let mut text = String::new();
        let mut has_runs = false;
        if let Some(source_text) = element.child(b"tx") {
            collect_text(xml, source_text, &mut text, &mut has_runs);
        }
        let text_span = match element.child(b"tx") {
            Some(source_text) => source_text.span.start - start..source_text.span.end - start,
            None => element.open.end - start..element.open.end - start,
        };
        Some(Self {
            xml: source.to_string(),
            text,
            text_span,
            prefix,
            has_runs,
        })
    }

    fn text_xml(&self, text: &str) -> String {
        let prefix = &self.prefix;
        format!(
            r#"<{prefix}tx><{prefix}rich><a:bodyPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/><a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>{}</a:t></a:r></a:p></{prefix}rich></{prefix}tx>"#,
            partial_escape(text)
        )
    }

    fn plain(&self, text: &str) -> String {
        let prefix = &self.prefix;
        // The encoder looks for text to replace, so there is some.
        let text = if text.is_empty() { " " } else { text };
        format!("<{prefix}title>{}</{prefix}title>", self.text_xml(text))
    }

    fn with_text(self, text: &str) -> String {
        if text == self.text {
            return self.xml;
        }
        let new_text = self.text_xml(text);
        if self.xml.ends_with("/>") && self.text_span.end == self.xml.len() {
            return format!(
                "{}>{new_text}</{}title>",
                self.xml[..self.xml.len() - 2].trim_end(),
                self.prefix
            );
        }
        format!(
            "{}{new_text}{}",
            &self.xml[..self.text_span.start],
            &self.xml[self.text_span.end..]
        )
    }
}

/// The namespace prefix of a start tag, with its colon.
fn name_prefix(tag: &[u8]) -> String {
    let name = tag[1..]
        .split(|byte| byte.is_ascii_whitespace() || matches!(byte, b'>' | b'/'))
        .next()
        .unwrap_or_default();
    match name.iter().position(|&byte| byte == b':') {
        Some(colon) => String::from_utf8_lossy(&name[..=colon]).into_owned(),
        None => String::new(),
    }
}

/// The text of rich runs, or the cached text of a cell reference.
fn collect_text(xml: &[u8], element: &Element, text: &mut String, has_runs: &mut bool) {
    if matches!(element.local_name.as_slice(), b"t" | b"v") {
        *has_runs |= element.local_name == b"t";
        let content = String::from_utf8_lossy(&xml[element.span.clone()]);
        let content = content
            .split_once('>')
            .and_then(|(_, rest)| rest.rsplit_once('<'))
            .map_or("", |(content, _)| content);
        text.push_str(&unescape(content).unwrap_or_default());
        return;
    }
    for child in &element.children {
        collect_text(xml, child, text, has_runs);
    }
}

struct TitleElements<'a> {
    chart: Option<&'a Element>,
    /// One entry for each axis, in document order.
    axes: Vec<Option<&'a Element>>,
}

fn title_elements(root: Option<&Element>) -> TitleElements<'_> {
    let chart = root.and_then(|root| root.child(b"chart"));
    TitleElements {
        chart: chart.and_then(|chart| chart.child(b"title")),
        axes: chart
            .and_then(|chart| chart.child(b"plotArea"))
            .into_iter()
            .flat_map(|plot_area| &plot_area.children)
            .filter(|child| {
                matches!(
                    child.local_name.as_slice(),
                    b"catAx" | b"valAx" | b"dateAx" | b"serAx"
                )
            })
            .map(|axis| axis.child(b"title"))
            .collect(),
    }
}

/// Puts the children of chart elements in the order the schema has them. An element with a child
/// that the schema does not name is left alone.
pub(crate) fn in_schema_order(xml: Vec<u8>) -> OmResult<Vec<u8>> {
    let Some(root) = parse_root(&xml, |_| true)? else {
        return Ok(xml);
    };
    if is_ordered(&root, b"") {
        return Ok(xml);
    }
    let mut output = xml[..root.span.start].to_vec();
    write_ordered(&xml, &root, b"", &mut output);
    output.extend_from_slice(&xml[root.span.end..]);
    Ok(output)
}

fn is_ordered(element: &Element, parent: &[u8]) -> bool {
    child_ranks(element, parent).is_none_or(|ranks| ranks.is_sorted())
        && element
            .children
            .iter()
            .all(|child| is_ordered(child, &element.local_name))
}

fn write_ordered(xml: &[u8], element: &Element, parent: &[u8], output: &mut Vec<u8>) {
    let mut order = (0..element.children.len()).collect::<Vec<_>>();
    if let Some(ranks) = child_ranks(element, parent) {
        order.sort_by_key(|&index| ranks[index]);
    }
    // The text between children, which is white space, keeps its place.
    let mut copied = element.span.start;
    for (place, index) in element.children.iter().zip(order) {
        output.extend_from_slice(&xml[copied..place.span.start]);
        write_ordered(xml, &element.children[index], &element.local_name, output);
        copied = place.span.end;
    }
    output.extend_from_slice(&xml[copied..element.span.end]);
}

fn child_ranks(element: &Element, parent: &[u8]) -> Option<Vec<usize>> {
    let name = std::str::from_utf8(&element.local_name).ok()?;
    let sequence = if name == "ser" {
        child_sequence(&format!("{}/ser", std::str::from_utf8(parent).ok()?))
    } else {
        child_sequence(name)
    }?;
    element
        .children
        .iter()
        .map(|child| {
            let child = match std::str::from_utf8(&child.local_name).ok()? {
                // The style of newer versions, with the older one as its fallback.
                "AlternateContent" if name == "chartSpace" => "style",
                child => child,
            };
            sequence
                .split(' ')
                .position(|names| names.split('|').any(|name| name == child))
        })
        .collect()
}

/// The child elements of a chart element in schema order, from ECMA-376 Part 1 `dml-chart.xsd`.
/// Names joined with `|` may come in any order.
fn child_sequence(element: &str) -> Option<&'static str> {
    Some(match element {
        "chartSpace" => {
            "date1904 lang roundedCorners style clrMapOvr pivotSource protection chart spPr txPr externalData printSettings userShapes extLst"
        }
        "chart" => {
            "title autoTitleDeleted pivotFmts view3D floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst"
        }
        "title" => "tx layout overlay spPr txPr extLst",
        "plotArea" => {
            "layout areaChart|area3DChart|lineChart|line3DChart|stockChart|radarChart|scatterChart|pieChart|pie3DChart|doughnutChart|barChart|bar3DChart|ofPieChart|surfaceChart|surface3DChart|bubbleChart valAx|catAx|dateAx|serAx dTable spPr extLst"
        }
        "legend" => "legendPos legendEntry layout overlay spPr txPr extLst",
        "view3D" => "rotX hPercent rotY depthPercent rAngAx perspective extLst",
        "scaling" => "logBase orientation max min extLst",
        "dLbls" => {
            "dLbl delete numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator showLeaderLines leaderLines extLst"
        }
        "dLbl" => {
            "idx delete layout tx numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator extLst"
        }
        "trendline" => {
            "name spPr trendlineType order period forward backward intercept dispRSqr dispEq trendlineLbl extLst"
        }
        "errBars" => "errDir errBarType errValType noEndCap plus minus val spPr extLst",
        "upDownBars" => "gapWidth upBars downBars extLst",
        "dTable" => "showHorzBorder showVertBorder showOutline showKeys spPr txPr extLst",
        "dPt" => "idx invertIfNegative marker bubble3D explosion spPr pictureOptions extLst",
        "dispUnits" => "custUnit|builtInUnit dispUnitsLbl extLst",
        "catAx" => {
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses|crossesAt auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl extLst"
        }
        "valAx" => {
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses|crossesAt crossBetween majorUnit minorUnit dispUnits extLst"
        }
        "dateAx" => {
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses|crossesAt auto lblOffset baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit extLst"
        }
        "serAx" => {
            "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses|crossesAt tickLblSkip tickMarkSkip extLst"
        }
        "lineChart" => {
            "grouping varyColors ser dLbls dropLines hiLowLines upDownBars marker smooth axId extLst"
        }
        "line3DChart" => "grouping varyColors ser dLbls dropLines gapDepth axId extLst",
        "stockChart" => "ser dLbls dropLines hiLowLines upDownBars axId extLst",
        "scatterChart" => "scatterStyle varyColors ser dLbls axId extLst",
        "radarChart" => "radarStyle varyColors ser dLbls axId extLst",
        "barChart" => "barDir grouping varyColors ser dLbls gapWidth overlap serLines axId extLst",
        "bar3DChart" => "barDir grouping varyColors ser dLbls gapWidth gapDepth shape axId extLst",
        "areaChart" => "grouping varyColors ser dLbls dropLines axId extLst",
        "area3DChart" => "grouping varyColors ser dLbls dropLines gapDepth axId extLst",
        "pieChart" => "varyColors ser dLbls firstSliceAng extLst",
        "pie3DChart" => "varyColors ser dLbls extLst",
        "doughnutChart" => "varyColors ser dLbls firstSliceAng holeSize extLst",
        "ofPieChart" => {
            "ofPieType varyColors ser dLbls gapWidth splitType splitPos custSplit secondPieSize serLines extLst"
        }
        "bubbleChart" => {
            "varyColors ser dLbls bubble3D bubbleScale showNegBubbles sizeRepresents axId extLst"
        }
        "surfaceChart" => "wireframe ser bandFmts axId extLst",
        "surface3DChart" => "wireframe ser bandFmts axId extLst",
        "lineChart/ser" | "line3DChart/ser" | "stockChart/ser" => {
            "idx order tx spPr marker dPt dLbls trendline errBars cat val smooth extLst"
        }
        "scatterChart/ser" => {
            "idx order tx spPr marker dPt dLbls trendline errBars xVal yVal smooth extLst"
        }
        "radarChart/ser" => "idx order tx spPr marker dPt dLbls cat val extLst",
        "barChart/ser" | "bar3DChart/ser" => {
            "idx order tx spPr invertIfNegative pictureOptions dPt dLbls trendline errBars cat val shape extLst"
        }
        "areaChart/ser" | "area3DChart/ser" => {
            "idx order tx spPr pictureOptions dPt dLbls trendline errBars cat val extLst"
        }
        "pieChart/ser" | "pie3DChart/ser" | "doughnutChart/ser" | "ofPieChart/ser" => {
            "idx order tx spPr explosion dPt dLbls cat val extLst"
        }
        "bubbleChart/ser" => {
            "idx order tx spPr invertIfNegative dPt dLbls trendline errBars xVal yVal bubbleSize bubble3D extLst"
        }
        "surfaceChart/ser" | "surface3DChart/ser" => "idx order tx spPr cat val extLst",
        _ => return None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn children_take_their_schema_order() {
        let ordered = |xml: &str| {
            String::from_utf8(in_schema_order(xml.as_bytes().to_vec()).unwrap()).unwrap()
        };
        assert_eq!(
            ordered(
                "<c:chartSpace>\n <c:chart><c:plotArea><c:barChart><c:varyColors/><c:barDir/><c:ser><c:cat/><c:tx/></c:ser></c:barChart><c:lineChart/><c:areaChart/></c:plotArea></c:chart>\n</c:chartSpace>"
            ),
            "<c:chartSpace>\n <c:chart><c:plotArea><c:barChart><c:barDir/><c:varyColors/><c:ser><c:tx/><c:cat/></c:ser></c:barChart><c:lineChart/><c:areaChart/></c:plotArea></c:chart>\n</c:chartSpace>"
        );
        let unknown = "<c:chart><c:legend/><x:new/><c:plotArea/></c:chart>";
        assert_eq!(ordered(unknown), unknown);
    }
}
