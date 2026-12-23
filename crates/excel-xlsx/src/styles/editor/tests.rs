use super::super::super::parse_stylesheet_summary;
use super::super::ColorBase;
use super::*;

const BOOK: &str = concat!(
    r#"<styleSheet xmlns="urn:main" xmlns:x14ac="urn:ac"><numFmts count="1"><numFmt numFmtId="170" formatCode="0.000"/></numFmts>"#,
    r#"<fonts count="2" x14ac:knownFonts="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="11"/></font></fonts>"#,
    r#"<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/><bgColor indexed="64"/></patternFill></fill></fills>"#,
    r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
    r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
    r#"<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
    r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" quotePrefix="1"><extLst><ext uri="u"><a:b xmlns:a="urn:a">t</a:b></ext></extLst></xf></cellXfs>"#,
    r#"<dxfs count="1"><dxf><numFmt numFmtId="171" formatCode="0"/></dxf></dxfs></styleSheet>"#
);

/// The stylesheet after one change to each of the styles, and the styles that have it.
fn derive(
    xml: &str,
    first_free: Option<usize>,
    styles: &[u64],
    change: &dyn Fn(&mut CellFormat),
) -> (String, Vec<u64>) {
    let summary = parse_stylesheet_summary(xml.as_bytes()).expect("source stylesheet");
    let first_free = FirstFree {
        styles: first_free,
        ..FirstFree::default()
    };
    let mut editor =
        StylesheetEditor::new(xml.as_bytes(), &summary, first_free).expect("stylesheet editor");
    let derived = styles
        .iter()
        .map(|style| editor.derive(StyleId(*style), change).expect("style").0)
        .collect();
    let output = editor.finish().expect("stylesheet");
    (
        output.map_or_else(
            || xml.to_string(),
            |output| String::from_utf8(output).expect("UTF-8"),
        ),
        derived,
    )
}

fn read(xml: &str, style: u64) -> CellFormat {
    let summary = parse_stylesheet_summary(xml.as_bytes()).expect("stylesheet");
    assert_eq!(summary.inconsistencies, Vec::<String>::new());
    summary.cell_format(StyleId(style))
}

#[test]
fn entries_are_appended_and_everything_else_keeps_its_bytes() {
    let (xml, styles) = derive(BOOK, None, &[0, 1], &|format| {
        format.font.bold = true;
        format.font.color = Some(StyleColor::rgb(0xFF0000));
        format.number_format = NumberFormat::Custom("0 \"<b>\"".to_string());
    });
    assert_eq!(styles, [2, 3]);
    let expected = BOOK
        .replace(
            r#"<numFmts count="1">"#,
            r#"<numFmts count="2">"#,
        )
        .replace(
            "</numFmts>",
            r#"<numFmt numFmtId="172" formatCode="0 &quot;&lt;b&gt;&quot;"/></numFmts>"#,
        )
        .replace(r#"<fonts count="2""#, r#"<fonts count="3""#)
        .replace(
            "</fonts>",
            r#"<font><b/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>"#,
        )
        .replace(r#"<cellXfs count="2">"#, r#"<cellXfs count="4">"#)
        .replace(
            "</cellXfs>",
            concat!(
                r#"<xf numFmtId="172" fontId="2" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>"#,
                r#"<xf numFmtId="172" fontId="2" fillId="0" borderId="0" xfId="0" quotePrefix="1" applyNumberFormat="1" applyFont="1"><extLst><ext uri="u"><a:b xmlns:a="urn:a">t</a:b></ext></extLst></xf></cellXfs>"#
            ),
        );
    assert_eq!(xml, expected);
    let format = read(&xml, 3);
    assert!(format.font.bold);
    assert_eq!(
        format.number_format,
        NumberFormat::Custom("0 \"<b>\"".to_string())
    );
}

#[test]
fn a_format_that_exists_is_used_again() {
    let green = |format: &mut CellFormat| {
        format.fill = CellFill::Pattern {
            pattern: "solid".to_string(),
            foreground: Some(StyleColor::rgb(0x00FF00)),
            background: Some(StyleColor {
                base: ColorBase::Indexed(64),
                tint: 0.0,
            }),
        };
    };
    let (once, styles) = derive(BOOK, None, &[0, 0], &green);
    assert_eq!(styles, [2, 2]);
    assert!(once.contains(r#"<fills count="3">"#));
    let (twice, styles) = derive(&once, None, &[0, 2], &green);
    assert_eq!((twice, styles), (once.clone(), vec![2, 2]));
    // Back to the default fill, with a note that this style decides its own.
    let (cleared, styles) = derive(&once, None, &[2], &|format| format.fill = CellFill::None);
    assert_eq!(styles, [3]);
    assert!(cleared.contains(
        r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFill="1"/></cellXfs>"#
    ));
}

#[test]
fn borders_alignment_and_protection_change_only_what_was_asked() {
    let (xml, _) = derive(BOOK, None, &[1], &|format| {
        format.borders.bottom = Some(BorderLine {
            style: "thin".to_string(),
            color: Some(StyleColor {
                base: ColorBase::Theme(4),
                tint: -0.25,
            }),
        });
        format.borders.diagonal_up = true;
        format.alignment.wrap = true;
        format.alignment.horizontal = Some("center".to_string());
        format.protection.locked = false;
    });
    assert!(xml.contains(
        r#"<border diagonalUp="1"><left/><right/><top/><bottom style="thin"><color theme="4" tint="-0.25"/></bottom><diagonal/></border></borders>"#
    ));
    assert!(xml.contains(
        r#"quotePrefix="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" wrapText="1"/><protection locked="0"/><extLst>"#
    ));
    let (xml, styles) = derive(&xml, None, &[2], &|format| {
        assert!(format.alignment.wrap && !format.protection.locked);
        format.alignment = CellAlignment::default();
        format.borders.bottom = None;
    });
    let format = read(&xml, styles[0]);
    assert_eq!(format.alignment, CellAlignment::default());
    assert_eq!(format.borders.bottom, None);
    assert!(!format.protection.locked);
}

#[test]
fn a_new_font_name_drops_what_described_the_old_font() {
    let (xml, styles) = derive(BOOK, None, &[0], &|format| {
        format.font.name = Some("A & B".to_string());
        format.font.underline = Some("double".to_string());
        format.font.size = Some(9.5);
    });
    assert!(xml.contains(
        r#"<font><u val="double"/><sz val="9.5"/><color theme="1"/><name val="A &amp; B"/></font></fonts>"#
    ));
    assert_eq!(read(&xml, styles[0]).font.name.as_deref(), Some("A & B"));
}

#[test]
fn missing_containers_are_added_in_order_with_their_defaults() {
    for source in [
        r#"<m:styleSheet xmlns:m="urn:main"/>"#,
        r#"<m:styleSheet xmlns:m="urn:main"><m:fonts/></m:styleSheet>"#,
    ] {
        let (xml, styles) = derive(source, None, &[0], &|format| {
            format.font.italic = true;
            format.fill = CellFill::Pattern {
                pattern: "darkUp".to_string(),
                foreground: None,
                background: None,
            };
        });
        assert_eq!(styles, [1]);
        assert_eq!(
            xml,
            concat!(
                r#"<m:styleSheet xmlns:m="urn:main"><m:fonts count="2"><m:font><m:sz val="11"/><m:name val="Calibri"/><m:family val="2"/></m:font>"#,
                r#"<m:font><m:i/><m:sz val="11"/><m:name val="Calibri"/><m:family val="2"/></m:font></m:fonts>"#,
                r#"<m:fills count="3"><m:fill><m:patternFill patternType="none"/></m:fill><m:fill><m:patternFill patternType="gray125"/></m:fill><m:fill><m:patternFill patternType="darkUp"/></m:fill></m:fills>"#,
                r#"<m:borders count="1"><m:border><m:left/><m:right/><m:top/><m:bottom/><m:diagonal/></m:border></m:borders>"#,
                r#"<m:cellXfs count="2"><m:xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><m:xf numFmtId="0" fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"/></m:cellXfs></m:styleSheet>"#
            )
        );
        assert!(read(&xml, 1).font.italic);
    }
}

#[test]
fn numbers_without_an_entry_do_not_come_to_mean_a_new_one() {
    let source = BOOK.replace(
        r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
        r#"<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0"/>"#,
    );
    let (xml, styles) = derive(&source, Some(5), &[0], &|format| format.font.bold = true);
    assert_eq!(styles, [5]);
    let summary = parse_stylesheet_summary(xml.as_bytes()).expect("stylesheet");
    assert_eq!((summary.fonts.len(), summary.cell_xfs.len()), (6, 6));
    for style in 2..5 {
        assert_eq!(
            summary.cell_format(StyleId(style)),
            summary.cell_format(StyleId(0))
        );
    }
    assert!(!summary.cell_format(StyleId(0)).font.bold);
    assert!(summary.cell_format(StyleId(5)).font.bold);
}

#[test]
fn entries_inside_alternatives_count_and_can_be_changed() {
    let source = BOOK.replace(
        "</fonts>",
        concat!(
            r#"<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="q"><font/></mc:Choice>"#,
            r#"<mc:Fallback><font><i/><sz val="8"/></font></mc:Fallback></mc:AlternateContent></fonts>"#
        ),
    )
    .replace(r#"quotePrefix="1""#, r#"quotePrefix="1" applyFont="1""#)
    .replace(
        r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" quotePrefix"#,
        r#"<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" quotePrefix"#,
    );
    let (xml, styles) = derive(&source, None, &[1], &|format| {
        assert!(format.font.italic);
        format.font.bold = true;
    });
    assert!(xml.contains(r#"</mc:AlternateContent><font><b/><i/><sz val="8"/></font></fonts>"#));
    let format = read(&xml, styles[0]);
    assert!(format.font.italic && format.font.bold);
    assert_eq!(format.font.size, Some(8.0));
}

#[test]
fn a_style_of_another_stylesheet_keeps_its_look() {
    let source_xml = concat!(
        r#"<m:styleSheet xmlns:m="urn:main" xmlns:q="urn:q"><m:numFmts><m:numFmt numFmtId="170" formatCode="0.0"/></m:numFmts>"#,
        r#"<m:fonts><m:font><m:sz val="20"/></m:font><m:font q:a="1"><m:i/><m:color indexed="10"/></m:font></m:fonts><m:fills><m:fill><m:patternFill/></m:fill></m:fills><m:borders><m:border><m:left style="thin"/></m:border></m:borders>"#,
        r#"<m:cellXfs><m:xf fontId="0"/><m:xf numFmtId="170" fontId="1" fillId="0" borderId="0" xfId="0"><m:alignment wrapText="1"/><m:extLst><m:ext/></m:extLst></m:xf><m:xf numFmtId="9" fontId="0"/></m:cellXfs>"#,
        r#"<m:colors><m:indexedColors><m:rgbColor rgb="00000000"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="0"/><m:rgbColor rgb="00123456"/></m:indexedColors></m:colors></m:styleSheet>"#
    );
    let source_summary = parse_stylesheet_summary(source_xml.as_bytes()).expect("source");
    let source =
        StylesheetEditor::new(source_xml.as_bytes(), &source_summary, FirstFree::default())
            .expect("source");
    let summary = parse_stylesheet_summary(BOOK.as_bytes()).expect("target");
    let mut editor =
        StylesheetEditor::new(BOOK.as_bytes(), &summary, FirstFree::default()).expect("target");
    let mut colors = WorkbookColors::default();
    colors.read_palette(&source_summary);
    let mut import = |style| {
        editor
            .import(&source, &colors, StyleId(style))
            .expect("import")
    };
    assert_eq!([0, 1, 2].map(&mut import), [0, 2, 3].map(StyleId));
    let xml = String::from_utf8(editor.finish().expect("target").expect("changed")).expect("UTF-8");
    assert!(xml.contains(r#"<font><i/><color rgb="FF123456"/></font></fonts>"#));
    assert!(xml.contains(
        r#"<xf numFmtId="172" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment wrapText="1"/></xf>"#
    ));
    assert_eq!(
        read(&xml, 2).number_format,
        NumberFormat::Custom("0.0".to_string())
    );
    // A cell in the default font takes on the default font here.
    assert_eq!(read(&xml, 3).number_format, NumberFormat::BuiltIn(9));
    assert_eq!(read(&xml, 3).font, read(&xml, 0).font);
}

#[test]
fn differential_formats_state_only_what_they_change() {
    let summary = parse_stylesheet_summary(BOOK.as_bytes()).expect("stylesheet");
    let count = summary.differential_formats.len() as u32;
    assert_eq!(
        summary.differential_formats[0].number_format.as_deref(),
        Some("0")
    );
    let mut editor =
        StylesheetEditor::new(BOOK.as_bytes(), &summary, FirstFree::default()).expect("editor");
    let solid = |rgb| CellFill::Pattern {
        pattern: "solid".to_string(),
        foreground: Some(StyleColor::rgb(rgb)),
        background: None,
    };
    let looks = |format: &mut DifferentialFormat| {
        format.font.bold = Some(true);
        format.font.italic = Some(false);
        format.font.color = Some(StyleColor::rgb(0x9C0006));
        format.fill = Some(solid(0xFFC7CE));
        format.borders.left = Some(BorderLine {
            style: "thin".to_string(),
            color: None,
        });
    };
    let first = editor.derive_differential(None, &looks).expect("format");
    assert_eq!(first, Some(count));
    // The same again is the same entry, and one that says nothing is none.
    assert_eq!(editor.derive_differential(None, &looks).unwrap(), first);
    let back = |format: &mut DifferentialFormat| *format = DifferentialFormat::default();
    assert_eq!(editor.derive_differential(first, &back).unwrap(), None);
    let code = |format: &mut DifferentialFormat| format.number_format = Some("0.0\"x\"".into());
    let second = editor.derive_differential(first, &code).expect("format");
    assert_eq!(second, Some(count + 1));
    let output = editor.finish().expect("stylesheet").expect("a change");
    let output = String::from_utf8(output).expect("UTF-8");
    let entry = concat!(
        r#"<dxf><font><b/><i val="0"/><color rgb="FF9C0006"/></font>"#,
        r#"<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>"#,
        r#"<border><left style="thin"/></border></dxf>"#,
    );
    assert!(output.contains(entry), "{output}");
    let summary = parse_stylesheet_summary(output.as_bytes()).expect("stylesheet");
    let mut expected = DifferentialFormat::default();
    looks(&mut expected);
    assert_eq!(summary.differential_formats[count as usize], expected);
    code(&mut expected);
    assert_eq!(summary.differential_formats[count as usize + 1], expected);
    assert_eq!(summary.dxfs.len() as u32, count + 2);
}

#[test]
fn rules_that_name_missing_formats_do_not_get_new_ones() {
    let summary = parse_stylesheet_summary(BOOK.as_bytes()).expect("stylesheet");
    let first_free = FirstFree {
        differential_formats: 4,
        ..FirstFree::default()
    };
    let mut editor = StylesheetEditor::new(BOOK.as_bytes(), &summary, first_free).expect("editor");
    let bold = |format: &mut DifferentialFormat| format.font.bold = Some(true);
    assert_eq!(editor.derive_differential(None, &bold).unwrap(), Some(4));
    let output = editor.finish().expect("stylesheet").expect("a change");
    let output = String::from_utf8(output).expect("UTF-8");
    assert!(
        output.contains("<dxf/><dxf/><dxf/><dxf><font><b/></font></dxf></dxfs>"),
        "{output}"
    );
}

#[test]
fn a_rule_leaves_the_colors_that_it_does_not_state() {
    let color = |rgb| Some(StyleColor::rgb(rgb));
    let fill = |pattern: &str, foreground, background| CellFill::Pattern {
        pattern: pattern.to_string(),
        foreground,
        background,
    };
    let (red, blue) = (color(0xFF0000), color(0x0000FF));
    for (rule, own, expected) in [
        // The color of a solid fill comes to lie behind the lines, and the other way round.
        (
            fill("lightUp", None, None),
            fill("solid", red, None),
            fill("lightUp", None, red),
        ),
        (
            fill("solid", None, None),
            fill("gray125", blue, red),
            fill("solid", red, blue),
        ),
        (
            fill("lightUp", blue, None),
            fill("gray125", None, red),
            fill("lightUp", blue, red),
        ),
        (
            fill("solid", blue, None),
            fill("solid", red, None),
            fill("solid", blue, None),
        ),
        (
            fill("solid", blue, None),
            CellFill::None,
            fill("solid", blue, None),
        ),
        (CellFill::None, fill("solid", red, None), CellFill::None),
    ] {
        let mut format = CellFormat {
            fill: own,
            ..CellFormat::default()
        };
        let rule = DifferentialFormat {
            fill: Some(rule),
            ..DifferentialFormat::default()
        };
        rule.apply(&mut format);
        assert_eq!(format.fill, expected);
    }
}

#[test]
fn a_rule_gives_an_empty_stylesheet_a_cell_format() {
    let xml = br#"<styleSheet xmlns="urn:main"/>"#;
    let summary = parse_stylesheet_summary(xml).expect("stylesheet");
    let mut editor = StylesheetEditor::new(xml, &summary, FirstFree::default()).expect("editor");
    let bold = |format: &mut DifferentialFormat| format.font.bold = Some(true);
    assert_eq!(editor.derive_differential(None, &bold).unwrap(), Some(0));
    assert_eq!(editor.derive_differential(None, &bold).unwrap(), Some(0));
    let output = editor.finish().expect("stylesheet").expect("a change");
    let summary = parse_stylesheet_summary(&output).expect("stylesheet");
    let output = String::from_utf8(output).expect("UTF-8");
    assert_eq!(output.matches("<xf ").count(), 1, "{output}");
    assert!(
        output.contains("<dxfs count=\"1\"><dxf><font><b/></font></dxf></dxfs>"),
        "{output}"
    );
    assert_eq!(
        summary.cell_format(StyleId(0)),
        CellFormat {
            font: summary.cell_format(StyleId(0)).font,
            ..CellFormat::default()
        }
    );
    assert_eq!(summary.fills.len(), 2);
}
