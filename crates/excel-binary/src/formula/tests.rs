use super::*;

/// Puts the tokens of a formula together.
#[derive(Default)]
struct Built {
    tokens: Vec<u8>,
    extra: Vec<u8>,
}

fn built(pieces: &[&[u8]]) -> Built {
    Built {
        tokens: pieces.concat(),
        extra: Vec::new(),
    }
}

fn counted_text(text: &str) -> Vec<u8> {
    let units = text.encode_utf16().collect::<Vec<_>>();
    let mut bytes = u16::try_from(units.len()).unwrap().to_le_bytes().to_vec();
    bytes.extend(units.iter().flat_map(|unit| unit.to_le_bytes()));
    bytes
}

/// A cell. `flags` say which half of the address is relative.
fn cell(token: u8, row: u32, column: u16, flags: u16) -> Vec<u8> {
    let mut bytes = vec![token];
    bytes.extend(row.to_le_bytes());
    bytes.extend((column | flags).to_le_bytes());
    bytes
}

const RELATIVE: u16 = 0xC000;
const ONE: &[u8] = &[0x1E, 1, 0];
const TWO: &[u8] = &[0x1E, 2, 0];

fn references() -> References {
    let name = |text: &str, sheet| DefinedName {
        text: text.to_string(),
        sheet,
    };
    let texts = |all: &[&str]| all.iter().map(ToString::to_string).collect::<Vec<_>>();
    let span = |book, first, last| SheetSpan { book, first, last };
    References {
        sheets: texts(&["Data", "Jan 24", "Feb"]),
        books: vec![
            Book::Itself,
            Book::Placeholders(texts(&["ADDIN.FN"])),
            Book::Other {
                number: 1,
                sheets: texts(&["There", "It's"]),
                names: vec![name("Rate", None), name("Local", Some(1))],
            },
        ],
        spans: vec![
            span(0, 0, 0),
            span(0, 1, 2),
            span(0, -1, -1),
            span(1, -2, -2),
            span(2, 0, 0),
            span(2, 0, 1),
        ],
        names: vec![
            name("Total", None),
            name("Total", Some(1)),
            name("Own", Some(0)),
        ],
        tables: BTreeMap::from([(
            7,
            TableNames {
                name: "Sales".to_string(),
                columns: texts(&["Price", "Tax [%]", "Sum"]),
            },
        )]),
    }
}

fn text_at(formula: &Built, place: Place) -> Result<String, String> {
    let tokens = Tokens {
        tokens: &formula.tokens,
        extra: &formula.extra,
    };
    formula_text(tokens, &references(), place).map_err(|why| why.0)
}

fn text(pieces: &[&[u8]]) -> String {
    let place = Place {
        sheet: Some(0),
        row: 4,
        column: 2,
        ..Place::default()
    };
    text_at(&built(pieces), place).unwrap()
}

#[test]
fn operators_take_their_operands_in_order() {
    assert_eq!(text(&[ONE, TWO, &[0x04], ONE, &[0x07]]), "1-2^1");
    assert_eq!(text(&[ONE, TWO, &[0x03, 0x15], ONE, &[0x05]]), "(1+2)*1");
    assert_eq!(text(&[ONE, &[0x13, 0x14]]), "-1%");
    assert_eq!(text(&[ONE, &[0x12], TWO, &[0x0E]]), "+1<>2");
    let number = 0.1_f64.to_le_bytes();
    assert_eq!(text(&[&[0x1F], &number]), "0.1");
}

#[test]
fn constants_are_written_as_they_are_typed() {
    let string = [&[0x17][..], &counted_text("say \"hi\"")].concat();
    assert_eq!(text(&[&string]), r#""say ""hi""""#);
    assert_eq!(text(&[&[0x1D, 1]]), "TRUE");
    assert_eq!(text(&[&[0x1C, 0x2A]]), "#N/A");
}

#[test]
fn spaces_and_line_breaks_return_to_where_they_were() {
    // = 1 + ( 2 )
    let spaced = [
        &[0x19, 0x40, 0, 1][..],
        ONE,
        &[0x19, 0x40, 0, 1],
        TWO,
        &[0x19, 0x40, 2, 1, 0x19, 0x40, 4, 1, 0x15],
        &[0x19, 0x40, 1, 1, 0x03],
    ];
    assert_eq!(text(&spaced), " 1\n+ ( 2 )");
}

#[test]
fn functions_have_their_arguments_and_a_name() {
    assert_eq!(text(&[&[0x41, 19, 0]]), "PI()");
    assert_eq!(text(&[ONE, &[0x41, 15, 0]]), "SIN(1)");
    assert_eq!(text(&[ONE, TWO, &[0x42, 2, 4, 0]]), "SUM(1,2)");
    assert_eq!(text(&[ONE, &[0x16], &[0x42, 2, 1, 0]]), "IF(1,)");
    // One area to sum has a shorter form.
    let area = [&[0x25][..], &[0; 4], &[1, 0, 0, 0], &[0, 0xC0], &[1, 0xC0]].concat();
    assert_eq!(text(&[&area, &[0x19, 0x10, 0, 0]]), "SUM(A1:B2)");
    // The name of the function is the first argument.
    let addin = [0x39, 3, 0, 1, 0, 0, 0];
    assert_eq!(text(&[&addin, ONE, &[0x42, 2, 255, 0]]), "ADDIN.FN(1)");
    // Commands of macro sheets.
    assert_eq!(text(&[&[0x42, 0, 0, 0x80]]), "BEEP()");
}

#[test]
fn choices_of_the_evaluation_do_not_show() {
    // IF(1,2,1) with jumps between its arguments, and CHOOSE with a table of them.
    let jump = |distance: u8| [0x19, 0x02, distance, 0];
    let formula = [
        ONE,
        &jump(7),
        TWO,
        &jump(3),
        ONE,
        &jump(3),
        &[0x42, 3, 1, 0],
    ];
    assert_eq!(text(&formula), "IF(1,2,1)");
    let table = [0x19, 0x04, 1, 0, 4, 0, 8, 0];
    assert_eq!(text(&[ONE, &table, TWO, &[0x42, 2, 100, 0]]), "CHOOSE(1,2)");
}

#[test]
fn cells_keep_their_dollar_signs() {
    assert_eq!(text(&[&cell(0x44, 9, 27, 0)]), "$AB$10");
    assert_eq!(text(&[&cell(0x24, 9, 27, RELATIVE)]), "AB10");
    assert_eq!(text(&[&cell(0x64, 9, 27, 0x4000)]), "AB$10");
    let column = [
        &[0x25][..],
        &[0; 4],
        &(ROWS - 1).to_le_bytes(),
        &[1, 0xC0],
        &[1, 0xC0],
    ];
    assert_eq!(text(&[&column.concat()]), "B:B");
}

#[test]
fn distances_count_from_the_cell_and_go_around_the_edges() {
    let place = |row, column| Place {
        sheet: Some(0),
        row,
        column,
        ..Place::default()
    };
    let one_up_and_left = cell(0x4C, ROWS - 1, 0x3FFF, RELATIVE);
    let formula = built(&[&one_up_and_left]);
    assert_eq!(text_at(&formula, place(4, 2)).unwrap(), "B4");
    assert_eq!(text_at(&formula, place(0, 0)).unwrap(), "XFD1048576");
}

#[test]
fn sheets_are_named_and_quoted() {
    let at = |span: u8| [&[0x3A, span, 0][..], &[0; 4], &[0, 0xC0]].concat();
    assert_eq!(text(&[&at(0)]), "Data!A1");
    assert_eq!(text(&[&at(1)]), "'Jan 24:Feb'!A1");
    assert_eq!(text(&[&at(2)]), "#REF!A1");
    assert_eq!(text(&[&at(4)]), "[1]There!A1");
    assert_eq!(text(&[&at(5)]), "'[1]There:It''s'!A1");
    // Rules count from their first cell.
    let rule = Place {
        is_rule: true,
        sheet: Some(0),
        row: 4,
        column: 2,
    };
    assert_eq!(text_at(&built(&[&at(0)]), rule).unwrap(), "Data!C5");
    let gone = [&[0x3C, 0, 0][..], &[0; 6]].concat();
    assert_eq!(text(&[&gone]), "Data!#REF!");
}

#[test]
fn names_say_where_they_belong_unless_that_is_clear() {
    let name = |index: u8| [0x43, index, 0, 0, 0];
    let place = |sheet| Place {
        sheet: Some(sheet),
        ..Place::default()
    };
    assert_eq!(text(&[&name(1)]), "Total");
    assert_eq!(text(&[&name(2)]), "'Jan 24'!Total");
    assert_eq!(text(&[&name(3)]), "Own");
    // The sheet has a name of its own that is the same.
    assert_eq!(text_at(&built(&[&name(1)]), place(1)).unwrap(), "[0]!Total");
    assert_eq!(text(&[&[0x39, 4, 0, 1, 0, 0, 0]]), "[1]!Rate");
    assert_eq!(text(&[&[0x39, 4, 0, 2, 0, 0, 0]]), "'[1]It''s'!Local");
}

#[test]
fn arrays_have_their_constants_after_the_tokens() {
    let mut formula = built(&[&[0x60], &[0; 14]]);
    formula.extra.extend(2_u32.to_le_bytes());
    formula.extra.extend(2_u32.to_le_bytes());
    formula.extra.push(0);
    formula.extra.extend(1.5_f64.to_le_bytes());
    formula.extra.push(1);
    formula.extra.extend(counted_text("a"));
    formula.extra.extend([2, 0, 4, 0x07, 0, 0, 0]);
    let place = Place::default();
    assert_eq!(
        text_at(&formula, place).unwrap(),
        r##"{1.5,"a";FALSE,#DIV/0!}"##
    );

    // More constants than there can be.
    formula.extra[..4].copy_from_slice(&u32::MAX.to_le_bytes());
    assert!(text_at(&formula, place).is_err());
}

#[test]
fn tables_are_named_with_their_rows_and_columns() {
    let table = |flags: u16, first: u16, last: u16| {
        let mut bytes = vec![0x18, 0x19, 0, 0];
        bytes.extend(flags.to_le_bytes());
        bytes.extend(7_u32.to_le_bytes());
        bytes.extend(first.to_le_bytes());
        bytes.extend(last.to_le_bytes());
        text(&[&bytes])
    };
    assert_eq!(table(0x01, 0, 0), "Sales[Price]");
    assert_eq!(table(0x02, 0, 1), "Sales[[Price]:[Tax '[%']]]");
    assert_eq!(table(0x02 << 2, 0, 0), "Sales[#Headers]");
    assert_eq!(table(0x01 | 0x10 << 2, 2, 2), "Sales[[#This Row],[Sum]]");
    assert_eq!(table(0x1000, 0, 0), "#REF!");
}

#[test]
fn damage_gives_a_reason_and_no_text() {
    let place = Place::default();
    for pieces in [
        &[&[0x03][..]][..],
        &[ONE, TWO],
        &[&[0x24, 1]],
        &[&[0x43, 9, 0, 0, 0]],
        &[&[0x41, 0xFF, 0x7F]],
        &[&[0x02]],
        &[&[0x42, 1, 4, 0]],
        &[],
    ] {
        assert!(text_at(&built(pieces), place).is_err(), "{pieces:?}");
    }
    let long = Built {
        tokens: [0x16].repeat(MAX_TOKEN_BYTES + 1),
        extra: Vec::new(),
    };
    assert_eq!(text_at(&long, place).unwrap_err(), "it is too long");
}
