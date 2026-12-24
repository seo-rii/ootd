//! What a sheet knows about its shapes besides how they look: their kinds, their texts, the
//! macros behind them, the settings of controls, and where embedded data are ([MS-XLS] 2.4.181).

use super::stream::Pieces;
use super::strings::RichText;
use super::styles::{FontLook, Styles};
use office_common::OmResult;

/// The kinds of objects.
pub(super) mod object {
    pub const GROUP: u16 = 0x00;
    pub const LINE: u16 = 0x01;
    pub const RECTANGLE: u16 = 0x02;
    pub const OVAL: u16 = 0x03;
    pub const ARC: u16 = 0x04;
    pub const CHART: u16 = 0x05;
    pub const TEXT: u16 = 0x06;
    pub const BUTTON: u16 = 0x07;
    pub const PICTURE: u16 = 0x08;
    pub const POLYGON: u16 = 0x09;
    pub const CHECK_BOX: u16 = 0x0B;
    pub const RADIO: u16 = 0x0C;
    pub const EDIT: u16 = 0x0D;
    pub const LABEL: u16 = 0x0E;
    pub const DIALOG: u16 = 0x0F;
    pub const SPINNER: u16 = 0x10;
    pub const SCROLL_BAR: u16 = 0x11;
    pub const LIST: u16 = 0x12;
    pub const GROUP_BOX: u16 = 0x13;
    pub const DROP_DOWN: u16 = 0x14;
    pub const NOTE: u16 = 0x19;
}

/// The tokens of a formula, which names a macro or cells.
pub(super) type Tokens = Vec<u8>;

/// The settings of spinners, scroll bars, and lists.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct Scroll {
    /// The value, the smallest and the largest one, and by how much it changes at a time.
    pub values: [i16; 5],
    pub is_horizontal: bool,
    pub width: i16,
    pub flags: u16,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct List {
    pub range: Option<Tokens>,
    pub selected: u16,
    pub flags: u8,
    pub class: u8,
    /// The style of a drop-down, and how many lines it shows.
    pub drop: Option<(u16, u16)>,
    pub items: Vec<String>,
    /// Which items are selected where several can be.
    pub choices: Vec<bool>,
}

/// Where the data of an object are that another application made.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct Embedded {
    /// A name of the workbook for what is linked, or cells of which the object is a picture.
    pub formula: Option<Tokens>,
    pub class: String,
    pub place: Option<u32>,
    /// How many bytes it has where all controls share a stream.
    pub size: u32,
    pub license: Vec<u8>,
    pub linked_cell: Option<Tokens>,
    pub list_range: Option<Tokens>,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct Object {
    pub kind: u16,
    pub id: u16,
    pub flags: u16,
    pub macro_name: Option<Tokens>,
    pub picture_flags: u16,
    pub embedded: Option<Embedded>,
    pub linked_cell: Option<Tokens>,
    pub scroll: Option<Scroll>,
    pub list: Option<List>,
    /// Whether it is checked, its key, and whether it looks flat.
    pub check: Option<(u16, u16, bool)>,
    pub is_first_button: bool,
    /// The key of a group box, and whether it looks flat.
    pub group_box: Option<(u16, bool)>,
    /// What can be typed, whether over several lines, and whether these can be scrolled.
    pub edit: Option<[u16; 3]>,
    pub text: Option<TextBox>,
}

/// The text of an object, and how it stands there.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct TextBox {
    pub rich: RichText,
    pub flags: u16,
    pub rotation: u16,
    /// What a button of a dialog does, and its key.
    pub control: [u16; 2],
    /// The font of a text that is empty.
    pub font: u16,
    /// The cell that the text comes from.
    pub cell: Option<Tokens>,
}

impl TextBox {
    /// From one: left, middle, right, and so on.
    pub fn horizontal(&self) -> u16 {
        self.flags >> 1 & 7
    }

    /// From one: top, middle, bottom, and so on.
    pub fn vertical(&self) -> u16 {
        self.flags >> 4 & 7
    }

    pub fn is_locked(&self) -> bool {
        self.flags & 1 << 9 != 0
    }

    /// The lines of the text, each with the parts of it that look the same.
    pub fn lines(&self, styles: &Styles) -> Vec<Vec<(FontLook, String)>> {
        let runs = runs(self, styles);
        let mut lines = Vec::new();
        let mut place = 0;
        for line in self.rich.text.split(['\n', '\r']) {
            let end = place + line.encode_utf16().count();
            let mut parts = Vec::new();
            for (index, (start, font)) in runs.iter().enumerate() {
                let next = runs.get(index + 1).map_or(usize::MAX, |(next, _)| *next);
                let (from, to) = (place.max(*start), end.min(next));
                if from < to {
                    let units = line.encode_utf16().skip(from - place).take(to - from);
                    let part = String::from_utf16_lossy(&units.collect::<Vec<_>>());
                    parts.push((font.clone(), part));
                }
            }
            lines.push(parts);
            place = end + 1;
        }
        lines
    }

    /// Reads a record with a text, which goes on in the records that continue it.
    pub fn read(mut values: Pieces<'_>, has_control: bool) -> OmResult<Self> {
        let (flags, rotation) = (values.u16()?, values.u16()?);
        let mut control = [values.u16()?, values.u16()?];
        values.skip(2)?;
        if !has_control {
            control = [0; 2];
        }
        let (length, size) = (values.u16()?, values.u16()?);
        let font = values.u16()?;
        let cell = formula(&mut values).unwrap_or_default();
        let mut rich = RichText::plain(values.text_of(length.into())?);
        // The last run only says where the text ends.
        for _ in 1..size / 8 {
            rich.add_run((values.u16()?, values.u16()?));
            values.skip(4)?;
        }
        Ok(Self {
            rich,
            flags,
            rotation,
            control,
            font,
            cell,
        })
    }
}

/// The start and the font of each run of a text.
fn runs(text: &TextBox, styles: &Styles) -> Vec<(usize, FontLook)> {
    let runs = text.rich.runs.iter();
    let runs = runs.map(|(start, font)| (usize::from(*start), styles.look(*font)));
    std::iter::once((0, styles.look(text.font)))
        .chain(runs)
        .collect()
}

/// The tokens of a formula after its size, with which it can be left out (`ObjFmla`).
fn formula(values: &mut Pieces<'_>) -> OmResult<Option<Tokens>> {
    let size = usize::from(values.u16()?);
    let mut inside = Pieces::new(values.take(size)?);
    if size == 0 {
        return Ok(None);
    }
    let count = usize::from(inside.u16()? & 0x7FFF);
    inside.skip(4)?;
    Ok(Some(inside.take(count)?.to_vec()))
}

impl Object {
    /// Reads a record, part by part. One that cannot be read ends it.
    pub fn read(mut values: Pieces<'_>) -> Self {
        let mut object = Self {
            kind: u16::MAX,
            ..Self::default()
        };
        while object.add(&mut values).unwrap_or(false) {}
        object
    }

    /// Whether Excel puts it there itself, as it does with the buttons of filters.
    pub fn is_automatic(&self) -> bool {
        self.flags & 1 << 8 != 0
    }

    /// Whether its text says what a button does.
    pub fn has_control_info(&self) -> bool {
        matches!(
            self.kind,
            object::GROUP
                | object::CHART
                | object::BUTTON
                | object::CHECK_BOX
                | object::RADIO
                | object::LABEL
        )
    }

    pub fn is_control(&self) -> bool {
        matches!(
            self.kind,
            object::BUTTON | object::CHECK_BOX..=object::DROP_DOWN
        )
    }

    /// Reads the next part and says whether others can follow.
    fn add(&mut self, values: &mut Pieces<'_>) -> OmResult<bool> {
        let (part, size) = (values.u16()?, values.u16()?);
        match part {
            0x00 => return Ok(false),
            // This one says something else in the place of its size.
            0x13 => {
                if size != 0 {
                    self.list = Some(self.read_list(values)?);
                }
                return Ok(true);
            }
            _ => {}
        }
        let mut data = Pieces::new(values.take(size.into())?);
        match part {
            0x15 => {
                (self.kind, self.id) = (data.u16()?, data.u16()?);
                self.flags = data.u16()?;
            }
            // The size of a formula is the size of its part.
            0x04 => self.macro_name = whole_formula(data)?,
            0x0E | 0x14 => self.linked_cell = whole_formula(data)?,
            0x08 => self.picture_flags = data.u16()?,
            0x09 => self.embedded = Some(Embedded::read(data, self.picture_flags)?),
            0x0C => {
                data.skip(4)?;
                let mut next = || data.u16().map(u16::cast_signed);
                self.scroll = Some(Scroll {
                    values: [next()?, next()?, next()?, next()?, next()?],
                    is_horizontal: next()? != 0,
                    width: next()?,
                    flags: data.u16()?,
                });
            }
            0x0F => {
                let key = data.u16()?;
                data.skip(2)?;
                self.group_box = Some((key, data.u16()? & 1 != 0));
            }
            0x10 => self.edit = Some([data.u16()?, data.u16()?, data.u16()?]),
            0x11 => {
                data.skip(2)?;
                self.is_first_button = data.u16()? != 0;
            }
            0x12 => {
                let (state, key) = (data.u16()?, data.u16()?);
                data.skip(2)?;
                self.check = Some((state, key, data.u16()? & 1 != 0));
            }
            _ => {}
        }
        Ok(true)
    }

    fn read_list(&self, values: &mut Pieces<'_>) -> OmResult<List> {
        let range = formula(values)?;
        let (count, selected) = (values.u16()?, values.u16()?);
        let (flags, class) = (values.u8()?, values.u8()?);
        values.skip(2)?;
        let mut list = List {
            range,
            selected,
            flags,
            class,
            ..List::default()
        };
        if self.kind == object::DROP_DOWN {
            list.drop = Some((values.u16()? & 3, values.u16()?));
            values.skip(2)?;
            let start = values.rest().len();
            values.text()?;
            if !(start - values.rest().len()).is_multiple_of(2) {
                values.skip(1)?;
            }
        }
        if flags & 2 != 0 {
            for _ in 0..count {
                list.items.push(values.text()?);
            }
        }
        if flags >> 4 & 3 != 0 {
            let choices = values.take(count.into())?;
            list.choices = choices.iter().map(|choice| *choice != 0).collect();
        }
        Ok(list)
    }
}

fn whole_formula(data: Pieces<'_>) -> OmResult<Option<Tokens>> {
    let size = u16::try_from(data.rest().len()).unwrap_or(u16::MAX);
    let data = [&size.to_le_bytes()[..], data.rest()].concat();
    formula(&mut Pieces::new(&data))
}

/// The token for an object that is in the file.
const IS_EMBEDDED: u8 = 0x02;

impl Embedded {
    fn read(mut data: Pieces<'_>, flags: u16) -> OmResult<Self> {
        let mut embedded = Self::default();
        let size = usize::from(data.u16()?);
        let mut inside = Pieces::new(data.take(size)?);
        if size > 0 {
            let count = usize::from(inside.u16()? & 0x7FFF);
            inside.skip(4)?;
            let tokens = inside.take(count)?;
            if tokens.first() != Some(&IS_EMBEDDED) {
                embedded.formula = Some(tokens.to_vec());
                return Ok(embedded);
            }
            // The name of its class is missing sometimes.
            if inside.skip(1).is_ok() {
                let length = usize::from(inside.u8().unwrap_or(0));
                if length > 0 && inside.skip(1).is_ok() {
                    embedded.class = inside.text_of(length).unwrap_or_default();
                }
            }
        }
        embedded.place = Some(data.u32()?);
        if flags & super::embedded::IS_IN_STREAM != 0 {
            embedded.size = data.u32()?;
        }
        if flags & super::embedded::IS_CONTROL != 0 {
            let size = data.u32().unwrap_or(0) as usize;
            embedded.license = data.take(size).unwrap_or_default().to_vec();
            embedded.linked_cell = formula(&mut data).unwrap_or_default();
            embedded.list_range = formula(&mut data).unwrap_or_default();
        }
        Ok(embedded)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn words(numbers: &[u16]) -> Vec<u8> {
        let bytes = numbers.iter().flat_map(|number| number.to_le_bytes());
        bytes.collect()
    }

    fn read(kind: u16, parts: &[&[u16]]) -> Object {
        let common = [&[0x15, 0x12, kind, 7, 0x4111][..], &[0; 6]].concat();
        let data = [&common, &parts.concat()[..], &[0, 0]].concat();
        Object::read(Pieces::new(&words(&data)))
    }

    #[test]
    fn each_kind_of_control_has_its_settings() {
        let button = read(object::RADIO, &[&[0x11, 4, 9, 1], &[0x12, 8, 2, 65, 0, 3]]);
        assert_eq!((button.id, button.is_automatic()), (7, true));
        assert!(button.is_first_button && button.is_control() && button.has_control_info());
        assert_eq!(button.check, Some((2, 65, true)));

        let frame = read(object::GROUP_BOX, &[&[0x0F, 6, 66, 0, 2]]);
        assert_eq!(frame.group_box, Some((66, false)));
        let edit = read(object::EDIT, &[&[0x10, 8, 1, 0, 1, 0]]);
        assert_eq!(edit.edit, Some([1, 0, 1]));

        // Below zero, and lying.
        let below = (-5_i16).cast_unsigned();
        let scroll = [0x0C, 20, 0, 0, below, below, 5, 1, 2, 1, 16, 9];
        let scroll = read(object::SCROLL_BAR, &[&scroll]).scroll.expect("scroll");
        assert_eq!(scroll.values, [-5, -5, 5, 1, 2]);
        assert!(scroll.is_horizontal);
        assert_eq!((scroll.width, scroll.flags), (16, 9));

        // A part that is cut ends the object, and what came before it stays.
        let cut = read(object::RADIO, &[&[0x12, 8, 1, 0, 0, 0], &[0x11, 40]]);
        assert_eq!(cut.check, Some((1, 0, false)));
        assert!(!cut.is_first_button);
    }

    #[test]
    fn lists_have_their_items_and_what_is_selected() {
        let items = [[1, 0].as_slice(), b"\0A", &[1, 0], b"\0B"].concat();
        let start = words(&[0x15, 0x12, object::LIST, 1, 0, 0, 0, 0, 0, 0, 0]);
        // No cells, two lines, and more than one of them can be selected.
        let list = words(&[0x13, 0x1FEE, 0, 2, 1, 0x12, 0]);
        let data = [&start[..], &list, &items, &[0, 1], &[0; 4]].concat();
        let list = Object::read(Pieces::new(&data)).list.expect("a list");
        assert_eq!((list.range, list.selected, list.drop), (None, 1, None));
        assert_eq!(list.items, ["A", "B"]);
        assert_eq!(list.choices, [false, true]);
    }
}
