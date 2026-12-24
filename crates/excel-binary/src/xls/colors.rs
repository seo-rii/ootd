//! The colors of shapes and controls. Cells keep the numbers of their colors, but DrawingML has
//! no numbers, so these become what the colors are.

use super::art::{Properties, property};

/// Red, green, and blue.
pub(super) type Rgb = [u8; 3];

/// The colors that no palette can change.
pub(super) const FIXED_COLORS: [Rgb; 8] = [
    [0, 0, 0],
    [0xFF, 0xFF, 0xFF],
    [0xFF, 0, 0],
    [0, 0xFF, 0],
    [0, 0, 0xFF],
    [0xFF, 0xFF, 0],
    [0xFF, 0, 0xFF],
    [0, 0xFF, 0xFF],
];

/// The colors from the number 8 on where a workbook does not have its own ([MS-XLS] 2.5.161).
const USUAL_COLORS: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000,
    0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366,
    0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00,
    0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99,
    0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900,
    0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366,
    0x333399, 0x333333,
];

/// The color with a number. `palette` are those from the number 8 on, if the workbook has them.
pub(super) fn numbered(index: u16, palette: &[Rgb]) -> Rgb {
    let place = usize::from(index);
    if let Some(color) = FIXED_COLORS.get(place) {
        return *color;
    }
    if let Some(color) = palette.get(place - 8) {
        return *color;
    }
    if let Some(color) = USUAL_COLORS.get(place - 8) {
        let [_, red, green, blue] = color.to_be_bytes();
        return [red, green, blue];
    }
    match index {
        // The backgrounds of windows and charts, of buttons, and of notes.
        0x41 | 0x4E => [0xFF; 3],
        0x43 => [0xF0; 3],
        0x44 => [0xA0; 3],
        0x50 => [0xFF, 0xFF, 0xE1],
        _ => [0; 3],
    }
}

/// The colors that Windows has for its own windows, by their numbers.
fn system(index: u16) -> Rgb {
    match index {
        0 | 10 | 11 | 22 => [0xC8; 3],
        2 | 13 => [0x33, 0x99, 0xFF],
        3 => [0xBF, 0xCD, 0xDB],
        4 | 15 => [0xF0; 3],
        5 | 14 | 20 => [0xFF; 3],
        12 => [0xAB; 3],
        16 | 17 => [0xA0; 3],
        21 => [0x69; 3],
        24 => [0xFF, 0xFF, 0xE1],
        _ => [0; 3],
    }
}

/// The properties of a shape with those that it leaves to the workbook.
#[derive(Clone, Copy)]
pub(super) struct Look<'a> {
    pub properties: &'a Properties,
    pub defaults: &'a Properties,
    pub palette: &'a [Rgb],
}

impl Look<'_> {
    pub fn get(&self, number: u16) -> Option<u32> {
        let own = self.properties.get(number);
        own.or_else(|| self.defaults.get(number))
    }

    /// A property, or what it is where nobody gives it.
    pub fn number(&self, number: u16, usual: i32) -> i32 {
        self.get(number).map_or(usual, u32::cast_signed)
    }

    pub fn flag(&self, number: u16, bit: u32, usual: bool) -> bool {
        let own = self.properties.flag(number, bit);
        let given = own.or_else(|| self.defaults.flag(number, bit));
        given.unwrap_or(usual)
    }

    /// The color in a property, where there is one.
    pub fn color(&self, number: u16) -> Option<Rgb> {
        self.resolve(self.raw_color(number), 0)
    }

    /// A color as properties have it ([MS-ODRAW] 2.2.2), before anyone looks up what it is.
    pub fn raw_color(&self, number: u16) -> u32 {
        let usual = match number {
            property::FILL_COLOR | property::FILL_BACK_COLOR => 0x00FF_FFFF,
            property::SHADOW_COLOR => 0x0080_8080,
            property::TRANSPARENT => u32::MAX,
            _ => 0,
        };
        self.get(number).unwrap_or(usual)
    }

    /// What a color is. It can depend on another one of the same shape.
    pub fn resolve(&self, value: u32, depth: usize) -> Option<Rgb> {
        let [red, green, blue, flags] = value.to_le_bytes();
        if flags == 0xFF || depth > 4 {
            return None;
        }
        if flags & 0x08 != 0 {
            return Some(numbered(u16::from(red), self.palette));
        }
        if flags & 0x10 == 0 {
            // A number of the palette of Windows says nothing here.
            return (flags & 0x01 == 0).then_some([red, green, blue]);
        }
        let index = u16::from_le_bytes([red, green]);
        let of = |number: u16| self.resolve(self.raw_color(number), depth + 1);
        let has_line = self.flag(property::LINE_BOOLEANS, 3, true);
        let has_fill = self.flag(property::FILL_BOOLEANS, 4, true);
        let color = match index & 0xFF {
            0xF0 => of(property::FILL_COLOR)?,
            0xF1 if has_line => of(property::LINE_COLOR)?,
            0xF1 => of(property::FILL_COLOR)?,
            0xF2 => of(property::LINE_COLOR)?,
            0xF3 => of(property::SHADOW_COLOR)?,
            0xF5 => of(property::FILL_BACK_COLOR)?,
            0xF7 if has_fill => of(property::FILL_COLOR)?,
            0xF7 => of(property::LINE_COLOR)?,
            0xF4 | 0xF6 | 0xF8..=0xFF => return None,
            other => system(other),
        };
        Some(modified(color, index, blue))
    }
}

/// A color after what its number says to do with it.
fn modified(color: Rgb, index: u16, level: u8) -> Rgb {
    let mut color = color;
    if index & 0x8000 != 0 {
        let [red, green, blue] = color.map(u32::from);
        let gray = (red * 77 + green * 150 + blue * 29) >> 8;
        color = [u8::try_from(gray).unwrap_or(0xFF); 3];
    }
    let part = |value: u8| {
        let product = u16::from(value) * u16::from(level) / 0xFF;
        u8::try_from(product).unwrap_or(0xFF)
    };
    color = color.map(|value| match index >> 8 & 0x0F {
        1 => part(value),
        2 => 0xFF - part(0xFF - value),
        3 => value.saturating_add(level),
        4 => value.saturating_sub(level),
        5 => level.saturating_sub(value),
        6 if value < level => 0,
        6 => 0xFF,
        _ => value,
    });
    if index & 0x2000 != 0 {
        color = color.map(|value| !value);
    }
    if index & 0x4000 != 0 {
        color = color.map(|value| value ^ 0x80);
    }
    color
}

/// Six digits, as DrawingML has a color.
pub(super) fn hexadecimal([red, green, blue]: Rgb) -> String {
    format!("{red:02X}{green:02X}{blue:02X}")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn colors_have_numbers_and_depend_on_each_other() {
        let own = [[1, 2, 3]];
        assert_eq!(numbered(8, &own), [1, 2, 3]);
        assert_eq!(numbered(25, &own), [0x99, 0x33, 0x66]);
        assert_eq!(numbered(2, &own), [0xFF, 0, 0]);
        assert_eq!(numbered(65, &[]), [0xFF; 3]);
        assert_eq!(numbered(64, &[]), [0; 3]);

        let properties = Properties::from_values(&[
            (property::FILL_COLOR, 0x0800_000A),
            (property::LINE_COLOR, 0x0030_2010),
            (property::FILL_BACK_COLOR, 0x1080_01F0),
            (property::SHADOW_COLOR, 0xFF00_0000),
        ]);
        let defaults = Properties::from_values(&[(property::TRANSPARENT, 0x1000_0005)]);
        let look = Look {
            properties: &properties,
            defaults: &defaults,
            palette: &[],
        };
        assert_eq!(look.color(property::FILL_COLOR), Some([0xFF, 0, 0]));
        assert_eq!(look.color(property::LINE_COLOR), Some([0x10, 0x20, 0x30]));
        assert_eq!(look.color(property::FILL_BACK_COLOR), Some([0x80, 0, 0]));
        assert_eq!(look.color(property::SHADOW_COLOR), None);
        assert_eq!(look.color(property::TRANSPARENT), Some([0xFF; 3]));
        // Lighter by half, reversed, and black or white.
        for (color, expected) in [
            (0x1080_02F2, [0x88, 0x90, 0x98]),
            (0x1000_20F2, [0xEF, 0xDF, 0xCF]),
            (0x1020_06F2, [0, 0xFF, 0xFF]),
            (0x1010_03F2, [0x20, 0x30, 0x40]),
        ] {
            assert_eq!(look.resolve(color, 0), Some(expected), "{color:08X}");
        }
        assert_eq!(hexadecimal([1, 0xAB, 0]), "01AB00");
    }
}
