//! Colors of a workbook as red, green, and blue.

use super::super::{StylesheetSummary, ThemePartSummary, WorkbookSupportParts};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ColorBase {
    Automatic,
    /// `0xRRGGBB`.
    Rgb(u32),
    /// A place in the theme: the light and dark pairs, six accents, and two hyperlinks.
    Theme(u32),
    /// A place in the palette.
    Indexed(u32),
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct StyleColor {
    pub base: ColorBase,
    /// `-1.0` is black and `1.0` white.
    pub tint: f64,
}

impl StyleColor {
    pub fn rgb(rgb: u32) -> Self {
        Self {
            base: ColorBase::Rgb(rgb),
            tint: 0.0,
        }
    }
}

/// The palette that `indexed` and `ColorIndex` number, from index 8 on. The first eight entries
/// repeat the next eight.
const PALETTE: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000,
    0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366,
    0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00,
    0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99,
    0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900,
    0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366,
    0x333399, 0x333333,
];

/// The colors of the Office 2007 theme, which a workbook without a theme takes, in the order that
/// `theme` numbers them.
const DEFAULT_THEME: [u32; 12] = [
    0xFFFFFF, 0x000000, 0xEEECE1, 0x1F497D, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6,
    0xF79646, 0x0000FF, 0x800080,
];

const THEME_NAMES: [&str; 12] = [
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

/// The theme and palette of a workbook.
pub struct WorkbookColors {
    theme: [u32; 12],
    palette: [u32; 56],
    has_own_palette: bool,
}

impl Default for WorkbookColors {
    fn default() -> Self {
        Self {
            theme: DEFAULT_THEME,
            palette: PALETTE,
            has_own_palette: false,
        }
    }
}

impl WorkbookColors {
    pub fn new(support_parts: &WorkbookSupportParts) -> Self {
        let mut colors = Self::default();
        if let Some(theme) = support_parts
            .theme_part_uris
            .first()
            .and_then(|part_uri| support_parts.theme_summaries.get(part_uri))
        {
            colors.read_theme(theme);
        }
        if let Some(styles) = &support_parts.styles_summary {
            colors.read_palette(styles);
        }
        colors
    }

    fn read_theme(&mut self, theme: &ThemePartSummary) {
        let entries = theme
            .color_scheme_child_names
            .iter()
            .zip(&theme.color_scheme_child_nested_attr_maps);
        for (name, attributes) in entries {
            let place = THEME_NAMES.iter().position(|known| name == known);
            let rgb = attributes.first().and_then(|attributes| {
                // A system color also names what it was when the file was saved.
                let value = attributes.get("lastClr").or(attributes.get("val"))?;
                u32::from_str_radix(value, 16).ok()
            });
            if let (Some(place), Some(rgb)) = (place, rgb) {
                self.theme[place] = rgb & 0x00FF_FFFF;
            }
        }
    }

    pub(super) fn read_palette(&mut self, styles: &StylesheetSummary) {
        let Some(index) = styles
            .colors_child_names
            .iter()
            .position(|name| name == "indexedColors")
        else {
            return;
        };
        let Some(entries) = styles.colors_nested_child_attr_maps.get(index) else {
            return;
        };
        for (place, entry) in entries.iter().enumerate().skip(8).take(PALETTE.len()) {
            let rgb = entry
                .get("rgb")
                .and_then(|rgb| u32::from_str_radix(rgb, 16).ok());
            if let Some(rgb) = rgb {
                self.palette[place - 8] = rgb & 0x00FF_FFFF;
            }
        }
        self.has_own_palette = self.palette != PALETTE;
    }

    /// What a color looks like, or `None` when that is left to the system.
    pub fn rgb(&self, color: &StyleColor) -> Option<u32> {
        let base = match color.base {
            ColorBase::Automatic => return None,
            ColorBase::Rgb(rgb) => rgb,
            ColorBase::Theme(place) => *self.theme.get(place as usize)?,
            ColorBase::Indexed(index @ 0..8) => self.palette[index as usize],
            ColorBase::Indexed(index) => *self.palette.get(index as usize - 8)?,
        };
        Some(tinted(base, color.tint))
    }

    /// The color of a palette entry, which `ColorIndex` numbers from 1.
    pub fn palette_color(&self, color_index: u32) -> Option<u32> {
        self.palette
            .get((color_index as usize).checked_sub(1)?)
            .copied()
    }

    /// The `ColorIndex` of the palette entry closest to a color.
    pub fn closest_color_index(&self, rgb: u32) -> u32 {
        let channels = |rgb: u32| [16, 8, 0].map(|shift| i64::from(rgb >> shift & 0xFF));
        let distance = |entry: &u32| {
            channels(*entry)
                .iter()
                .zip(channels(rgb))
                .map(|(left, right)| (left - right).pow(2))
                .sum::<i64>()
        };
        let closest = (0..self.palette.len())
            .min_by_key(|index| distance(&self.palette[*index]))
            .unwrap_or(0);
        closest as u32 + 1
    }

    /// A color that means the same in a workbook with another palette.
    pub(super) fn portable(&self, color: &StyleColor) -> StyleColor {
        match color.base {
            ColorBase::Indexed(_) if self.has_own_palette => match self.rgb(color) {
                Some(rgb) => StyleColor::rgb(rgb),
                None => *color,
            },
            _ => *color,
        }
    }
}

/// A color made darker or lighter as Excel does it: on hue, lightness, and saturation in steps of
/// 1/240, which is what makes its results differ from a floating-point conversion by one.
fn tinted(rgb: u32, tint: f64) -> u32 {
    const STEPS: i64 = 240;
    const FULL: i64 = 255;
    if tint == 0.0 {
        return rgb;
    }
    let tint = tint.clamp(-1.0, 1.0);
    let [red, green, blue] = [16, 8, 0].map(|shift| i64::from(rgb >> shift & 0xFF));
    let (high, low) = (red.max(green).max(blue), red.min(green).min(blue));
    let sum = high + low;
    let range = high - low;
    let lightness = (sum * STEPS + FULL) / (2 * FULL);
    let changed = if tint < 0.0 {
        lightness as f64 * (1.0 + tint)
    } else {
        lightness as f64 * (1.0 - tint) + STEPS as f64 * tint
    } as i64;
    if range == 0 {
        let gray = ((changed * FULL + STEPS / 2) / STEPS) as u32;
        return gray << 16 | gray << 8 | gray;
    }
    let saturation = if lightness <= STEPS / 2 {
        (range * STEPS + sum / 2) / sum
    } else {
        (range * STEPS + (2 * FULL - sum) / 2) / (2 * FULL - sum)
    };
    let distance = |channel: i64| ((high - channel) * (STEPS / 6) + range / 2) / range;
    let hue = if red == high {
        distance(blue) - distance(green)
    } else if green == high {
        STEPS / 3 + distance(red) - distance(blue)
    } else {
        2 * STEPS / 3 + distance(green) - distance(red)
    };
    let upper = if changed <= STEPS / 2 {
        (changed * (STEPS + saturation) + STEPS / 2) / STEPS
    } else {
        changed + saturation - (changed * saturation + STEPS / 2) / STEPS
    };
    let lower = 2 * changed - upper;
    let channel = |hue: i64| {
        let hue = hue.rem_euclid(STEPS);
        let ramp = |steps: i64| lower + ((upper - lower) * steps + STEPS / 12) / (STEPS / 6);
        let value = if hue < STEPS / 6 {
            ramp(hue)
        } else if hue < STEPS / 2 {
            upper
        } else if hue < STEPS * 2 / 3 {
            ramp(STEPS * 2 / 3 - hue)
        } else {
            lower
        };
        ((value * FULL + STEPS / 2) / STEPS).clamp(0, FULL) as u32
    };
    channel(hue + STEPS / 3) << 16 | channel(hue) << 8 | channel(hue - STEPS / 3)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tints_give_the_colors_of_excels_palette() {
        const TINTS: [f64; 5] = [
            0.7999816888943144,
            0.5999938962981048,
            0.3999755851924192,
            -0.249977111117893,
            -0.499984740745262,
        ];
        for (base, shades) in [
            (0x4F81BD, [0xDCE6F1, 0xB8CCE4, 0x95B3D7, 0x366092, 0x244062]),
            (0x1F497D, [0xC5D9F1, 0x8DB4E2, 0x538DD5, 0x16365C, 0x0F243E]),
            (0xC0504D, [0xF2DCDB, 0xE6B8B7, 0xDA9694, 0x963634, 0x632523]),
            (0x5B9BD5, [0xDDEBF7, 0xBDD7EE, 0x9BC2E6, 0x2F75B5, 0x1F4E78]),
        ] {
            assert_eq!(TINTS.map(|tint| tinted(base, tint)), shades);
        }
        assert_eq!(
            [
                -0.0499893185216834,
                -0.149998474074526,
                -0.349986266670736,
                -0.499984740745262
            ]
            .map(|tint| tinted(0xFFFFFF, tint)),
            [0xF2F2F2, 0xD9D9D9, 0xA6A6A6, 0x808080]
        );
        assert_eq!(tinted(0x123456, 0.0), 0x123456);
        assert_eq!(
            [-1.0, 1.0].map(|tint| tinted(0x4F81BD, tint)),
            [0, 0xFFFFFF]
        );
    }
}
