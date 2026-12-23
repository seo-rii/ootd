//! Colors as styles and rules name them.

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
