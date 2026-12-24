//! The part of a worksheet around its cells.

use memchr::{memchr, memmem};
use std::borrow::Cow;

/// The worksheet without what is inside its `sheetData`, for readers of the elements around it. In
/// a large worksheet almost every byte is a cell, and each of those readers walks the whole part.
///
/// A part whose cells cannot be told from the rest without parsing it is returned as it is.
pub(crate) fn outside_sheet_data(xml: &[u8]) -> Cow<'_, [u8]> {
    match sheet_data_content(xml) {
        Some((start, end)) => Cow::Owned([&xml[..start], &xml[end..]].concat()),
        None => Cow::Borrowed(xml),
    }
}

fn sheet_data_content(xml: &[u8]) -> Option<(usize, usize)> {
    const OPEN: &[u8] = b"<sheetData";
    const CLOSE: &[u8] = b"</sheetData>";
    let open = memmem::find(xml, OPEN)?;
    let start = open + memchr(b'>', &xml[open..])? + 1;
    if xml[..start].ends_with(b"/>") || !matches!(xml[open + OPEN.len()], b'>' | b' ') {
        return None;
    }
    let end = start + memmem::find(&xml[start..], CLOSE)?;
    // A comment or CDATA section around the cells can hold either tag.
    let is_plain = |outside: &[u8]| memmem::find(outside, b"<!").is_none();
    let is_only_one = memmem::find(&xml[end + CLOSE.len()..], CLOSE).is_none();
    (is_only_one && is_plain(&xml[..start]) && is_plain(&xml[end..])).then_some((start, end))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn outside(xml: &str) -> String {
        String::from_utf8(outside_sheet_data(xml.as_bytes()).into_owned()).unwrap()
    }

    #[test]
    fn only_the_cells_are_left_out() {
        assert_eq!(
            outside("<worksheet><sheetData><row r=\"1\"/></sheetData><hyperlinks/></worksheet>"),
            "<worksheet><sheetData></sheetData><hyperlinks/></worksheet>"
        );
        for whole in [
            "<worksheet><sheetData/><hyperlinks/></worksheet>",
            "<x:worksheet><x:sheetData><x:row/></x:sheetData></x:worksheet>",
            "<worksheet><!-- <sheetData> --><hyperlinks/><sheetData></sheetData></worksheet>",
            "<worksheet><sheetData></sheetData><hyperlinks/><sheetData></sheetData></worksheet>",
            "<worksheet><sheetData><row/>",
            "<worksheet><sheetDataX></sheetData></worksheet>",
        ] {
            assert_eq!(outside(whole), whole);
        }
    }
}
