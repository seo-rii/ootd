//! Links that lead from cells to files, pages, addresses, and other cells.

use crate::rules::{intersection, without};
use crate::{WorksheetData, WorksheetStructuralOwners};
use office_common::{Rect, StructuralShift};

/// One link and the cells that have it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Hyperlink {
    /// Tells the links and notes of a worksheet apart while they move and change.
    pub key: u32,
    pub range: Rect,
    /// The file, the page, or the mailbox, or nothing for a place in this workbook.
    pub address: String,
    /// The place in the file, the page, or this workbook.
    pub sub_address: String,
    pub screen_tip: String,
    /// The text of the cell when the link was made, which files repeat.
    pub display: Option<String>,
    /// The relationship that has the address in the worksheet's source.
    pub relationship_id: Option<String>,
    /// The element that it was read from.
    pub source: Option<Vec<u8>>,
}

impl Hyperlink {
    pub fn new(range: Rect, address: &str, sub_address: &str) -> Self {
        Self {
            key: 0,
            range,
            address: address.to_string(),
            sub_address: sub_address.to_string(),
            screen_tip: String::new(),
            display: None,
            relationship_id: None,
            source: None,
        }
    }

    /// The link for other cells, which has nothing of the source any more.
    fn copied_to(&self, range: Rect) -> Self {
        Self {
            key: 0,
            range,
            relationship_id: None,
            source: None,
            ..self.clone()
        }
    }
}

/// The part of a copied rectangle in its destination.
pub(crate) fn copied_rect(range: Rect, source: Rect, target: Rect, transpose: bool) -> Rect {
    let (row, col) = (
        range.row_first - source.row_first,
        range.col_first - source.col_first,
    );
    let (height, width) = (range.height() - 1, range.width() - 1);
    let (row, col, height, width) = if transpose {
        (col, row, width, height)
    } else {
        (row, col, height, width)
    };
    Rect {
        row_first: target.row_first + row,
        row_last: target.row_first + row + height,
        col_first: target.col_first + col,
        col_last: target.col_first + col + width,
    }
}

impl WorksheetStructuralOwners {
    /// A key that no link or note of the worksheet has had.
    pub(crate) fn next_annotation_key(&mut self) -> u32 {
        self.last_annotation += 1;
        self.last_annotation
    }

    /// Gives the links and notes that were just read their keys.
    pub fn number_annotations(&mut self) {
        for index in 0..self.hyperlinks.len() {
            self.hyperlinks[index].key = self.next_annotation_key();
        }
        for index in 0..self.notes.len() {
            self.notes[index].key = self.next_annotation_key();
        }
    }

    /// Keeps the keys of the links and notes that a save wrote for those that were read back.
    pub(crate) fn keep_annotation_keys(&mut self, old: &Self) {
        self.last_annotation = self.last_annotation.max(old.last_annotation);
        for index in 0..self.hyperlinks.len() {
            let range = self.hyperlinks[index].range;
            let old = old.hyperlinks.iter().find(|link| link.range == range);
            self.hyperlinks[index].key = match old {
                Some(old) => old.key,
                None => self.next_annotation_key(),
            };
        }
        for index in 0..self.notes.len() {
            let cell = self.notes[index].cell;
            let old = old.notes.iter().find(|note| note.cell == cell);
            self.notes[index].key = match old {
                Some(old) => old.key,
                None => self.next_annotation_key(),
            };
        }
    }
}

impl WorksheetData {
    pub fn hyperlinks(&self) -> &[Hyperlink] {
        &self.structural_owners.hyperlinks
    }

    pub fn hyperlink(&self, key: u32) -> Option<&Hyperlink> {
        self.hyperlinks().iter().find(|link| link.key == key)
    }

    /// The links that share a cell with the areas, in their order.
    pub fn hyperlinks_of(&self, areas: &[Rect]) -> Vec<&Hyperlink> {
        self.hyperlinks()
            .iter()
            .filter(|link| areas.iter().any(|area| link.range.overlaps(area)))
            .collect()
    }

    /// Gives cells a link in place of the ones that they have, and returns its key.
    pub fn add_hyperlink(&mut self, mut link: Hyperlink) -> u32 {
        self.clear_hyperlinks(&[link.range]);
        let owners = &mut self.structural_owners;
        link.key = owners.next_annotation_key();
        let key = link.key;
        owners.hyperlinks.push(link);
        self.hyperlinks_changed(true);
        key
    }

    /// Puts a link in the place of the one that has its key. False where nothing changed.
    pub fn replace_hyperlink(&mut self, mut link: Hyperlink) -> bool {
        let links = &mut self.structural_owners.hyperlinks;
        let Some(old) = links.iter_mut().find(|old| old.key == link.key) else {
            return false;
        };
        if *old == link {
            return false;
        }
        if old.address != link.address {
            link.relationship_id = None;
        }
        *old = link;
        self.hyperlinks_changed(true)
    }

    /// Takes the links off the cells of the areas. What is left of a link stays, as several links
    /// if need be.
    pub fn clear_hyperlinks(&mut self, areas: &[Rect]) -> bool {
        let owners = &mut self.structural_owners;
        let is_met = |link: &Hyperlink| areas.iter().any(|area| link.range.overlaps(area));
        if !owners.hyperlinks.iter().any(is_met) {
            return false;
        }
        for mut link in std::mem::take(&mut owners.hyperlinks) {
            if !is_met(&link) {
                owners.hyperlinks.push(link);
                continue;
            }
            for (index, range) in without(&[link.range], areas).into_iter().enumerate() {
                if index > 0 {
                    link.key = owners.next_annotation_key();
                    link.source = None;
                }
                owners.hyperlinks.push(Hyperlink {
                    range,
                    ..link.clone()
                });
            }
        }
        self.hyperlinks_changed(true)
    }

    /// The links that the cells of `source` have after a copy to `target`.
    pub fn copied_hyperlinks(&self, source: Rect, target: Rect, transpose: bool) -> Vec<Hyperlink> {
        self.hyperlinks()
            .iter()
            .filter_map(|link| {
                let range = intersection(link.range, source)?;
                Some(link.copied_to(copied_rect(range, source, target, transpose)))
            })
            .collect()
    }

    /// Puts the links of copied cells in the place of those that the cells of the areas have.
    pub fn put_hyperlinks(&mut self, areas: &[Rect], links: Vec<Hyperlink>) -> bool {
        let mut changed = self.clear_hyperlinks(areas);
        for link in &links {
            for range in areas
                .iter()
                .filter_map(|area| intersection(link.range, *area))
            {
                self.add_hyperlink(link.copied_to(range));
                changed = true;
            }
        }
        changed
    }

    /// Moves the links of cells that are cut to where these go on the same worksheet. They come in
    /// the place of the links that the cells there have.
    pub fn cut_hyperlinks(&mut self, source: Rect, target: Rect) -> bool {
        let mut kept = self.structural_owners.hyperlinks.clone();
        let is_met = |link: &Hyperlink| link.range.overlaps(&source);
        if !kept.iter().any(is_met) {
            return self.clear_hyperlinks(&[target]);
        }
        // What goes along keeps its key, and what stays of the same link gets another one.
        let mut moved = Vec::new();
        for link in &mut kept {
            if let Some(range) = intersection(link.range, source) {
                let left = link.range != range;
                moved.push(Hyperlink {
                    range: copied_rect(range, source, target, false),
                    source: link.source.clone().filter(|_| !left),
                    ..link.clone()
                });
            }
        }
        self.clear_hyperlinks(&[source, target]);
        let owners = &mut self.structural_owners;
        for index in 0..owners.hyperlinks.len() {
            let key = owners.hyperlinks[index].key;
            if moved.iter().any(|link| link.key == key) {
                owners.hyperlinks[index].key = owners.next_annotation_key();
            }
        }
        owners.hyperlinks.extend(moved);
        self.hyperlinks_changed(true)
    }

    /// Moves links to where their cells go. `moved` tells the new range of one, or nothing where
    /// it stays.
    pub fn move_hyperlinks(&mut self, moved: impl Fn(Rect) -> Option<Rect>) -> bool {
        let mut changed = false;
        for link in &mut self.structural_owners.hyperlinks {
            if let Some(range) = moved(link.range) {
                changed |= range != link.range;
                link.range = range;
            }
        }
        self.hyperlinks_changed(changed)
    }

    /// Moves links and notes with their cells, and takes those on deleted cells away. The source
    /// follows on its own, unless a link comes apart or a threaded comment goes.
    pub(crate) fn shift_annotations(&mut self, shift: StructuralShift) {
        let owners = &mut self.structural_owners;
        let mut is_split = false;
        for mut link in std::mem::take(&mut owners.hyperlinks) {
            for (index, range) in shift.shift_rect_split(link.range).into_iter().enumerate() {
                if index > 0 {
                    is_split = true;
                    link.key = owners.next_annotation_key();
                    link.source = None;
                }
                owners.hyperlinks.push(Hyperlink {
                    range,
                    ..link.clone()
                });
            }
        }
        let mut loses_thread = false;
        owners
            .notes
            .retain_mut(|note| match shift.shift_cell(note.cell) {
                Some(cell) => {
                    note.cell = cell;
                    true
                }
                None => {
                    loses_thread |= note.is_threaded;
                    false
                }
            });
        owners.notes.sort_by_key(|note| note.cell);
        self.hyperlinks_changed(is_split);
        self.notes_changed(loses_thread);
    }

    fn hyperlinks_changed(&mut self, changed: bool) -> bool {
        if changed {
            self.layout_changes.hyperlinks = true;
            self.dirty = true;
        }
        changed
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use office_common::StructuralAxis;

    fn rect(row_first: u32, col_first: u32, row_last: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }

    fn worksheet(ranges: &[Rect]) -> WorksheetData {
        let mut worksheet = WorksheetData::default();
        for (index, range) in ranges.iter().enumerate() {
            worksheet.structural_owners.hyperlinks.push(Hyperlink {
                relationship_id: Some(format!("rId{index}")),
                source: Some(b"<hyperlink/>".to_vec()),
                ..Hyperlink::new(*range, &format!("page{index}"), "")
            });
        }
        worksheet.structural_owners.number_annotations();
        worksheet
    }

    fn told(worksheet: &WorksheetData) -> Vec<(u32, &str, Rect)> {
        worksheet
            .hyperlinks()
            .iter()
            .map(|link| (link.key, link.address.as_str(), link.range))
            .collect()
    }

    #[test]
    fn a_link_comes_apart_around_cells_that_lose_it() {
        let mut worksheet = worksheet(&[rect(1, 1, 3, 1), rect(5, 1, 5, 1)]);
        assert!(!worksheet.clear_hyperlinks(&[rect(1, 2, 9, 2)]));
        assert!(!worksheet.layout_changes.hyperlinks);
        assert!(worksheet.clear_hyperlinks(&[rect(2, 1, 2, 1)]));
        assert_eq!(
            told(&worksheet),
            [
                (1, "page0", rect(1, 1, 1, 1)),
                (3, "page0", rect(3, 1, 3, 1)),
                (2, "page1", rect(5, 1, 5, 1)),
            ]
        );
        // Both parts have the address that the file has, and only one of them its element.
        let links = worksheet.hyperlinks();
        assert_eq!(links[1].relationship_id.as_deref(), Some("rId0"));
        assert!(links[0].source.is_some() && links[1].source.is_none());
        assert!(worksheet.layout_changes.hyperlinks && worksheet.dirty);
    }

    #[test]
    fn a_new_address_leaves_the_relationship_behind() {
        let mut worksheet = worksheet(&[rect(1, 1, 1, 1)]);
        let mut link = worksheet.hyperlinks()[0].clone();
        assert!(!worksheet.replace_hyperlink(link.clone()));
        link.screen_tip = "tip".to_string();
        assert!(worksheet.replace_hyperlink(link.clone()));
        assert!(worksheet.hyperlinks()[0].relationship_id.is_some());
        link.address = "elsewhere".to_string();
        assert!(worksheet.replace_hyperlink(link));
        assert_eq!(worksheet.hyperlinks()[0].relationship_id, None);
    }

    #[test]
    fn copies_have_the_part_of_a_link_that_was_copied() {
        let mut worksheet = worksheet(&[rect(1, 1, 3, 1), rect(7, 7, 7, 7)]);
        let copied = worksheet.copied_hyperlinks(rect(2, 1, 4, 2), rect(7, 6, 8, 8), true);
        assert_eq!(copied.len(), 1);
        assert_eq!(copied[0].range, rect(7, 6, 7, 7));
        assert!(worksheet.put_hyperlinks(&[rect(7, 6, 8, 8)], copied));
        assert_eq!(
            told(&worksheet),
            [
                (1, "page0", rect(1, 1, 3, 1)),
                (3, "page0", rect(7, 6, 7, 7)),
            ]
        );
        assert_eq!(worksheet.hyperlinks()[1].relationship_id, None);
    }

    #[test]
    fn a_link_keeps_its_key_when_its_cells_are_cut() {
        let mut worksheet = worksheet(&[
            rect(1, 1, 1, 1),
            rect(2, 1, 4, 1),
            rect(6, 1, 6, 1),
            rect(9, 9, 9, 9),
        ]);
        assert!(worksheet.cut_hyperlinks(rect(1, 1, 2, 1), rect(5, 1, 6, 1)));
        assert_eq!(
            told(&worksheet),
            [
                (5, "page1", rect(3, 1, 4, 1)),
                (4, "page3", rect(9, 9, 9, 9)),
                (1, "page0", rect(5, 1, 5, 1)),
                (2, "page1", rect(6, 1, 6, 1)),
            ]
        );
        // The cells go over some of themselves.
        assert!(worksheet.cut_hyperlinks(rect(5, 1, 6, 1), rect(4, 1, 5, 1)));
        assert_eq!(
            told(&worksheet),
            [
                (5, "page1", rect(3, 1, 3, 1)),
                (4, "page3", rect(9, 9, 9, 9)),
                (1, "page0", rect(4, 1, 4, 1)),
                (2, "page1", rect(5, 1, 5, 1)),
            ]
        );
        assert!(!worksheet.cut_hyperlinks(rect(20, 1, 20, 1), rect(21, 1, 21, 1)));
        assert!(worksheet.cut_hyperlinks(rect(20, 1, 20, 1), rect(9, 9, 9, 9)));
        assert_eq!(worksheet.hyperlinks().len(), 3);
    }

    #[test]
    fn links_follow_cells_that_move() {
        let mut worksheet = worksheet(&[rect(1, 1, 2, 2), rect(3, 1, 3, 1), rect(9, 1, 9, 1)]);
        let shift = |first, count, band| StructuralShift {
            axis: StructuralAxis::Rows,
            first,
            count,
            insert: false,
            band,
            until: None,
            grows_from: None,
        };
        worksheet.shift_annotations(shift(3, 2, None));
        assert_eq!(
            told(&worksheet),
            [
                (1, "page0", rect(1, 1, 2, 2)),
                (3, "page2", rect(7, 1, 7, 1)),
            ]
        );
        assert!(!worksheet.layout_changes.hyperlinks);
        // Only the first column moves up.
        worksheet.shift_annotations(shift(1, 1, Some((1, 1))));
        assert_eq!(
            told(&worksheet),
            [
                (1, "page0", rect(1, 1, 1, 1)),
                (4, "page0", rect(1, 2, 2, 2)),
                (3, "page2", rect(6, 1, 6, 1)),
            ]
        );
        assert!(worksheet.layout_changes.hyperlinks);
    }
}
