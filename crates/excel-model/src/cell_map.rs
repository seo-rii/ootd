//! The cells of a worksheet, in blocks that copies of the worksheet share.
//!
//! A copy of a workbook, for a save or to go back to when an edit fails, takes no more than a
//! list of its blocks. A block is copied when one of its cells changes in either of the two. Two
//! versions of a worksheet are compared the same way: blocks that they share are equal.

use super::CellData;
use office_common::Rect;
use std::cmp::Ordering;
use std::fmt;
use std::ops::{Bound, Index, RangeBounds};
use std::slice;
use std::sync::Arc;

/// The row and column of a cell, from one.
type Key = (u32, u32);
type Cell = (Key, CellData);

/// The most cells of a block.
const BLOCK_CELLS: usize = 128;
/// A block with fewer cells than this joins one next to it that has room.
const SMALL_BLOCK_CELLS: usize = BLOCK_CELLS / 4;

/// Cells by row and column, in the order of rows.
#[derive(Clone, Default)]
pub struct CellMap {
    /// In order, and none of them empty.
    blocks: Vec<Block>,
    len: usize,
}

#[derive(Clone)]
struct Block {
    first: Key,
    cells: Arc<Vec<Cell>>,
}

impl Block {
    fn new(cells: Vec<Cell>) -> Self {
        Self {
            first: cells[0].0,
            cells: Arc::new(cells),
        }
    }

    fn is_shared_with(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.cells, &other.cells)
    }

    fn position(&self, key: Key) -> Result<usize, usize> {
        self.cells.binary_search_by_key(&key, |(key, _)| *key)
    }
}

impl CellMap {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn len(&self) -> usize {
        self.len
    }

    pub fn is_empty(&self) -> bool {
        self.len == 0
    }

    /// The block that has a cell, if any has it.
    fn block_of(&self, key: Key) -> Option<usize> {
        self.blocks
            .partition_point(|block| block.first <= key)
            .checked_sub(1)
    }

    pub fn get(&self, key: &Key) -> Option<&CellData> {
        let block = &self.blocks[self.block_of(*key)?];
        let position = block.position(*key).ok()?;
        Some(&block.cells[position].1)
    }

    pub fn get_mut(&mut self, key: &Key) -> Option<&mut CellData> {
        let index = self.block_of(*key)?;
        let block = &mut self.blocks[index];
        let position = block.position(*key).ok()?;
        Some(&mut Arc::make_mut(&mut block.cells)[position].1)
    }

    pub fn contains_key(&self, key: &Key) -> bool {
        self.get(key).is_some()
    }

    /// Puts a cell in and returns the one that was there.
    pub fn insert(&mut self, key: Key, cell: CellData) -> Option<CellData> {
        let Some(index) = self.block_of(key) else {
            self.insert_before(0, 0, (key, cell));
            return None;
        };
        match self.blocks[index].position(key) {
            Ok(position) => {
                let cells = Arc::make_mut(&mut self.blocks[index].cells);
                Some(std::mem::replace(&mut cells[position].1, cell))
            }
            Err(position) => {
                self.insert_before(index, position, (key, cell));
                None
            }
        }
    }

    /// Puts a new cell into a block and returns where it is now.
    fn insert_before(&mut self, index: usize, position: usize, cell: Cell) -> (usize, usize) {
        self.len += 1;
        let Some(block) = self.blocks.get_mut(index) else {
            self.blocks.push(Block::new(vec![cell]));
            return (index, 0);
        };
        if block.cells.len() < BLOCK_CELLS {
            if position == 0 {
                block.first = cell.0;
            }
            Arc::make_mut(&mut block.cells).insert(position, cell);
            return (index, position);
        }
        // Cells that come in order fill their blocks.
        if position == BLOCK_CELLS {
            let has_room = |block: &Block| block.cells.len() < BLOCK_CELLS;
            if self.blocks.get(index + 1).is_some_and(has_room) {
                return self.insert_at(index + 1, 0, cell);
            }
            self.blocks.insert(index + 1, Block::new(vec![cell]));
            return (index + 1, 0);
        }
        let half = Arc::make_mut(&mut block.cells).split_off(BLOCK_CELLS / 2);
        self.blocks.insert(index + 1, Block::new(half));
        match position.checked_sub(BLOCK_CELLS / 2) {
            Some(position) if position > 0 => self.insert_at(index + 1, position, cell),
            _ => self.insert_at(index, position, cell),
        }
    }

    /// Puts a cell into a block that has room for it.
    fn insert_at(&mut self, index: usize, position: usize, cell: Cell) -> (usize, usize) {
        let block = &mut self.blocks[index];
        if position == 0 {
            block.first = cell.0;
        }
        Arc::make_mut(&mut block.cells).insert(position, cell);
        (index, position)
    }

    pub fn remove(&mut self, key: &Key) -> Option<CellData> {
        let index = self.block_of(*key)?;
        let block = &mut self.blocks[index];
        let position = block.position(*key).ok()?;
        self.len -= 1;
        if block.cells.len() == 1 {
            let block = self.blocks.remove(index);
            return Some(match Arc::try_unwrap(block.cells) {
                Ok(mut cells) => cells.remove(0).1,
                Err(cells) => cells[0].1.clone(),
            });
        }
        let cells = Arc::make_mut(&mut block.cells);
        let (_, removed) = cells.remove(position);
        block.first = cells[0].0;
        self.join_small_block(index);
        Some(removed)
    }

    /// Joins a block that has become small with one next to it.
    fn join_small_block(&mut self, index: usize) {
        let size = |index: usize| self.blocks.get(index).map(|block| block.cells.len());
        let Some(len) = size(index).filter(|len| *len < SMALL_BLOCK_CELLS) else {
            return;
        };
        let fits = |other: Option<usize>| other.is_some_and(|other| len + other <= BLOCK_CELLS / 2);
        let left = if fits(size(index + 1)) {
            index
        } else if index > 0 && fits(size(index - 1)) {
            index - 1
        } else {
            return;
        };
        let right = self.blocks.remove(left + 1);
        let right = Arc::try_unwrap(right.cells).unwrap_or_else(|shared| (*shared).clone());
        Arc::make_mut(&mut self.blocks[left].cells).extend(right);
    }

    /// The place of a cell, whether it is there or not.
    pub fn entry(&mut self, key: Key) -> CellEntry<'_> {
        CellEntry { map: self, key }
    }

    /// Puts the cells that `change` gives in the places of those it is asked about.
    pub fn update(&mut self, mut change: impl FnMut(&Key, &CellData) -> Option<CellData>) {
        for block in &mut self.blocks {
            for position in 0..block.cells.len() {
                let (key, cell) = &block.cells[position];
                if let Some(cell) = change(key, cell) {
                    Arc::make_mut(&mut block.cells)[position].1 = cell;
                }
            }
        }
    }

    /// Keeps the cells for which `keep` is true.
    pub fn retain(&mut self, mut keep: impl FnMut(&Key, &CellData) -> bool) {
        for block in &mut self.blocks {
            let kept = block.cells.iter().map(|(key, cell)| keep(key, cell));
            let kept: Vec<bool> = kept.collect();
            if kept.iter().all(|kept| *kept) {
                continue;
            }
            let mut kept = kept.into_iter();
            Arc::make_mut(&mut block.cells).retain(|_| kept.next().unwrap_or(true));
            if let Some((first, _)) = block.cells.first() {
                block.first = *first;
            }
        }
        self.blocks.retain(|block| !block.cells.is_empty());
        self.len = self.blocks.iter().map(|block| block.cells.len()).sum();
    }

    pub fn clear(&mut self) {
        *self = Self::default();
    }

    pub fn iter(&self) -> Cells<'_> {
        Cells {
            front: [].iter(),
            blocks: self.blocks.iter(),
            back: [].iter(),
        }
    }

    pub fn keys(&self) -> impl DoubleEndedIterator<Item = &Key> + Clone {
        self.iter().map(|(key, _)| key)
    }

    pub fn values(&self) -> impl DoubleEndedIterator<Item = &CellData> + Clone {
        self.iter().map(|(_, cell)| cell)
    }

    pub fn first_key_value(&self) -> Option<(&Key, &CellData)> {
        self.iter().next()
    }

    pub fn last_key_value(&self) -> Option<(&Key, &CellData)> {
        self.iter().next_back()
    }

    /// The cells from one place to another in the order of rows.
    pub fn range(&self, range: impl RangeBounds<Key>) -> Cells<'_> {
        let start = match range.start_bound() {
            Bound::Unbounded => (0, 0),
            Bound::Included(key) => self.first_from(*key, false),
            Bound::Excluded(key) => self.first_from(*key, true),
        };
        let end = match range.end_bound() {
            Bound::Unbounded => (self.blocks.len(), 0),
            Bound::Included(key) => self.first_from(*key, true),
            Bound::Excluded(key) => self.first_from(*key, false),
        };
        let part = |block: usize, from: usize, to: Option<usize>| match self.blocks.get(block) {
            Some(block) => block.cells[from..to.unwrap_or(block.cells.len())].iter(),
            None => [].iter(),
        };
        if start >= end {
            return Cells::default();
        }
        if start.0 == end.0 {
            return Cells {
                front: part(start.0, start.1, Some(end.1)),
                ..Cells::default()
            };
        }
        Cells {
            front: part(start.0, start.1, None),
            blocks: self.blocks[start.0 + 1..end.0].iter(),
            back: part(end.0, 0, Some(end.1)),
        }
    }

    /// The cells of a rectangle, row by row.
    pub fn within(&self, rect: Rect) -> CellsWithin<'_> {
        let (block, position) = self.first_from((rect.row_first, rect.col_first), false);
        CellsWithin {
            blocks: &self.blocks[block..],
            position,
            rect,
        }
    }

    /// The block and position of the first cell from `key` on, or after it.
    fn first_from(&self, key: Key, after: bool) -> (usize, usize) {
        let Some(index) = self.block_of(key) else {
            return (0, 0);
        };
        let position = match self.blocks[index].position(key) {
            Ok(position) => position + usize::from(after),
            Err(position) => position,
        };
        if position == self.blocks[index].cells.len() {
            (index + 1, 0)
        } else {
            (index, position)
        }
    }

    /// How many cells are stored together with those of another version of the worksheet. None of
    /// these differs. There may be other cells that do not.
    pub fn count_shared(&self, other: &Self) -> usize {
        let mut others = other.blocks.iter().peekable();
        let mut shared = 0;
        for block in &self.blocks {
            while others.next_if(|other| other.first < block.first).is_some() {}
            if others
                .peek()
                .is_some_and(|other| other.is_shared_with(block))
            {
                shared += block.cells.len();
            }
        }
        shared
    }

    /// The cells that differ from those of another version of the worksheet: new ones, ones that
    /// are gone, and ones with another value, formula, or style. Each one comes with what it was
    /// and what it is.
    pub fn differences<'a>(&'a self, before: &'a Self) -> Vec<CellDifference<'a>> {
        let mut differences = Vec::new();
        let mut old = Position::new(&before.blocks);
        let mut new = Position::new(&self.blocks);
        loop {
            if let (Some(a), Some(b)) = (old.whole_block(), new.whole_block())
                && a.is_shared_with(b)
            {
                old.skip_block();
                new.skip_block();
                continue;
            }
            let order = match (old.cell(), new.cell()) {
                (None, None) => return differences,
                (Some(_), None) => Ordering::Less,
                (None, Some(_)) => Ordering::Greater,
                (Some((old, _)), Some((new, _))) => old.cmp(new),
            };
            let was = (order != Ordering::Greater).then(|| old.take()).flatten();
            let is = (order != Ordering::Less).then(|| new.take()).flatten();
            if was != is
                && let Some((key, _)) = was.or(is)
            {
                differences.push(CellDifference {
                    key: *key,
                    was: was.map(|(_, cell)| cell),
                    is: is.map(|(_, cell)| cell),
                });
            }
        }
    }
}

/// A cell that is not the same in two versions of a worksheet.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CellDifference<'a> {
    pub key: (u32, u32),
    pub was: Option<&'a CellData>,
    pub is: Option<&'a CellData>,
}

/// A place in the cells of a map, from the first to the last.
struct Position<'a> {
    blocks: slice::Iter<'a, Block>,
    cells: slice::Iter<'a, Cell>,
}

impl<'a> Position<'a> {
    fn new(blocks: &'a [Block]) -> Self {
        Self {
            blocks: blocks.iter(),
            cells: [].iter(),
        }
    }

    /// The next block, unless the place is within one.
    fn whole_block(&self) -> Option<&'a Block> {
        if self.cells.len() > 0 {
            return None;
        }
        self.blocks.as_slice().first()
    }

    fn skip_block(&mut self) {
        self.blocks.next();
    }

    fn cell(&mut self) -> Option<&'a Cell> {
        if self.cells.len() == 0 {
            self.cells = self.blocks.next()?.cells.iter();
        }
        self.cells.as_slice().first()
    }

    fn take(&mut self) -> Option<&'a Cell> {
        self.cells.next()
    }
}

/// The place of a cell in a [`CellMap`].
pub struct CellEntry<'a> {
    map: &'a mut CellMap,
    key: Key,
}

impl<'a> CellEntry<'a> {
    /// The cell, which is `cell` if there was none.
    pub fn or_insert(self, cell: CellData) -> &'a mut CellData {
        let Self { map, key } = self;
        let place = match map.block_of(key) {
            None => Err((0, 0)),
            Some(index) => match map.blocks[index].position(key) {
                Ok(position) => Ok((index, position)),
                Err(position) => Err((index, position)),
            },
        };
        let (index, position) = place
            .unwrap_or_else(|(index, position)| map.insert_before(index, position, (key, cell)));
        &mut Arc::make_mut(&mut map.blocks[index].cells)[position].1
    }
}

/// Cells in the order of rows.
#[derive(Clone, Default)]
pub struct Cells<'a> {
    front: slice::Iter<'a, Cell>,
    blocks: slice::Iter<'a, Block>,
    back: slice::Iter<'a, Cell>,
}

impl<'a> Iterator for Cells<'a> {
    type Item = (&'a Key, &'a CellData);

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            if let Some((key, cell)) = self.front.next() {
                return Some((key, cell));
            }
            match self.blocks.next() {
                Some(block) => self.front = block.cells.iter(),
                None => return self.back.next().map(|(key, cell)| (key, cell)),
            }
        }
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        let known = self.front.len() + self.back.len();
        let blocks = self.blocks.len();
        (known + blocks, Some(known + blocks * BLOCK_CELLS))
    }
}

impl DoubleEndedIterator for Cells<'_> {
    fn next_back(&mut self) -> Option<Self::Item> {
        loop {
            if let Some((key, cell)) = self.back.next_back() {
                return Some((key, cell));
            }
            match self.blocks.next_back() {
                Some(block) => self.back = block.cells.iter(),
                None => return self.front.next_back().map(|(key, cell)| (key, cell)),
            }
        }
    }
}

/// The cells of a rectangle, row by row.
///
/// The cells right and left of it are passed over, without looking at each of them where there are
/// many.
#[derive(Clone)]
pub struct CellsWithin<'a> {
    /// The blocks from the one of the next cell on.
    blocks: &'a [Block],
    position: usize,
    rect: Rect,
}

impl CellsWithin<'_> {
    /// Goes on to the first cell from `key` on.
    fn seek(&mut self, key: Key) {
        const NEAR: usize = 8;
        let Some(block) = self.blocks.first() else {
            return;
        };
        let rest = &block.cells[self.position..];
        if rest.last().is_some_and(|(last, _)| *last >= key) {
            let near = rest.iter().take(NEAR).position(|(cell, _)| *cell >= key);
            self.position += near.unwrap_or_else(|| rest.partition_point(|(cell, _)| *cell < key));
            return;
        }
        // The last block that begins before the key may have it, or the one after that.
        let near = self.blocks.iter().take(NEAR);
        let after = match near.skip(1).position(|block| block.first > key) {
            Some(place) => place + 1,
            None => self.blocks.partition_point(|block| block.first <= key),
        };
        self.blocks = &self.blocks[after - 1..];
        self.position = match self.blocks[0].position(key) {
            Ok(position) | Err(position) => position,
        };
        if self.position == self.blocks[0].cells.len() {
            self.blocks = &self.blocks[1..];
            self.position = 0;
        }
    }
}

impl<'a> Iterator for CellsWithin<'a> {
    type Item = (&'a Key, &'a CellData);

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            let block = self.blocks.first()?;
            let Some((key, cell)) = block.cells.get(self.position) else {
                self.blocks = &self.blocks[1..];
                self.position = 0;
                continue;
            };
            let (row, column) = *key;
            if row > self.rect.row_last {
                return None;
            }
            if column < self.rect.col_first {
                self.seek((row, self.rect.col_first));
            } else if column > self.rect.col_last {
                self.seek((row.saturating_add(1), self.rect.col_first));
            } else {
                self.position += 1;
                return Some((key, cell));
            }
        }
    }
}

impl<'a> IntoIterator for &'a CellMap {
    type Item = (&'a Key, &'a CellData);
    type IntoIter = Cells<'a>;

    fn into_iter(self) -> Cells<'a> {
        self.iter()
    }
}

/// The cells of a map that is given up.
pub struct IntoCells {
    blocks: std::vec::IntoIter<Block>,
    cells: std::vec::IntoIter<Cell>,
}

impl Iterator for IntoCells {
    type Item = Cell;

    fn next(&mut self) -> Option<Cell> {
        loop {
            if let Some(cell) = self.cells.next() {
                return Some(cell);
            }
            let cells = self.blocks.next()?.cells;
            self.cells = Arc::try_unwrap(cells)
                .unwrap_or_else(|shared| (*shared).clone())
                .into_iter();
        }
    }
}

impl IntoIterator for CellMap {
    type Item = Cell;
    type IntoIter = IntoCells;

    fn into_iter(self) -> IntoCells {
        IntoCells {
            blocks: self.blocks.into_iter(),
            cells: Vec::new().into_iter(),
        }
    }
}

impl Extend<Cell> for CellMap {
    fn extend<T: IntoIterator<Item = Cell>>(&mut self, cells: T) {
        for (key, cell) in cells {
            // Most cells come in order, and then none has to be looked for.
            let follows = self
                .blocks
                .last()
                .is_none_or(|block| block.cells.last().is_none_or(|(last, _)| *last < key));
            if !follows {
                self.insert(key, cell);
                continue;
            }
            self.len += 1;
            match self.blocks.last_mut() {
                Some(block) if block.cells.len() < BLOCK_CELLS => {
                    let cells = Arc::make_mut(&mut block.cells);
                    if cells.len() == cells.capacity() {
                        // The block after a full one will be full too.
                        cells.reserve_exact(BLOCK_CELLS - cells.len());
                    }
                    cells.push((key, cell));
                }
                _ => self.blocks.push(Block::new(vec![(key, cell)])),
            }
        }
        if let Some(block) = self.blocks.last_mut()
            && let Some(cells) = Arc::get_mut(&mut block.cells)
        {
            cells.shrink_to_fit();
        }
    }
}

impl FromIterator<Cell> for CellMap {
    fn from_iter<T: IntoIterator<Item = Cell>>(cells: T) -> Self {
        let mut map = Self::default();
        map.extend(cells);
        map
    }
}

impl<const N: usize> From<[Cell; N]> for CellMap {
    fn from(cells: [Cell; N]) -> Self {
        cells.into_iter().collect()
    }
}

impl Index<&Key> for CellMap {
    type Output = CellData;

    fn index(&self, key: &Key) -> &CellData {
        self.get(key).expect("the worksheet has the cell")
    }
}

impl PartialEq for CellMap {
    fn eq(&self, other: &Self) -> bool {
        self.len == other.len && other.differences(self).is_empty()
    }
}

impl fmt::Debug for CellMap {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.debug_map().entries(self).finish()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use office_common::CellValue;
    use std::collections::BTreeMap;

    fn cell(value: u32) -> CellData {
        CellData {
            value: CellValue::Number(f64::from(value)),
            formula: None,
            style_id: None,
        }
    }

    /// Numbers that look random and are the same in every run.
    struct Draws(u32);

    impl Draws {
        fn below(&mut self, limit: u32) -> u32 {
            self.0 ^= self.0 << 13;
            self.0 ^= self.0 >> 17;
            self.0 ^= self.0 << 5;
            self.0 % limit
        }
    }

    /// Checks the order and the size of the blocks and that both maps have the same cells.
    fn check(map: &CellMap, expected: &BTreeMap<Key, CellData>) {
        assert_eq!(map.len(), expected.len());
        assert!(map.iter().eq(expected.iter()));
        assert!(map.iter().rev().eq(expected.iter().rev()));
        for block in &map.blocks {
            assert!((1..=BLOCK_CELLS).contains(&block.cells.len()));
            assert_eq!(block.first, block.cells[0].0);
        }
    }

    #[test]
    fn cells_are_kept_in_order_whatever_comes_and_goes() {
        let mut draws = Draws(7);
        let mut map = CellMap::new();
        let mut expected = BTreeMap::new();
        for step in 0..20_000 {
            let key = (draws.below(60), draws.below(40));
            // The map grows, shrinks almost to nothing, and grows again.
            let grows = !(6_000..14_000).contains(&step);
            match draws.below(10) {
                0 => {
                    assert_eq!(map.get(&key), expected.get(&key));
                    assert_eq!(map.contains_key(&key), expected.contains_key(&key));
                }
                1 => {
                    *map.entry(key).or_insert(cell(1)) = cell(step);
                    expected.insert(key, cell(step));
                }
                2 => assert_eq!(map.get_mut(&key), expected.get_mut(&key)),
                draw if (draw < 8) == grows => {
                    let value = cell(step);
                    assert_eq!(map.insert(key, value.clone()), expected.insert(key, value));
                }
                _ => assert_eq!(map.remove(&key), expected.remove(&key)),
            }
            if step % 500 == 0 {
                check(&map, &expected);
            }
        }
        check(&map, &expected);
        assert!(map.clone().into_iter().eq(expected.clone()));
        assert_eq!(expected.clone().into_iter().collect::<CellMap>(), map);
        let turned = expected.clone().into_iter().rev().collect::<CellMap>();
        check(&turned, &expected);
        assert_eq!(turned, map);

        for _ in 0..2_000 {
            let (a, b) = (draws.below(62), draws.below(62));
            let from = (a.min(b), draws.below(42));
            let to = (a.max(b), draws.below(42));
            if from > to {
                assert_eq!(map.range(from..=to).count(), 0);
                continue;
            }
            assert!(map.range(from..=to).eq(expected.range(from..=to)));
            assert!(map.range(from..to).eq(expected.range(from..to)));
            assert!(map.range(from..).rev().eq(expected.range(from..).rev()));
            assert!(map.range(..to).eq(expected.range(..to)));
        }

        for _ in 0..2_000 {
            let (row, column) = (draws.below(62), draws.below(42));
            let rect = Rect {
                row_first: row,
                row_last: row + draws.below(30),
                col_first: column,
                col_last: column + draws.below(5) * draws.below(9),
            };
            let expected = expected.iter();
            let expected = expected.filter(|((row, column), _)| rect.contains(*row, *column));
            assert!(map.within(rect).eq(expected), "{rect:?}");
        }

        map.retain(|key, _| key.0 % 3 == 0 && key.1 != 5);
        expected.retain(|key, _| key.0 % 3 == 0 && key.1 != 5);
        check(&map, &expected);
        map.update(|key, _| (key.1 == 7).then(|| cell(key.0)));
        for (key, value) in expected.iter_mut().filter(|(key, _)| key.1 == 7) {
            *value = cell(key.0);
        }
        check(&map, &expected);
        for key in expected.keys().rev() {
            assert!(map.remove(key).is_some());
        }
        assert!(map.is_empty() && map.blocks.is_empty());
        assert_eq!(map.first_key_value(), None);
        assert_eq!(map.range(..).count(), 0);
    }

    #[test]
    fn cells_that_come_in_order_fill_their_blocks() {
        let cells = |rows: std::ops::Range<u32>| rows.map(|row| ((row, 0), cell(row)));
        let map = cells(0..1_000).collect::<CellMap>();
        assert_eq!(map.blocks.len(), 1_000_usize.div_ceil(BLOCK_CELLS));
        let mut inserted = CellMap::new();
        for (key, cell) in cells(0..1_000) {
            inserted.insert(key, cell);
        }
        assert_eq!(inserted.blocks.len(), map.blocks.len());
        assert_eq!(map.last_key_value(), Some((&(999, 0), &cell(999))));
        assert_eq!(map[&(500, 0)], cell(500));
    }

    #[test]
    fn a_rectangle_of_a_wide_worksheet_is_found() {
        let cells =
            (1..40).flat_map(|row| (1..1_000).map(move |column| ((row, column), cell(row))));
        let map = cells.collect::<CellMap>();
        for (columns, rows) in [
            ((3, 3), (1, 39)),
            ((998, 1_200), (2, 90)),
            ((400, 700), (5, 6)),
        ] {
            let rect = Rect {
                row_first: rows.0,
                row_last: rows.1,
                col_first: columns.0,
                col_last: columns.1,
            };
            let found = map.within(rect).map(|(key, _)| *key);
            let expected = map.keys().copied();
            assert!(found.eq(expected.filter(|(row, column)| rect.contains(*row, *column))));
        }
        let outside = Rect {
            row_first: 50,
            row_last: 60,
            col_first: 1,
            col_last: 1,
        };
        assert_eq!(map.within(outside).count(), 0);
        assert_eq!(CellMap::new().within(outside).count(), 0);
    }

    #[test]
    fn a_copy_shares_the_blocks_that_do_not_change() {
        let before = (0..10_000)
            .map(|index| ((index / 10, index % 10), cell(index)))
            .collect::<CellMap>();
        let mut after = before.clone();
        assert!(after.differences(&before).is_empty());
        after.insert((400, 3), cell(1));
        after.insert((400, 30), cell(2));
        after.remove(&(700, 7));
        // The same value again is no difference.
        after.insert((800, 0), cell(8_000));
        let shared = |map: &CellMap| {
            let blocks = map.blocks.iter();
            blocks
                .filter(|block| before.blocks.iter().any(|old| old.is_shared_with(block)))
                .count()
        };
        assert!(shared(&after) >= before.blocks.len() - 3);
        let cells = after.count_shared(&before);
        assert!(cells < after.len() && cells >= after.len() - 4 * BLOCK_CELLS);
        let differences = after.differences(&before);
        let found: Vec<_> = differences
            .iter()
            .map(|difference| (difference.key, difference.was, difference.is))
            .collect();
        assert_eq!(
            found,
            [
                ((400, 3), Some(&cell(4_003)), Some(&cell(1))),
                ((400, 30), None, Some(&cell(2))),
                ((700, 7), Some(&cell(7_007)), None),
            ]
        );
        assert_ne!(after, before);
        assert_eq!(before.get(&(400, 3)), Some(&cell(4_003)));

        // Whatever the blocks are, the differences are those of the cells.
        let mut draws = Draws(3);
        let mut expected: BTreeMap<Key, CellData> = before.clone().into_iter().collect();
        let mut map = before.clone();
        for step in 0..3_000 {
            let key = (300 + draws.below(200), draws.below(12));
            if draws.below(2) == 0 {
                map.insert(key, cell(step));
                expected.insert(key, cell(step));
            } else {
                map.remove(&key);
                expected.remove(&key);
            }
        }
        check(&map, &expected);
        let mut keys = before
            .keys()
            .chain(expected.keys())
            .copied()
            .collect::<Vec<_>>();
        keys.sort_unstable();
        keys.dedup();
        keys.retain(|key| before.get(key) != expected.get(key));
        let found = map.differences(&before);
        assert!(found.iter().map(|difference| difference.key).eq(keys));
        assert_eq!(expected.into_iter().collect::<CellMap>(), map);
    }
}
