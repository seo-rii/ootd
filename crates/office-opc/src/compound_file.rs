//! Compound files: storages and streams in one file, as `[MS-CFB]` describes them. Encrypted OOXML
//! packages are in such a file, and so are the workbooks of Excel 97 to 2003.

use office_common::{OmError, OmResult};
use std::cmp::Ordering;

const SIGNATURE: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const HEADER_FAT_SECTORS: usize = 109;
const ENTRY_SIZE: usize = 128;
const MINI_SECTOR_SIZE: usize = 64;
/// Streams that are shorter than this are in the mini stream.
const MINI_STREAM_CUTOFF: usize = 4096;
/// The sector size of the files that are written.
const SECTOR_SIZE: usize = 512;
const NUMBERS_PER_SECTOR: usize = SECTOR_SIZE / size_of::<u32>();

/// Sector numbers from this one on have a meaning of their own.
const FIRST_SPECIAL_SECTOR: u32 = 0xffff_fffa;
const DIFAT_SECTOR: u32 = 0xffff_fffc;
const FAT_SECTOR: u32 = 0xffff_fffd;
const END_OF_CHAIN: u32 = 0xffff_fffe;
const NONE: u32 = 0xffff_ffff;

const STORAGE: u8 = 1;
const STREAM: u8 = 2;
const ROOT: u8 = 5;

#[derive(Debug)]
struct Entry {
    kind: u8,
    name: String,
    class: [u8; 16],
    left: u32,
    right: u32,
    child: u32,
    first_sector: u32,
    size: u64,
}

/// A compound file that is read. What names a sector twice, or one that is not there, is no compound
/// file.
#[derive(Debug)]
pub struct CompoundFile<'a> {
    input: &'a [u8],
    sector_size: usize,
    /// The next sector of each sector.
    next: Vec<u32>,
    next_mini: Vec<u32>,
    /// The sectors that hold the mini stream.
    mini_stream: Vec<u32>,
    entries: Vec<Entry>,
}

impl<'a> CompoundFile<'a> {
    /// Reads the directory of a compound file.
    pub fn parse(input: &'a [u8]) -> OmResult<Self> {
        Self::read(input).ok_or_else(|| OmError::parse("the compound file is damaged"))
    }

    /// Whether a file begins as a compound file does.
    pub fn has_signature(input: &[u8]) -> bool {
        input.starts_with(&SIGNATURE)
    }

    fn read(input: &'a [u8]) -> Option<Self> {
        let sector_size = match (number16(input, 26)?, number16(input, 30)?) {
            (3, 9) => 512,
            (4, 12) => 4096,
            _ => return None,
        };
        if !Self::has_signature(input)
            || number16(input, 28)? != 0xfffe
            || number16(input, 32)? != 6
            || number32(input, 56)? != MINI_STREAM_CUTOFF as u32
        {
            return None;
        }
        let mut file = Self {
            input,
            sector_size,
            next: Vec::new(),
            next_mini: Vec::new(),
            mini_stream: Vec::new(),
            entries: Vec::new(),
        };
        let mut fat_sectors = (0..HEADER_FAT_SECTORS)
            .map(|index| number32(input, 76 + index * size_of::<u32>()))
            .collect::<Option<Vec<_>>>()?;
        let mut sector = number32(input, 68)?;
        let count = number32(input, 72)?;
        if count as usize > file.sector_count() {
            return None;
        }
        for _ in 0..count {
            let mut numbers = file.numbers(sector)?;
            sector = numbers.pop()?;
            fat_sectors.extend(numbers);
        }
        fat_sectors.retain(|sector| *sector < FIRST_SPECIAL_SECTOR);
        if fat_sectors.len() != number32(input, 44)? as usize
            || fat_sectors.len() > file.sector_count()
        {
            return None;
        }
        for sector in fat_sectors {
            let numbers = file.numbers(sector)?;
            file.next.extend(numbers);
        }

        let directory = file.bytes(&chain(&file.next, number32(input, 48)?)?)?;
        file.entries = directory
            .chunks_exact(ENTRY_SIZE)
            .map(|entry| read_entry(entry, sector_size))
            .collect::<Option<Vec<_>>>()?;
        let root = file.entries.first().filter(|root| root.kind == ROOT)?;
        if root.size > 0 {
            file.mini_stream = chain(&file.next, root.first_sector)?;
        }
        let first_mini_fat = number32(input, 60)?;
        if first_mini_fat < FIRST_SPECIAL_SECTOR {
            for sector in chain(&file.next, first_mini_fat)? {
                let numbers = file.numbers(sector)?;
                file.next_mini.extend(numbers);
            }
        }
        Some(file)
    }

    /// The last sector can be short.
    fn sector_count(&self) -> usize {
        self.input
            .len()
            .div_ceil(self.sector_size)
            .saturating_sub(1)
    }

    fn sector(&self, sector: u32) -> Option<&'a [u8]> {
        let start = (sector as usize)
            .checked_add(1)?
            .checked_mul(self.sector_size)?;
        let end = start.checked_add(self.sector_size)?.min(self.input.len());
        self.input.get(start..end).filter(|bytes| !bytes.is_empty())
    }

    fn numbers(&self, sector: u32) -> Option<Vec<u32>> {
        (0..self.sector_size / size_of::<u32>())
            .map(|index| number32(self.sector(sector)?, index * size_of::<u32>()))
            .collect()
    }

    fn bytes(&self, sectors: &[u32]) -> Option<Vec<u8>> {
        let mut bytes =
            Vec::with_capacity(sectors.len().min(self.sector_count()) * self.sector_size);
        for sector in sectors {
            bytes.extend_from_slice(self.sector(*sector)?);
        }
        Some(bytes)
    }

    /// The entries of a storage, by their numbers.
    fn children(&self, storage: usize) -> Option<Vec<usize>> {
        let mut seen = vec![false; self.entries.len()];
        let mut children = Vec::new();
        let mut pending = vec![self.entries.get(storage)?.child];
        while let Some(number) = pending.pop() {
            if number == NONE {
                continue;
            }
            let entry = self.entries.get(number as usize)?;
            let was_seen = std::mem::replace(&mut seen[number as usize], true);
            if was_seen || !matches!(entry.kind, STORAGE | STREAM) {
                return None;
            }
            children.push(number as usize);
            pending.extend([entry.left, entry.right]);
        }
        Some(children)
    }

    /// The content of a stream in the root storage, whose name can be in capitals or not, or `None`
    /// if there is no such stream.
    pub fn stream(&self, name: &str) -> OmResult<Option<Vec<u8>>> {
        let damaged =
            || OmError::parse(format!("the stream {name} of the compound file is damaged"));
        let mut found = self.children(0).ok_or_else(damaged)?;
        found.retain(|entry| {
            let entry = &self.entries[*entry];
            entry.kind == STREAM && compare_names(&entry.name, name) == Ordering::Equal
        });
        match found.as_slice() {
            [] => Ok(None),
            [entry] => self
                .content(&self.entries[*entry])
                .ok_or_else(damaged)
                .map(Some),
            _ => Err(damaged()),
        }
    }

    /// The names of the storages in the root storage.
    pub fn storage_names(&self) -> Vec<&str> {
        let children = self.children(0).unwrap_or_default().into_iter();
        let storages = children.filter(|entry| self.entries[*entry].kind == STORAGE);
        storages
            .map(|entry| self.entries[entry].name.as_str())
            .collect()
    }

    /// The storage that these names lead to, or `None` if there is no such storage. No name at all
    /// leads to the root storage.
    pub fn storage(&self, path: &[&str]) -> OmResult<Option<CompoundStorage>> {
        let damaged = || {
            let path = path.join("/");
            OmError::parse(format!(
                "the storage {path} of the compound file is damaged"
            ))
        };
        let mut storage = 0;
        for name in path {
            let children = self.children(storage).ok_or_else(damaged)?;
            let mut children = children.into_iter();
            let found = children.find(|entry| {
                let entry = &self.entries[*entry];
                entry.kind == STORAGE && compare_names(&entry.name, name) == Ordering::Equal
            });
            let Some(found) = found else {
                return Ok(None);
            };
            storage = found;
        }
        let mut seen = vec![false; self.entries.len()];
        self.items(storage, &mut seen).ok_or_else(damaged).map(Some)
    }

    /// The items of a storage. No item is in two storages, so nothing goes round in circles.
    fn items(&self, storage: usize, seen: &mut [bool]) -> Option<CompoundStorage> {
        if std::mem::replace(&mut seen[storage], true) {
            return None;
        }
        let mut items = Vec::new();
        for number in self.children(storage)? {
            let entry = &self.entries[number];
            let item = if entry.kind == STORAGE {
                CompoundItem::Storage(self.items(number, seen)?)
            } else if std::mem::replace(&mut seen[number], true) {
                return None;
            } else {
                CompoundItem::Stream(self.content(entry)?)
            };
            items.push((entry.name.clone(), item));
        }
        Some(CompoundStorage {
            class: self.entries[storage].class,
            items,
        })
    }

    fn content(&self, entry: &Entry) -> Option<Vec<u8>> {
        let size = usize::try_from(entry.size).ok()?;
        if size == 0 {
            return Some(Vec::new());
        }
        let mut content = if size >= MINI_STREAM_CUTOFF {
            self.bytes(&chain(&self.next, entry.first_sector)?)?
        } else {
            let mut content = Vec::with_capacity(size + MINI_SECTOR_SIZE);
            for mini_sector in chain(&self.next_mini, entry.first_sector)? {
                let place = (mini_sector as usize).checked_mul(MINI_SECTOR_SIZE)?;
                let sector = *self.mini_stream.get(place / self.sector_size)?;
                let start = place % self.sector_size;
                content.extend(self.sector(sector)?.get(start..start + MINI_SECTOR_SIZE)?);
            }
            content
        };
        // Some programs state a size that is too large. The formats inside have sizes of their own.
        content.truncate(size);
        Some(content)
    }
}

/// The sectors that follow each other from the first one on.
fn chain(next: &[u32], first: u32) -> Option<Vec<u32>> {
    let mut sectors = Vec::new();
    let mut sector = first;
    while sector != END_OF_CHAIN {
        // A chain that has more sectors than there are goes round in circles.
        if sectors.len() >= next.len() {
            return None;
        }
        sectors.push(sector);
        sector = *next.get(sector as usize)?;
    }
    Some(sectors)
}

fn read_entry(entry: &[u8], sector_size: usize) -> Option<Entry> {
    let kind = entry[66];
    let name = match (kind, usize::from(number16(entry, 64)?)) {
        (0, _) => String::new(),
        (STORAGE | STREAM | ROOT, length @ 2..=64) if length % 2 == 0 => {
            let units = entry[..length - 2].chunks_exact(2);
            let units = units.map(|unit| u16::from_le_bytes([unit[0], unit[1]]));
            String::from_utf16(&units.collect::<Vec<_>>()).ok()?
        }
        _ => return None,
    };
    let size = u64::from(number32(entry, 120)?);
    // The upper half means nothing where sectors have 512 bytes.
    let upper = if sector_size == 512 {
        0
    } else {
        number32(entry, 124)?
    };
    Some(Entry {
        kind,
        name,
        class: entry[80..96].try_into().ok()?,
        left: number32(entry, 68)?,
        right: number32(entry, 72)?,
        child: number32(entry, 76)?,
        first_sector: number32(entry, 116)?,
        size: size | u64::from(upper) << 32,
    })
}

/// The order of names in a storage: the shorter one is first, and capitals do not matter.
fn compare_names(left: &str, right: &str) -> Ordering {
    let capitals = |name: &str| name.to_uppercase().encode_utf16().collect::<Vec<_>>();
    let length = |name: &str| name.encode_utf16().count();
    length(left)
        .cmp(&length(right))
        .then_with(|| capitals(left).cmp(&capitals(right)))
}

/// A storage with what it holds.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct CompoundStorage {
    /// The class of the application that knows the content, or only zeros.
    pub class: [u8; 16],
    pub items: Vec<(String, CompoundItem)>,
}

impl From<Vec<(String, CompoundItem)>> for CompoundStorage {
    fn from(items: Vec<(String, CompoundItem)>) -> Self {
        Self {
            class: [0; 16],
            items,
        }
    }
}

/// What a storage holds under one name.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum CompoundItem {
    Storage(CompoundStorage),
    Stream(Vec<u8>),
}

struct Writer {
    entries: Vec<Entry>,
    sectors: Vec<u8>,
    next: Vec<u32>,
    mini_stream: Vec<u8>,
    next_mini: Vec<u32>,
}

/// Writes a compound file with this storage as its root.
pub fn write_compound_file(root: impl Into<CompoundStorage>) -> OmResult<Vec<u8>> {
    let root = root.into();
    let mut writer = Writer {
        entries: Vec::new(),
        sectors: Vec::new(),
        next: Vec::new(),
        mini_stream: Vec::new(),
        next_mini: Vec::new(),
    };
    writer.entry(ROOT, "Root Entry");
    writer.entries[0].class = root.class;
    writer.entries[0].child = writer.storage(root.items)?;
    writer.finish()
}

impl Writer {
    fn entry(&mut self, kind: u8, name: &str) -> usize {
        self.entries.push(Entry {
            kind,
            name: name.to_string(),
            class: [0; 16],
            left: NONE,
            right: NONE,
            child: NONE,
            first_sector: 0,
            size: 0,
        });
        self.entries.len() - 1
    }

    /// Adds the items of a storage and gives the one at the top of their tree.
    fn storage(&mut self, mut items: Vec<(String, CompoundItem)>) -> OmResult<u32> {
        items.sort_by(|left, right| compare_names(&left.0, &right.0));
        let has_twin = |pair: &[(String, CompoundItem)]| {
            compare_names(&pair[0].0, &pair[1].0) == Ordering::Equal
        };
        let is_valid = |name: &str| {
            (1..=31).contains(&name.encode_utf16().count()) && !name.contains(['/', '\\', ':', '!'])
        };
        if items.windows(2).any(has_twin) || !items.iter().all(|(name, _)| is_valid(name)) {
            return Err(OmError::invalid_argument(
                "the names in a storage must be valid and differ",
            ));
        }
        let mut numbers = Vec::with_capacity(items.len());
        for (name, item) in items {
            let number = match item {
                CompoundItem::Storage(storage) => {
                    let number = self.entry(STORAGE, &name);
                    self.entries[number].class = storage.class;
                    self.entries[number].child = self.storage(storage.items)?;
                    number
                }
                CompoundItem::Stream(content) => {
                    let number = self.entry(STREAM, &name);
                    let first_sector = self.stream(&content)?;
                    let entry = &mut self.entries[number];
                    (entry.first_sector, entry.size) = (first_sector, content.len() as u64);
                    number
                }
            };
            numbers.push(number as u32);
        }
        Ok(self.tree(&numbers))
    }

    /// Joins sorted entries to a tree in which the middle one is at the top.
    fn tree(&mut self, numbers: &[u32]) -> u32 {
        let middle = numbers.len() / 2;
        let Some(&number) = numbers.get(middle) else {
            return NONE;
        };
        let left = self.tree(&numbers[..middle]);
        let right = self.tree(&numbers[middle + 1..]);
        let entry = &mut self.entries[number as usize];
        (entry.left, entry.right) = (left, right);
        number
    }

    fn stream(&mut self, content: &[u8]) -> OmResult<u32> {
        if content.len() >= MINI_STREAM_CUTOFF {
            return self.chain(content);
        }
        if content.is_empty() {
            return Ok(END_OF_CHAIN);
        }
        let first = append(
            content,
            MINI_SECTOR_SIZE,
            &mut self.mini_stream,
            &mut self.next_mini,
        );
        Ok(first)
    }

    fn chain(&mut self, content: &[u8]) -> OmResult<u32> {
        // The sectors beyond this one have a lock among them, and sizes do not fit any more.
        if self.sectors.len() + content.len() > 0x7f00_0000 {
            return Err(OmError::resource_limit(
                "the workbook is too large for a compound file",
            ));
        }
        if content.is_empty() {
            return Ok(END_OF_CHAIN);
        }
        Ok(append(
            content,
            SECTOR_SIZE,
            &mut self.sectors,
            &mut self.next,
        ))
    }

    fn finish(mut self) -> OmResult<Vec<u8>> {
        let mini_stream = std::mem::take(&mut self.mini_stream);
        self.entries[0].first_sector = self.chain(&mini_stream)?;
        self.entries[0].size = mini_stream.len() as u64;
        let mut mini_fat = self.next_mini.clone();
        mini_fat.resize(mini_fat.len().next_multiple_of(NUMBERS_PER_SECTOR), NONE);
        let first_mini_fat = self.chain(&number_bytes(&mini_fat))?;
        let mut directory = self
            .entries
            .iter()
            .flat_map(entry_bytes)
            .collect::<Vec<_>>();
        while directory.len() % SECTOR_SIZE != 0 {
            directory.extend(entry_bytes(&Entry {
                kind: 0,
                name: String::new(),
                class: [0; 16],
                left: NONE,
                right: NONE,
                child: NONE,
                first_sector: 0,
                size: 0,
            }));
        }
        let first_directory = self.chain(&directory)?;

        // The sectors of the FAT are in it, and so are those that list more of them than the header
        // has room for.
        let used = self.next.len();
        let (mut fat_count, mut difat_count) = (0, 0);
        while fat_count * NUMBERS_PER_SECTOR < used + fat_count + difat_count {
            fat_count += 1;
            difat_count = fat_count
                .saturating_sub(HEADER_FAT_SECTORS)
                .div_ceil(NUMBERS_PER_SECTOR - 1);
        }
        self.next.resize(used + fat_count, FAT_SECTOR);
        self.next
            .resize(used + fat_count + difat_count, DIFAT_SECTOR);
        self.next.resize(fat_count * NUMBERS_PER_SECTOR, NONE);
        let mut fat_sectors = (used..used + fat_count)
            .map(|sector| sector as u32)
            .collect::<Vec<_>>();
        let listed = fat_sectors.split_off(fat_sectors.len().min(HEADER_FAT_SECTORS));
        fat_sectors.resize(HEADER_FAT_SECTORS, NONE);
        let first_difat = (used + fat_count) as u32;
        let mut difat = Vec::new();
        for (index, sectors) in listed.chunks(NUMBERS_PER_SECTOR - 1).enumerate() {
            difat.extend_from_slice(sectors);
            difat.resize((index + 1) * NUMBERS_PER_SECTOR - 1, NONE);
            difat.push(if index + 1 < difat_count {
                first_difat + index as u32 + 1
            } else {
                END_OF_CHAIN
            });
        }

        let mut file = Vec::with_capacity(SECTOR_SIZE * (1 + self.next.len()));
        file.extend_from_slice(&SIGNATURE);
        file.extend_from_slice(&[0; 16]);
        for number in [0x003e_u16, 3, 0xfffe, 9, 6, 0, 0, 0] {
            file.extend_from_slice(&number.to_le_bytes());
        }
        let has_mini_fat = !self.next_mini.is_empty();
        file.extend(number_bytes(&[
            0,
            fat_count as u32,
            first_directory,
            0,
            MINI_STREAM_CUTOFF as u32,
            first_mini_fat,
            if has_mini_fat {
                (mini_fat.len() / NUMBERS_PER_SECTOR) as u32
            } else {
                0
            },
            if difat_count > 0 {
                first_difat
            } else {
                END_OF_CHAIN
            },
            difat_count as u32,
        ]));
        file.extend(number_bytes(&fat_sectors));
        file.extend_from_slice(&self.sectors);
        file.extend(number_bytes(&self.next));
        file.extend(number_bytes(&difat));
        Ok(file)
    }
}

/// Appends content in sectors of its own and gives the first one.
fn append(content: &[u8], sector_size: usize, sectors: &mut Vec<u8>, next: &mut Vec<u32>) -> u32 {
    let first = next.len() as u32;
    let count = content.len().div_ceil(sector_size) as u32;
    sectors.extend_from_slice(content);
    sectors.resize(sectors.len().next_multiple_of(sector_size), 0);
    next.extend((1..count).map(|index| first + index));
    next.push(END_OF_CHAIN);
    first
}

fn number_bytes(numbers: &[u32]) -> Vec<u8> {
    numbers
        .iter()
        .flat_map(|number| number.to_le_bytes())
        .collect()
}

fn entry_bytes(entry: &Entry) -> [u8; ENTRY_SIZE] {
    let mut bytes = [0; ENTRY_SIZE];
    let mut put = |place: usize, value: &[u8]| {
        bytes[place..place + value.len()].copy_from_slice(value);
    };
    for (index, unit) in entry.name.encode_utf16().enumerate() {
        put(index * 2, &unit.to_le_bytes());
    }
    if entry.kind != 0 {
        let length = (entry.name.encode_utf16().count() + 1) * 2;
        put(64, &(length as u16).to_le_bytes());
    }
    // All nodes of the tree are black.
    put(66, &[entry.kind, u8::from(entry.kind != 0)]);
    put(68, &number_bytes(&[entry.left, entry.right, entry.child]));
    put(80, &entry.class);
    put(116, &entry.first_sector.to_le_bytes());
    put(120, &entry.size.to_le_bytes());
    bytes
}

fn number16(bytes: &[u8], place: usize) -> Option<u16> {
    let bytes = bytes.get(place..place.checked_add(2)?)?;
    Some(u16::from_le_bytes([bytes[0], bytes[1]]))
}

fn number32(bytes: &[u8], place: usize) -> Option<u32> {
    let bytes = bytes.get(place..place.checked_add(4)?)?;
    Some(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn stream(content: &[u8]) -> CompoundItem {
        CompoundItem::Stream(content.to_vec())
    }

    fn content(seed: usize, length: usize) -> Vec<u8> {
        (0..length).map(|index| (index * 7 + seed) as u8).collect()
    }

    #[test]
    fn written_streams_read_back() {
        // The last one needs FAT sectors that the header has no room for.
        let lengths = [0, 1, 64, 65, 4_095, 4_096, 5_000, 7_500_000];
        let mut items = lengths
            .iter()
            .enumerate()
            .map(|(seed, length)| (format!("Stream {length}"), stream(&content(seed, *length))))
            .collect::<Vec<_>>();
        let inner = CompoundStorage {
            class: *b"class of storage",
            items: vec![("\u{6}Primary".to_string(), stream(b"inside"))],
        };
        items.push(("Storage".to_string(), CompoundItem::Storage(inner.clone())));
        let file = write_compound_file(items).expect("file");
        assert_eq!(file.len() % SECTOR_SIZE, 0);
        assert!(CompoundFile::has_signature(&file));
        let read = CompoundFile::parse(&file).expect("compound file");
        for (seed, length) in lengths.iter().enumerate() {
            let found = read.stream(&format!("STREAM {length}")).expect("stream");
            assert!(found == Some(content(seed, *length)), "{length}");
        }
        assert_eq!(read.stream("Storage").expect("no stream"), None);
        assert_eq!(read.stream("\u{6}Primary").expect("no stream"), None);
        let children = read.children(0).expect("children");
        assert_eq!(children.len(), lengths.len() + 1);
        let storage = children
            .into_iter()
            .find(|child| read.entries[*child].kind == STORAGE)
            .expect("storage");
        let inside = read.children(storage).expect("children")[0];
        let inside = read.content(&read.entries[inside]).expect("content");
        assert_eq!(inside, b"inside");
        assert_eq!(read.storage_names(), ["Storage"]);
        assert_eq!(read.storage(&["storage"]).expect("storage"), Some(inner));
        assert_eq!(read.storage(&["Stream 64"]).expect("no storage"), None);
        let all = read.storage(&[]).expect("root").expect("root");
        assert_eq!(all.items.len(), lengths.len() + 1);
    }

    #[test]
    fn a_storage_inside_itself_is_damage() {
        let inner = vec![("Stream".to_string(), stream(b"inside"))];
        let inner = CompoundItem::Storage(inner.into());
        let file = write_compound_file(vec![("Storage".to_string(), inner)]).expect("file");
        let read = CompoundFile::parse(&file).expect("compound file");
        let storage = read.children(0).expect("children")[0];
        let mut looping = CompoundFile::parse(&file).expect("compound file");
        looping.entries[storage].child = storage as u32;
        assert!(looping.storage(&[]).is_err());
        assert!(read.storage(&[]).is_ok());
    }

    #[test]
    fn damaged_files_are_refused() {
        let items = vec![
            ("Small".to_string(), stream(&content(1, 100))),
            ("Large".to_string(), stream(&content(2, 5_000))),
        ];
        let file = write_compound_file(items).expect("file");
        assert!(CompoundFile::parse(&file[..600]).is_err());
        assert!(CompoundFile::parse(b"PK").is_err());
        // A chain that leads back to its first sector.
        let fat = file.len() - SECTOR_SIZE;
        let mut looping = file.clone();
        looping[fat + 4..fat + 8].copy_from_slice(&0_u32.to_le_bytes());
        let read = CompoundFile::parse(&looping).expect("the directory is whole");
        assert!(read.stream("Large").is_err());
        assert!(read.stream("Small").expect("stream").is_some());
        // Every byte of the structure can be wrong without a panic.
        for place in (0..file.len()).filter(|place| !(512..5_632).contains(place)) {
            let mut wrong = file.clone();
            wrong[place] ^= 0xff;
            if let Ok(read) = CompoundFile::parse(&wrong) {
                let _ = (read.stream("Small"), read.stream("Large"));
            }
        }
        let twins = vec![
            ("A".to_string(), stream(b"")),
            ("a".to_string(), stream(b"")),
        ];
        assert!(write_compound_file(twins).is_err());
    }
}
