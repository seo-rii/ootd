//! Workbooks that a password protects ([MS-OFFCRYPTO] 2.3.5 to 2.3.7). The records of their
//! stream are encrypted, but not what kinds of records they are.

use super::kind;
use super::stream::record_at;
use crate::records::Values;
use office_common::{OmError, OmResult};
use sha1::{Digest, Sha1};

/// How many bytes are encrypted with the same key.
const BLOCK_SIZE: usize = 1024;

/// [MS-OFFCRYPTO] 2.3.7.2.
const PADDING: [u8; 15] = [
    0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF, 0x0F, 0x00,
];
const INITIAL_CODES: [u16; 15] = [
    0xE1F0, 0x1D0F, 0xCC9C, 0x84C0, 0x110C, 0x0E10, 0xF1CE, 0x313E, 0x1872, 0xE139, 0xD40F, 0x84F9,
    0x280C, 0xA96A, 0x4EC3,
];
const MATRIX: [u16; 105] = [
    0xAEFC, 0x4DD9, 0x9BB2, 0x2745, 0x4E8A, 0x9D14, 0x2A09, 0x7B61, 0xF6C2, 0xFDA5, 0xEB6B, 0xC6F7,
    0x9DCF, 0x2BBF, 0x4563, 0x8AC6, 0x05AD, 0x0B5A, 0x16B4, 0x2D68, 0x5AD0, 0x0375, 0x06EA, 0x0DD4,
    0x1BA8, 0x3750, 0x6EA0, 0xDD40, 0xD849, 0xA0B3, 0x5147, 0xA28E, 0x553D, 0xAA7A, 0x44D5, 0x6F45,
    0xDE8A, 0xAD35, 0x4A4B, 0x9496, 0x390D, 0x721A, 0xEB23, 0xC667, 0x9CEF, 0x29FF, 0x53FE, 0xA7FC,
    0x5FD9, 0x47D3, 0x8FA6, 0x0F6D, 0x1EDA, 0x3DB4, 0x7B68, 0xF6D0, 0xB861, 0x60E3, 0xC1C6, 0x93AD,
    0x377B, 0x6EF6, 0xDDEC, 0x45A0, 0x8B40, 0x06A1, 0x0D42, 0x1A84, 0x3508, 0x6A10, 0xAA51, 0x4483,
    0x8906, 0x022D, 0x045A, 0x08B4, 0x1168, 0x76B4, 0xED68, 0xCAF1, 0x85C3, 0x1BA7, 0x374E, 0x6E9C,
    0x3730, 0x6E60, 0xDCC0, 0xA9A1, 0x4363, 0x86C6, 0x1DAD, 0x3331, 0x6662, 0xCCC4, 0x89A9, 0x0373,
    0x06E6, 0x0DCC, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48C4,
];

/// How the stream of a workbook is encrypted.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum Encryption {
    Xor {
        key: u16,
        verifier: u16,
    },
    /// The key has 40 bits, whatever the password is.
    Weak {
        salt: [u8; 16],
        verifier: [u8; 16],
        verifier_hash: [u8; 16],
    },
    /// The key has as many bytes as the header says.
    Strong {
        key_size: usize,
        salt: [u8; 16],
        verifier: [u8; 16],
        verifier_hash: [u8; 20],
    },
}

/// What turns the stream into readable data.
enum Cipher {
    Xor([u8; 16]),
    Rc4 {
        base: Vec<u8>,
        key_size: Option<usize>,
        /// The block that was needed last, and what its bytes are mixed with.
        block: Option<(usize, Vec<u8>)>,
    },
}

fn unsupported(what: &str) -> OmError {
    OmError::encrypted_workbook_unsupported(format!("encryption with {what} is not supported"))
}

fn array<const SIZE: usize>(values: &mut Values<'_>) -> OmResult<[u8; SIZE]> {
    let taken = values.take(SIZE)?;
    Ok(taken.try_into().expect("as many bytes as were taken"))
}

impl Encryption {
    /// How a stream is encrypted, if it is. The record that says so is one of the first.
    pub fn of(stream: &[u8]) -> OmResult<Option<Self>> {
        let (_, _, mut place) = record_at(stream, 0)?;
        loop {
            let (kind, data, next) = record_at(stream, place)?;
            match kind {
                kind::FILE_PASS => return Self::read(Values::new(data)).map(Some),
                // These can stand before it.
                kind::WRITE_PROTECT | kind::BOF => place = next,
                _ => return Ok(None),
            }
        }
    }

    fn read(mut values: Values<'_>) -> OmResult<Self> {
        if values.u16()? == 0 {
            return Ok(Self::Xor {
                key: values.u16()?,
                verifier: values.u16()?,
            });
        }
        match (values.u16()?, values.u16()?) {
            (1, 1) => Ok(Self::Weak {
                salt: array(&mut values)?,
                verifier: array(&mut values)?,
                verifier_hash: array(&mut values)?,
            }),
            (2..=4, 2) => {
                values.skip(4)?;
                let header_size = values.count(1)?;
                let mut header = Values::new(values.take(header_size)?);
                header.skip(8)?;
                let algorithm = (header.u32()?, header.u32()?);
                if !matches!(algorithm, (0x6801 | 0, 0x8004) | (0, 0)) {
                    return Err(unsupported("an algorithm that Excel did not use"));
                }
                let key_bits = match header.u32()? {
                    0 => 40,
                    bits @ 40..=128 if bits % 8 == 0 => bits as usize,
                    _ => return Err(unsupported("a key of an unknown size")),
                };
                if values.u32()? != 16 {
                    return Err(unsupported("a salt of an unknown size"));
                }
                let (salt, verifier) = (array(&mut values)?, array(&mut values)?);
                values.skip(4)?;
                Ok(Self::Strong {
                    key_size: key_bits / 8,
                    salt,
                    verifier,
                    verifier_hash: array(&mut values)?,
                })
            }
            _ => Err(unsupported("an unknown version")),
        }
    }

    /// The readable stream, or `None` if the password does not fit.
    pub fn decrypt(&self, stream: &[u8], password: &str) -> OmResult<Option<Vec<u8>>> {
        let Some(mut cipher) = self.cipher(password) else {
            return Ok(None);
        };
        let mut readable = stream.to_vec();
        let mut place = 0;
        // Zeros can follow the last record.
        while stream.len() - place >= 4 {
            let (kind, data, next) = record_at(stream, place)?;
            let start = place + 4;
            place = next;
            let is_readable = matches!(
                kind,
                kind::BOF
                    | kind::FILE_PASS
                    | kind::INTERFACE_HDR
                    | kind::USR_EXCL
                    | kind::FILE_LOCK
            );
            if is_readable || data.is_empty() {
                continue;
            }
            // Where the sheets begin can be read by anyone.
            let skipped = if kind == kind::BOUND_SHEET8 {
                data.len().min(4)
            } else {
                0
            };
            cipher.apply(&mut readable[start..next], start, skipped);
        }
        Ok(Some(readable))
    }

    /// The cipher for a password, or `None` if it is the wrong one.
    fn cipher(&self, password: &str) -> Option<Cipher> {
        let units = password.encode_utf16();
        let units = units.flat_map(u16::to_le_bytes).collect::<Vec<_>>();
        match self {
            Self::Xor { key, verifier } => {
                let password = single_bytes(password);
                let fits = (1..=15).contains(&password.len())
                    && xor_verifier(&password) == *verifier
                    && xor_key(&password) == *key;
                fits.then(|| Cipher::Xor(xor_array(&password)))
            }
            Self::Weak {
                salt,
                verifier,
                verifier_hash,
            } => {
                let hash = md5(&units);
                let once = [&hash[..5], salt].concat();
                let cipher = Cipher::Rc4 {
                    base: md5(&once.repeat(16))[..5].to_vec(),
                    key_size: None,
                    block: None,
                };
                let mut rc4 = cipher.rc4(0);
                let mut verifier = *verifier;
                let mut hash = *verifier_hash;
                rc4.apply(&mut verifier);
                rc4.apply(&mut hash);
                (md5(&verifier) == hash).then_some(cipher)
            }
            Self::Strong {
                key_size,
                salt,
                verifier,
                verifier_hash,
            } => {
                let base = Sha1::new().chain_update(salt).chain_update(units);
                let cipher = Cipher::Rc4 {
                    base: base.finalize().to_vec(),
                    key_size: Some(*key_size),
                    block: None,
                };
                let mut rc4 = cipher.rc4(0);
                let mut verifier = *verifier;
                let mut hash = *verifier_hash;
                rc4.apply(&mut verifier);
                rc4.apply(&mut hash);
                (Sha1::digest(verifier)[..] == hash).then_some(cipher)
            }
        }
    }
}

impl Cipher {
    /// Decrypts the data of a record, which starts at a place of the stream. The key goes on over
    /// bytes that are skipped.
    fn apply(&mut self, data: &mut [u8], place: usize, skipped: usize) {
        if let Self::Xor(key) = self {
            let first = place + data.len();
            for (index, byte) in data.iter_mut().enumerate().skip(skipped) {
                *byte = (*byte ^ key[(first + index) % 16]).rotate_right(5);
            }
            return;
        }
        for (place, byte) in (place..).zip(data).skip(skipped) {
            *byte ^= self.block(place / BLOCK_SIZE)[place % BLOCK_SIZE];
        }
    }

    fn block(&mut self, number: usize) -> &[u8] {
        let is_ready =
            matches!(self, Self::Rc4 { block: Some((ready, _)), .. } if *ready == number);
        if !is_ready {
            let mut bytes = vec![0; BLOCK_SIZE];
            self.rc4(u32::try_from(number).unwrap_or(u32::MAX))
                .apply(&mut bytes);
            if let Self::Rc4 { block, .. } = self {
                *block = Some((number, bytes));
            }
        }
        match self {
            Self::Rc4 {
                block: Some((_, bytes)),
                ..
            } => bytes,
            _ => unreachable!("the block has just been made"),
        }
    }

    fn rc4(&self, block: u32) -> Rc4 {
        let Self::Rc4 { base, key_size, .. } = self else {
            unreachable!("only this cipher has blocks");
        };
        let block = block.to_le_bytes();
        match key_size {
            None => Rc4::new(&md5(&[base, &block[..]].concat())),
            Some(size) => {
                let hash = Sha1::new().chain_update(base).chain_update(block);
                let hash = hash.finalize();
                let mut key = hash[..*size].to_vec();
                if *size == 5 {
                    key.resize(16, 0);
                }
                Rc4::new(&key)
            }
        }
    }
}

/// The password in one byte for each character, as old versions took it.
fn single_bytes(password: &str) -> Vec<u8> {
    let bytes = password.encode_utf16().map(u16::to_le_bytes);
    bytes
        .map(|[low, high]| if low == 0 { high } else { low })
        .collect()
}

fn xor_verifier(password: &[u8]) -> u16 {
    let length = u8::try_from(password.len()).expect("at most 15");
    let bytes = std::iter::once(&length).chain(password);
    let verifier = bytes.rev().fold(0_u16, |verifier, byte| {
        let rotated = verifier << 1 & 0x7FFF | verifier >> 14 & 1;
        rotated ^ u16::from(*byte)
    });
    verifier ^ 0xCE4B
}

fn xor_key(password: &[u8]) -> u16 {
    let mut key = INITIAL_CODES[password.len() - 1];
    let mut element = MATRIX.len();
    for byte in password.iter().rev() {
        for bit in 0..7 {
            element -= 1;
            if byte << bit & 0x40 != 0 {
                key ^= MATRIX[element];
            }
        }
    }
    key
}

fn xor_array(password: &[u8]) -> [u8; 16] {
    let key = xor_key(password).to_le_bytes();
    let padded = password.iter().chain(&PADDING);
    let mut array = [0; 16];
    for (index, (slot, byte)) in array.iter_mut().zip(padded).enumerate() {
        *slot = (byte ^ key[index % 2]).rotate_right(1);
    }
    array
}

struct Rc4 {
    state: [u8; 256],
    first: u8,
    second: u8,
}

impl Rc4 {
    fn new(key: &[u8]) -> Self {
        let mut state = [0; 256];
        for (index, slot) in (0..=u8::MAX).zip(&mut state) {
            *slot = index;
        }
        let mut second = 0_u8;
        for index in 0..256 {
            second = second
                .wrapping_add(state[index])
                .wrapping_add(key[index % key.len()]);
            state.swap(index, usize::from(second));
        }
        Self {
            state,
            first: 0,
            second: 0,
        }
    }

    fn apply(&mut self, data: &mut [u8]) {
        for byte in data {
            self.first = self.first.wrapping_add(1);
            let (first, state) = (usize::from(self.first), &mut self.state);
            self.second = self.second.wrapping_add(state[first]);
            let second = usize::from(self.second);
            state.swap(first, second);
            let sum = state[first].wrapping_add(state[second]);
            *byte ^= state[usize::from(sum)];
        }
    }
}

/// The hash that Excel 97 used (RFC 1321). Nothing else in this workspace needs it.
pub(super) fn md5(data: &[u8]) -> [u8; 16] {
    const SHIFTS: [[u32; 4]; 4] = [
        [7, 12, 17, 22],
        [5, 9, 14, 20],
        [4, 11, 16, 23],
        [6, 10, 15, 21],
    ];
    let mut padded = data.to_vec();
    padded.push(0x80);
    padded.resize(padded.len().next_multiple_of(64), 0);
    if padded.len() - data.len() < 9 {
        padded.resize(padded.len() + 64, 0);
    }
    let bits = (data.len() as u64).wrapping_mul(8);
    let end = padded.len();
    padded[end - 8..].copy_from_slice(&bits.to_le_bytes());

    let mut hash = [0x6745_2301_u32, 0xEFCD_AB89, 0x98BA_DCFE, 0x1032_5476];
    for block in padded.chunks_exact(64) {
        let mut words = [0; 16];
        for (word, bytes) in words.iter_mut().zip(block.chunks_exact(4)) {
            *word = u32::from_le_bytes(bytes.try_into().expect("four bytes"));
        }
        let [mut a, mut b, mut c, mut d] = hash;
        for step in 0..64 {
            let (mixed, word) = match step / 16 {
                0 => (b & c | !b & d, step),
                1 => (d & b | !d & c, 5 * step + 1),
                2 => (b ^ c ^ d, 3 * step + 5),
                _ => (c ^ (b | !d), 7 * step),
            };
            let constant = ((step as f64 + 1.0).sin().abs() * 4_294_967_296.0) as u32;
            let sum = a
                .wrapping_add(mixed)
                .wrapping_add(constant)
                .wrapping_add(words[word % 16]);
            a = d;
            d = c;
            c = b;
            b = b.wrapping_add(sum.rotate_left(SHIFTS[step / 16][step % 4]));
        }
        for (part, value) in hash.iter_mut().zip([a, b, c, d]) {
            *part = part.wrapping_add(value);
        }
    }
    let mut bytes = [0; 16];
    for (bytes, part) in bytes.chunks_exact_mut(4).zip(hash) {
        bytes.copy_from_slice(&part.to_le_bytes());
    }
    bytes
}

#[cfg(test)]
mod tests {
    use super::*;

    fn hexadecimal(bytes: &[u8]) -> String {
        bytes.iter().map(|byte| format!("{byte:02x}")).collect()
    }

    #[test]
    fn hashes_are_those_of_the_standard() {
        for (text, hash) in [
            ("", "d41d8cd98f00b204e9800998ecf8427e"),
            ("abc", "900150983cd24fb0d6963f7d28e17f72"),
            (
                "12345678901234567890123456789012345678901234567890123456789012345678901234567890",
                "57edf4a22be3c955ac49da2e2107b67a",
            ),
        ] {
            assert_eq!(hexadecimal(&md5(text.as_bytes())), hash);
        }
    }

    #[test]
    fn the_stream_cipher_has_its_known_results() {
        let mut data = *b"Plaintext";
        Rc4::new(b"Key").apply(&mut data);
        assert_eq!(hexadecimal(&data), "bbf316e8d940af0ad3");
    }

    #[test]
    fn a_password_can_be_checked_and_undoes_the_obfuscation() {
        let password = b"abc";
        let encryption = Encryption::Xor {
            key: xor_key(password),
            verifier: xor_verifier(password),
        };
        assert!(encryption.cipher("abd").is_none());
        assert!(encryption.cipher("").is_none());
        assert!(encryption.cipher("a password that is too long").is_none());
        let Some(Cipher::Xor(array)) = encryption.cipher("abc") else {
            panic!("the password fits");
        };
        let mut data = *b"some text";
        for (index, byte) in data.iter_mut().enumerate() {
            *byte = byte.rotate_left(5) ^ array[(100 + 9 + index) % 16];
        }
        Cipher::Xor(array).apply(&mut data, 100, 0);
        assert_eq!(&data, b"some text");
    }
}
