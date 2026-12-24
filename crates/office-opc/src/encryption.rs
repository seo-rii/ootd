//! Packages that are encrypted with a password, as `[MS-OFFCRYPTO]` describes them: ECMA-376
//! standard encryption, which Office 2007 wrote, and agile encryption, which it writes since.

use crate::compound_file::{CompoundFile, CompoundItem, write_compound_file};
use aes::cipher::generic_array::GenericArray;
use aes::cipher::{BlockDecrypt, BlockEncrypt, KeyInit};
use aes::{Aes128, Aes192, Aes256};
use hmac::digest::Digest;
use hmac::{Hmac, Mac};
use office_common::{OmError, OmResult};
use quick_xml::NsReader;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use sha1::Sha1;
use sha2::{Sha256, Sha384, Sha512};

/// The password with which Office opens a file without asking for one.
pub const DEFAULT_PASSWORD: &str = "VelvetSweatshop";
/// The most characters that Office takes for a password.
pub const MAX_PASSWORD_LENGTH: usize = 255;

const INFO_STREAM: &str = "EncryptionInfo";
const PACKAGE_STREAM: &str = "EncryptedPackage";
const ENCRYPTION_NAMESPACE: &str = "http://schemas.microsoft.com/office/2006/encryption";
const PASSWORD_NAMESPACE: &str = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";
const CERTIFICATE_NAMESPACE: &str =
    "http://schemas.microsoft.com/office/2006/keyEncryptor/certificate";

const BLOCK_SIZE: usize = 16;
const SEGMENT_SIZE: usize = 4096;
const MAX_SPIN_COUNT: u32 = 10_000_000;
const STANDARD_SPIN_COUNT: u32 = 50_000;
/// How often the packages that are written hash the password, as in Office.
const SPIN_COUNT: u32 = 100_000;

const VERIFIER_INPUT_KEY: [u8; 8] = [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79];
const VERIFIER_VALUE_KEY: [u8; 8] = [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e];
const PACKAGE_KEY_KEY: [u8; 8] = [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6];
const HMAC_KEY_KEY: [u8; 8] = [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6];
const HMAC_VALUE_KEY: [u8; 8] = [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33];

fn damaged(what: &str) -> OmError {
    OmError::parse(format!("the encrypted workbook is damaged: {what}"))
}

fn unsupported(what: impl std::fmt::Display) -> OmError {
    OmError::encrypted_workbook_unsupported(format!("encryption with {what} is not supported"))
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Hash {
    Sha1,
    Sha256,
    Sha384,
    Sha512,
}

fn digest<D: Digest>(parts: &[&[u8]]) -> Vec<u8> {
    let mut digest = D::new();
    for part in parts {
        digest.update(part);
    }
    digest.finalize().to_vec()
}

/// The hash of a password that has been hashed again and again.
fn spun<D: Digest>(salt: &[u8], password: &[u8], count: u32) -> Vec<u8> {
    let first = D::new().chain_update(salt).chain_update(password);
    let mut hash = first.finalize();
    for round in 0..count {
        let next = D::new().chain_update(round.to_le_bytes());
        hash = next.chain_update(&hash).finalize();
    }
    hash.to_vec()
}

impl Hash {
    fn named(name: &str) -> OmResult<Self> {
        match name {
            "SHA1" | "SHA-1" => Ok(Self::Sha1),
            "SHA256" | "SHA-256" => Ok(Self::Sha256),
            "SHA384" | "SHA-384" => Ok(Self::Sha384),
            "SHA512" | "SHA-512" => Ok(Self::Sha512),
            name => Err(unsupported(name)),
        }
    }

    fn of(self, parts: &[&[u8]]) -> Vec<u8> {
        match self {
            Self::Sha1 => digest::<Sha1>(parts),
            Self::Sha256 => digest::<Sha256>(parts),
            Self::Sha384 => digest::<Sha384>(parts),
            Self::Sha512 => digest::<Sha512>(parts),
        }
    }

    fn of_password(self, salt: &[u8], password: &str, count: u32) -> Vec<u8> {
        let units = password.encode_utf16();
        let password = units.flat_map(u16::to_le_bytes).collect::<Vec<_>>();
        match self {
            Self::Sha1 => spun::<Sha1>(salt, &password, count),
            Self::Sha256 => spun::<Sha256>(salt, &password, count),
            Self::Sha384 => spun::<Sha384>(salt, &password, count),
            Self::Sha512 => spun::<Sha512>(salt, &password, count),
        }
    }

    fn hmac(self, key: &[u8], parts: &[&[u8]]) -> OmResult<Vec<u8>> {
        macro_rules! hmac {
            ($digest:ty) => {{
                let mut hmac = <Hmac<$digest> as Mac>::new_from_slice(key)
                    .map_err(|_| damaged("the key of its check"))?;
                for part in parts {
                    hmac.update(part);
                }
                hmac.finalize().into_bytes().to_vec()
            }};
        }
        Ok(match self {
            Self::Sha1 => hmac!(Sha1),
            Self::Sha256 => hmac!(Sha256),
            Self::Sha384 => hmac!(Sha384),
            Self::Sha512 => hmac!(Sha512),
        })
    }
}

enum Cipher {
    Aes128(Aes128),
    Aes192(Aes192),
    Aes256(Aes256),
}

impl Cipher {
    fn new(key: &[u8]) -> OmResult<Self> {
        match key.len() {
            16 => Ok(Self::Aes128(Aes128::new(GenericArray::from_slice(key)))),
            24 => Ok(Self::Aes192(Aes192::new(GenericArray::from_slice(key)))),
            32 => Ok(Self::Aes256(Aes256::new(GenericArray::from_slice(key)))),
            length => Err(unsupported(format!("AES keys of {} bits", length * 8))),
        }
    }

    fn decrypt_block(&self, block: &mut [u8]) {
        let block = GenericArray::from_mut_slice(block);
        match self {
            Self::Aes128(aes) => aes.decrypt_block(block),
            Self::Aes192(aes) => aes.decrypt_block(block),
            Self::Aes256(aes) => aes.decrypt_block(block),
        }
    }

    fn encrypt_block(&self, block: &mut [u8]) {
        let block = GenericArray::from_mut_slice(block);
        match self {
            Self::Aes128(aes) => aes.encrypt_block(block),
            Self::Aes192(aes) => aes.encrypt_block(block),
            Self::Aes256(aes) => aes.encrypt_block(block),
        }
    }

    /// Decrypts whole blocks that are chained from an initialization vector on.
    fn decrypt(&self, vector: &[u8], data: &mut [u8]) {
        let mut previous = [0; BLOCK_SIZE];
        previous.copy_from_slice(vector);
        for block in data.chunks_exact_mut(BLOCK_SIZE) {
            let mut encrypted = [0; BLOCK_SIZE];
            encrypted.copy_from_slice(block);
            self.decrypt_block(block);
            for (byte, mask) in block.iter_mut().zip(previous) {
                *byte ^= mask;
            }
            previous = encrypted;
        }
    }

    fn encrypt(&self, vector: &[u8], data: &mut [u8]) {
        let mut previous = [0; BLOCK_SIZE];
        previous.copy_from_slice(vector);
        for block in data.chunks_exact_mut(BLOCK_SIZE) {
            for (byte, mask) in block.iter_mut().zip(previous) {
                *byte ^= mask;
            }
            self.encrypt_block(block);
            previous.copy_from_slice(block);
        }
    }
}

/// Cuts a hash to a length, or fills it up as the specification has it.
fn fitted(mut hash: Vec<u8>, length: usize) -> Vec<u8> {
    hash.resize(length, 0x36);
    hash
}

/// The salt and the algorithms of an element of agile encryption.
#[derive(Debug, Clone)]
struct KeyData {
    salt: Vec<u8>,
    key_length: usize,
    hash: Hash,
    hash_size: usize,
}

impl KeyData {
    fn read(element: &BytesStart<'_>) -> OmResult<Self> {
        let cipher = text(element, "cipherAlgorithm")?;
        if cipher != "AES" {
            return Err(unsupported(cipher));
        }
        let chaining = text(element, "cipherChaining")?;
        if chaining != "ChainingModeCBC" {
            return Err(unsupported(chaining));
        }
        let key_bits = number(element, "keyBits")?;
        let data = Self {
            salt: binary(element, "saltValue")?,
            key_length: key_bits as usize / 8,
            hash: Hash::named(&text(element, "hashAlgorithm")?)?,
            hash_size: number(element, "hashSize")? as usize,
        };
        if !matches!(key_bits, 128 | 192 | 256) {
            return Err(unsupported(format!("AES keys of {key_bits} bits")));
        }
        if number(element, "blockSize")? as usize != BLOCK_SIZE
            || number(element, "saltSize")? as usize != data.salt.len()
            || data.hash_size != data.hash.of(&[]).len()
        {
            return Err(damaged("the sizes of its algorithms"));
        }
        Ok(data)
    }

    fn vector(&self, block_key: Option<&[u8]>) -> Vec<u8> {
        let vector = match block_key {
            Some(block_key) => self.hash.of(&[&self.salt, block_key]),
            None => self.salt.clone(),
        };
        fitted(vector, BLOCK_SIZE)
    }
}

/// The element with the key of the package, which the password opens.
#[derive(Debug, Clone)]
struct PasswordKey {
    data: KeyData,
    spin_count: u32,
    verifier_input: Vec<u8>,
    verifier_value: Vec<u8>,
    package_key: Vec<u8>,
}

impl PasswordKey {
    fn read(element: &BytesStart<'_>) -> OmResult<Self> {
        let spin_count = number(element, "spinCount")?;
        if spin_count > MAX_SPIN_COUNT {
            return Err(damaged("the number of its rounds"));
        }
        Ok(Self {
            data: KeyData::read(element)?,
            spin_count,
            verifier_input: blocks(element, "encryptedVerifierHashInput")?,
            verifier_value: blocks(element, "encryptedVerifierHashValue")?,
            package_key: blocks(element, "encryptedKeyValue")?,
        })
    }

    fn cipher(&self, hash: &[u8], block_key: &[u8]) -> OmResult<Cipher> {
        let key = self.data.hash.of(&[hash, block_key]);
        Cipher::new(&fitted(key, self.data.key_length))
    }

    /// The key of the package, unless the password is another one.
    fn open(&self, password: &str) -> OmResult<Option<Vec<u8>>> {
        let KeyData { salt, hash, .. } = &self.data;
        let spun = hash.of_password(salt, password, self.spin_count);
        let vector = self.data.vector(None);
        let decrypted = |data: &[u8], block_key: &[u8]| -> OmResult<Vec<u8>> {
            let mut data = data.to_vec();
            self.cipher(&spun, block_key)?.decrypt(&vector, &mut data);
            Ok(data)
        };
        let mut input = decrypted(&self.verifier_input, &VERIFIER_INPUT_KEY)?;
        let value = decrypted(&self.verifier_value, &VERIFIER_VALUE_KEY)?;
        // What fills the last block up is no part of the input.
        input.truncate(salt.len());
        if value.get(..self.data.hash_size) != Some(hash.of(&[&input]).as_slice()) {
            return Ok(None);
        }
        decrypted(&self.package_key, &PACKAGE_KEY_KEY).map(Some)
    }
}

#[derive(Debug, Clone)]
struct Agile {
    key_data: KeyData,
    /// The encrypted key and the encrypted value of the check for changes.
    integrity: Option<(Vec<u8>, Vec<u8>)>,
    password_key: PasswordKey,
}

#[derive(Debug, Clone)]
struct Standard {
    key_length: usize,
    salt: Vec<u8>,
    verifier: Vec<u8>,
    verifier_hash: Vec<u8>,
}

#[derive(Debug, Clone)]
enum Method {
    Agile(Box<Agile>),
    Standard(Standard),
}

/// An encrypted package whose password is still to be given.
#[derive(Debug, Clone)]
pub struct EncryptedPackage {
    method: Method,
    /// The size of the package and the encrypted bytes.
    stream: Vec<u8>,
}

/// Whether a file is a compound file with the streams of an encrypted package. It can still turn
/// out to be damaged.
pub fn is_encrypted_package(input: &[u8]) -> bool {
    CompoundFile::has_signature(input) && streams(input).is_some()
}

fn streams(input: &[u8]) -> Option<(Vec<u8>, Vec<u8>)> {
    let file = CompoundFile::parse(input).ok()?;
    let stream = |name: &str| file.stream(name).ok().flatten();
    Some((stream(INFO_STREAM)?, stream(PACKAGE_STREAM)?))
        .filter(|(info, package)| !info.is_empty() && !package.is_empty())
}

impl EncryptedPackage {
    /// Reads how a package is encrypted, or gives `None` for a file that is none.
    pub fn read(input: &[u8]) -> OmResult<Option<Self>> {
        if !CompoundFile::has_signature(input) {
            return Ok(None);
        }
        let Some((info, stream)) = streams(input) else {
            return Ok(None);
        };
        let version = |place: usize| -> Option<u16> {
            Some(u16::from_le_bytes([
                *info.get(place)?,
                *info.get(place + 1)?,
            ]))
        };
        let method = match (version(0), version(2)) {
            (Some(4), Some(4)) => {
                Method::Agile(Box::new(read_agile(info.get(8..).unwrap_or_default())?))
            }
            (Some(2..=4), Some(2)) => Method::Standard(read_standard(&info)?),
            (Some(3 | 4), Some(3)) => return Err(unsupported("a method of its own")),
            _ => return Err(damaged("the version of its encryption")),
        };
        Ok(Some(Self { method, stream }))
    }

    /// The package, unless the password is another one.
    pub fn decrypt(&self, password: &str) -> OmResult<Option<Vec<u8>>> {
        let (size, encrypted) = self
            .stream
            .split_first_chunk::<8>()
            .ok_or_else(|| damaged("the size of the package"))?;
        let mut data = encrypted[..encrypted.len() / BLOCK_SIZE * BLOCK_SIZE].to_vec();
        match &self.method {
            Method::Standard(standard) => {
                let Some(cipher) = standard.open(password)? else {
                    return Ok(None);
                };
                for block in data.chunks_exact_mut(BLOCK_SIZE) {
                    cipher.decrypt_block(block);
                }
            }
            Method::Agile(agile) => {
                let Some(mut key) = agile.password_key.open(password)? else {
                    return Ok(None);
                };
                key.truncate(agile.key_data.key_length);
                let cipher = Cipher::new(&key)?;
                agile.check(&cipher, &self.stream)?;
                for (index, segment) in data.chunks_mut(SEGMENT_SIZE).enumerate() {
                    let block_key = (index as u32).to_le_bytes();
                    cipher.decrypt(&agile.key_data.vector(Some(&block_key)), segment);
                }
            }
        }
        let size = usize::try_from(u64::from_le_bytes(*size)).unwrap_or(usize::MAX);
        if size > data.len() {
            return Err(damaged("a part of the package is missing"));
        }
        data.truncate(size);
        Ok(Some(data))
    }
}

impl Agile {
    /// Refuses a package that was changed after it was encrypted.
    fn check(&self, cipher: &Cipher, stream: &[u8]) -> OmResult<()> {
        let Some((key, value)) = &self.integrity else {
            return Ok(());
        };
        let KeyData {
            hash, hash_size, ..
        } = &self.key_data;
        let (mut key, mut value) = (key.clone(), value.clone());
        cipher.decrypt(&self.key_data.vector(Some(&HMAC_KEY_KEY)), &mut key);
        cipher.decrypt(&self.key_data.vector(Some(&HMAC_VALUE_KEY)), &mut value);
        key.truncate(*hash_size);
        if value.get(..*hash_size) != Some(hash.hmac(&key, &[stream])?.as_slice()) {
            return Err(damaged("it was changed after it was encrypted"));
        }
        Ok(())
    }
}

impl Standard {
    fn open(&self, password: &str) -> OmResult<Option<Cipher>> {
        let hash = Hash::Sha1;
        let spun = hash.of_password(&self.salt, password, STANDARD_SPIN_COUNT);
        let last = hash.of(&[&spun, &[0; 4]]);
        let mut key = Vec::new();
        for filling in [0x36, 0x5c] {
            let mut buffer = [filling; 64];
            for (byte, mask) in buffer.iter_mut().zip(&last) {
                *byte ^= mask;
            }
            key.extend(hash.of(&[&buffer]));
        }
        key.truncate(self.key_length);
        let cipher = Cipher::new(&key)?;
        let (mut verifier, mut expected) = (self.verifier.clone(), self.verifier_hash.clone());
        for data in [&mut verifier, &mut expected] {
            for block in data.chunks_exact_mut(BLOCK_SIZE) {
                cipher.decrypt_block(block);
            }
        }
        let is_right = expected.starts_with(&hash.of(&[&verifier]));
        Ok(is_right.then_some(cipher))
    }
}

fn read_standard(info: &[u8]) -> OmResult<Standard> {
    const AES_FLAG: u32 = 0x20;
    const EXTERNAL_FLAG: u32 = 0x10;
    let number = |place: usize| -> OmResult<u32> {
        let bytes = place.checked_add(4).and_then(|end| info.get(place..end));
        let bytes = bytes.and_then(|bytes| bytes.try_into().ok());
        bytes
            .map(u32::from_le_bytes)
            .ok_or_else(|| damaged("the header of its encryption"))
    };
    let header = 12;
    let (flags, algorithm, hash) = (number(header)?, number(header + 8)?, number(header + 12)?);
    if flags & EXTERNAL_FLAG != 0 || flags & AES_FLAG == 0 {
        return Err(unsupported("another algorithm than AES"));
    }
    let key_bits = match (algorithm, number(header + 16)?) {
        (0x660e, 0 | 128) | (0, 0 | 128) => 128,
        (0x660f, 0 | 192) | (0, 192) => 192,
        (0x6610, 0 | 256) | (0, 256) => 256,
        (algorithm, _) => return Err(unsupported(format!("the algorithm {algorithm:#x}"))),
    };
    if !matches!(hash, 0 | 0x8004) {
        return Err(unsupported(format!("the hash {hash:#x}")));
    }
    let verifier = header.saturating_add(number(8)? as usize);
    let bytes = |place: usize, length: usize| {
        let start = verifier.saturating_add(place);
        info.get(start..start.saturating_add(length))
            .map(<[u8]>::to_vec)
            .ok_or_else(|| damaged("the check of its password"))
    };
    if number(verifier)? != 16 || number(verifier.saturating_add(36))? != 20 {
        return Err(damaged("the sizes of its algorithms"));
    }
    Ok(Standard {
        key_length: key_bits / 8,
        salt: bytes(4, 16)?,
        verifier: bytes(20, 16)?,
        verifier_hash: bytes(40, 32)?,
    })
}

fn read_agile(xml: &[u8]) -> OmResult<Agile> {
    let invalid = |_| damaged("the description of its encryption");
    let mut reader = NsReader::from_reader(xml);
    let (mut key_data, mut integrity, mut password_key) = (None, None, None);
    loop {
        let (namespace, event) = reader.read_resolved_event().map_err(invalid)?;
        let element = match event {
            Event::Start(element) | Event::Empty(element) => element,
            Event::Eof => break,
            _ => continue,
        };
        let ResolveResult::Bound(namespace) = namespace else {
            continue;
        };
        let is_in = |wanted: &str| namespace.as_ref() == wanted.as_bytes();
        match element.local_name().as_ref() {
            b"keyData" if is_in(ENCRYPTION_NAMESPACE) => {
                key_data = Some(KeyData::read(&element)?);
            }
            b"dataIntegrity" if is_in(ENCRYPTION_NAMESPACE) => {
                integrity = Some((
                    blocks(&element, "encryptedHmacKey")?,
                    blocks(&element, "encryptedHmacValue")?,
                ));
            }
            b"encryptedKey" if is_in(PASSWORD_NAMESPACE) => {
                password_key = Some(PasswordKey::read(&element)?);
            }
            _ => {}
        }
    }
    Ok(Agile {
        key_data: key_data.ok_or_else(|| damaged("the description of its encryption"))?,
        integrity,
        password_key: password_key.ok_or_else(|| unsupported("certificates alone"))?,
    })
}

fn text(element: &BytesStart<'_>, name: &str) -> OmResult<String> {
    let attribute = element.try_get_attribute(name).ok().flatten();
    attribute
        .and_then(|attribute| attribute.unescape_value().ok().map(String::from))
        .ok_or_else(|| damaged(&format!("{name} is missing")))
}

fn number(element: &BytesStart<'_>, name: &str) -> OmResult<u32> {
    let number = text(element, name)?.trim().parse();
    number.map_err(|_| damaged(&format!("{name} is no number")))
}

fn binary(element: &BytesStart<'_>, name: &str) -> OmResult<Vec<u8>> {
    decode_base64(&text(element, name)?).ok_or_else(|| damaged(&format!("{name} is no Base64")))
}

fn blocks(element: &BytesStart<'_>, name: &str) -> OmResult<Vec<u8>> {
    let bytes = binary(element, name)?;
    if bytes.is_empty() || bytes.len() % BLOCK_SIZE != 0 {
        return Err(damaged(&format!("the length of {name}")));
    }
    Ok(bytes)
}

const BASE64: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

fn encode_base64(bytes: &[u8]) -> String {
    let mut text = String::new();
    for chunk in bytes.chunks(3) {
        let bits = (0..3).fold(0, |bits, index| {
            bits << 8 | u32::from(chunk.get(index).copied().unwrap_or(0))
        });
        for index in 0..4 {
            text.push(if index <= chunk.len() {
                char::from(BASE64[(bits >> (18 - 6 * index) & 63) as usize])
            } else {
                '='
            });
        }
    }
    text
}

fn decode_base64(text: &str) -> Option<Vec<u8>> {
    let characters = text.bytes().filter(|byte| !byte.is_ascii_whitespace());
    let characters = characters.collect::<Vec<_>>();
    if characters.len() % 4 != 0 {
        return None;
    }
    let padding = characters.iter().rev().take_while(|byte| **byte == b'=');
    let padding = padding.count();
    if padding > 2 {
        return None;
    }
    let (mut bytes, mut bits) = (Vec::with_capacity(characters.len() / 4 * 3), 0_u32);
    let data = &characters[..characters.len() - padding];
    for (index, character) in data.iter().enumerate() {
        let digit = BASE64.iter().position(|digit| digit == character)?;
        bits = bits << 6 | digit as u32;
        if index % 4 > 0 {
            bytes.push((bits >> (6 - 2 * (index % 4))) as u8);
        }
    }
    Some(bytes)
}

/// Encrypts a package as Office does today: with AES-256 and SHA-512.
pub fn encrypt_package(package: &[u8], password: &str) -> OmResult<Vec<u8>> {
    encrypt_with(package, password, SPIN_COUNT)
}

fn random<const LENGTH: usize>() -> OmResult<[u8; LENGTH]> {
    let mut bytes = [0; LENGTH];
    getrandom::fill(&mut bytes)
        .map_err(|error| OmError::io(format!("no random numbers for the encryption: {error}")))?;
    Ok(bytes)
}

fn encrypt_with(package: &[u8], password: &str, spin_count: u32) -> OmResult<Vec<u8>> {
    let length = password.encode_utf16().count();
    if !(1..=MAX_PASSWORD_LENGTH).contains(&length) {
        return Err(OmError::invalid_argument(format!(
            "a password must have 1 to {MAX_PASSWORD_LENGTH} characters"
        )));
    }
    let hash = Hash::Sha512;
    let key_data = || -> OmResult<KeyData> {
        Ok(KeyData {
            salt: random::<16>()?.to_vec(),
            key_length: 32,
            hash,
            hash_size: 64,
        })
    };
    let (package_data, password_data) = (key_data()?, key_data()?);
    let package_key = random::<32>()?;
    let cipher = Cipher::new(&package_key)?;

    let mut stream = Vec::with_capacity(package.len() + 8 + BLOCK_SIZE);
    stream.extend_from_slice(&(package.len() as u64).to_le_bytes());
    stream.extend_from_slice(package);
    stream.resize(8 + package.len().next_multiple_of(BLOCK_SIZE), 0);
    for (index, segment) in stream[8..].chunks_mut(SEGMENT_SIZE).enumerate() {
        let block_key = (index as u32).to_le_bytes();
        cipher.encrypt(&package_data.vector(Some(&block_key)), segment);
    }

    let mut hmac_key = random::<64>()?;
    let mut hmac_value = hash.hmac(&hmac_key, &[&stream])?;
    cipher.encrypt(&package_data.vector(Some(&HMAC_KEY_KEY)), &mut hmac_key);
    cipher.encrypt(&package_data.vector(Some(&HMAC_VALUE_KEY)), &mut hmac_value);

    let mut password_key = PasswordKey {
        spin_count,
        verifier_input: random::<16>()?.to_vec(),
        verifier_value: Vec::new(),
        package_key: package_key.to_vec(),
        data: password_data,
    };
    password_key.verifier_value = hash.of(&[&password_key.verifier_input]);
    let spun = hash.of_password(&password_key.data.salt, password, spin_count);
    let vector = password_key.data.vector(None);
    let sealed = |mut data: Vec<u8>, block_key: &[u8]| -> OmResult<String> {
        let cipher = password_key.cipher(&spun, block_key)?;
        cipher.encrypt(&vector, &mut data);
        Ok(encode_base64(&data))
    };
    let algorithms = |data: &KeyData| {
        format!(
            r#"saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="{}""#,
            encode_base64(&data.salt)
        )
    };
    let description = format!(
        concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n",
            r#"<encryption xmlns="{}" xmlns:p="{}" xmlns:c="{}"><keyData {}/>"#,
            r#"<dataIntegrity encryptedHmacKey="{}" encryptedHmacValue="{}"/>"#,
            r#"<keyEncryptors><keyEncryptor uri="{}"><p:encryptedKey spinCount="{}" {} "#,
            r#"encryptedVerifierHashInput="{}" encryptedVerifierHashValue="{}" "#,
            r#"encryptedKeyValue="{}"/></keyEncryptor></keyEncryptors></encryption>"#
        ),
        ENCRYPTION_NAMESPACE,
        PASSWORD_NAMESPACE,
        CERTIFICATE_NAMESPACE,
        algorithms(&package_data),
        encode_base64(&hmac_key),
        encode_base64(&hmac_value),
        PASSWORD_NAMESPACE,
        spin_count,
        algorithms(&password_key.data),
        sealed(password_key.verifier_input.clone(), &VERIFIER_INPUT_KEY)?,
        sealed(password_key.verifier_value.clone(), &VERIFIER_VALUE_KEY)?,
        sealed(password_key.package_key.clone(), &PACKAGE_KEY_KEY)?,
    );
    let mut info = vec![4, 0, 4, 0, 0x40, 0, 0, 0];
    info.extend_from_slice(description.as_bytes());
    write_compound_file(vec![
        ("\u{6}DataSpaces".to_string(), data_spaces()),
        (INFO_STREAM.to_string(), CompoundItem::Stream(info)),
        (PACKAGE_STREAM.to_string(), CompoundItem::Stream(stream)),
    ])
}

/// The storage that says that the stream with the package is encrypted.
fn data_spaces() -> CompoundItem {
    const DATA_SPACE: &str = "StrongEncryptionDataSpace";
    const TRANSFORM: &str = "StrongEncryptionTransform";
    let prefixed = |text: &str| {
        let units = text.encode_utf16().flat_map(u16::to_le_bytes);
        let units = units.collect::<Vec<_>>();
        let mut bytes = (units.len() as u32).to_le_bytes().to_vec();
        bytes.extend(units);
        bytes.resize(bytes.len().next_multiple_of(4), 0);
        bytes
    };
    let numbers = |numbers: &[u32]| {
        let bytes = numbers.iter().flat_map(|number| number.to_le_bytes());
        bytes.collect::<Vec<_>>()
    };
    // The versions of the reader, the updater, and the writer.
    let versions = numbers(&[1, 1, 1]);
    let stream =
        |name: &str, parts: &[Vec<u8>]| (name.to_string(), CompoundItem::Stream(parts.concat()));
    let storage = |name: &str, item: (String, CompoundItem)| {
        (name.to_string(), CompoundItem::Storage(vec![item].into()))
    };

    let entry = [
        numbers(&[1, 0]),
        prefixed(PACKAGE_STREAM),
        prefixed(DATA_SPACE),
    ]
    .concat();
    let entry_length = entry.len() as u32 + 4;
    let map = [numbers(&[8, 1, entry_length]), entry];
    let identity = [
        numbers(&[1]),
        prefixed("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}"),
    ]
    .concat();
    let transform = [
        numbers(&[identity.len() as u32 + 4]),
        identity,
        prefixed("Microsoft.Container.EncryptionTransform"),
        versions.clone(),
        // No name of an algorithm, no block size, and no mode, and the size of what follows.
        numbers(&[0, 0, 0, 4]),
    ];
    let items = vec![
        stream(
            "Version",
            &[prefixed("Microsoft.Container.DataSpaces"), versions],
        ),
        stream("DataSpaceMap", &map),
        storage(
            "DataSpaceInfo",
            stream(DATA_SPACE, &[numbers(&[8, 1]), prefixed(TRANSFORM)]),
        ),
        storage(
            "TransformInfo",
            storage(TRANSFORM, stream("\u{6}Primary", &transform)),
        ),
    ];
    CompoundItem::Storage(items.into())
}

#[cfg(test)]
mod tests;
