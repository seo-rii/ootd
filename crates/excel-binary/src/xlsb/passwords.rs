//! Passwords that protect workbooks and sheets. Only their hashes are stored.

use crate::records::Values;
use crate::xml::Xml;
use office_common::OmResult;

/// A hash, its salt, and how it was made ([MS-XLSB] 2.5.80).
pub(super) struct PasswordHash {
    algorithm: Option<String>,
    hash: String,
    salt: String,
}

impl PasswordHash {
    pub fn read(values: &mut Values<'_>) -> OmResult<Self> {
        let mut bytes = || -> OmResult<String> {
            let size = values.count(1)?;
            Ok(base64(values.take(size)?))
        };
        let (hash, salt) = (bytes()?, bytes()?);
        Ok(Self {
            algorithm: values.optional_text()?,
            hash,
            salt,
        })
    }

    /// Writes the attributes, whose names begin with what the password protects.
    pub fn write(&self, xml: &mut Xml, prefix: &str, spins: u32) {
        let Some(algorithm) = &self.algorithm else {
            return;
        };
        let name = |name: &str| {
            let (first, rest) = name.split_at(1);
            if prefix.is_empty() {
                name.to_string()
            } else {
                format!("{prefix}{}{rest}", first.to_ascii_uppercase())
            }
        };
        xml.attribute(&name("algorithmName"), algorithm);
        xml.attribute(&name("hashValue"), &self.hash);
        xml.attribute(&name("saltValue"), &self.salt);
        xml.attribute(&name("spinCount"), spins);
    }
}

fn base64(bytes: &[u8]) -> String {
    const DIGITS: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut text = String::new();
    for chunk in bytes.chunks(3) {
        let mut group = [0; 3];
        group[..chunk.len()].copy_from_slice(chunk);
        let group = u32::from_be_bytes([0, group[0], group[1], group[2]]);
        for digit in 0..4 {
            text.push(if digit <= chunk.len() {
                char::from(DIGITS[(group >> (18 - 6 * digit) & 63) as usize])
            } else {
                '='
            });
        }
    }
    text
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn hashes_are_written_in_base_64() {
        for (bytes, text) in [
            (&b""[..], ""),
            (b"f", "Zg=="),
            (b"fo", "Zm8="),
            (b"foo", "Zm9v"),
            (b"\xFF\xFE\xFD\xFC", "//79/A=="),
        ] {
            assert_eq!(base64(bytes), text);
        }
    }
}
