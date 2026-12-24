//! Bytes of package parts, which many owners hold at the same time.

use std::fmt::{Debug, Formatter};
use std::ops::{Deref, DerefMut};
use std::sync::Arc;

use serde::{Deserialize, Serialize};

/// The bytes of a part, held once for all their owners.
///
/// The worksheet part of a large workbook has a hundred megabytes and more. The package, the
/// worksheet that was read from it, and every copy of the workbook that an edit or a save makes
/// refer to the same bytes. Whoever changes them gets a copy of their own.
#[derive(Clone, Default, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize, Deserialize)]
#[serde(transparent)]
pub struct SharedBytes(Arc<Vec<u8>>);

impl SharedBytes {
    /// The bytes as a vector, without a copy when nothing else refers to them.
    pub fn into_vec(self) -> Vec<u8> {
        Arc::unwrap_or_clone(self.0)
    }

    /// Whether both refer to the same bytes in memory.
    pub fn is_shared_with(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.0, &other.0)
    }
}

impl Deref for SharedBytes {
    type Target = Vec<u8>;

    fn deref(&self) -> &Vec<u8> {
        &self.0
    }
}

impl DerefMut for SharedBytes {
    fn deref_mut(&mut self) -> &mut Vec<u8> {
        Arc::make_mut(&mut self.0)
    }
}

impl AsRef<[u8]> for SharedBytes {
    fn as_ref(&self) -> &[u8] {
        &self.0
    }
}

impl Debug for SharedBytes {
    fn fmt(&self, formatter: &mut Formatter<'_>) -> std::fmt::Result {
        Debug::fmt(&*self.0, formatter)
    }
}

impl From<Vec<u8>> for SharedBytes {
    fn from(bytes: Vec<u8>) -> Self {
        Self(Arc::new(bytes))
    }
}

impl From<&[u8]> for SharedBytes {
    fn from(bytes: &[u8]) -> Self {
        bytes.to_vec().into()
    }
}

impl From<SharedBytes> for Vec<u8> {
    fn from(bytes: SharedBytes) -> Self {
        bytes.into_vec()
    }
}

impl PartialEq<[u8]> for SharedBytes {
    fn eq(&self, other: &[u8]) -> bool {
        self.as_slice() == other
    }
}

impl PartialEq<&[u8]> for SharedBytes {
    fn eq(&self, other: &&[u8]) -> bool {
        self.as_slice() == *other
    }
}

impl<const N: usize> PartialEq<[u8; N]> for SharedBytes {
    fn eq(&self, other: &[u8; N]) -> bool {
        self.as_slice() == other
    }
}

impl<const N: usize> PartialEq<&[u8; N]> for SharedBytes {
    fn eq(&self, other: &&[u8; N]) -> bool {
        self.as_slice() == *other
    }
}

impl PartialEq<Vec<u8>> for SharedBytes {
    fn eq(&self, other: &Vec<u8>) -> bool {
        *self.0 == *other
    }
}

impl PartialEq<SharedBytes> for Vec<u8> {
    fn eq(&self, other: &SharedBytes) -> bool {
        *self == *other.0
    }
}

#[cfg(test)]
mod tests {
    use super::SharedBytes;

    #[test]
    fn copies_share_bytes_until_one_is_changed() {
        let first = SharedBytes::from(b"<row/>".to_vec());
        let mut second = first.clone();
        assert!(second.is_shared_with(&first));

        second.extend_from_slice(b"<row/>");

        assert!(!second.is_shared_with(&first));
        assert_eq!(first, b"<row/>");
        assert_eq!(second.into_vec(), b"<row/><row/>");
    }

    #[test]
    fn a_sole_owner_gets_the_vector_without_a_copy() {
        let bytes = SharedBytes::from(vec![1, 2, 3]);
        let place = bytes.as_ptr();

        let vector = bytes.into_vec();

        assert_eq!(vector.as_ptr(), place);
    }
}
