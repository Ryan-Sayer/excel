//! The hashes the encryption schemes name, over the RustCrypto crates.

use hmac::{Hmac, KeyInit, Mac};
use md5::Md5;
use sha1::Sha1;
use sha2::{Digest, Sha256, Sha384, Sha512};

/// The longest digest here (SHA-512).
pub(crate) const MAX_DIGEST: usize = 64;

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Hash {
    Md5,
    Sha1,
    Sha256,
    Sha384,
    Sha512,
}

fn run<D: Digest>(parts: &[&[u8]], out: &mut [u8; MAX_DIGEST]) -> usize {
    let mut d = D::new();
    for p in parts {
        d.update(p);
    }
    let r = d.finalize();
    out[..r.len()].copy_from_slice(&r);
    r.len()
}

macro_rules! mac {
    ($d:ty, $key:expr, $data:expr) => {{
        let mut m = <Hmac<$d> as KeyInit>::new_from_slice($key).ok()?;
        m.update($data);
        Some(m.finalize().into_bytes().to_vec())
    }};
}

impl Hash {
    /// The name a `<keyData hashAlgorithm="…">` attribute uses (MD5 and RIPEMD are not offered).
    pub fn from_name(name: &str) -> Option<Hash> {
        Some(match name {
            "SHA1" => Hash::Sha1,
            "SHA256" => Hash::Sha256,
            "SHA384" => Hash::Sha384,
            "SHA512" => Hash::Sha512,
            _ => return None,
        })
    }

    pub fn size(self) -> usize {
        match self {
            Hash::Md5 => 16,
            Hash::Sha1 => 20,
            Hash::Sha256 => 32,
            Hash::Sha384 => 48,
            Hash::Sha512 => 64,
        }
    }

    /// Hashes the parts as if joined, writing the digest into `out` and returning its length.
    pub fn digest_into(self, parts: &[&[u8]], out: &mut [u8; MAX_DIGEST]) -> usize {
        match self {
            Hash::Md5 => run::<Md5>(parts, out),
            Hash::Sha1 => run::<Sha1>(parts, out),
            Hash::Sha256 => run::<Sha256>(parts, out),
            Hash::Sha384 => run::<Sha384>(parts, out),
            Hash::Sha512 => run::<Sha512>(parts, out),
        }
    }

    pub fn digest(self, parts: &[&[u8]]) -> Vec<u8> {
        let mut out = [0u8; MAX_DIGEST];
        let n = self.digest_into(parts, &mut out);
        out[..n].to_vec()
    }

    pub fn hmac(self, key: &[u8], data: &[u8]) -> Option<Vec<u8>> {
        match self {
            Hash::Md5 => mac!(Md5, key, data),
            Hash::Sha1 => mac!(Sha1, key, data),
            Hash::Sha256 => mac!(Sha256, key, data),
            Hash::Sha384 => mac!(Sha384, key, data),
            Hash::Sha512 => mac!(Sha512, key, data),
        }
    }
}

/// Compares two byte strings without stopping at the first difference.
pub(crate) fn same(a: &[u8], b: &[u8]) -> bool {
    a.len() == b.len() && a.iter().zip(b).fold(0u8, |acc, (x, y)| acc | (x ^ y)) == 0
}

/// A password as Excel hashes it: UTF-16, little-endian, no terminator.
pub(crate) fn utf16le(s: &str) -> Vec<u8> {
    s.encode_utf16().flat_map(u16::to_le_bytes).collect()
}
