//! Password-protected `.xlsx` and `.xlsm` ([MS-OFFCRYPTO]): Agile encryption (Office 2010 and later)
//! and Standard encryption (Office 2007). Every length and count read from the file is checked before
//! it is used, so a damaged `EncryptionInfo` is an error, never a panic or a long wait.

use aes::{Aes128, Aes192, Aes256};
use cbc::cipher::{BlockCipherDecrypt, BlockModeDecrypt, KeyInit, KeyIvInit, block_padding::NoPadding};

use super::hash::{Hash, MAX_DIGEST, same, utf16le};
use crate::error::{Error, Result};
use crate::xml::{Event, Reader, Tag, local};

/// The most password-hash rounds a file may ask for. Excel writes 100,000; a file asking for more is
/// refused rather than left to run for minutes.
const SPIN_LIMIT: u64 = 10_000_000;

// The fixed "block keys" Agile encryption mixes into each derived key.
const VERIFIER_INPUT: [u8; 8] = [0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79];
const VERIFIER_HASH: [u8; 8] = [0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E];
const PACKAGE_KEY: [u8; 8] = [0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6];
const INTEGRITY_KEY: [u8; 8] = [0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6];
const INTEGRITY_VALUE: [u8; 8] = [0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33];

const PASSWORD_URI: &str = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

fn damaged(why: &str) -> Error {
    Error::Unsupported(format!("the encrypted workbook is damaged: {why}"))
}

fn unsupported(what: &str) -> Error {
    Error::Unsupported(format!("this workbook uses {what}, which is not supported"))
}

/// How a workbook was encrypted, read from its `EncryptionInfo` stream.
pub(crate) enum Scheme {
    Agile(Box<Agile>),
    Standard(Standard),
}

impl Scheme {
    pub fn parse(info: &[u8]) -> Result<Scheme> {
        let word = |at: usize| info.get(at..at + 2).map(|b| u16::from_le_bytes([b[0], b[1]]));
        let (Some(major), Some(minor)) = (word(0), word(2)) else {
            return Err(damaged("EncryptionInfo is cut short"));
        };
        match (major, minor) {
            (4, 4) => Agile::parse(info.get(8..).unwrap_or_default()).map(|a| Scheme::Agile(Box::new(a))),
            (2..=4, 2) => Standard::parse(info).map(Scheme::Standard),
            (3 | 4, 3) => Err(unsupported("extensible encryption")),
            _ => Err(unsupported(&format!("encryption version {major}.{minor}"))),
        }
    }

    /// The plain zip package, or [`Error::WrongPassword`].
    pub fn decrypt(&self, package: &[u8], password: &str) -> Result<Vec<u8>> {
        match self {
            Scheme::Agile(a) => a.decrypt(package, password),
            Scheme::Standard(s) => s.decrypt(package, password),
        }
    }
}

// ---------------------------------------------------------------------------------------------
// Agile

/// The cipher and hash a `keyData` or `encryptedKey` element names.
struct Params {
    salt: Vec<u8>,
    key_bytes: usize,
    hash: Hash,
}

impl Params {
    fn read(tag: &Tag<'_>) -> Result<Params> {
        let attr = |name: &str| tag.attr_str(name.as_bytes());
        let cipher = attr("cipherAlgorithm").unwrap_or_default();
        if cipher != "AES" {
            return Err(unsupported(&format!("the {cipher} cipher")));
        }
        let chaining = attr("cipherChaining").unwrap_or_default();
        if chaining != "ChainingModeCBC" {
            return Err(unsupported(&format!("the {chaining} cipher mode")));
        }
        let name = attr("hashAlgorithm").unwrap_or_default();
        let hash = Hash::from_name(&name).ok_or_else(|| unsupported(&format!("the {name} hash")))?;
        let number = |n: &str| attr(n).and_then(|v| v.trim().parse::<usize>().ok());
        if number("blockSize") != Some(16) {
            return Err(damaged("an unusable cipher block size"));
        }
        let bits = number("keyBits").unwrap_or(0);
        if !matches!(bits, 128 | 192 | 256) {
            return Err(damaged("an unusable key size"));
        }
        if number("hashSize") != Some(hash.size()) {
            return Err(damaged("the hash size does not fit the hash"));
        }
        let salt = attr("saltValue").and_then(|v| base64(&v)).ok_or_else(|| damaged("an unreadable salt"))?;
        if salt.is_empty() || salt.len() > 1024 {
            return Err(damaged("an unusable salt"));
        }
        Ok(Params { salt, key_bytes: bits / 8, hash })
    }

    /// The IV for one block of the package, or for one of the integrity values.
    fn iv(&self, block: &[u8]) -> [u8; 16] {
        fit16(&self.hash.digest(&[&self.salt, block]))
    }
}

/// The password key encryptor: what is needed to check a password and unwrap the package key.
struct Wrap {
    params: Params,
    spins: u32,
    verifier_input: Vec<u8>,
    verifier_hash: Vec<u8>,
    key_value: Vec<u8>,
}

pub(crate) struct Agile {
    data: Params,
    wrap: Wrap,
    /// The encrypted HMAC key and value, when the file carries a `dataIntegrity` element.
    integrity: Option<(Vec<u8>, Vec<u8>)>,
}

impl Agile {
    fn parse(xml: &[u8]) -> Result<Agile> {
        let mut reader = Reader::new(xml);
        let mut data = None;
        let mut wrap: Option<Wrap> = None;
        let mut integrity = None;
        let mut password_encryptor = false;
        loop {
            match reader.next() {
                Event::Start(tag) | Event::Empty(tag) => match tag.local_name() {
                    b"keyData" => data = Some(Params::read(&tag)?),
                    b"keyEncryptor" => password_encryptor = tag.attr_str(b"uri").is_some_and(|u| u == PASSWORD_URI),
                    b"encryptedKey" if password_encryptor && wrap.is_none() => wrap = Some(Wrap::read(&tag)?),
                    b"dataIntegrity" => {
                        let get = |n: &str| tag.attr_str(n.as_bytes()).and_then(|v| base64(&v));
                        integrity = get("encryptedHmacKey").zip(get("encryptedHmacValue"));
                        if integrity.is_none() {
                            return Err(damaged("an unreadable integrity check"));
                        }
                    }
                    _ => {}
                },
                Event::End(name) if local(name) == b"keyEncryptor" => password_encryptor = false,
                Event::Eof => break,
                _ => {}
            }
        }
        let data = data.ok_or_else(|| damaged("it names no key data"))?;
        let wrap = wrap.ok_or_else(|| unsupported("a way of unlocking it other than a password"))?;
        Ok(Agile { data, wrap, integrity })
    }

    fn decrypt(&self, package: &[u8], password: &str) -> Result<Vec<u8>> {
        let wrap = &self.wrap;
        let seed = spin(wrap.params.hash, &wrap.params.salt, password, wrap.spins);
        let unwrap = |encrypted: &[u8], block: &[u8; 8]| -> Result<Vec<u8>> {
            let key = fit(&wrap.params.hash.digest(&[&seed, block]), wrap.params.key_bytes, 0x36);
            cbc_decrypt(encrypted, &key, &fit16(&wrap.params.salt))
        };
        let verifier = unwrap(&wrap.verifier_input, &VERIFIER_INPUT)?;
        let verifier_hash = unwrap(&wrap.verifier_hash, &VERIFIER_HASH)?;
        let size = wrap.params.hash.size();
        let computed = wrap.params.hash.digest(&[&verifier[..wrap.params.salt.len().min(verifier.len())]]);
        if verifier_hash.len() < size || !same(&computed, &verifier_hash[..size]) {
            return Err(Error::WrongPassword);
        }
        // From here the password is right, so a failure means the file is damaged.
        let mut secret = unwrap(&wrap.key_value, &PACKAGE_KEY)?;
        if secret.len() < self.data.key_bytes {
            return Err(damaged("the package key is too short"));
        }
        secret.truncate(self.data.key_bytes);

        if let Some((enc_key, enc_value)) = &self.integrity {
            let hmac_key = cbc_decrypt(enc_key, &secret, &self.data.iv(&INTEGRITY_KEY))?;
            let expected = cbc_decrypt(enc_value, &secret, &self.data.iv(&INTEGRITY_VALUE))?;
            let size = self.data.hash.size();
            // The specification says a hash-sized key; some writers use a salt-sized one.
            let authentic = expected.len() >= size
                && [size, self.data.salt.len()]
                    .iter()
                    .filter(|&&n| n <= hmac_key.len())
                    .any(|&n| self.data.hash.hmac(&hmac_key[..n], package).is_some_and(|mac| same(&mac, &expected[..size])));
            if !authentic {
                return Err(damaged("it failed its integrity check"));
            }
        }

        let (size, body) = split_package(package)?;
        let mut plain = body[..size.div_ceil(16) * 16].to_vec();
        for (index, segment) in plain.chunks_mut(4096).enumerate() {
            let iv = self.data.iv(&(index as u32).to_le_bytes());
            decrypt_in_place(segment, &secret, Some(&iv))?;
        }
        plain.truncate(size);
        Ok(plain)
    }
}

impl Wrap {
    fn read(tag: &Tag<'_>) -> Result<Wrap> {
        let spins = tag.attr_str(b"spinCount").and_then(|v| v.trim().parse::<u64>().ok()).ok_or_else(|| damaged("no spin count"))?;
        if spins > SPIN_LIMIT {
            return Err(Error::Unsupported(format!(
                "the encryption asks for {spins} password rounds, which is more than this crate will do"
            )));
        }
        let get = |n: &str| tag.attr_str(n.as_bytes()).and_then(|v| base64(&v)).ok_or_else(|| damaged("an unreadable key"));
        Ok(Wrap {
            params: Params::read(tag)?,
            spins: spins as u32,
            verifier_input: get("encryptedVerifierHashInput")?,
            verifier_hash: get("encryptedVerifierHashValue")?,
            key_value: get("encryptedKeyValue")?,
        })
    }
}

/// The password hash all the keys start from: `H(salt + password)`, then `H(round + previous)` for each
/// round.
fn spin(hash: Hash, salt: &[u8], password: &str, rounds: u32) -> Vec<u8> {
    let mut value = [0u8; MAX_DIGEST];
    let mut len = hash.digest_into(&[salt, &utf16le(password)], &mut value);
    let mut next = [0u8; MAX_DIGEST];
    for round in 0..rounds {
        len = hash.digest_into(&[&round.to_le_bytes(), &value[..len]], &mut next);
        value = next;
    }
    value[..len].to_vec()
}

// ---------------------------------------------------------------------------------------------
// Standard

pub(crate) struct Standard {
    key_bytes: usize,
    salt: [u8; 16],
    verifier: [u8; 16],
    verifier_hash: Vec<u8>,
}

impl Standard {
    fn parse(info: &[u8]) -> Result<Standard> {
        let dword = |b: &[u8], at: usize| b.get(at..at + 4).map(|v| u32::from_le_bytes([v[0], v[1], v[2], v[3]]));
        let short = || damaged("EncryptionInfo is cut short");
        let flags = dword(info, 4).ok_or_else(short)?;
        if flags & 0x10 != 0 {
            return Err(unsupported("encryption through an external provider"));
        }
        let header_size = dword(info, 8).ok_or_else(short)? as usize;
        if header_size < 32 {
            return Err(damaged("an unusable header"));
        }
        let header = info.get(12..12usize.saturating_add(header_size)).ok_or_else(short)?;
        let algorithm = dword(header, 8).ok_or_else(short)?;
        let hash = dword(header, 12).ok_or_else(short)?;
        let bits = dword(header, 16).ok_or_else(short)?;
        if algorithm == 0x6801 {
            return Err(unsupported("Standard RC4 encryption"));
        }
        if hash != 0x8004 || !matches!((algorithm, bits), (0x660E, 128) | (0x660F, 192) | (0x6610, 256)) {
            return Err(unsupported(&format!("Standard encryption with algorithm {algorithm:#x} and hash {hash:#x}")));
        }
        let verifier = &info[12 + header_size..];
        if verifier.len() < 72 || dword(verifier, 0) != Some(16) || dword(verifier, 36) != Some(20) {
            return Err(damaged("an unusable verifier"));
        }
        Ok(Standard {
            key_bytes: bits as usize / 8,
            salt: fit16(&verifier[4..20]),
            verifier: fit16(&verifier[20..36]),
            verifier_hash: verifier[40..72].to_vec(),
        })
    }

    fn decrypt(&self, package: &[u8], password: &str) -> Result<Vec<u8>> {
        let sha1 = Hash::Sha1;
        let key = standard_key(&self.salt, password, self.key_bytes);

        let mut check = self.verifier;
        decrypt_in_place(&mut check, &key, None)?;
        let mut expected = self.verifier_hash.clone();
        decrypt_in_place(&mut expected, &key, None)?;
        if !same(&sha1.digest(&[&check]), &expected[..20]) {
            return Err(Error::WrongPassword);
        }

        let (size, body) = split_package(package)?;
        let mut plain = body[..size.div_ceil(16) * 16].to_vec();
        decrypt_in_place(&mut plain, &key, None)?;
        plain.truncate(size);
        Ok(plain)
    }
}

/// The AES key Standard encryption derives from a password: 50,000 SHA-1 rounds, then the 0x36 and 0x5C
/// expansion of the final hash.
fn standard_key(salt: &[u8; 16], password: &str, key_bytes: usize) -> Vec<u8> {
    let sha1 = Hash::Sha1;
    let seed = spin(sha1, salt, password, 50_000);
    let last = sha1.digest(&[&seed, &0u32.to_le_bytes()]);
    let expand = |fill: u8| {
        let mut buffer = [fill; 64];
        for (b, h) in buffer.iter_mut().zip(&last) {
            *b ^= h;
        }
        sha1.digest(&[&buffer])
    };
    let mut key = expand(0x36);
    key.extend(expand(0x5C));
    key.truncate(key_bytes);
    key
}

// ---------------------------------------------------------------------------------------------
// Shared

/// The size the package says it has and the encrypted bytes after that size, checked against each other.
fn split_package(package: &[u8]) -> Result<(usize, &[u8])> {
    let (head, body) = package.split_at_checked(8).ok_or_else(|| damaged("the package is cut short"))?;
    let size = u64::from_le_bytes(head.try_into().map_err(|_| damaged("the package is cut short"))?);
    let padded = size.div_ceil(16).checked_mul(16);
    match padded {
        Some(p) if size > 0 && p <= body.len() as u64 => Ok((size as usize, body)),
        _ => Err(damaged("the package is cut short")),
    }
}

/// `bytes` cut or padded (with `fill`) to `size`.
fn fit(bytes: &[u8], size: usize, fill: u8) -> Vec<u8> {
    let mut out = vec![fill; size];
    let n = bytes.len().min(size);
    out[..n].copy_from_slice(&bytes[..n]);
    out
}

fn fit16(bytes: &[u8]) -> [u8; 16] {
    let mut out = [0x36u8; 16];
    let n = bytes.len().min(16);
    out[..n].copy_from_slice(&bytes[..n]);
    out
}

fn cbc_decrypt(data: &[u8], key: &[u8], iv: &[u8; 16]) -> Result<Vec<u8>> {
    let mut buf = data.to_vec();
    decrypt_in_place(&mut buf, key, Some(iv))?;
    Ok(buf)
}

/// AES with no padding: CBC when there is an IV, ECB when there is not. The key size picks AES-128, 192
/// or 256.
fn decrypt_in_place(buf: &mut [u8], key: &[u8], iv: Option<&[u8; 16]>) -> Result<()> {
    if !buf.len().is_multiple_of(16) {
        return Err(damaged("encrypted data that is not a whole number of blocks"));
    }
    let bad_key = |_| damaged("an unusable key size");
    macro_rules! run {
        ($aes:ty) => {{
            match iv {
                Some(iv) => {
                    let cipher = cbc::Decryptor::<$aes>::new_from_slices(key, iv).map_err(bad_key)?;
                    cipher.decrypt_padded::<NoPadding>(buf).map_err(|_| damaged("a block cannot be decrypted"))?;
                }
                None => {
                    let cipher = <$aes>::new_from_slice(key).map_err(bad_key)?;
                    for block in buf.chunks_exact_mut(16) {
                        let block: &mut [u8; 16] = block.try_into().map_err(|_| damaged("a block cannot be decrypted"))?;
                        cipher.decrypt_block(block.into());
                    }
                }
            }
        }};
    }
    match key.len() {
        16 => run!(Aes128),
        24 => run!(Aes192),
        32 => run!(Aes256),
        _ => return Err(damaged("an unusable key size")),
    }
    Ok(())
}

/// Standard base64 with or without padding; whitespace is skipped.
pub(crate) fn base64(text: &str) -> Option<Vec<u8>> {
    fn value(c: u8) -> Option<u32> {
        Some(match c {
            b'A'..=b'Z' => u32::from(c - b'A'),
            b'a'..=b'z' => u32::from(c - b'a') + 26,
            b'0'..=b'9' => u32::from(c - b'0') + 52,
            b'+' => 62,
            b'/' => 63,
            _ => return None,
        })
    }
    let mut out = Vec::with_capacity(text.len() / 4 * 3 + 3);
    let (mut acc, mut bits) = (0u32, 0u32);
    let mut padding = false;
    for c in text.bytes().filter(|c| !c.is_ascii_whitespace()) {
        if c == b'=' {
            padding = true;
            continue;
        }
        if padding {
            return None;
        }
        acc = (acc << 6) | value(c)?;
        bits += 6;
        if bits >= 8 {
            bits -= 8;
            out.push((acc >> bits) as u8);
            acc &= (1 << bits) - 1;
        }
    }
    // Left-over bits must be the zero padding of a final group.
    (acc == 0 && bits < 6).then_some(out)
}

#[cfg(test)]
mod tests {
    use aes::cipher::BlockCipherEncrypt;

    use super::*;
    use crate::xls::cfb::Compound;

    /// The `EncryptionInfo` and `EncryptedPackage` streams of a file Excel saved.
    fn streams(name: &str) -> (Vec<u8>, Vec<u8>) {
        let bytes = std::fs::read(format!("{}/tests/encrypted/{name}", env!("CARGO_MANIFEST_DIR"))).unwrap();
        let cf = Compound::open(&bytes).unwrap();
        (cf.root_stream("EncryptionInfo").unwrap().unwrap(), cf.root_stream("EncryptedPackage").unwrap().unwrap())
    }

    fn ecb_encrypt(buf: &mut [u8], key: &[u8]) {
        macro_rules! run {
            ($aes:ty) => {{
                let cipher = <$aes>::new_from_slice(key).unwrap();
                for block in buf.chunks_exact_mut(16) {
                    let block: &mut [u8; 16] = block.try_into().unwrap();
                    cipher.encrypt_block(block.into());
                }
            }};
        }
        match key.len() {
            16 => run!(Aes128),
            24 => run!(Aes192),
            _ => run!(Aes256),
        }
    }

    /// A Standard-encrypted package made here: Excel 16 cannot write Office 2007 files, so this checks
    /// the reader against the algorithm as written in [MS-OFFCRYPTO] 2.3.4.7 and 2.3.3, run forwards.
    fn standard_file(password: &str, bits: u32, plain: &[u8]) -> (Vec<u8>, Vec<u8>) {
        let salt: [u8; 16] = std::array::from_fn(|i| (i * 11 + 5) as u8);
        let key = standard_key(&salt, password, bits as usize / 8);
        let algorithm = match bits {
            128 => 0x660Eu32,
            192 => 0x660F,
            _ => 0x6610,
        };
        let mut info = vec![3, 0, 2, 0];
        info.extend(0x24u32.to_le_bytes());
        info.extend(32u32.to_le_bytes());
        for field in [0x24u32, 0, algorithm, 0x8004, bits, 0x18, 0, 0] {
            info.extend(field.to_le_bytes());
        }
        let verifier: [u8; 16] = std::array::from_fn(|i| (i * 3 + 1) as u8);
        let mut enc_verifier = verifier;
        ecb_encrypt(&mut enc_verifier, &key);
        let mut hash = Hash::Sha1.digest(&[&verifier]);
        hash.resize(32, 0);
        ecb_encrypt(&mut hash, &key);
        info.extend(16u32.to_le_bytes());
        info.extend(salt);
        info.extend(enc_verifier);
        info.extend(20u32.to_le_bytes());
        info.extend(hash);

        let mut body = plain.to_vec();
        body.resize(plain.len().div_ceil(16) * 16, 0);
        ecb_encrypt(&mut body, &key);
        let mut package = (plain.len() as u64).to_le_bytes().to_vec();
        package.extend(body);
        (info, package)
    }

    #[test]
    fn standard_encryption_round_trips() {
        let plain: Vec<u8> = (0..1000u32).map(|i| (i * 7) as u8).collect();
        for bits in [128, 192, 256] {
            let (info, package) = standard_file("Pass wörd", bits, &plain);
            let scheme = Scheme::parse(&info).unwrap();
            assert_eq!(scheme.decrypt(&package, "Pass wörd").unwrap(), plain, "{bits} bits");
            assert!(matches!(scheme.decrypt(&package, "pass wörd"), Err(Error::WrongPassword)));
        }
    }

    #[test]
    fn standard_encryption_damage_is_an_error() {
        let plain = vec![9u8; 100];
        let (info, package) = standard_file("pw", 128, &plain);
        let scheme = Scheme::parse(&info).unwrap();
        for len in [0, 4, 8, 20, package.len() - 1] {
            assert!(scheme.decrypt(&package[..len], "pw").is_err(), "{len}");
        }
        // A size that is far larger than the data.
        let mut huge = package.clone();
        huge[..8].copy_from_slice(&u64::MAX.to_le_bytes());
        assert!(scheme.decrypt(&huge, "pw").is_err());
        for len in 0..info.len() {
            let _ = Scheme::parse(&info[..len]);
        }
        let mut odd = info.clone();
        odd[8..12].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(Scheme::parse(&odd).is_err());
        // The RC4 variant is named, not guessed at.
        let mut rc4 = info;
        rc4[20..24].copy_from_slice(&0x6801u32.to_le_bytes());
        assert!(matches!(Scheme::parse(&rc4), Err(Error::Unsupported(m)) if m.contains("RC4")));
    }

    #[test]
    fn the_files_use_the_schemes_their_names_say() {
        let (info, _) = streams("agile.xlsx");
        let Scheme::Agile(a) = Scheme::parse(&info).unwrap() else { panic!("not agile") };
        assert_eq!((a.data.key_bytes, a.data.hash, a.wrap.spins), (32, Hash::Sha512, 100_000));
        assert!(a.integrity.is_some());
    }

    fn base64_encode(bytes: &[u8]) -> String {
        const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
        let mut out = String::new();
        for chunk in bytes.chunks(3) {
            let n = chunk.iter().enumerate().fold(0u32, |n, (i, b)| n | u32::from(*b) << (16 - 8 * i));
            for i in 0..4 {
                if i <= chunk.len() {
                    out.push(ALPHABET[(n >> (18 - 6 * i) & 63) as usize] as char);
                } else {
                    out.push('=');
                }
            }
        }
        out
    }

    fn cbc_encrypt(buf: &mut [u8], key: &[u8], iv: &[u8; 16]) {
        use cbc::cipher::BlockModeEncrypt;
        macro_rules! run {
            ($aes:ty) => {{
                let len = buf.len();
                cbc::Encryptor::<$aes>::new_from_slices(key, iv).unwrap().encrypt_padded::<NoPadding>(buf, len).unwrap();
            }};
        }
        match key.len() {
            16 => run!(Aes128),
            24 => run!(Aes192),
            _ => run!(Aes256),
        }
    }

    /// An Agile package made here, so that the AES key sizes and hashes Excel 16 never writes (it always
    /// writes AES-256 with SHA-512) are read too. Built as [MS-OFFCRYPTO] 2.3.4.10 and 2.3.4.13 say,
    /// run forwards.
    fn agile_file(name: &str, hash: Hash, bits: usize, password: &str, plain: &[u8]) -> (Vec<u8>, Vec<u8>) {
        let key_bytes = bits / 8;
        let salt: Vec<u8> = (0..16).map(|i| (i * 9 + 1) as u8).collect();
        let wrap_salt: Vec<u8> = (0..16).map(|i| (i * 5 + 7) as u8).collect();
        let spins = 1000;
        let secret: Vec<u8> = (0..key_bytes).map(|i| (i * 3 + 100) as u8).collect();

        // The password key encryptor.
        let seed = spin(hash, &wrap_salt, password, spins);
        let wrap_iv = fit16(&wrap_salt);
        let wrap = |data: &[u8], block: &[u8; 8]| {
            let key = fit(&hash.digest(&[&seed, block]), key_bytes, 0x36);
            let mut buf = data.to_vec();
            buf.resize(data.len().div_ceil(16) * 16, 0);
            cbc_encrypt(&mut buf, &key, &wrap_iv);
            base64_encode(&buf)
        };
        let verifier: Vec<u8> = (0..16).map(|i| (i * 17 + 3) as u8).collect();
        let enc_input = wrap(&verifier, &VERIFIER_INPUT);
        let enc_hash = wrap(&hash.digest(&[&verifier]), &VERIFIER_HASH);
        let enc_key = wrap(&secret, &PACKAGE_KEY);

        // The package, in 4,096-byte segments.
        let data = Params { salt: salt.clone(), key_bytes, hash };
        let mut body = plain.to_vec();
        body.resize(plain.len().div_ceil(16) * 16, 0);
        for (i, segment) in body.chunks_mut(4096).enumerate() {
            cbc_encrypt(segment, &secret, &data.iv(&(i as u32).to_le_bytes()));
        }
        let mut package = (plain.len() as u64).to_le_bytes().to_vec();
        package.extend(body);

        // The integrity check: an HMAC over the whole stream, its key and value encrypted.
        let hmac_key: Vec<u8> = (0..hash.size()).map(|i| (i * 7 + 2) as u8).collect();
        let mut mac = hash.hmac(&hmac_key, &package).unwrap();
        let (mut enc_hmac_key, mut enc_hmac_value) = (hmac_key, std::mem::take(&mut mac));
        enc_hmac_key.resize(enc_hmac_key.len().div_ceil(16) * 16, 0);
        enc_hmac_value.resize(enc_hmac_value.len().div_ceil(16) * 16, 0);
        cbc_encrypt(&mut enc_hmac_key, &secret, &data.iv(&INTEGRITY_KEY));
        cbc_encrypt(&mut enc_hmac_value, &secret, &data.iv(&INTEGRITY_VALUE));

        let xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"><keyData saltSize="16" blockSize="16" keyBits="{bits}" hashSize="{size}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="{name}" saltValue="{salt}"/><dataIntegrity encryptedHmacKey="{hk}" encryptedHmacValue="{hv}"/><keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="{spins}" saltSize="16" blockSize="16" keyBits="{bits}" hashSize="{size}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="{name}" saltValue="{wsalt}" encryptedVerifierHashInput="{i}" encryptedVerifierHashValue="{h}" encryptedKeyValue="{k}"/></keyEncryptor></keyEncryptors></encryption>"#,
            size = hash.size(),
            salt = base64_encode(&salt),
            wsalt = base64_encode(&wrap_salt),
            hk = base64_encode(&enc_hmac_key),
            hv = base64_encode(&enc_hmac_value),
            i = enc_input,
            h = enc_hash,
            k = enc_key,
        );
        let mut info = vec![4, 0, 4, 0, 0x40, 0, 0, 0];
        info.extend(xml.bytes());
        (info, package)
    }

    #[test]
    fn agile_encryption_round_trips_for_every_hash_and_key_size() {
        // Longer than one 4,096-byte segment, and not a whole number of blocks.
        let plain: Vec<u8> = (0..10_000u32).map(|i| (i * 31 + i / 7) as u8).collect();
        for (name, hash) in [("SHA1", Hash::Sha1), ("SHA256", Hash::Sha256), ("SHA384", Hash::Sha384), ("SHA512", Hash::Sha512)] {
            for bits in [128, 192, 256] {
                let (info, package) = agile_file(name, hash, bits, "pässword", &plain);
                let scheme = Scheme::parse(&info).unwrap_or_else(|e| panic!("{name} {bits}: {e}"));
                assert_eq!(scheme.decrypt(&package, "pässword").unwrap(), plain, "{name} {bits}");
                assert!(matches!(scheme.decrypt(&package, "password"), Err(Error::WrongPassword)), "{name} {bits}");
                let mut tampered = package.clone();
                tampered[5000] ^= 0x10;
                assert!(scheme.decrypt(&tampered, "pässword").is_err(), "{name} {bits}: tampered");
            }
        }
    }

    #[test]
    fn absurd_spin_counts_are_refused_quickly() {
        let (info, package) = streams("agile.xlsx");
        let text = String::from_utf8_lossy(&info[8..]).into_owned();
        assert!(text.contains("spinCount=\"100000\""));
        let started = std::time::Instant::now();
        for count in ["10000001", "4294967295", "99999999999999999999", "-1", "x", ""] {
            let mut bad = info[..8].to_vec();
            bad.extend(text.replace("spinCount=\"100000\"", &format!("spinCount=\"{count}\"")).bytes());
            assert!(Scheme::parse(&bad).is_err(), "{count:?}");
        }
        assert!(started.elapsed().as_secs() < 2);
        // The limit itself is allowed (and is not run here).
        let mut ok = info[..8].to_vec();
        ok.extend(text.replace("spinCount=\"100000\"", "spinCount=\"10000000\"").bytes());
        assert!(Scheme::parse(&ok).is_ok());
        let _ = package;
    }

    #[test]
    fn damaged_agile_info_is_an_error() {
        let (info, package) = streams("agile.xlsx");
        let text = String::from_utf8_lossy(&info[8..]).into_owned();
        let with = |from: &str, to: &str| {
            let mut v = info[..8].to_vec();
            v.extend(text.replacen(from, to, 1).bytes());
            v
        };
        for (from, to) in [
            ("cipherAlgorithm=\"AES\"", "cipherAlgorithm=\"DES\""),
            ("cipherChaining=\"ChainingModeCBC\"", "cipherChaining=\"ChainingModeCFB\""),
            ("hashAlgorithm=\"SHA512\"", "hashAlgorithm=\"MD5\""),
            ("keyBits=\"256\"", "keyBits=\"7\""),
            ("blockSize=\"16\"", "blockSize=\"8\""),
            ("hashSize=\"64\"", "hashSize=\"20\""),
            ("saltValue=\"", "saltValue=\"!!"),
            ("encryptedKeyValue=\"", "encryptedKeyValue=\"!!"),
            ("keyData", "keyDatum"),
            (
                "uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\"",
                "uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/certificate\"",
            ),
        ] {
            let bad = with(from, to);
            assert!(Scheme::parse(&bad).is_err(), "{from} -> {to}");
        }
        // Unsupported schemes say which.
        let Err(Error::Unsupported(m)) = Scheme::parse(&with("cipherAlgorithm=\"AES\"", "cipherAlgorithm=\"DES\"")) else { panic!() };
        assert!(m.contains("DES"), "{m}");
        // Cut at every length, and with the package cut short, nothing panics.
        for len in 0..info.len() {
            let _ = Scheme::parse(&info[..len]);
        }
        let scheme = Scheme::parse(&info).unwrap();
        for len in [0, 7, 8, 9, 100, package.len() - 1] {
            assert!(scheme.decrypt(&package[..len], "excel-test").is_err(), "{len}");
        }
        let mut tampered = package.clone();
        tampered[200] ^= 1;
        let Err(Error::Unsupported(m)) = scheme.decrypt(&tampered, "excel-test") else { panic!("opened") };
        assert!(m.contains("integrity"), "{m}");
    }

    #[test]
    fn base64_decodes() {
        assert_eq!(base64("aGVsbG8=").as_deref(), Some(&b"hello"[..]));
        assert_eq!(base64("aGVsbG8").as_deref(), Some(&b"hello"[..]));
        assert_eq!(base64("aGVs\nbG8h").as_deref(), Some(&b"hello!"[..]));
        assert_eq!(base64("").as_deref(), Some(&b""[..]));
        assert!(base64("a$b").is_none());
        assert!(base64("aGVsbG8=x").is_none());
    }

    #[test]
    fn never_panics_on_junk_info() {
        for len in 0..200usize {
            let info: Vec<u8> = (0..len).map(|i| (i * 7 + 3) as u8).collect();
            let _ = Scheme::parse(&info);
            let mut v = vec![4, 0, 4, 0, 0x40, 0, 0, 0];
            v.extend_from_slice(&info);
            let _ = Scheme::parse(&v);
            let mut v = vec![4, 0, 2, 0, 0x24, 0, 0, 0];
            v.extend_from_slice(&info);
            let _ = Scheme::parse(&v);
        }
    }
}
