//! Password-protected `.xls` ([MS-XLS] 2.4.117 FilePass, [MS-OFFCRYPTO] 2.3.6 and 2.3.5): RC4, and RC4
//! CryptoAPI. XOR obfuscation, the oldest scheme, is not supported.
//!
//! Decrypting keeps every record where it was: the `FILEPASS` record becomes an empty record of type 0
//! of the same length, so the sheet offsets in the `BOUNDSHEET` records stay right.

use rc4::{KeyInit, Rc4, StreamCipher};

use super::hash::{Hash, same, utf16le};
use crate::error::{Error, Result};

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
const FILEPASS: u16 = 0x002F;
const BOUNDSHEET: u16 = 0x0085;
/// Records Excel leaves unencrypted: BOF, FILEPASS, USREXCL, FILELOCK, INTERFACEHDR, RRDINFO, RRDHEAD.
const PLAIN_RECORDS: [u16; 7] = [BOF, FILEPASS, 0x0194, 0x0195, 0x00E1, 0x0196, 0x0138];

/// Old RC4 passwords are at most 15 characters.
const OLD_RC4_PASSWORD: usize = 15;

fn damaged(why: &str) -> Error {
    Error::Unsupported(format!("the encrypted .xls file is damaged: {why}"))
}

fn u16_at(b: &[u8], at: usize) -> Option<u16> {
    b.get(at..at + 2).map(|s| u16::from_le_bytes([s[0], s[1]]))
}

fn u32_at(b: &[u8], at: usize) -> Option<u32> {
    b.get(at..at + 4).map(|s| u32::from_le_bytes([s[0], s[1], s[2], s[3]]))
}

/// A record's place in the stream: where its header starts, its type and the length of its body.
struct Record {
    at: usize,
    kind: u16,
    len: usize,
}

/// The records from the start of the stream, stopping at the first one that does not fit.
fn records(stream: &[u8]) -> impl Iterator<Item = Record> + '_ {
    let mut at = 0;
    std::iter::from_fn(move || {
        let kind = u16_at(stream, at)?;
        let len = usize::from(u16_at(stream, at + 2)?);
        if at + 4 + len > stream.len() {
            return None;
        }
        let r = Record { at, kind, len };
        at += 4 + len;
        Some(r)
    })
}

enum Kind {
    /// RC4 with MD5 (version 1.1).
    Rc4,
    /// RC4 CryptoAPI (versions 2.2 to 4.2): key size in bits.
    CryptoApi(usize),
    /// XOR obfuscation, the oldest scheme: recognised, not supported.
    Xor,
}

fn xor_unsupported() -> Error {
    Error::Unsupported("this .xls file uses XOR obfuscation, which is not supported".into())
}

/// A workbook stream with a `FILEPASS` record, and how that record says it was locked.
pub(crate) struct Locked<'a> {
    stream: &'a [u8],
    pass_at: usize,
    pass_len: usize,
    kind: Kind,
    salt: [u8; 16],
    /// The encrypted verifier and its encrypted hash, one after the other.
    verifier: Vec<u8>,
}

impl<'a> Locked<'a> {
    /// `Ok(None)` when the stream has no `FILEPASS` record; an error when the scheme is not supported.
    pub fn find(stream: &'a [u8]) -> Result<Option<Locked<'a>>> {
        // FILEPASS sits in the globals, which end at the first EOF.
        let Some(pass) = records(stream).take_while(|r| r.kind != EOF).find(|r| r.kind == FILEPASS) else {
            return Ok(None);
        };
        if records(stream).next().map(|r| r.kind) != Some(BOF) {
            return Err(damaged("the stream does not start with a BOF record"));
        }
        let body = &stream[pass.at + 4..pass.at + 4 + pass.len];
        let (kind, salt, verifier) = match u16_at(body, 0) {
            Some(0) => (Kind::Xor, [0; 16], Vec::new()),
            Some(1) => match (u16_at(body, 2), u16_at(body, 4)) {
                (Some(1), Some(1)) => {
                    // Salt, verifier and hash of the verifier, 16 bytes each.
                    let salt: [u8; 16] = body.get(6..22).and_then(|s| s.try_into().ok()).ok_or_else(|| damaged("a cut-short FILEPASS"))?;
                    let v = body.get(22..54).ok_or_else(|| damaged("a cut-short FILEPASS"))?;
                    (Kind::Rc4, salt, v.to_vec())
                }
                (Some(2..=4), Some(2)) => {
                    let short = || damaged("a cut-short FILEPASS");
                    let header_size = u32_at(body, 10).ok_or_else(short)? as usize;
                    let header = body.get(14..14usize.saturating_add(header_size)).ok_or_else(short)?;
                    if header_size < 32 {
                        return Err(damaged("an unusable encryption header"));
                    }
                    let algorithm = u32_at(header, 8).ok_or_else(short)?;
                    let hash = u32_at(header, 12).ok_or_else(short)?;
                    let bits = match u32_at(header, 16).ok_or_else(short)? {
                        0 => 40,
                        b => b as usize,
                    };
                    if algorithm != 0x6801 || hash != 0x8004 {
                        return Err(Error::Unsupported(format!(
                            "this .xls file uses an encryption algorithm ({algorithm:#x}, hash {hash:#x}) that is not supported"
                        )));
                    }
                    if !(40..=128).contains(&bits) || bits % 8 != 0 {
                        return Err(damaged("an unusable key size"));
                    }
                    // Salt size (16), salt, encrypted verifier, hash size (20), encrypted hash.
                    let rest = body.get(14 + header_size..).unwrap_or_default();
                    if rest.len() < 60 || u32_at(rest, 0) != Some(16) || u32_at(rest, 36) != Some(20) {
                        return Err(damaged("an unusable verifier"));
                    }
                    let salt: [u8; 16] = rest[4..20].try_into().map_err(|_| short())?;
                    let mut v = rest[20..36].to_vec();
                    v.extend_from_slice(&rest[40..60]);
                    (Kind::CryptoApi(bits), salt, v)
                }
                (major, minor) => {
                    return Err(Error::Unsupported(format!(
                        "this .xls file uses RC4 encryption version {}.{}, which is not supported",
                        major.unwrap_or(0),
                        minor.unwrap_or(0)
                    )));
                }
            },
            _ => return Err(damaged("a cut-short FILEPASS")),
        };
        Ok(Some(Locked { stream, pass_at: pass.at, pass_len: pass.len, kind, salt, verifier }))
    }

    /// True for XOR obfuscation, which is recognised but cannot be opened.
    pub fn is_xor(&self) -> bool {
        matches!(self.kind, Kind::Xor)
    }

    /// The key for one 1,024-byte block of the stream.
    fn keys(&self, password: &str) -> Result<Keys> {
        match self.kind {
            Kind::Xor => Err(xor_unsupported()),
            Kind::Rc4 => {
                if password.encode_utf16().count() > OLD_RC4_PASSWORD {
                    return Err(Error::WrongPassword);
                }
                let first = Hash::Md5.digest(&[&utf16le(password)]);
                let mut repeated = Vec::with_capacity(16 * 21);
                for _ in 0..16 {
                    repeated.extend_from_slice(&first[..5]);
                    repeated.extend_from_slice(&self.salt);
                }
                Ok(Keys { hash: Hash::Md5, seed: Hash::Md5.digest(&[&repeated])[..5].to_vec(), bits: 128 })
            }
            Kind::CryptoApi(bits) => {
                let seed = Hash::Sha1.digest(&[&self.salt, &utf16le(password)]);
                Ok(Keys { hash: Hash::Sha1, seed, bits })
            }
        }
    }

    /// The plain stream, or [`Error::WrongPassword`].
    pub fn decrypt(&self, password: &str) -> Result<Vec<u8>> {
        let keys = self.keys(password)?;
        let mut check = self.verifier.clone();
        keys.apply(0, &mut check)?;
        let (verifier, hash) = check.split_at(16);
        let digest = match self.kind {
            Kind::Rc4 => Hash::Md5.digest(&[verifier]),
            Kind::CryptoApi(_) => Hash::Sha1.digest(&[verifier]),
            Kind::Xor => return Err(xor_unsupported()),
        };
        if !same(&digest, hash) {
            return Err(Error::WrongPassword);
        }
        let mut plain = self.crypt(&keys)?;
        plain[self.pass_at..self.pass_at + 2].fill(0);
        plain[self.pass_at + 4..self.pass_at + 4 + self.pass_len].fill(0);
        Ok(plain)
    }

    /// Runs the stream through RC4, leaving alone what Excel never encrypts. RC4 is its own opposite, so
    /// this decrypts an encrypted stream and encrypts a plain one.
    ///
    /// The whole stream is one RC4 stream, restarted with a new key every 1,024 bytes counted from the
    /// start of the stream. Some records are then put back as they were.
    fn crypt(&self, keys: &Keys) -> Result<Vec<u8>> {
        let stream = self.stream;
        let mut out = stream.to_vec();
        for (block, chunk) in out.chunks_mut(1024).enumerate() {
            keys.apply(block as u32, chunk)?;
        }
        for r in records(stream) {
            let body = r.at + 4;
            out[r.at..body].copy_from_slice(&stream[r.at..body]);
            if r.at <= self.pass_at || PLAIN_RECORDS.contains(&r.kind) {
                out[body..body + r.len].copy_from_slice(&stream[body..body + r.len]);
            } else if r.kind == BOUNDSHEET && r.len >= 4 {
                // The sheet's position in the stream is not encrypted.
                out[body..body + 4].copy_from_slice(&stream[body..body + 4]);
            }
        }
        Ok(out)
    }
}

struct Keys {
    hash: Hash,
    seed: Vec<u8>,
    bits: usize,
}

impl Keys {
    /// Runs the RC4 stream for `block` over `data`: encrypting and decrypting are the same thing.
    fn apply(&self, block: u32, data: &mut [u8]) -> Result<()> {
        let digest = self.hash.digest(&[&self.seed, &block.to_le_bytes()]);
        let mut key = digest[..(self.bits / 8).min(digest.len())].to_vec();
        if self.bits == 40 {
            // A 40-bit key is padded with zeros to 128 bits.
            key.resize(16, 0);
        }
        let mut rc4 = Rc4::new_from_slice(&key).map_err(|_| damaged("an unusable key size"))?;
        rc4.apply_keystream(data);
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::crypto::cfbwrite;
    use crate::xls::cfb::Compound;
    use crate::{Value, Workbook};

    fn workbook_stream(name: &str) -> Vec<u8> {
        let bytes = std::fs::read(format!("{}/tests/encrypted/{name}", env!("CARGO_MANIFEST_DIR"))).unwrap();
        Compound::open(&bytes).unwrap().root_stream("Workbook").unwrap().unwrap()
    }

    fn record(kind: u16, body: &[u8]) -> Vec<u8> {
        let mut out = kind.to_le_bytes().to_vec();
        out.extend((body.len() as u16).to_le_bytes());
        out.extend(body);
        out
    }

    #[test]
    fn the_files_use_the_schemes_their_names_say() {
        let stream = workbook_stream("rc4-cryptoapi.xls");
        assert!(matches!(Locked::find(&stream).unwrap().unwrap().kind, Kind::CryptoApi(128)));
    }

    /// Excel 16 will not write the Office 97/2000 scheme, so this one is made here: a real workbook's
    /// stream, locked with the RC4 (MD5) scheme as [MS-OFFCRYPTO] 2.3.6 describes it, then read back.
    #[test]
    fn old_rc4_round_trips() {
        let password = "pass-word";
        let plain = workbook_stream("velvet.xls");
        let plain = Locked::find(&plain).unwrap().unwrap().decrypt("VelvetSweatshop").unwrap();
        let at = records(&plain).find(|r| r.kind == 0).map(|r| (r.at, r.len)).unwrap();
        assert!(at.1 >= 54);

        // The stream with an RC4 FILEPASS in place of the blank record, verifier not yet encrypted.
        let salt: [u8; 16] = std::array::from_fn(|i| (i * 13 + 2) as u8);
        let verifier: [u8; 16] = std::array::from_fn(|i| (i * 5 + 9) as u8);
        let mut pre = plain.clone();
        let mut body = vec![1, 0, 1, 0, 1, 0];
        body.extend(salt);
        body.extend([0u8; 32]);
        body.resize(at.1, 0);
        pre[at.0..at.0 + 2].copy_from_slice(&FILEPASS.to_le_bytes());
        pre[at.0 + 4..at.0 + 4 + at.1].copy_from_slice(&body);
        let keys = Locked::find(&pre).unwrap().unwrap().keys(password).unwrap();
        let mut check = verifier.to_vec();
        check.extend(Hash::Md5.digest(&[&verifier]));
        keys.apply(0, &mut check).unwrap();
        pre[at.0 + 4 + 22..at.0 + 4 + 54].copy_from_slice(&check);

        let encrypted = Locked::find(&pre).unwrap().unwrap().crypt(&keys).unwrap();
        assert_ne!(encrypted, pre);

        let locked = Locked::find(&encrypted).unwrap().unwrap();
        assert!(matches!(locked.kind, Kind::Rc4));
        assert!(matches!(locked.decrypt("wrong"), Err(Error::WrongPassword)));
        assert!(matches!(locked.decrypt("0123456789abcdef"), Err(Error::WrongPassword)), "over 15 characters");
        assert_eq!(locked.decrypt(password).unwrap(), plain);

        // And as a workbook.
        let file = cfbwrite::single_stream("Workbook", &encrypted).unwrap();
        let wb = Workbook::from_bytes_with_password(file.clone(), password).unwrap();
        assert_eq!(wb.sheet_names(), ["Sales", "Second"]);
        let sales = wb.range("Sales").unwrap();
        assert!(matches!(sales.at(1, 1), Value::Number(n) if n == 12.5));
        assert!(matches!(Workbook::from_bytes(file.clone()).err(), Some(Error::Encrypted)));
        assert!(matches!(Workbook::from_bytes_with_password(file, "nope").err(), Some(Error::WrongPassword)));
    }

    #[test]
    fn xor_obfuscation_is_named_as_unsupported() {
        let mut stream = record(BOF, &[0, 6, 5, 0, 0, 0, 0, 0]);
        stream.extend(record(FILEPASS, &[0, 0, 0x12, 0x34, 0x56, 0x78]));
        stream.extend(record(EOF, &[]));
        let locked = Locked::find(&stream).unwrap().unwrap();
        assert!(locked.is_xor());
        let Err(Error::Unsupported(m)) = locked.decrypt("password") else { panic!("not an error") };
        assert!(m.contains("XOR"), "{m}");
    }

    #[test]
    fn a_damaged_filepass_is_an_error() {
        let stream = workbook_stream("rc4-cryptoapi.xls");
        let pass = records(&stream).find(|r| r.kind == FILEPASS).unwrap();
        // Cut the stream inside the FILEPASS record, and garble its body one byte at a time.
        for cut in 0..pass.at + 4 + pass.len {
            let _ = Locked::find(&stream[..cut]).map(|l| l.map(|l| l.decrypt("x")));
        }
        for i in 0..pass.len {
            for value in [0u8, 1, 0x7F, 0xFF] {
                let mut damaged = stream.clone();
                damaged[pass.at + 4 + i] = value;
                let _ = Locked::find(&damaged).map(|l| l.map(|l| l.decrypt("excel-test")));
            }
        }
        // A key size that makes no sense.
        let mut damaged = stream.clone();
        damaged[pass.at + 4 + 14 + 16..pass.at + 4 + 14 + 20].copy_from_slice(&9999u32.to_le_bytes());
        assert!(Locked::find(&damaged).is_err());
    }

    /// Excel 16 always writes 128-bit keys, so a 40-bit file is made here: a real workbook's FILEPASS
    /// with the key size changed to 40 and the verifier and stream encrypted to match.
    #[test]
    fn forty_bit_cryptoapi_round_trips() {
        let original = workbook_stream("rc4-cryptoapi.xls");
        let plain = Locked::find(&original).unwrap().unwrap().decrypt("excel-test").unwrap();
        let pass = records(&original).find(|r| r.kind == FILEPASS).unwrap();
        let end = pass.at + 4 + pass.len;

        let mut pre = plain.clone();
        pre[pass.at..end].copy_from_slice(&original[pass.at..end]);
        let body = pass.at + 4;
        pre[body + 14 + 16..body + 14 + 20].copy_from_slice(&40u32.to_le_bytes());
        let keys = Locked::find(&pre).unwrap().unwrap().keys("forty").unwrap();
        let verifier: [u8; 16] = std::array::from_fn(|i| (i * 7 + 3) as u8);
        let mut check = verifier.to_vec();
        check.extend(Hash::Sha1.digest(&[&verifier]));
        keys.apply(0, &mut check).unwrap();
        let rest = body + 14 + u32_at(&original[body..end], 10).unwrap() as usize;
        pre[rest + 20..rest + 36].copy_from_slice(&check[..16]);
        pre[rest + 40..rest + 60].copy_from_slice(&check[16..]);

        let encrypted = Locked::find(&pre).unwrap().unwrap().crypt(&keys).unwrap();
        let locked = Locked::find(&encrypted).unwrap().unwrap();
        assert!(matches!(locked.kind, Kind::CryptoApi(40)));
        assert!(matches!(locked.decrypt("excel-test"), Err(Error::WrongPassword)));
        assert_eq!(locked.decrypt("forty").unwrap(), plain);

        let file = cfbwrite::single_stream("Workbook", &encrypted).unwrap();
        let wb = Workbook::from_bytes_with_password(file, "forty").unwrap();
        assert_eq!(wb.range("Second").unwrap().height(), 401);
    }
}
