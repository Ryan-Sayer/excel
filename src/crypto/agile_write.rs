//! Writing a password-protected `.xlsx` or `.xlsm`: Agile encryption ([MS-OFFCRYPTO] 2.3.4), the way
//! Excel 2010 and later write it. AES-256 in CBC mode, SHA-512, 100,000 password rounds, and the
//! `dataIntegrity` HMAC Excel checks before it opens the file.

use aes::Aes256;
use cbc::cipher::{BlockModeEncrypt, KeyIvInit, block_padding::NoPadding};
use zeroize::{Zeroize, Zeroizing};

use super::cfbtree::{self, Node};
use super::hash::{Hash, MAX_DIGEST, utf16le};
use crate::error::{Error, Result};

/// Excel's own limit on a password, in characters.
const MAX_PASSWORD_CHARS: usize = 255;
/// What Excel writes.
const SPIN_COUNT: u32 = 100_000;
const SEGMENT: usize = 4096;
const SALT_SIZE: usize = 16;
const KEY_BYTES: usize = 32;
const HASH: Hash = Hash::Sha512;

// The fixed "block keys" each derived key and IV is mixed with (the same ones the reader uses).
const VERIFIER_INPUT: [u8; 8] = [0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79];
const VERIFIER_HASH: [u8; 8] = [0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E];
const PACKAGE_KEY: [u8; 8] = [0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6];
const INTEGRITY_KEY: [u8; 8] = [0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6];
const INTEGRITY_VALUE: [u8; 8] = [0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33];

/// Wraps a zip package (an `.xlsx` or `.xlsm` file's bytes) in an Agile-encrypted compound file that
/// Excel opens with the password.
///
/// This is **file encryption**: the whole workbook is scrambled until the password is given, like
/// *File › Info › Protect Workbook › Encrypt with Password*. It is not sheet or workbook-structure
/// protection, which only stops edits in Excel and encrypts nothing.
///
/// The password may be 1 to 255 characters, any Unicode. Keys and salts come from the operating
/// system's random number generator, so two calls give different files.
///
/// # Errors
///
/// - [`Error::Invalid`] for an empty password, a password over 255 characters, or bytes that are not a
///   zip package.
/// - [`Error::Unsupported`] if the system's random number generator fails, or the package is too big
///   for a compound file.
///
/// ```
/// # fn main() -> Result<(), excel::Error> {
/// let mut book = excel::write::Workbook::new();
/// book.add_sheet("Data")?;
/// let locked = excel::encrypt(&book.to_bytes()?, "made-up password")?;
/// assert!(excel::Workbook::from_bytes(locked.clone()).is_err()); // needs the password
/// assert!(excel::Workbook::from_bytes_with_password(locked, "made-up password").is_ok());
/// # Ok(()) }
/// ```
pub fn encrypt(package_bytes: &[u8], password: &str) -> Result<Vec<u8>> {
    encrypt_with(package_bytes, password, SPIN_COUNT, &mut system_random)
}

fn system_random(buf: &mut [u8]) -> Result<()> {
    getrandom::fill(buf).map_err(|_| Error::Unsupported("the system's random number generator is not available".into()))
}

pub(crate) fn check_password(password: &str) -> Result<()> {
    if password.is_empty() {
        return Err(Error::Invalid("a password to encrypt with cannot be empty".into()));
    }
    if password.encode_utf16().count() > MAX_PASSWORD_CHARS {
        return Err(Error::Invalid(format!("a password to encrypt with is at most {MAX_PASSWORD_CHARS} characters, as in Excel")));
    }
    Ok(())
}

/// A key or IV: the hash of the parts, cut or padded with 0x36 to `size`.
fn derive(parts: &[&[u8]], size: usize) -> Zeroizing<Vec<u8>> {
    let mut out = Zeroizing::new(vec![0x36u8; size]);
    let mut digest = [0u8; MAX_DIGEST];
    let n = HASH.digest_into(parts, &mut digest);
    let take = n.min(size);
    out[..take].copy_from_slice(&digest[..take]);
    digest.zeroize();
    out
}

/// The IV for one segment of the package, or for one of the integrity values.
fn iv(salt: &[u8], block: &[u8]) -> [u8; 16] {
    let mut out = [0u8; 16];
    out.copy_from_slice(&derive(&[salt, block], 16));
    out
}

/// `H(salt + password)`, then `H(round + previous)` for each round.
fn password_hash(salt: &[u8], password: &str, rounds: u32) -> Zeroizing<Vec<u8>> {
    let utf16 = Zeroizing::new(utf16le(password));
    let mut value = [0u8; MAX_DIGEST];
    let mut next = [0u8; MAX_DIGEST];
    let mut len = HASH.digest_into(&[salt, &utf16], &mut value);
    for round in 0..rounds {
        len = HASH.digest_into(&[&round.to_le_bytes(), &value[..len]], &mut next);
        value = next;
    }
    let out = Zeroizing::new(value[..len].to_vec());
    value.zeroize();
    next.zeroize();
    out
}

/// AES-256-CBC with no padding; `data` must be a whole number of blocks.
fn cbc_encrypt(data: &mut [u8], key: &[u8], iv: &[u8; 16]) -> Result<()> {
    let cipher = cbc::Encryptor::<Aes256>::new_from_slices(key, iv).map_err(|_| Error::Invalid("an unusable encryption key".into()))?;
    let len = data.len();
    cipher.encrypt_padded::<NoPadding>(data, len).map_err(|_| Error::Invalid("data that is not a whole number of cipher blocks".into()))?;
    Ok(())
}

fn encrypted(data: &[u8], key: &[u8], iv: &[u8; 16]) -> Result<Vec<u8>> {
    let mut out = data.to_vec();
    cbc_encrypt(&mut out, key, iv)?;
    Ok(out)
}

fn base64(bytes: &[u8]) -> String {
    const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity(bytes.len().div_ceil(3) * 4);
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

/// The encryption itself, with the randomness and round count open to the tests.
fn encrypt_with(package: &[u8], password: &str, spins: u32, random: &mut dyn FnMut(&mut [u8]) -> Result<()>) -> Result<Vec<u8>> {
    check_password(password)?;
    if !package.starts_with(b"PK") {
        return Err(Error::Invalid("only a zip package (an .xlsx or .xlsm file) can be encrypted".into()));
    }
    let mut fresh = |n: usize| -> Result<Zeroizing<Vec<u8>>> {
        let mut v = Zeroizing::new(vec![0u8; n]);
        random(&mut v)?;
        Ok(v)
    };
    let data_salt = fresh(SALT_SIZE)?;
    let password_salt = fresh(SALT_SIZE)?;
    let verifier_input = fresh(SALT_SIZE)?;
    let package_key = fresh(KEY_BYTES)?;
    let hmac_key = fresh(HASH.size())?;

    // The package: its length, then every 4,096-byte segment under its own IV.
    let padded = package.len().div_ceil(16) * 16;
    let mut body = Vec::with_capacity(8 + padded);
    body.extend_from_slice(&(package.len() as u64).to_le_bytes());
    body.extend_from_slice(package);
    body.resize(8 + padded, 0);
    for (index, segment) in body[8..].chunks_mut(SEGMENT).enumerate() {
        cbc_encrypt(segment, &package_key, &iv(&data_salt, &(index as u32).to_le_bytes()))?;
    }

    // The integrity check: an HMAC of everything in the EncryptedPackage stream, its key and value
    // both encrypted under the package key.
    let mac = Zeroizing::new(HASH.hmac(&hmac_key, &body).ok_or_else(|| Error::Invalid("an unusable integrity key".into()))?);
    let encrypted_hmac_key = encrypted(&hmac_key, &package_key, &iv(&data_salt, &INTEGRITY_KEY))?;
    let encrypted_hmac_value = encrypted(&mac, &package_key, &iv(&data_salt, &INTEGRITY_VALUE))?;

    // The password: three keys derived from it wrap the verifier and the package key. Their IV is the
    // password salt itself.
    let seed = password_hash(&password_salt, password, spins);
    let mut salt_iv = [0u8; 16];
    salt_iv.copy_from_slice(&password_salt);
    let wrap = |block: &[u8; 8], data: &[u8]| -> Result<Vec<u8>> {
        let key = derive(&[&seed, block], KEY_BYTES);
        encrypted(data, &key, &salt_iv)
    };
    let encrypted_verifier_input = wrap(&VERIFIER_INPUT, &verifier_input)?;
    let encrypted_verifier_hash = wrap(&VERIFIER_HASH, &derive(&[&verifier_input], HASH.size()))?;
    let encrypted_key_value = wrap(&PACKAGE_KEY, &package_key)?;

    let info = encryption_info(&Info {
        data_salt: &data_salt,
        hmac_key: &encrypted_hmac_key,
        hmac_value: &encrypted_hmac_value,
        spins,
        password_salt: &password_salt,
        verifier_input: &encrypted_verifier_input,
        verifier_hash: &encrypted_verifier_hash,
        key_value: &encrypted_key_value,
    });

    cfbtree::build(vec![
        Node::Storage("\u{6}DataSpaces", data_spaces()),
        Node::Stream("EncryptedPackage", body),
        Node::Stream("EncryptionInfo", info),
    ])
}

struct Info<'a> {
    data_salt: &'a [u8],
    hmac_key: &'a [u8],
    hmac_value: &'a [u8],
    spins: u32,
    password_salt: &'a [u8],
    verifier_input: &'a [u8],
    verifier_hash: &'a [u8],
    key_value: &'a [u8],
}

/// The `EncryptionInfo` stream: version 4.4, a flags word, and the XML descriptor.
fn encryption_info(i: &Info<'_>) -> Vec<u8> {
    let cipher = format!(
        r#"saltSize="{SALT_SIZE}" blockSize="16" keyBits="{}" hashSize="{}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512""#,
        KEY_BYTES * 8,
        HASH.size()
    );
    let xml = format!(
        concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
            "<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\" ",
            "xmlns:p=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\" ",
            "xmlns:c=\"http://schemas.microsoft.com/office/2006/keyEncryptor/certificate\">",
            "<keyData {cipher} saltValue=\"{salt}\"/>",
            "<dataIntegrity encryptedHmacKey=\"{hk}\" encryptedHmacValue=\"{hv}\"/>",
            "<keyEncryptors><keyEncryptor uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">",
            "<p:encryptedKey spinCount=\"{spins}\" {cipher} saltValue=\"{psalt}\" encryptedVerifierHashInput=\"{vi}\" ",
            "encryptedVerifierHashValue=\"{vh}\" encryptedKeyValue=\"{kv}\"/>",
            "</keyEncryptor></keyEncryptors></encryption>"
        ),
        cipher = cipher,
        salt = base64(i.data_salt),
        hk = base64(i.hmac_key),
        hv = base64(i.hmac_value),
        spins = i.spins,
        psalt = base64(i.password_salt),
        vi = base64(i.verifier_input),
        vh = base64(i.verifier_hash),
        kv = base64(i.key_value),
    );
    let mut out = vec![4, 0, 4, 0, 0x40, 0, 0, 0];
    out.extend_from_slice(xml.as_bytes());
    out
}

// The `\x06DataSpaces` storage: it says the EncryptedPackage stream sits in the "StrongEncryptionDataSpace",
// which applies the "StrongEncryptionTransform". Excel looks for it, and these bytes are the ones it writes.

/// A length-prefixed UTF-16 string, padded to a multiple of four bytes.
fn lp_utf16(s: &str) -> Vec<u8> {
    let units: Vec<u8> = s.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let mut out = (units.len() as u32).to_le_bytes().to_vec();
    out.extend_from_slice(&units);
    while !out.len().is_multiple_of(4) {
        out.push(0);
    }
    out
}

fn dword(n: u32) -> [u8; 4] {
    n.to_le_bytes()
}

fn data_spaces() -> Vec<Node> {
    let version = {
        let mut v = lp_utf16("Microsoft.Container.DataSpaces");
        for _ in 0..3 {
            v.extend_from_slice(&dword(1)); // reader, updater and writer versions 1.0
        }
        v
    };
    let map = {
        let mut entry = Vec::new();
        entry.extend_from_slice(&dword(1)); // one reference component
        entry.extend_from_slice(&dword(0)); // of the stream kind
        entry.extend_from_slice(&lp_utf16("EncryptedPackage"));
        entry.extend_from_slice(&lp_utf16("StrongEncryptionDataSpace"));
        let mut v = Vec::new();
        v.extend_from_slice(&dword(8)); // header length
        v.extend_from_slice(&dword(1)); // one entry
        v.extend_from_slice(&dword(entry.len() as u32 + 4));
        v.extend_from_slice(&entry);
        v
    };
    let space = {
        let mut v = Vec::new();
        v.extend_from_slice(&dword(8));
        v.extend_from_slice(&dword(1)); // one transform
        v.extend_from_slice(&lp_utf16("StrongEncryptionTransform"));
        v
    };
    let primary = {
        let mut header = Vec::new();
        header.extend_from_slice(&dword(1)); // transform type: encryption
        header.extend_from_slice(&lp_utf16("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}"));
        let mut v = Vec::new();
        v.extend_from_slice(&dword(header.len() as u32 + 4));
        v.extend_from_slice(&header);
        v.extend_from_slice(&lp_utf16("Microsoft.Container.EncryptionTransform"));
        for _ in 0..3 {
            v.extend_from_slice(&dword(1)); // reader, updater and writer versions 1.0
        }
        v.extend_from_slice(&dword(0)); // no encryption name
        v.extend_from_slice(&dword(0)); // block size
        v.extend_from_slice(&dword(0)); // cipher mode
        v.extend_from_slice(&dword(4)); // reserved
        v
    };
    vec![
        Node::Stream("Version", version),
        Node::Stream("DataSpaceMap", map),
        Node::Storage("DataSpaceInfo", vec![Node::Stream("StrongEncryptionDataSpace", space)]),
        Node::Storage("TransformInfo", vec![Node::Storage("StrongEncryptionTransform", vec![Node::Stream("\u{6}Primary", primary)])]),
    ]
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xls::cfb::Compound;

    fn unhex(s: &str) -> Vec<u8> {
        (0..s.len() / 2).map(|i| u8::from_str_radix(&s[i * 2..i * 2 + 2], 16).unwrap()).collect()
    }

    fn stream<'a>(nodes: &'a [Node], name: &str) -> Option<&'a Vec<u8>> {
        nodes.iter().find_map(|n| match n {
            Node::Stream(n, d) if *n == name => Some(d),
            Node::Storage(_, kids) => stream(kids, name),
            _ => None,
        })
    }

    #[test]
    fn the_data_space_streams_match_the_ones_excel_wrote() {
        // Copied from the Excel 16 file tests/encrypted/agile.xlsx.
        let spaces = data_spaces();
        assert_eq!(
            stream(&spaces, "Version").unwrap(),
            &unhex(
                "3c0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e004400610074006100530070006100630065007300010000000100000001000000"
            )
        );
        assert_eq!(
            stream(&spaces, "DataSpaceMap").unwrap(),
            &unhex(
                "08000000010000006800000001000000000000002000000045006e0063007200790070007400650064005000610063006b00610067006500320000005300740072006f006e00670045006e006300720079007000740069006f006e004400610074006100530070006100630065000000"
            )
        );
        assert_eq!(
            stream(&spaces, "StrongEncryptionDataSpace").unwrap(),
            &unhex(
                "0800000001000000320000005300740072006f006e00670045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d000000"
            )
        );
        assert_eq!(
            stream(&spaces, "\u{6}Primary").unwrap(),
            &unhex(
                "58000000010000004c0000007b00460046003900410033004600300033002d0035003600450046002d0034003600310033002d0042004400440035002d003500410034003100430031004400300037003200340036007d004e0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e0045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d00000001000000010000000100000000000000000000000000000004000000"
            )
        );
    }

    #[test]
    fn base64_encodes() {
        assert_eq!(base64(b"hello"), "aGVsbG8=");
        assert_eq!(base64(b"hello!"), "aGVsbG8h");
        assert_eq!(base64(b""), "");
        assert_eq!(super::super::ooxml::base64(&base64(&[0, 255, 7, 8])).unwrap(), [0, 255, 7, 8]);
    }

    #[test]
    fn the_password_rules() {
        assert!(matches!(check_password(""), Err(Error::Invalid(_))));
        assert!(check_password(&"a".repeat(255)).is_ok());
        assert!(matches!(check_password(&"a".repeat(256)), Err(Error::Invalid(_))));
        assert!(check_password(&"\u{65e5}".repeat(255)).is_ok());
        // Counted in UTF-16 units, as Excel counts: an emoji is two.
        assert!(matches!(check_password(&format!("{}\u{1F600}", "a".repeat(254))), Err(Error::Invalid(_))));
    }

    #[test]
    fn a_file_that_is_not_a_package_is_refused() {
        assert!(matches!(encrypt(b"", "x"), Err(Error::Invalid(_))));
        assert!(matches!(encrypt(b"not a zip", "x"), Err(Error::Invalid(_))));
    }

    #[test]
    fn the_output_is_a_compound_file_with_the_expected_streams() {
        let file = encrypt_with(b"PK-pretend zip bytes", "pw", 10, &mut system_random).unwrap();
        let cf = Compound::open(&file).unwrap();
        assert!(cf.root_stream("EncryptionInfo").unwrap().unwrap().starts_with(&[4, 0, 4, 0, 0x40, 0, 0, 0]));
        assert!(cf.root_stream("EncryptedPackage").unwrap().is_some());
    }

    #[test]
    fn two_encryptions_differ_and_both_decrypt() {
        let zip = {
            let mut z = b"PK".to_vec();
            z.extend((0..10_000).map(|i| (i % 253) as u8));
            z
        };
        let a = encrypt_with(&zip, "same", 50, &mut system_random).unwrap();
        let b = encrypt_with(&zip, "same", 50, &mut system_random).unwrap();
        assert_ne!(a, b);
        for file in [a, b] {
            assert_eq!(crate::decrypt(&file, "same").unwrap(), zip);
        }
    }
}
