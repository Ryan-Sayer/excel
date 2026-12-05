//! Opening and writing password-protected workbooks.
//!
//! An encrypted `.xlsx` is a compound file holding an `EncryptionInfo` and an `EncryptedPackage` stream
//! (see [`ooxml`]); an encrypted `.xls` keeps its `Workbook` stream and says how it was locked in a
//! `FILEPASS` record (see [`biff`]). Either way the work is the same: check the password against the
//! verifier in the file, then decrypt. Writing ([`agile_write`]) goes the other way, in the Agile scheme
//! only. The ciphers and hashes come from the RustCrypto crates.

mod agile_write;
pub(crate) mod biff;
mod cfbtree;
mod cfbwrite;
mod hash;
pub(crate) mod ooxml;

pub(crate) use agile_write::check_password;
pub use agile_write::encrypt;

use crate::error::{Error, Result};
use crate::xls::cfb::{self, Compound};

/// Excel's built-in password, used when a workbook is "read-only recommended" or was encrypted without
/// one being typed. Excel opens those files without asking, so this crate does too.
const DEFAULT_PASSWORD: &str = "VelvetSweatshop";

/// Runs `open` with the password given and then with Excel's default one, until one fits. A wrong
/// password is [`Error::WrongPassword`] when one was given and [`Error::Encrypted`] when none was.
pub(crate) fn attempt<T>(password: Option<&str>, mut open: impl FnMut(&str) -> Result<T>) -> Result<T> {
    for candidate in password.into_iter().chain(std::iter::once(DEFAULT_PASSWORD)) {
        match open(candidate) {
            Err(Error::WrongPassword) => {}
            other => return other,
        }
    }
    Err(if password.is_some() { Error::WrongPassword } else { Error::Encrypted })
}

/// True when this compound file is a password-protected `.xlsx`.
pub(crate) fn is_encrypted_package(cf: &Compound<'_>) -> bool {
    matches!(cf.root_stream("EncryptedPackage"), Ok(Some(_)))
}

/// The ordinary zip package inside a password-protected `.xlsx`.
pub(crate) fn open_package(cf: &Compound<'_>, password: Option<&str>) -> Result<Vec<u8>> {
    let (Some(info), Some(package)) = (cf.root_stream("EncryptionInfo")?, cf.root_stream("EncryptedPackage")?) else {
        return Err(Error::Unsupported("the encrypted workbook is damaged: it has no EncryptionInfo".into()));
    };
    let scheme = ooxml::Scheme::parse(&info)?;
    attempt(password, |p| scheme.decrypt(&package, p))
}

/// The plain `Workbook` stream of a password-protected `.xls`, with the `FILEPASS` record blanked out.
pub(crate) fn open_stream(stream: &[u8], password: Option<&str>) -> Result<Vec<u8>> {
    let locked = biff::Locked::find(stream)?.ok_or(Error::Encrypted)?;
    // XOR obfuscation cannot be opened with any password, but "it needs a password" is still true.
    if locked.is_xor() && password.is_none() {
        return Err(Error::Encrypted);
    }
    attempt(password, |p| locked.decrypt(p))
}

/// Takes the password off a workbook: the plain file, ready to store or hand on.
///
/// - A password-protected `.xlsx` or `.xlsm` comes back as the ordinary zip package.
/// - A password-protected `.xls` comes back as a compound file with its `Workbook` stream decrypted.
///   Other streams (document properties and the like) are not carried over.
/// - A workbook with no password comes back unchanged.
///
/// Excel's own default password (`VelvetSweatshop`) is tried after yours. The file is not changed;
/// you get a new copy.
///
/// ```no_run
/// let plain = excel::decrypt(&std::fs::read("locked.xlsx")?, "the password")?;
/// std::fs::write("plain.xlsx", plain)?;
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
pub fn decrypt(bytes: &[u8], password: &str) -> Result<Vec<u8>> {
    if !cfb::is_compound(bytes) {
        return Ok(bytes.to_vec());
    }
    let cf = Compound::open(bytes)?;
    if is_encrypted_package(&cf) {
        return open_package(&cf, Some(password));
    }
    let Some(stream) = cf.root_stream("Workbook")? else { return Ok(bytes.to_vec()) };
    if biff::Locked::find(&stream)?.is_none() {
        return Ok(bytes.to_vec());
    }
    let plain = open_stream(&stream, Some(password))?;
    cfbwrite::single_stream("Workbook", &plain)
}
