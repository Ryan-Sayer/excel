# Password-protected workbooks

A workbook saved with **File › Info › Protect Workbook › Encrypt with Password** is encrypted: the
whole file is scrambled until the right password is given. The crate opens these with the
`encryption` feature, which is **on by default**.

```toml
[dependencies]
excel = "0.2"                                                  # passwords supported
# excel = { version = "0.2", default-features = false }      # leave the crypto crates out
```

## Opening one

Give the password when opening, for reading or for editing:

```rust
# #[cfg(feature = "encryption")] {
use excel::{Value, Workbook};

# let bytes = include_bytes!(concat!(env!("CARGO_MANIFEST_DIR"), "/tests/encrypted/agile.xlsx")).to_vec();
let book = Workbook::from_bytes_with_password(bytes, "excel-test")?;
let range = book.range("Sales")?;
println!("{:?}", range.get(0, 0));
# }
# Ok::<(), excel::Error>(())
```

From a file: [`Workbook::open_with_password`](crate::Workbook::open_with_password). Everything
after opening (rows, ranges, tables, serde) works exactly as for any other workbook.

### The answer to "which password?"

- A **wrong password** gives [`Error::WrongPassword`](crate::Error::WrongPassword).
- **No password** gives [`Error::Encrypted`](crate::Error::Encrypted), so you can ask for one:

```rust
# #[cfg(feature = "encryption")] {
use excel::{Error, Workbook};

# let bytes = include_bytes!(concat!(env!("CARGO_MANIFEST_DIR"), "/tests/encrypted/agile.xlsx")).to_vec();
let book = match Workbook::from_bytes(bytes.clone()) {
    Err(Error::Encrypted) => {
        let password = "excel-test"; // ask the person, or look it up
        Workbook::from_bytes_with_password(bytes, password)?
    }
    other => other?,
};
assert_eq!(book.sheet_names(), ["Sales", "Second"]);
# }
# Ok::<(), excel::Error>(())
```

Passwords are case sensitive and compared exactly as Excel does (so `"Secret"` isn't `"secret"`, and
a trailing space counts). Excel limits `.xls` passwords to 15 characters.

### Files that open without asking

Excel encrypts some files with its own built-in password, `VelvetSweatshop` (for example a workbook
marked "read-only recommended" with protection). Excel opens those without asking, and so does
the plain [`Workbook::open`](crate::Workbook::open) / [`from_bytes`](crate::Workbook::from_bytes):
it tries that password for you. When you do give a password, yours is tried first.

## Getting the unlocked file

[`excel::decrypt`](crate::decrypt) gives the plain file, for storing or passing to another tool:

```rust
# #[cfg(feature = "encryption")] {
# let bytes = include_bytes!(concat!(env!("CARGO_MANIFEST_DIR"), "/tests/encrypted/agile.xlsx")).to_vec();
let plain = excel::decrypt(&bytes, "excel-test")?;
assert!(plain.starts_with(b"PK")); // an ordinary .xlsx zip again
# }
# Ok::<(), excel::Error>(())
```

For an `.xlsx` that is the original zip package. For an `.xls` it is a compound file whose workbook
stream is decrypted, which this crate, calamine and Excel all open; other streams in the file
(document properties and the like) are left out. A file without a password comes back unchanged.

## Editing

[`Editor::open_with_password`](crate::Editor::open_with_password) and
[`Editor::from_bytes_with_password`](crate::Editor::from_bytes_with_password) edit an encrypted
`.xlsx` like any other, but **the saved file has no password**: writing encrypted workbooks isn't
supported yet. Put the password back in Excel if the file must stay protected, and be careful where
you save it in the meantime. (An `.xls` can't be edited, encrypted or not.)

## What's supported

| File | Encryption | Excel versions | Supported |
| --- | --- | --- | --- |
| `.xlsx`, `.xlsm` | Agile (AES-128/192/256 with SHA-1/256/384/512, integrity checked) | 2010 and later | Yes |
| `.xlsx`, `.xlsm` | Standard (AES with SHA-1) | 2007 | Yes |
| `.xls` | RC4 CryptoAPI (40 to 128 bit) | 2002 to 2003, and later saving as `.xls` | Yes |
| `.xls` | RC4 (MD5) | 97 to 2000 | Yes |
| `.xls` | XOR obfuscation | 95 and older | No: [`Error::Unsupported`](crate::Error::Unsupported) naming it |
| `.xlsx` | Certificate-based (no password) | | No |

Damaged encryption headers, cut-off files and absurd settings (such as a key-derivation spin count
over ten million) are errors, never panics or minutes of hashing.

## Passwords that don't encrypt

In an `.xlsx`, a **Protect Sheet** or **Protect Workbook (structure)** password only stops people
changing things in Excel. It doesn't encrypt the file: such workbooks open normally without any
password, and the crate reads them as usual.

## Turning the feature off

With `default-features = false` the password functions don't exist and no crypto crates are
compiled; an encrypted workbook then always gives [`Error::Encrypted`](crate::Error::Encrypted).
