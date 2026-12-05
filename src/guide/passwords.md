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

## Saving with a password

[`write::Workbook::save_with_password`](crate::write::Workbook::save_with_password) and
[`to_bytes_with_password`](crate::write::Workbook::to_bytes_with_password) write a workbook that
Excel asks a password for:

```rust
# #[cfg(feature = "encryption")] {
let mut book = excel::write::Workbook::new();
let id = book.add_sheet("Data")?;
book.sheet(id).write(0, 0, "Name", None)?;

let bytes = book.to_bytes_with_password("a made-up password")?;
// or: book.save_with_password("report.xlsx", "a made-up password")?;

let back = excel::Workbook::from_bytes_with_password(bytes, "a made-up password")?;
assert_eq!(back.range("Data")?.at(0, 0).to_text(), "Name");
# }
# Ok::<(), excel::Error>(())
```

This is **file encryption** (the "open password"): without the password nobody can read the
workbook. It is not sheet or workbook protection, which only stops edits in Excel and encrypts
nothing.

- The file is written the way Excel 2010 and later write it: Agile encryption with AES-256 and
  SHA-512, 100,000 rounds of password hashing, and the integrity check Excel makes. Fresh random
  salts and keys come from the operating system for every file, so saving the same workbook twice
  gives two different files.
- The password is 1 to 255 characters, any Unicode. An empty or longer password is
  [`Error::Invalid`](crate::Error::Invalid). (Excel's `VelvetSweatshop` default is for opening
  files; it is not a way to write one.)
- Only `.xlsx` and `.xlsm` can be written with a password. Writing an `.xls` with a password is not
  supported.
- If you already have the package bytes (a file you made another way), [`excel::encrypt`](crate::encrypt)
  wraps them. It is the opposite of [`excel::decrypt`](crate::decrypt).
- The password is not stored in the file, and the crate wipes the keys it makes from memory when it
  is done with them. It cannot wipe the copy of your password that your own program holds.
- A lost password cannot be recovered. Keep it somewhere safe.

## Editing

[`Editor::open_with_password`](crate::Editor::open_with_password) and
[`Editor::from_bytes_with_password`](crate::Editor::from_bytes_with_password) edit an encrypted
`.xlsx` like any other. **Plain `save` and `to_bytes` lock the result again with the same
password**, so editing never unlocks a file by accident.

- To give it a new password, save with [`Editor::save_with_password`](crate::Editor::save_with_password)
  or [`Editor::to_bytes_with_password`](crate::Editor::to_bytes_with_password).
- To save it without a password, call [`Editor::remove_password`](crate::Editor::remove_password)
  first.
- [`Editor::has_password`](crate::Editor::has_password) tells you which you will get.

A file locked with Excel's built-in default password (one that opens without asking) is saved without
a password, as Excel itself does. (An `.xls` can't be edited, encrypted or not.)

## What's supported

| File | Encryption | Excel versions | Supported |
| --- | --- | --- | --- |
| `.xlsx`, `.xlsm` | Agile (AES-128/192/256 with SHA-1/256/384/512, integrity checked) | 2010 and later | Yes |
| `.xlsx`, `.xlsm` | Standard (AES with SHA-1) | 2007 | Yes |
| `.xls` | RC4 CryptoAPI (40 to 128 bit) | 2002 to 2003, and later saving as `.xls` | Yes |
| `.xls` | RC4 (MD5) | 97 to 2000 | Yes |
| `.xls` | XOR obfuscation | 95 and older | No: [`Error::Unsupported`](crate::Error::Unsupported) naming it |
| `.xlsx` | Certificate-based (no password) | | No |

Writing is narrower: only **Agile (AES-256, SHA-512)** `.xlsx` and `.xlsm` files, which every Excel
from 2010 on opens.

Damaged encryption headers, cut-off files and absurd settings (such as a key-derivation spin count
over ten million) are errors, never panics or minutes of hashing.

## Passwords that don't encrypt

In an `.xlsx`, a **Protect Sheet** or **Protect Workbook (structure)** password only stops people
changing things in Excel. It doesn't encrypt the file: such workbooks open normally without any
password, and the crate reads them as usual.

## Turning the feature off

With `default-features = false` the password functions don't exist and no crypto crates are
compiled; an encrypted workbook then always gives [`Error::Encrypted`](crate::Error::Encrypted), and
the saving functions above do not exist.
