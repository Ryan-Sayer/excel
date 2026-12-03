# Password-protected workbooks

<!--
  PLACEHOLDER. Password-protected workbook support is being built on another branch. Fill this
  chapter in after that branch is merged: how to open an encrypted workbook with a password (for
  reading and for editing), what is supported, the new error for a wrong password, and the limits.
  Then update README.md, CHANGELOG.md ("Unreleased"), the "What it doesn't do (yet)" list, and
  the `Error::Encrypted` and "Old and odd files" text that say passwords are not read.
-->

**Support for password-protected workbooks is coming.** This chapter will explain how to open one
with a password, once that lands.

## Today

Workbooks protected with a password to open are **not readable yet**. When you open one, the crate
tells you what it is rather than failing with a confusing error:

- an encrypted `.xlsx` or `.xlsm` (which Excel stores in an OLE compound file, not a zip file) gives
  [`Error::Encrypted`](crate::Error::Encrypted);
- an `.xls` file with a password gives [`Error::Encrypted`](crate::Error::Encrypted) too, when read.

[`Editor`](crate::Editor) gives the same error for an encrypted `.xlsx`. (It cannot edit any `.xls`,
encrypted or not.)

```rust
use excel::{Error, Workbook};

# let bytes: Vec<u8> = b"not an encrypted workbook".to_vec();
match Workbook::from_bytes(bytes) {
    Err(Error::Encrypted) => println!("this workbook needs a password"),
    Err(other) => println!("could not open it: {other}"),
    Ok(book) => println!("{} sheets", book.sheets().len()),
}
```

Until then, remove the password in Excel first (File, Info, Protect Workbook, Encrypt with
Password, then clear the password and save).

In an `.xlsx`, a "protect sheet" or "protect workbook structure" password only stops people changing
things in Excel. It does not encrypt the file, and the file opens normally.
