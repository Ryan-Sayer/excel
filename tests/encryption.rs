//! Password-protected workbooks. The files in `tests/encrypted/` were saved by Excel 16 from made-up
//! data (a "Sales" sheet and a "Second" sheet); the password is `excel-test` unless the name says
//! otherwise.
#![cfg(feature = "encryption")]

use std::io::Cursor;

use calamine::{Data, Reader};
use excel::{Editor, Error, Value, Workbook};

const PASSWORD: &str = "excel-test";
const UNICODE_PASSWORD: &str = "p\u{e4}ssw\u{f6}rd-\u{65e5}\u{672c}";

/// Every file, with the password that opens it.
const FILES: [(&str, &str); 4] =
    [("agile.xlsx", PASSWORD), ("agile.xlsm", PASSWORD), ("agile-unicode.xlsx", UNICODE_PASSWORD), ("rc4-cryptoapi.xls", PASSWORD)];

fn file(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/tests/encrypted/{name}", env!("CARGO_MANIFEST_DIR"))).unwrap()
}

/// What every test file holds, as text: the "Sales" sheet and the first rows of "Second".
fn check(wb: &Workbook, what: &str) {
    assert_eq!(wb.sheet_names(), ["Sales", "Second"], "{what}");
    let sales: Vec<Vec<String>> = wb.range("Sales").unwrap().rows().map(|r| r.iter().map(Value::to_text).collect()).collect();
    assert_eq!(sales[0], ["Name", "Amount", "Date"], "{what}");
    assert_eq!(&sales[1][..2], ["Alice", "12.5"], "{what}");
    assert!(matches!(wb.range("Sales").unwrap().at(1, 2), Value::Date(d) if d == 45366.0), "{what}: 2024-03-15");
    assert_eq!(&sales[2][..2], ["Bob", "99"], "{what}");
    assert_eq!(&sales[3][..2], ["Zo\u{eb} \u{fc}n\u{ef}", "1234.5678"], "{what}");
    assert_eq!(sales[4][0], "Total", "{what}");
    let second = wb.range("Second").unwrap();
    assert_eq!(second.height(), 401, "{what}");
    assert_eq!(second.at(0, 0).to_text(), "hello", "{what}");
    assert_eq!(second.at(0, 1).to_text(), "42", "{what}");
    assert_eq!(second.at(400, 0).to_text(), "row 400", "{what}");
    assert_eq!(second.at(400, 1).to_text(), "400", "{what}");
}

#[test]
fn opens_with_the_right_password() {
    for (name, password) in FILES {
        let wb = Workbook::from_bytes_with_password(file(name), password).unwrap_or_else(|e| panic!("{name}: {e}"));
        check(&wb, name);
    }
}

#[test]
fn opens_from_a_path() {
    let path = format!("{}/tests/encrypted/agile.xlsx", env!("CARGO_MANIFEST_DIR"));
    check(&Workbook::open_with_password(&path, PASSWORD).unwrap(), "open_with_password");
}

#[test]
fn a_wrong_password_is_wrong_password() {
    for (name, _) in FILES {
        let err = Workbook::from_bytes_with_password(file(name), "not the password").err().unwrap_or_else(|| panic!("{name} opened"));
        assert!(matches!(err, Error::WrongPassword), "{name}: {err:?}");
        let err = Workbook::from_bytes_with_password(file(name), "").err().unwrap_or_else(|| panic!("{name} opened"));
        assert!(matches!(err, Error::WrongPassword), "{name}: {err:?}");
    }
}

#[test]
fn a_nearly_right_password_is_wrong() {
    // Case matters, and so does every character.
    for password in ["Excel-test", "excel-tes", "excel-test ", "excel-test\u{0}"] {
        let err = Workbook::from_bytes_with_password(file("agile.xlsx"), password).err().unwrap();
        assert!(matches!(err, Error::WrongPassword), "{password:?}: {err:?}");
    }
}

#[test]
fn no_password_is_encrypted() {
    for (name, _) in FILES {
        let err = Workbook::from_bytes(file(name)).err().unwrap_or_else(|| panic!("{name} opened"));
        assert!(matches!(err, Error::Encrypted), "{name}: {err:?}");
        let err = Editor::from_bytes(file(name)).err();
        assert!(err.is_some(), "{name} opened for editing");
    }
}

#[test]
fn excels_default_password_needs_no_password() {
    for name in ["velvet.xlsx", "velvet.xls"] {
        check(&Workbook::from_bytes(file(name)).unwrap_or_else(|e| panic!("{name}: {e}")), name);
        // Giving some other password changes nothing: the file does not need one.
        check(&Workbook::from_bytes_with_password(file(name), "anything").unwrap(), name);
    }
    check(&Workbook::from_bytes_with_password(file("velvet.xlsx"), "VelvetSweatshop").unwrap(), "explicit");
}

#[test]
fn a_file_with_no_password_opens_with_one_given() {
    let plain = excel::decrypt(&file("agile.xlsx"), PASSWORD).unwrap();
    check(&Workbook::from_bytes_with_password(plain, "unneeded").unwrap(), "plain with a password");
}

#[test]
fn decrypt_gives_a_file_excel_and_calamine_read() {
    for (name, password) in FILES.into_iter().chain([("velvet.xlsx", "x"), ("velvet.xls", "x")]) {
        let plain = excel::decrypt(&file(name), password).unwrap_or_else(|e| panic!("{name}: {e}"));
        if name.ends_with(".xls") {
            assert!(plain.starts_with(&[0xD0, 0xCF, 0x11, 0xE0]), "{name}: a compound file");
        } else {
            assert!(plain.starts_with(b"PK"), "{name}: a zip");
        }
        check(&Workbook::from_bytes(plain.clone()).unwrap_or_else(|e| panic!("{name}: {e}")), name);
        // For checking by hand in Excel.
        std::fs::write(format!("{}/decrypted-{name}", env!("CARGO_TARGET_TMPDIR")), &plain).unwrap();

        let mut cal = calamine::open_workbook_auto_from_rs(Cursor::new(plain)).unwrap_or_else(|e| panic!("{name}: calamine: {e}"));
        assert_eq!(cal.sheet_names(), ["Sales", "Second"], "{name}");
        let range = cal.worksheet_range("Sales").unwrap();
        assert_eq!(range.get((0, 0)), Some(&Data::String("Name".into())), "{name}");
        assert_eq!(range.get((1, 1)), Some(&Data::Float(12.5)), "{name}");
        assert_eq!(range.get((3, 0)), Some(&Data::String("Zo\u{eb} \u{fc}n\u{ef}".into())), "{name}");
        assert_eq!(cal.worksheet_range("Second").unwrap().height(), 401, "{name}");
    }
}

#[test]
fn decrypt_errors() {
    assert!(matches!(excel::decrypt(&file("agile.xlsx"), "nope"), Err(Error::WrongPassword)));
    assert!(matches!(excel::decrypt(&file("rc4-cryptoapi.xls"), "nope"), Err(Error::WrongPassword)));
    // A file that is not encrypted comes back as it was.
    let plain = excel::decrypt(&file("agile.xlsx"), PASSWORD).unwrap();
    assert_eq!(excel::decrypt(&plain, "x").unwrap(), plain);
}

#[test]
fn editing_an_encrypted_workbook_saves_it_plain() {
    let mut editor = Editor::from_bytes_with_password(file("agile.xlsx"), PASSWORD).unwrap();
    editor.set_cell("Sales", 1, 1, 77.25).unwrap();
    editor.set_cell("Sales", 5, 0, "Added").unwrap();
    let bytes = editor.to_bytes().unwrap();
    assert!(bytes.starts_with(b"PK"), "saved unencrypted");

    // It opens with no password, and the edit is there.
    let wb = Workbook::from_bytes(bytes.clone()).unwrap();
    let sales = wb.range("Sales").unwrap();
    assert_eq!(sales.at(1, 1).to_text(), "77.25");
    assert_eq!(sales.at(5, 0).to_text(), "Added");
    assert_eq!(sales.at(0, 0).to_text(), "Name");
    assert_eq!(wb.range("Second").unwrap().height(), 401);

    // For checking by hand in Excel.
    let out = format!("{}/edited-from-encrypted.xlsx", env!("CARGO_TARGET_TMPDIR"));
    std::fs::write(out, bytes).unwrap();

    // The path form too.
    let path = format!("{}/tests/encrypted/agile.xlsm", env!("CARGO_MANIFEST_DIR"));
    assert!(Editor::open_with_password(&path, PASSWORD).is_ok());
    assert!(matches!(Editor::open_with_password(&path, "no").err(), Some(Error::WrongPassword)));
}

#[test]
fn an_encrypted_xls_cannot_be_edited() {
    let err = Editor::from_bytes_with_password(file("rc4-cryptoapi.xls"), PASSWORD).err().unwrap();
    assert!(matches!(err, Error::Unsupported(_)), "{err:?}");
}

/// Damaged files must be errors. Every attempt here may fail or even succeed; none may panic. An
/// `.xlsx` costs 100,000 hash rounds a try, so each one runs through one of the four entry points, in
/// turn; an `.xls` runs through all of them.
fn poke(bytes: &[u8], password: &str, turn: usize, all: bool) {
    let pick = turn % 4;
    if all || pick == 0 {
        let _ = Workbook::from_bytes_with_password(bytes.to_vec(), password).map(|wb| wb.range("Sales").map(|r| r.height()));
    }
    if all || pick == 1 {
        let _ = Workbook::from_bytes(bytes.to_vec());
    }
    if all || pick == 2 {
        let _ = Editor::from_bytes_with_password(bytes.to_vec(), password);
    }
    if all || pick == 3 {
        let _ = excel::decrypt(bytes, password);
    }
}

#[test]
fn truncated_files_never_panic() {
    for (name, password) in FILES {
        let bytes = file(name);
        // Agile files cost 100,000 hash rounds a try, so they get fewer tries.
        let steps = if name.ends_with(".xls") { 120 } else { 24 };
        let mut lengths: Vec<usize> = (0..steps).map(|i| bytes.len() * i / steps).collect();
        lengths.extend([0, 1, 7, 8, 511, 512, 513, bytes.len() - 1, bytes.len() - 511, bytes.len() - 512]);
        for (turn, len) in lengths.into_iter().enumerate() {
            poke(&bytes[..len.min(bytes.len())], password, turn, name.ends_with(".xls"));
        }
    }
}

#[test]
fn garbled_files_never_panic() {
    // A small deterministic generator: the same damage every run.
    let mut state = 0x2545_F491_4F6C_DD1Du64;
    let mut next = move || {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state
    };
    for (name, password) in FILES {
        let bytes = file(name);
        let tries = if name.ends_with(".xls") { 150 } else { 20 };
        for turn in 0..tries {
            let mut damaged = bytes.clone();
            for _ in 0..1 + next() % 4 {
                let at = (next() % damaged.len() as u64) as usize;
                damaged[at] = (next() & 0xFF) as u8;
            }
            poke(&damaged, password, turn, name.ends_with(".xls"));
        }
    }
}
