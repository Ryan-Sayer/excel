//! What `excel` decrypts and encrypts, calamine reads too. The files are the made-up ones in the
//! `excel` crate's `tests/encrypted/`; the password is `excel-test` unless the name says otherwise.

use std::io::Cursor;

use calamine::{Data, Reader};

const PASSWORD: &str = "excel-test";
const UNICODE_PASSWORD: &str = "p\u{e4}ssw\u{f6}rd-\u{65e5}\u{672c}";

fn file(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/../tests/encrypted/{name}", env!("CARGO_MANIFEST_DIR"))).unwrap()
}

#[test]
fn calamine_reads_what_excel_decrypts() {
    let files = [
        ("agile.xlsx", PASSWORD),
        ("agile.xlsm", PASSWORD),
        ("agile-unicode.xlsx", UNICODE_PASSWORD),
        ("rc4-cryptoapi.xls", PASSWORD),
        ("velvet.xlsx", "x"),
        ("velvet.xls", "x"),
    ];
    for (name, password) in files {
        let plain = excel::decrypt(&file(name), password).unwrap_or_else(|e| panic!("{name}: {e}"));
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
fn calamine_reads_a_workbook_excel_locked_and_unlocked() {
    let mut book = excel::write::Workbook::new();
    let id = book.add_sheet("Data").unwrap();
    book.sheet(id).write(0, 0, "Item", None).unwrap().write(1, 1, 12.5, None).unwrap();
    let bytes = book.to_bytes_with_password("made-up-write-pw").unwrap();
    let plain = excel::decrypt(&bytes, "made-up-write-pw").unwrap();
    let mut cal = calamine::open_workbook_auto_from_rs(Cursor::new(plain)).unwrap();
    assert_eq!(cal.worksheet_range("Data").unwrap().get((1, 1)), Some(&Data::Float(12.5)));
}
