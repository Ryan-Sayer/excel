//! Fuzzed XML for the sheet, shared strings, styles and workbook parts inside a well-formed package,
//! so mutations reach the XML parsers instead of breaking the zip. Read every way, then edited.
#![no_main]

libfuzzer_sys::fuzz_target!(|data: &[u8]| {
    let package = excel_fuzz::package_from_parts(data);
    excel_fuzz::exercise(package.clone());
    excel_fuzz::edit(package);
});
