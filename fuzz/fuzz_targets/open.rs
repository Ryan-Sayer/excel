//! Any bytes as a whole workbook (.xlsx or .xls), read every way.
#![no_main]

libfuzzer_sys::fuzz_target!(|data: &[u8]| {
    excel_fuzz::exercise(data.to_vec());
});
