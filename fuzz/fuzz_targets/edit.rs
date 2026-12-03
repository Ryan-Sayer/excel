//! Any bytes as a whole workbook, edited and saved in memory, then read back.
#![no_main]

libfuzzer_sys::fuzz_target!(|data: &[u8]| {
    excel_fuzz::edit(data.to_vec());
});
