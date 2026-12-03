//! The formula translator, both ways, on any text.
#![no_main]

libfuzzer_sys::fuzz_target!(|data: &[u8]| {
    if let Ok(text) = std::str::from_utf8(data) {
        let stored = excel::formula::to_file(text, None);
        let _ = excel::formula::to_display(&stored.text);
        let _ = excel::formula::to_file(text, Some("Table1"));
        let _ = excel::formula::to_display(text);
    }
});
