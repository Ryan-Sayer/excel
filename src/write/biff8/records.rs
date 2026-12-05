//! Records and strings: the two shapes everything in a BIFF8 stream is made of.

/// The most data one record can hold.
pub(super) const MAX_RECORD: usize = 8224;
pub(super) const CONTINUE: u16 = 0x003C;

/// Appends a record: its number, its length, its data.
pub(super) fn record(out: &mut Vec<u8>, id: u16, data: &[u8]) {
    debug_assert!(data.len() <= MAX_RECORD, "record {id:#06x} is {} bytes", data.len());
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&(data.len() as u16).to_le_bytes());
    out.extend_from_slice(data);
}

/// A record with a few `u16` fields.
pub(super) fn record_u16s(out: &mut Vec<u8>, id: u16, fields: &[u16]) {
    let data: Vec<u8> = fields.iter().flat_map(|f| f.to_le_bytes()).collect();
    record(out, id, &data);
}

/// Text as UTF-16 units, and whether any unit needs two bytes (otherwise it is stored one byte each).
pub(super) fn units_of(text: &str) -> (Vec<u16>, bool) {
    let units: Vec<u16> = text.encode_utf16().collect();
    let wide = units.iter().any(|u| *u > 0xFF);
    (units, wide)
}

pub(super) fn push_chars(out: &mut Vec<u8>, units: &[u16], wide: bool) {
    if wide {
        for u in units {
            out.extend_from_slice(&u.to_le_bytes());
        }
    } else {
        out.extend(units.iter().map(|u| *u as u8));
    }
}

/// A string with a one-byte length (`ShortXLUnicodeString`): sheet names. The caller keeps it to 255.
pub(super) fn short_string(text: &str) -> Vec<u8> {
    let (units, wide) = units_of(text);
    let mut out = vec![units.len() as u8, u8::from(wide)];
    push_chars(&mut out, &units, wide);
    out
}

/// A string with a two-byte length (`XLUnicodeString`): number formats.
pub(super) fn long_string(text: &str) -> Vec<u8> {
    let (units, wide) = units_of(text);
    let mut out = (units.len() as u16).to_le_bytes().to_vec();
    out.push(u8::from(wide));
    push_chars(&mut out, &units, wide);
    out
}

/// A record whose data ends in characters that may run past the record: the rest goes in CONTINUE
/// records, each starting with a byte that says again whether its characters are one or two bytes.
/// Characters are never split in half.
pub(super) fn text_record(out: &mut Vec<u8>, id: u16, prefix: &[u8], units: &[u16], wide: bool) {
    let per = if wide { 2 } else { 1 };
    let mut current = prefix.to_vec();
    let mut id = id;
    let mut at = 0;
    loop {
        let fit = ((MAX_RECORD - current.len()) / per).min(units.len() - at);
        push_chars(&mut current, &units[at..at + fit], wide);
        at += fit;
        record(out, id, &current);
        if at == units.len() {
            return;
        }
        id = CONTINUE;
        current = vec![u8::from(wide)];
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn records(data: &[u8]) -> Vec<(u16, Vec<u8>)> {
        let mut out = Vec::new();
        let mut at = 0;
        while at < data.len() {
            let id = u16::from_le_bytes([data[at], data[at + 1]]);
            let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
            out.push((id, data[at + 4..at + 4 + len].to_vec()));
            at += 4 + len;
        }
        out
    }

    #[test]
    fn long_text_continues_at_character_boundaries() {
        for wide in [false, true] {
            let text: Vec<u16> = (0..20_000u32).map(|i| if wide { 0x0100 + (i % 200) as u16 } else { (i % 200) as u16 + 1 }).collect();
            let mut out = Vec::new();
            text_record(&mut out, 0x0207, &[0, 0, u8::from(wide)], &text, wide);
            let recs = records(&out);
            assert!(recs.len() >= 2);
            assert_eq!(recs[0].0, 0x0207);
            let mut back: Vec<u16> = Vec::new();
            for (i, (id, data)) in recs.iter().enumerate() {
                assert!(data.len() <= MAX_RECORD);
                let body = if i == 0 {
                    &data[3..]
                } else {
                    assert_eq!(*id, CONTINUE);
                    assert_eq!(data[0], u8::from(wide));
                    &data[1..]
                };
                if wide {
                    assert_eq!(body.len() % 2, 0);
                    back.extend(body.chunks(2).map(|c| u16::from_le_bytes([c[0], c[1]])));
                } else {
                    back.extend(body.iter().map(|b| u16::from(*b)));
                }
            }
            assert_eq!(back, text);
        }
    }
}
