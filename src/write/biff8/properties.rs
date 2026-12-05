//! The document properties of an `.xls`: two small property-set streams next to the workbook.

/// {F29F85E0-4FF9-1068-AB91-08002B27B3D9}
const SUMMARY_INFORMATION: [u8; 16] = [0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10, 0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3, 0xD9];
/// {D5CDD502-2E9C-101B-9397-08002B2CF9AE}
const DOCUMENT_SUMMARY_INFORMATION: [u8; 16] =
    [0x02, 0xD5, 0xCD, 0xD5, 0x9C, 0x2E, 0x1B, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2B, 0x2C, 0xF9, 0xAE];

const PID_CODEPAGE: u32 = 1;
const PID_TITLE: u32 = 2;
const PID_AUTHOR: u32 = 4;
const PID_LAST_AUTHOR: u32 = 8;
const PID_COMPANY: u32 = 0x0F;

/// One property's value.
enum Value<'a> {
    CodePage(u16),
    Text(&'a str),
}

fn value_bytes(v: &Value<'_>) -> Vec<u8> {
    match v {
        Value::CodePage(cp) => {
            let mut b = 2u32.to_le_bytes().to_vec(); // VT_I2
            b.extend_from_slice(&cp.to_le_bytes());
            b.extend_from_slice(&[0, 0]);
            b
        }
        Value::Text(t) => {
            let mut units: Vec<u16> = t.encode_utf16().collect();
            units.push(0);
            let mut b = 0x1Fu32.to_le_bytes().to_vec(); // VT_LPWSTR
            b.extend_from_slice(&(units.len() as u32).to_le_bytes());
            for u in &units {
                b.extend_from_slice(&u.to_le_bytes());
            }
            while !b.len().is_multiple_of(4) {
                b.push(0);
            }
            b
        }
    }
}

/// A property-set stream with one section.
fn stream(format: &[u8; 16], props: &[(u32, Value<'_>)]) -> Vec<u8> {
    let table = 8 + props.len() * 8;
    let values: Vec<Vec<u8>> = props.iter().map(|(_, v)| value_bytes(v)).collect();
    let mut section = Vec::new();
    let size = table + values.iter().map(Vec::len).sum::<usize>();
    section.extend_from_slice(&(size as u32).to_le_bytes());
    section.extend_from_slice(&(props.len() as u32).to_le_bytes());
    let mut offset = table;
    for ((id, _), v) in props.iter().zip(&values) {
        section.extend_from_slice(&id.to_le_bytes());
        section.extend_from_slice(&(offset as u32).to_le_bytes());
        offset += v.len();
    }
    for v in &values {
        section.extend_from_slice(v);
    }
    let mut out = Vec::new();
    out.extend_from_slice(&0xFFFEu16.to_le_bytes()); // byte order
    out.extend_from_slice(&0u16.to_le_bytes()); // version
    out.extend_from_slice(&0x0002_0006u32.to_le_bytes()); // made on Windows
    out.extend_from_slice(&[0; 16]); // no class
    out.extend_from_slice(&1u32.to_le_bytes()); // one section
    out.extend_from_slice(format);
    out.extend_from_slice(&48u32.to_le_bytes()); // where it starts
    out.extend_from_slice(&section);
    out
}

/// The `SummaryInformation` stream (title, author) and the `DocumentSummaryInformation` stream
/// (company), for whichever of them are set.
pub(super) fn streams(title: Option<&str>, author: Option<&str>, company: Option<&str>) -> Vec<(&'static str, Vec<u8>)> {
    let mut out = Vec::new();
    if title.is_some() || author.is_some() {
        let mut props = vec![(PID_CODEPAGE, Value::CodePage(1200))];
        if let Some(t) = title {
            props.push((PID_TITLE, Value::Text(t)));
        }
        if let Some(a) = author {
            props.push((PID_AUTHOR, Value::Text(a)));
            props.push((PID_LAST_AUTHOR, Value::Text(a)));
        }
        out.push(("\u{5}SummaryInformation", stream(&SUMMARY_INFORMATION, &props)));
    }
    if let Some(c) = company {
        let props = [(PID_CODEPAGE, Value::CodePage(1200)), (PID_COMPANY, Value::Text(c))];
        out.push(("\u{5}DocumentSummaryInformation", stream(&DOCUMENT_SUMMARY_INFORMATION, &props)));
    }
    out
}
