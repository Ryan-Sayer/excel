//! The smallest possible compound files: a few streams in the root storage. [`decrypt`](crate::decrypt)
//! uses it to hand back a plain `.xls`, and the `.xls` writer makes its files with it.

use crate::error::{Error, Result};

const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FAT_SECTOR: u32 = 0xFFFF_FFFD;
const DIFAT_SECTOR: u32 = 0xFFFF_FFFC;
const FREE: u32 = 0xFFFF_FFFF;
/// How many allocation-table sectors the header itself lists.
const HEADER_DIFAT: usize = 109;
/// Streams this size or bigger live in ordinary sectors; smaller ones would need a mini stream.
const MINI_CUTOFF: usize = 4096;

fn put_name(entry: &mut [u8], name: &str) {
    let units: Vec<u16> = name.encode_utf16().take(31).collect();
    for (i, u) in units.iter().enumerate() {
        entry[i * 2..i * 2 + 2].copy_from_slice(&u.to_le_bytes());
    }
    entry[64..66].copy_from_slice(&(((units.len() + 1) * 2) as u16).to_le_bytes());
}

struct Node {
    name: String,
    kind: u8,
    red: bool,
    left: u32,
    right: u32,
    child: u32,
    start: u32,
    size: u64,
}

impl Node {
    fn bytes(&self) -> [u8; 128] {
        let mut e = [0u8; 128];
        put_name(&mut e, &self.name);
        e[66] = self.kind;
        e[67] = u8::from(!self.red);
        e[68..72].copy_from_slice(&self.left.to_le_bytes());
        e[72..76].copy_from_slice(&self.right.to_le_bytes());
        e[76..80].copy_from_slice(&self.child.to_le_bytes());
        e[116..120].copy_from_slice(&self.start.to_le_bytes());
        e[120..128].copy_from_slice(&self.size.to_le_bytes());
        e
    }
}

/// A compound file holding `data` as the stream `name`. Short streams are padded with zeros to 4,096
/// bytes, which the readers of a BIFF stream ignore.
#[cfg(any(feature = "encryption", test))]
pub(crate) fn single_stream(name: &str, data: &[u8]) -> Result<Vec<u8>> {
    streams(&[(name, data)])
}

/// A compound file holding up to three streams in the root storage. Short streams are padded with zeros
/// to 4,096 bytes (the size below which a stream would have to live in the mini stream).
pub(crate) fn streams(items: &[(&str, &[u8])]) -> Result<Vec<u8>> {
    assert!((1..=3).contains(&items.len()), "the writer lays out one to three streams");
    // The directory is a tree ordered by name length, then name.
    let mut order: Vec<usize> = (0..items.len()).collect();
    order.sort_by_key(|&i| (items[i].0.encode_utf16().count(), items[i].0.to_uppercase()));

    let padded: Vec<usize> = items.iter().map(|(_, d)| d.len().max(MINI_CUTOFF)).collect();
    // Version 3 with 512-byte sectors at every size, as Excel writes them: some readers (calamine
    // among them) cannot read version 4. Past 109 allocation-table sectors (about 7 MB) the rest are
    // listed in DIFAT sectors.
    let sector = 512usize;
    let sectors_of: Vec<usize> = padded.iter().map(|p| p.div_ceil(sector)).collect();
    let data_sectors: usize = sectors_of.iter().sum();
    let entries = 1 + items.len();
    let dir_sectors = (entries * 128).div_ceil(sector);
    let per_fat = sector / 4;
    let per_difat = per_fat - 1; // the last slot points at the next DIFAT sector
    let difat_for = |fat: usize| fat.saturating_sub(HEADER_DIFAT).div_ceil(per_difat);
    let mut fat_sectors = 1usize;
    while fat_sectors * per_fat < data_sectors + dir_sectors + fat_sectors + difat_for(fat_sectors) {
        fat_sectors += 1;
    }
    let difat_sectors = difat_for(fat_sectors);
    let all_sectors = data_sectors + dir_sectors + fat_sectors + difat_sectors;
    if all_sectors >= FAT_SECTOR as usize - 16 {
        return Err(Error::Unsupported("the workbook is too big to be written back as a compound file".into()));
    }
    let dir_first = data_sectors as u32;
    let first_fat = (data_sectors + dir_sectors) as u32;
    let first_difat = first_fat + fat_sectors as u32;

    let mut out = vec![0u8; sector]; // the header, one sector long
    out[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    out[24..26].copy_from_slice(&0x003Eu16.to_le_bytes());
    out[26..28].copy_from_slice(&3u16.to_le_bytes());
    out[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    out[30..32].copy_from_slice(&9u16.to_le_bytes());
    out[32..34].copy_from_slice(&6u16.to_le_bytes());
    out[44..48].copy_from_slice(&(fat_sectors as u32).to_le_bytes());
    out[48..52].copy_from_slice(&dir_first.to_le_bytes());
    out[56..60].copy_from_slice(&(MINI_CUTOFF as u32).to_le_bytes());
    out[60..64].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    let difat_start = if difat_sectors == 0 { END_OF_CHAIN } else { first_difat };
    out[68..72].copy_from_slice(&difat_start.to_le_bytes());
    out[72..76].copy_from_slice(&(difat_sectors as u32).to_le_bytes());
    for i in 0..HEADER_DIFAT {
        let id = if i < fat_sectors { first_fat + i as u32 } else { FREE };
        out[76 + i * 4..80 + i * 4].copy_from_slice(&id.to_le_bytes());
    }

    // The streams, in the order given, each starting on a sector.
    let mut starts: Vec<u32> = Vec::with_capacity(items.len());
    let mut next = 0u32;
    for (i, (_, data)) in items.iter().enumerate() {
        starts.push(next);
        out.extend_from_slice(data);
        out.resize(sector + (next as usize + sectors_of[i]) * sector, 0);
        next += sectors_of[i] as u32;
    }

    // Directory entries: the root, then the streams as a balanced tree.
    let mut nodes: Vec<Node> = Vec::with_capacity(entries);
    nodes.push(Node { name: "Root Entry".into(), kind: 5, red: false, left: FREE, right: FREE, child: FREE, start: END_OF_CHAIN, size: 0 });
    for (i, (name, data)) in items.iter().enumerate() {
        let _ = data;
        nodes.push(Node {
            name: (*name).into(),
            kind: 2,
            red: false,
            left: FREE,
            right: FREE,
            child: FREE,
            start: starts[i],
            size: padded[i] as u64,
        });
    }
    // `order[k]` is the k-th stream by name, whose entry is `order[k] + 1`.
    let entry = |k: usize| order[k] as u32 + 1;
    match items.len() {
        1 => nodes[0].child = entry(0),
        2 => {
            nodes[0].child = entry(0);
            nodes[entry(0) as usize].right = entry(1);
            nodes[entry(1) as usize].red = true;
        }
        _ => {
            nodes[0].child = entry(1);
            nodes[entry(1) as usize].left = entry(0);
            nodes[entry(1) as usize].right = entry(2);
        }
    }
    let mut directory = vec![0u8; dir_sectors * sector];
    for (i, n) in nodes.iter().enumerate() {
        directory[i * 128..i * 128 + 128].copy_from_slice(&n.bytes());
    }
    for slot in entries..dir_sectors * sector / 128 {
        directory[slot * 128 + 68..slot * 128 + 80].fill(0xFF);
    }
    out.extend_from_slice(&directory);

    let mut fat = vec![FREE; fat_sectors * per_fat];
    for (i, &count) in sectors_of.iter().enumerate() {
        for k in 0..count {
            fat[starts[i] as usize + k] = if k + 1 == count { END_OF_CHAIN } else { starts[i] + k as u32 + 1 };
        }
    }
    for k in 0..dir_sectors {
        fat[data_sectors + k] = if k + 1 == dir_sectors { END_OF_CHAIN } else { (data_sectors + k) as u32 + 1 };
    }
    for slot in &mut fat[data_sectors + dir_sectors..data_sectors + dir_sectors + fat_sectors] {
        *slot = FAT_SECTOR;
    }
    for slot in &mut fat[data_sectors + dir_sectors + fat_sectors..all_sectors] {
        *slot = DIFAT_SECTOR;
    }
    for id in fat {
        out.extend_from_slice(&id.to_le_bytes());
    }

    // The DIFAT sectors: the allocation-table sectors the header had no room for, 127 to a sector,
    // each sector ending with the next one's number.
    for d in 0..difat_sectors {
        for k in 0..per_difat {
            let i = HEADER_DIFAT + d * per_difat + k;
            let id = if i < fat_sectors { first_fat + i as u32 } else { FREE };
            out.extend_from_slice(&id.to_le_bytes());
        }
        let next = if d + 1 == difat_sectors { END_OF_CHAIN } else { first_difat + d as u32 + 1 };
        out.extend_from_slice(&next.to_le_bytes());
    }
    debug_assert_eq!(out.len(), sector * (1 + all_sectors));
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xls::cfb::Compound;

    #[test]
    fn the_reader_gets_the_stream_back() {
        // 4 MB used to switch to version 4; 8 MB and 20 MB need one and several DIFAT sectors.
        for len in [0usize, 10, 4095, 4096, 5000, 300_000, 4_000_000, 7_200_000, 8_000_000, 20_000_000] {
            let data: Vec<u8> = (0..len).map(|i| (i % 251) as u8).collect();
            let file = single_stream("Workbook", &data).unwrap();
            let back = Compound::open(&file).unwrap().root_stream("Workbook").unwrap().unwrap();
            assert_eq!(&back[..len], &data[..], "length {len}");
            assert!(back[len..].iter().all(|b| *b == 0));
            assert_eq!(u16::from_le_bytes([file[26], file[27]]), 3, "always version 3");
        }
    }

    #[test]
    fn several_streams_are_all_found() {
        let a: Vec<u8> = (0..9000).map(|i| (i % 13) as u8).collect();
        let b = [7u8; 100];
        let c: Vec<u8> = (0..5000).map(|i| (i % 29) as u8).collect();
        for count in 1..=3 {
            let all = [("Workbook", &a[..]), ("\u{5}SummaryInformation", &b[..]), ("\u{5}DocumentSummaryInformation", &c[..])];
            let file = streams(&all[..count]).unwrap();
            let cf = Compound::open(&file).unwrap();
            for (name, data) in &all[..count] {
                let back = cf.root_stream(name).unwrap().unwrap();
                assert_eq!(&back[..data.len()], *data, "{name}");
            }
        }
    }
}
