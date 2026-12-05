//! A compound file writer for a tree of storages and streams, small streams included (they go in the
//! mini stream, as the format requires). [`cfbwrite`](crate::cfbwrite) only writes one big stream; an
//! encrypted `.xlsx` needs the `\x06DataSpaces` storage tree beside it.
//!
//! Sectors are 512 bytes (version 3), with DIFAT sectors when the allocation table outgrows the header,
//! so any size of package is written the way the oldest readers expect.

use crate::error::{Error, Result};

const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FAT_SECTOR: u32 = 0xFFFF_FFFD;
const DIFAT_SECTOR: u32 = 0xFFFF_FFFC;
const FREE: u32 = 0xFFFF_FFFF;
const SECTOR: usize = 512;
const MINI_SECTOR: usize = 64;
/// Streams shorter than this live in the mini stream.
const MINI_CUTOFF: usize = 4096;
/// Allocation-table entries that fit in a sector, and DIFAT entries (the last slot chains on).
const FAT_PER_SECTOR: usize = SECTOR / 4;
const DIFAT_PER_SECTOR: usize = SECTOR / 4 - 1;
const HEADER_FAT_SLOTS: usize = 109;

/// A storage (folder) or a stream (file) to put in the compound file.
pub(crate) enum Node {
    Storage(&'static str, Vec<Node>),
    Stream(&'static str, Vec<u8>),
}

impl Node {
    fn name(&self) -> &'static str {
        match self {
            Node::Storage(name, _) | Node::Stream(name, _) => name,
        }
    }
}

/// One directory entry, once the tree is flattened.
struct Entry {
    name: &'static str,
    kind: u8, // 1 storage, 2 stream, 5 root
    left: u32,
    right: u32,
    child: u32,
    red: bool,
    start: u32,
    size: u64,
}

/// Where a stream's bytes go, in the order the entries were made.
struct Payload {
    entry: usize,
    data: Vec<u8>,
}

/// The order the format sorts sibling names in: shorter first, then by upper-cased UTF-16.
fn name_order(a: &str, b: &str) -> std::cmp::Ordering {
    let key = |s: &str| s.to_uppercase().encode_utf16().collect::<Vec<u16>>();
    let (ka, kb) = (key(a), key(b));
    ka.len().cmp(&kb.len()).then_with(|| ka.cmp(&kb))
}

/// Adds the children of one storage as a balanced search tree and returns the id of its root. The
/// bottom level of an unbalanced tree is coloured red, which keeps the red-black rules true.
fn add_children(nodes: Vec<Node>, entries: &mut Vec<Entry>, payloads: &mut Vec<Payload>) -> u32 {
    if nodes.is_empty() {
        return FREE;
    }
    let mut nodes = nodes;
    nodes.sort_by(|a, b| name_order(a.name(), b.name()));
    // A storage's own children follow it, so they get their ids before the next sibling.
    let count = nodes.len();
    let mut ids = Vec::with_capacity(count);
    for node in nodes {
        let id = entries.len();
        ids.push(id);
        match node {
            Node::Stream(name, data) => {
                entries.push(Entry {
                    name,
                    kind: 2,
                    left: FREE,
                    right: FREE,
                    child: FREE,
                    red: false,
                    start: END_OF_CHAIN,
                    size: data.len() as u64,
                });
                payloads.push(Payload { entry: id, data });
            }
            Node::Storage(name, kids) => {
                entries.push(Entry { name, kind: 1, left: FREE, right: FREE, child: FREE, red: false, start: 0, size: 0 });
                let child = add_children(kids, entries, payloads);
                entries[id].child = child;
            }
        }
    }
    let depth = usize::BITS - count.leading_zeros(); // levels in the tree
    let perfect = count == (1usize << depth) - 1;
    link(&ids, 1, depth, perfect, entries).unwrap_or(FREE)
}

/// Builds the search tree over `ids` (already in order): the middle one is the root of each run.
fn link(ids: &[usize], level: u32, depth: u32, perfect: bool, entries: &mut [Entry]) -> Option<u32> {
    if ids.is_empty() {
        return None;
    }
    let mid = ids.len() / 2;
    let id = ids[mid];
    entries[id].red = !perfect && level == depth && depth > 1;
    entries[id].left = link(&ids[..mid], level + 1, depth, perfect, entries).unwrap_or(FREE);
    entries[id].right = link(&ids[mid + 1..], level + 1, depth, perfect, entries).unwrap_or(FREE);
    Some(id as u32)
}

fn put_name(entry: &mut [u8], name: &str) {
    let units: Vec<u16> = name.encode_utf16().take(31).collect();
    for (i, u) in units.iter().enumerate() {
        entry[i * 2..i * 2 + 2].copy_from_slice(&u.to_le_bytes());
    }
    entry[64..66].copy_from_slice(&(((units.len() + 1) * 2) as u16).to_le_bytes());
}

fn directory_entry(e: &Entry) -> [u8; 128] {
    let mut out = [0u8; 128];
    put_name(&mut out, e.name);
    out[66] = e.kind;
    out[67] = if e.red { 0 } else { 1 };
    out[68..72].copy_from_slice(&e.left.to_le_bytes());
    out[72..76].copy_from_slice(&e.right.to_le_bytes());
    out[76..80].copy_from_slice(&e.child.to_le_bytes());
    out[116..120].copy_from_slice(&e.start.to_le_bytes());
    out[120..128].copy_from_slice(&e.size.to_le_bytes());
    out
}

fn too_big() -> Error {
    Error::Unsupported("the workbook is too big to be written as a compound file".into())
}

/// A compound file with `root` as the contents of its root storage.
pub(crate) fn build(root: Vec<Node>) -> Result<Vec<u8>> {
    let mut entries =
        vec![Entry { name: "Root Entry", kind: 5, left: FREE, right: FREE, child: FREE, red: false, start: END_OF_CHAIN, size: 0 }];
    let mut payloads = Vec::new();
    let child = add_children(root, &mut entries, &mut payloads);
    entries[0].child = child;

    // Which streams go where. Short ones are packed into the mini stream, 64 bytes at a time.
    let mut mini_stream: Vec<u8> = Vec::new();
    let mut mini_fat: Vec<u32> = Vec::new();
    let mut big: Vec<Payload> = Vec::new();
    for p in payloads {
        if p.data.len() >= MINI_CUTOFF {
            big.push(p);
        } else if p.data.is_empty() {
            entries[p.entry].start = END_OF_CHAIN;
        } else {
            let first = mini_fat.len() as u32;
            let sectors = p.data.len().div_ceil(MINI_SECTOR);
            for i in 0..sectors {
                mini_fat.push(if i + 1 == sectors { END_OF_CHAIN } else { first + i as u32 + 1 });
            }
            entries[p.entry].start = first;
            mini_stream.extend_from_slice(&p.data);
            mini_stream.resize(mini_fat.len() * MINI_SECTOR, 0);
        }
    }

    let sectors_for = |bytes: usize| bytes.div_ceil(SECTOR);
    let big_sectors: usize = big.iter().map(|p| sectors_for(p.data.len())).sum();
    let mini_stream_sectors = sectors_for(mini_stream.len());
    let mini_fat_sectors = sectors_for(mini_fat.len() * 4);
    let dir_sectors = sectors_for(entries.len() * 128);
    let content = big_sectors + mini_stream_sectors + mini_fat_sectors + dir_sectors;

    // The allocation table lists every sector, its own and the DIFAT's included.
    let mut fat_sectors = 1usize;
    let difat_sectors = |fat: usize| fat.saturating_sub(HEADER_FAT_SLOTS).div_ceil(DIFAT_PER_SECTOR);
    while fat_sectors * FAT_PER_SECTOR < content + fat_sectors + difat_sectors(fat_sectors) {
        fat_sectors += 1;
    }
    let difat = difat_sectors(fat_sectors);
    let total = content + fat_sectors + difat;
    if total >= FREE as usize / 2 {
        return Err(too_big());
    }

    // Sector numbers, in the order the sectors are laid out.
    let mut next = 0u32;
    let mut take = |n: usize| {
        let first = next;
        next += n as u32;
        first
    };
    let mut fat = vec![FREE; fat_sectors * FAT_PER_SECTOR];
    let chain = |fat: &mut Vec<u32>, first: u32, n: usize| {
        for i in 0..n {
            fat[first as usize + i] = if i + 1 == n { END_OF_CHAIN } else { first + i as u32 + 1 };
        }
    };
    let mut body: Vec<u8> = Vec::with_capacity(total * SECTOR);
    for p in &big {
        let n = sectors_for(p.data.len());
        let first = take(n);
        chain(&mut fat, first, n);
        entries[p.entry].start = first;
        body.extend_from_slice(&p.data);
        body.resize(body.len().div_ceil(SECTOR) * SECTOR, 0);
    }
    let mini_stream_start = if mini_stream_sectors > 0 {
        let first = take(mini_stream_sectors);
        chain(&mut fat, first, mini_stream_sectors);
        body.extend_from_slice(&mini_stream);
        body.resize(body.len().div_ceil(SECTOR) * SECTOR, 0);
        first
    } else {
        END_OF_CHAIN
    };
    entries[0].start = mini_stream_start;
    entries[0].size = mini_stream.len() as u64;
    let mini_fat_start = if mini_fat_sectors > 0 {
        let first = take(mini_fat_sectors);
        chain(&mut fat, first, mini_fat_sectors);
        for id in &mini_fat {
            body.extend_from_slice(&id.to_le_bytes());
        }
        body.resize(body.len().div_ceil(SECTOR) * SECTOR, 0);
        // Slots past the last mini sector are free, not zero.
        let used = mini_fat.len() * 4;
        let end = body.len();
        body[end - (mini_fat_sectors * SECTOR - used)..].fill(0xFF);
        first
    } else {
        END_OF_CHAIN
    };
    let dir_start = take(dir_sectors);
    chain(&mut fat, dir_start, dir_sectors);
    for e in &entries {
        body.extend_from_slice(&directory_entry(e));
    }
    while !body.len().is_multiple_of(SECTOR) {
        // The rest of the last directory sector: unused entries.
        let mut blank = [0u8; 128];
        blank[68..80].fill(0xFF);
        body.extend_from_slice(&blank);
    }
    let first_fat = take(fat_sectors);
    for i in 0..fat_sectors {
        fat[first_fat as usize + i] = FAT_SECTOR;
    }
    let first_difat = take(difat);
    for i in 0..difat {
        fat[first_difat as usize + i] = DIFAT_SECTOR;
    }

    // The header, with the first 109 allocation-table sector numbers.
    let fat_ids: Vec<u32> = (0..fat_sectors as u32).map(|i| first_fat + i).collect();
    let mut head = vec![0u8; SECTOR];
    head[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    head[24..26].copy_from_slice(&0x003Eu16.to_le_bytes());
    head[26..28].copy_from_slice(&3u16.to_le_bytes());
    head[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    head[30..32].copy_from_slice(&9u16.to_le_bytes());
    head[32..34].copy_from_slice(&6u16.to_le_bytes());
    head[44..48].copy_from_slice(&(fat_sectors as u32).to_le_bytes());
    head[48..52].copy_from_slice(&dir_start.to_le_bytes());
    head[56..60].copy_from_slice(&(MINI_CUTOFF as u32).to_le_bytes());
    head[60..64].copy_from_slice(&mini_fat_start.to_le_bytes());
    head[64..68].copy_from_slice(&(mini_fat_sectors as u32).to_le_bytes());
    head[68..72].copy_from_slice(&(if difat > 0 { first_difat } else { END_OF_CHAIN }).to_le_bytes());
    head[72..76].copy_from_slice(&(difat as u32).to_le_bytes());
    for i in 0..HEADER_FAT_SLOTS {
        let id = fat_ids.get(i).copied().unwrap_or(FREE);
        head[76 + i * 4..80 + i * 4].copy_from_slice(&id.to_le_bytes());
    }

    let mut out = head;
    out.reserve(total * SECTOR);
    out.extend_from_slice(&body);
    for id in &fat {
        out.extend_from_slice(&id.to_le_bytes());
    }
    // The DIFAT sectors: the rest of the allocation-table sector numbers, each sector chaining to the next.
    let rest = fat_ids.get(HEADER_FAT_SLOTS..).unwrap_or_default();
    for (i, group) in (0..difat).map(|i| (i, rest.chunks(DIFAT_PER_SECTOR).nth(i).unwrap_or_default())) {
        let mut sector = vec![0xFFu8; SECTOR];
        for (j, id) in group.iter().enumerate() {
            sector[j * 4..j * 4 + 4].copy_from_slice(&id.to_le_bytes());
        }
        let link = if i + 1 == difat { END_OF_CHAIN } else { first_difat + i as u32 + 1 };
        sector[SECTOR - 4..].copy_from_slice(&link.to_le_bytes());
        out.extend_from_slice(&sector);
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xls::cfb::Compound;

    fn pattern(len: usize, seed: usize) -> Vec<u8> {
        (0..len).map(|i| ((i * 7 + seed) % 251) as u8).collect()
    }

    #[test]
    fn root_streams_of_every_size_read_back() {
        for len in [1usize, 63, 64, 65, 4095, 4096, 4097, 70_000] {
            let small = pattern(100, 1);
            let file =
                build(vec![Node::Stream("Small", small.clone()), Node::Stream("Big", pattern(len, 2)), Node::Stream("Empty", vec![])])
                    .unwrap();
            let cf = Compound::open(&file).unwrap();
            assert_eq!(cf.root_stream("Small").unwrap().unwrap(), small, "{len}");
            assert_eq!(cf.root_stream("Big").unwrap().unwrap(), pattern(len, 2), "{len}");
        }
    }

    #[test]
    fn a_package_past_the_header_table_gets_difat_sectors() {
        // 109 allocation-table sectors cover 109 * 128 sectors; go past that.
        let len = 109 * 128 * 512 + 100_000;
        let data = pattern(len, 3);
        let file = build(vec![Node::Stream("Big", data.clone()), Node::Stream("Small", pattern(10, 4))]).unwrap();
        assert_eq!(u32::from_le_bytes(file[72..76].try_into().unwrap()), 1, "one DIFAT sector");
        let cf = Compound::open(&file).unwrap();
        assert_eq!(cf.root_stream("Big").unwrap().unwrap(), data);
        assert_eq!(cf.root_stream("Small").unwrap().unwrap(), pattern(10, 4));
    }

    #[test]
    fn siblings_are_sorted_shortest_first() {
        assert_eq!(name_order("b", "aa"), std::cmp::Ordering::Less);
        assert_eq!(name_order("ab", "AA"), std::cmp::Ordering::Greater);
        assert_eq!(name_order("\u{6}DataSpaces", "EncryptionInfo"), std::cmp::Ordering::Less);
    }
}
