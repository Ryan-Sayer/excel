//! The smallest possible compound file: one stream in the root storage. [`decrypt`](crate::decrypt) uses
//! it to hand back a plain `.xls`.

use crate::error::{Error, Result};

const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FAT_SECTOR: u32 = 0xFFFF_FFFD;
const FREE: u32 = 0xFFFF_FFFF;
/// Streams this size or bigger live in ordinary sectors; smaller ones would need a mini stream.
const MINI_CUTOFF: usize = 4096;

fn put_name(entry: &mut [u8], name: &str) {
    let units: Vec<u16> = name.encode_utf16().take(31).collect();
    for (i, u) in units.iter().enumerate() {
        entry[i * 2..i * 2 + 2].copy_from_slice(&u.to_le_bytes());
    }
    entry[64..66].copy_from_slice(&(((units.len() + 1) * 2) as u16).to_le_bytes());
}

fn entry(name: &str, kind: u8, child: u32, start: u32, size: u64) -> [u8; 128] {
    let mut e = [0u8; 128];
    put_name(&mut e, name);
    e[66] = kind;
    e[67] = 1; // black
    e[68..72].copy_from_slice(&FREE.to_le_bytes());
    e[72..76].copy_from_slice(&FREE.to_le_bytes());
    e[76..80].copy_from_slice(&child.to_le_bytes());
    e[116..120].copy_from_slice(&start.to_le_bytes());
    e[120..128].copy_from_slice(&size.to_le_bytes());
    e
}

/// A compound file holding `data` as the stream `name`. Short streams are padded with zeros to 4,096
/// bytes, which the readers of a BIFF stream ignore.
pub(crate) fn single_stream(name: &str, data: &[u8]) -> Result<Vec<u8>> {
    let padded = data.len().max(MINI_CUTOFF);
    // 512-byte sectors, or 4,096-byte ones when the allocation table would not fit in the header.
    let sector = if padded <= 109 * 128 * 512 / 2 { 512usize } else { 4096 };
    let data_sectors = padded.div_ceil(sector);
    let per_fat = sector / 4;
    let mut fat_sectors = 1;
    while fat_sectors * per_fat < data_sectors + 1 + fat_sectors {
        fat_sectors += 1;
    }
    if fat_sectors > 109 {
        return Err(Error::Unsupported("the workbook is too big to be written back as a compound file".into()));
    }
    let dir_sector = data_sectors as u32;
    let first_fat = data_sectors as u32 + 1;

    let mut out = vec![0u8; sector]; // the header, one sector long
    out[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    out[24..26].copy_from_slice(&0x003Eu16.to_le_bytes());
    out[26..28].copy_from_slice(&(if sector == 512 { 3u16 } else { 4u16 }).to_le_bytes());
    out[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    out[30..32].copy_from_slice(&(if sector == 512 { 9u16 } else { 12u16 }).to_le_bytes());
    out[32..34].copy_from_slice(&6u16.to_le_bytes());
    out[40..44].copy_from_slice(&(if sector == 512 { 0u32 } else { 1u32 }).to_le_bytes());
    out[44..48].copy_from_slice(&(fat_sectors as u32).to_le_bytes());
    out[48..52].copy_from_slice(&dir_sector.to_le_bytes());
    out[56..60].copy_from_slice(&(MINI_CUTOFF as u32).to_le_bytes());
    out[60..64].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    out[68..72].copy_from_slice(&END_OF_CHAIN.to_le_bytes());
    for i in 0..109 {
        let id = if i < fat_sectors { first_fat + i as u32 } else { FREE };
        out[76 + i * 4..80 + i * 4].copy_from_slice(&id.to_le_bytes());
    }

    out.extend_from_slice(data);
    out.resize(sector + data_sectors * sector, 0);

    let mut directory = vec![0u8; sector];
    directory[..128].copy_from_slice(&entry("Root Entry", 5, 1, END_OF_CHAIN, 0));
    directory[128..256].copy_from_slice(&entry(name, 2, FREE, 0, padded as u64));
    for slot in 2..sector / 128 {
        directory[slot * 128 + 68..slot * 128 + 80].fill(0xFF);
    }
    out.extend_from_slice(&directory);

    let mut fat = vec![FREE; fat_sectors * per_fat];
    for (i, slot) in fat.iter_mut().take(data_sectors).enumerate() {
        *slot = if i + 1 == data_sectors { END_OF_CHAIN } else { i as u32 + 1 };
    }
    fat[data_sectors] = END_OF_CHAIN;
    for slot in &mut fat[data_sectors + 1..data_sectors + 1 + fat_sectors] {
        *slot = FAT_SECTOR;
    }
    for id in fat {
        out.extend_from_slice(&id.to_le_bytes());
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xls::cfb::Compound;

    #[test]
    fn the_reader_gets_the_stream_back() {
        for len in [0usize, 10, 4095, 4096, 5000, 300_000] {
            let data: Vec<u8> = (0..len).map(|i| (i % 251) as u8).collect();
            let file = single_stream("Workbook", &data).unwrap();
            let back = Compound::open(&file).unwrap().root_stream("Workbook").unwrap().unwrap();
            assert_eq!(&back[..len], &data[..], "length {len}");
            assert!(back[len..].iter().all(|b| *b == 0));
        }
    }
}
