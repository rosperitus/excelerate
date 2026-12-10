//! Writing the OLE compound file an xls lives in.
//!
//! The container is a FAT filesystem, and this writes the smallest one that
//! holds a few named streams: the data sectors, the directory naming the root
//! and the streams, and the allocation table listing all of it.
//!
//! Short streams belong in the mini stream, a second filesystem inside the root
//! entry's own stream; [`compound`] puts them there. [`streams`], which an xls
//! is written with, pads a short stream up to the cutoff instead - the
//! records past its end read as nothing, and the reader stops at the `EOF`
//! record long before.

/// Every compound file starts with these eight bytes.
const SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
/// The only sector size this writer uses.
const SECTOR: usize = 512;
/// Streams shorter than this belong in the mini stream.
const MINI_CUTOFF: usize = 4096;
/// The sector size of the mini stream.
const MINI_SECTOR: usize = 64;
/// End of a sector chain.
const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
/// A sector holding part of the allocation table.
const FAT_SECTOR: u32 = 0xFFFF_FFFD;
/// A sector holding part of the list of allocation table sectors.
const DIFAT_SECTOR: u32 = 0xFFFF_FFFC;
/// How many table sectors the header itself can list.
const HEADER_FAT_SLOTS: usize = 109;
/// How many table sectors one list sector names; its last slot links on.
const DIFAT_SLOTS: usize = SECTOR / 4 - 1;
/// A free sector, and the empty directory pointer.
const FREE: u32 = 0xFFFF_FFFF;

/// Wraps several named streams in a compound file, in the order given: the
/// workbook, then the property sets beside it. Each is padded up to the
/// mini cutoff, as an xls has always been written here.
#[must_use]
pub fn streams(named: &[(&str, &[u8])]) -> Vec<u8> {
    let padded: Vec<(&str, Vec<u8>)> = named
        .iter()
        .map(|(name, data)| {
            let mut data = data.to_vec();
            data.resize(data.len().max(MINI_CUTOFF), 0);
            (*name, data)
        })
        .collect();
    let entries: Vec<(&str, &[u8])> = padded.iter().map(|(n, d)| (*n, d.as_slice())).collect();
    compound(&entries)
}

/// One entry of the directory being built.
struct Node<'a> {
    name: &'a str,
    /// 5 for the root, 1 for a storage, 2 for a stream.
    kind: u8,
    data: &'a [u8],
    children: Vec<u32>,
    /// The first sector, or mini sector, of a stream.
    start: u32,
}

/// A compound file holding `entries`, each a path - storages named before
/// the stream, `/` between - and the bytes of the stream. Streams shorter
/// than 4096 bytes go in the mini stream, as the format asks.
#[must_use]
pub fn compound(entries: &[(&str, &[u8])]) -> Vec<u8> {
    let mut nodes = nodes_of(entries);
    let (mini, mini_fat) = mini_stream(&mut nodes);

    // The regular sectors: long streams, then the mini stream, then the
    // mini table; each a chain of its own.
    let mut data = Vec::new();
    let mut chains: Vec<(usize, usize)> = Vec::new();
    let mut place = |bytes: &[u8], data: &mut Vec<u8>| {
        let start = data.len() / SECTOR;
        data.extend_from_slice(bytes);
        data.resize(data.len().div_ceil(SECTOR) * SECTOR, 0);
        chains.push((start, bytes.len().div_ceil(SECTOR)));
        start
    };
    for node in nodes
        .iter_mut()
        .filter(|n| n.kind == 2 && n.data.len() >= MINI_CUTOFF)
    {
        node.start = u32::try_from(place(node.data, &mut data)).unwrap_or(END_OF_CHAIN);
    }
    let mini_len = mini.len();
    if !mini.is_empty() {
        nodes[0].start = u32::try_from(place(&mini, &mut data)).unwrap_or(END_OF_CHAIN);
    }
    let mini_fat_bytes: Vec<u8> = mini_fat.iter().flat_map(|e| e.to_le_bytes()).collect();
    let mini_fat_at = (!mini_fat.is_empty()).then(|| place(&mini_fat_bytes, &mut data));
    let mini_fat_sectors = mini_fat_bytes.len().div_ceil(SECTOR);

    let data_sectors = data.len() / SECTOR;
    // Four 128-byte entries to a directory sector.
    let directory_sectors = nodes.len().div_ceil(SECTOR / 128);

    // The table has to describe itself, and past 109 sectors of it (about
    // 7 MB of streams) the header cannot list them all and list sectors
    // follow, which the table describes too; the sizes are found by trying.
    let mut fat_sectors = 1;
    let mut difat_sectors = 0;
    loop {
        let total = data_sectors + directory_sectors + fat_sectors + difat_sectors;
        let needed = total.div_ceil(SECTOR / 4);
        let lists = needed
            .saturating_sub(HEADER_FAT_SLOTS)
            .div_ceil(DIFAT_SLOTS);
        if needed <= fat_sectors && lists <= difat_sectors {
            break;
        }
        fat_sectors = fat_sectors.max(needed);
        difat_sectors = difat_sectors.max(lists);
    }
    let directory_sector = data_sectors;
    let first_fat_sector = directory_sector + directory_sectors;
    let first_difat_sector = first_fat_sector + fat_sectors;

    let mut fat = vec![FREE; fat_sectors * (SECTOR / 4)];
    let mut chain = |from: usize, count: usize| {
        for (i, entry) in fat.iter_mut().enumerate().skip(from).take(count) {
            *entry = if i + 1 == from + count {
                END_OF_CHAIN
            } else {
                u32::try_from(i + 1).unwrap_or(END_OF_CHAIN)
            };
        }
    };
    for &(start, count) in &chains {
        chain(start, count);
    }
    chain(directory_sector, directory_sectors);
    for i in 0..fat_sectors {
        fat[first_fat_sector + i] = FAT_SECTOR;
    }
    for i in 0..difat_sectors {
        fat[first_difat_sector + i] = DIFAT_SECTOR;
    }

    let total = 1 + data_sectors + directory_sectors + fat_sectors + difat_sectors;
    let mut out = Vec::with_capacity(total * SECTOR);
    out.extend_from_slice(&header(
        fat_sectors,
        first_fat_sector,
        directory_sector,
        (difat_sectors, first_difat_sector),
        mini_fat_at.map(|at| (at, mini_fat_sectors)),
    ));
    out.extend_from_slice(&data);
    out.extend_from_slice(&directory(&nodes, mini_len, directory_sectors));
    for entry in fat {
        out.extend_from_slice(&entry.to_le_bytes());
    }
    // The table sectors the header had no room for, 127 to a list sector,
    // each list ending with the next one's number.
    let overflow: Vec<usize> = (HEADER_FAT_SLOTS..fat_sectors)
        .map(|i| first_fat_sector + i)
        .collect();
    for i in 0..difat_sectors {
        let start = i * DIFAT_SLOTS;
        let slots = overflow.get(start..).unwrap_or(&[]);
        for slot in 0..DIFAT_SLOTS {
            let value = slots
                .get(slot)
                .map_or(FREE, |&s| u32::try_from(s).unwrap_or(FREE));
            out.extend_from_slice(&value.to_le_bytes());
        }
        let next = if i + 1 < difat_sectors {
            u32::try_from(first_difat_sector + i + 1).unwrap_or(END_OF_CHAIN)
        } else {
            END_OF_CHAIN
        };
        out.extend_from_slice(&next.to_le_bytes());
    }
    out
}

/// The directory tree of `entries`: the root, then each storage and stream
/// in the order its path first names it.
fn nodes_of<'a>(entries: &[(&'a str, &'a [u8])]) -> Vec<Node<'a>> {
    let mut nodes = vec![Node {
        name: "Root Entry",
        kind: 5,
        data: &[],
        children: Vec::new(),
        start: END_OF_CHAIN,
    }];
    for (path, data) in entries {
        let mut parent = 0usize;
        let parts: Vec<&str> = path.split('/').collect();
        for (i, part) in parts.iter().enumerate() {
            let last = i + 1 == parts.len();
            let found = nodes[parent]
                .children
                .iter()
                .map(|&c| c as usize)
                .find(|&c| nodes[c].name == *part);
            parent = match found {
                Some(c) if !last => c,
                _ => {
                    let id = nodes.len();
                    nodes.push(Node {
                        name: part,
                        kind: if last { 2 } else { 1 },
                        data: if last { data } else { &[] },
                        children: Vec::new(),
                        start: END_OF_CHAIN,
                    });
                    nodes[parent]
                        .children
                        .push(u32::try_from(id).unwrap_or(FREE));
                    id
                }
            };
        }
    }

    nodes
}

/// Moves the short streams into the mini stream: their bytes in 64-byte
/// sectors, and the mini table chaining them.
fn mini_stream(nodes: &mut [Node<'_>]) -> (Vec<u8>, Vec<u32>) {
    // The mini stream: short streams in 64-byte sectors, chained in the mini
    // table; the stream itself is the root entry's.
    let mut mini = Vec::new();
    let mut mini_fat: Vec<u32> = Vec::new();
    for node in nodes
        .iter_mut()
        .filter(|n| n.kind == 2 && n.data.len() < MINI_CUTOFF)
    {
        if node.data.is_empty() {
            continue;
        }
        let first = mini.len() / MINI_SECTOR;
        let count = node.data.len().div_ceil(MINI_SECTOR);
        node.start = u32::try_from(first).unwrap_or(END_OF_CHAIN);
        mini.extend_from_slice(node.data);
        mini.resize((first + count) * MINI_SECTOR, 0);
        for i in first..first + count {
            mini_fat.push(if i + 1 == first + count {
                END_OF_CHAIN
            } else {
                u32::try_from(i + 1).unwrap_or(END_OF_CHAIN)
            });
        }
    }
    (mini, mini_fat)
}

/// The 512-byte header, including the list of table sectors.
fn header(
    fat_sectors: usize,
    first_fat_sector: usize,
    directory_sector: usize,
    (difat_sectors, first_difat_sector): (usize, usize),
    mini_fat: Option<(usize, usize)>,
) -> [u8; SECTOR] {
    let mut head = [0u8; SECTOR];
    head[..8].copy_from_slice(&SIGNATURE);
    // Minor and major version, and the little-endian byte order mark.
    head[0x18..0x1A].copy_from_slice(&0x003Eu16.to_le_bytes());
    head[0x1A..0x1C].copy_from_slice(&0x0003u16.to_le_bytes());
    head[0x1C..0x1E].copy_from_slice(&0xFFFEu16.to_le_bytes());
    // Sector size 2^9, mini sector size 2^6.
    head[0x1E..0x20].copy_from_slice(&9u16.to_le_bytes());
    head[0x20..0x22].copy_from_slice(&6u16.to_le_bytes());
    let fat_count = u32::try_from(fat_sectors).unwrap_or(1);
    head[0x2C..0x30].copy_from_slice(&fat_count.to_le_bytes());
    let directory = u32::try_from(directory_sector).unwrap_or(0);
    head[0x30..0x34].copy_from_slice(&directory.to_le_bytes());
    head[0x38..0x3C].copy_from_slice(&u32::try_from(MINI_CUTOFF).unwrap_or(4096).to_le_bytes());
    // The mini table, if any; the list sectors, if the table outgrew the
    // header.
    let (mini_start, mini_count) = mini_fat.map_or((END_OF_CHAIN, 0), |(at, n)| {
        (
            u32::try_from(at).unwrap_or(END_OF_CHAIN),
            u32::try_from(n).unwrap_or(0),
        )
    });
    head[0x3C..0x40].copy_from_slice(&mini_start.to_le_bytes());
    head[0x40..0x44].copy_from_slice(&mini_count.to_le_bytes());
    let first_difat = if difat_sectors == 0 {
        END_OF_CHAIN
    } else {
        u32::try_from(first_difat_sector).unwrap_or(END_OF_CHAIN)
    };
    head[0x44..0x48].copy_from_slice(&first_difat.to_le_bytes());
    let difat_count = u32::try_from(difat_sectors).unwrap_or(0);
    head[0x48..0x4C].copy_from_slice(&difat_count.to_le_bytes());
    for i in 0..HEADER_FAT_SLOTS {
        let at = 0x4C + i * 4;
        let value = if i < fat_sectors {
            u32::try_from(first_fat_sector + i).unwrap_or(FREE)
        } else {
            FREE
        };
        head[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    head
}

/// The directory, an entry per node in order.
///
/// The children of each storage are kept as a red-black tree ordered the
/// way the format compares names: shorter first, then by upper case. Readers
/// walk that tree to find a stream by name, so a plain chain of siblings is
/// not enough once there is more than one.
fn directory(nodes: &[Node<'_>], mini_len: usize, sectors: usize) -> Vec<u8> {
    let mut out = vec![0u8; sectors * SECTOR];
    let mut links = vec![(FREE, FREE, true); nodes.len()];
    let mut roots = vec![FREE; nodes.len()];
    for (id, node) in nodes.iter().enumerate() {
        let mut order = node.children.clone();
        order.sort_by_key(|&c| {
            let upper: Vec<u16> = nodes[c as usize]
                .name
                .to_uppercase()
                .encode_utf16()
                .collect();
            (upper.len(), upper)
        });
        let depth = usize::BITS - order.len().leading_zeros();
        let perfect = (order.len() + 1).is_power_of_two();
        roots[id] = tree(&order, 1, depth, perfect, &mut links);
    }
    for (id, node) in nodes.iter().enumerate() {
        let size = match node.kind {
            5 => mini_len,
            2 => node.data.len(),
            _ => 0,
        };
        let start = if node.kind == 1 { 0 } else { node.start };
        write_entry(
            &mut out[id * 128..id * 128 + 128],
            node.name,
            node.kind,
            start,
            size,
            roots[id],
            links[id],
        );
    }
    out
}

/// Builds a balanced tree over `order` (ids sorted by name) and returns the
/// id of its root. Every node is black except those on the last level of a
/// tree that is not full: that keeps every path from the root through the
/// same number of black nodes, which is the rule.
fn tree(
    order: &[u32],
    level: u32,
    depth: u32,
    perfect: bool,
    links: &mut [(u32, u32, bool)],
) -> u32 {
    if order.is_empty() {
        return FREE;
    }
    let middle = order.len() / 2;
    let left = tree(&order[..middle], level + 1, depth, perfect, links);
    let right = tree(&order[middle + 1..], level + 1, depth, perfect, links);
    let black = perfect || level < depth;
    links[order[middle] as usize] = (left, right, black);
    order[middle]
}

/// One 128-byte directory entry; `siblings` is left, right and whether the
/// entry is black.
fn write_entry(
    entry: &mut [u8],
    name: &str,
    kind: u8,
    start: u32,
    size: usize,
    child: u32,
    (left, right, black): (u32, u32, bool),
) {
    let units: Vec<u16> = name.encode_utf16().take(31).collect();
    for (i, unit) in units.iter().enumerate() {
        entry[i * 2..i * 2 + 2].copy_from_slice(&unit.to_le_bytes());
    }
    // The length counts the terminating zero.
    let length = u16::try_from(units.len() * 2 + 2).unwrap_or(0);
    entry[0x40..0x42].copy_from_slice(&length.to_le_bytes());
    entry[0x42] = kind;
    entry[0x43] = u8::from(black);
    entry[0x44..0x48].copy_from_slice(&left.to_le_bytes());
    entry[0x48..0x4C].copy_from_slice(&right.to_le_bytes());
    entry[0x4C..0x50].copy_from_slice(&child.to_le_bytes());
    entry[0x74..0x78].copy_from_slice(&start.to_le_bytes());
    entry[0x78..0x80].copy_from_slice(&(size as u64).to_le_bytes());
}

#[cfg(test)]
mod tests {
    use super::{compound, streams};
    use crate::reader::ole::Ole;

    /// A stream too big for the header to list every table sector: past about
    /// 7 MB the list continues in sectors of its own, and without them the
    /// tail of the stream is unreachable.
    #[test]
    fn a_stream_past_the_header_list_reads_back_whole() {
        let stream: Vec<u8> = (0..20_000_000u32).map(|i| (i % 251) as u8).collect();
        let file = streams(&[("Workbook", &stream)]);
        let ole = Ole::new(&file).expect("the container opens");
        assert_eq!(ole.stream("Workbook").as_deref(), Some(stream.as_slice()));
    }

    /// The workbook and the two property sets, as Excel lays them out: each
    /// found again by name through the directory tree.
    #[test]
    fn several_streams_read_back_by_name() {
        let workbook = b"book".repeat(3000);
        let summary = b"summary".to_vec();
        let document = b"document".repeat(700);
        let file = streams(&[
            ("Workbook", &workbook),
            ("\u{5}SummaryInformation", &summary),
            ("\u{5}DocumentSummaryInformation", &document),
        ]);
        let ole = Ole::new(&file).expect("the container opens");
        for (name, data) in [
            ("Workbook", &workbook),
            ("\u{5}SummaryInformation", &summary),
            ("\u{5}DocumentSummaryInformation", &document),
        ] {
            let back = ole.stream(name).expect("the stream is there");
            assert_eq!(&back[..data.len()], data.as_slice(), "{name:?}");
        }
    }

    #[test]
    fn a_small_stream_reads_back_whole() {
        let stream = b"records".repeat(1000);
        let file = streams(&[("Workbook", &stream)]);
        let ole = Ole::new(&file).expect("the container opens");
        let back = ole.stream("Workbook").expect("the stream is there");
        assert_eq!(&back[..stream.len()], stream.as_slice());
    }

    /// Storages and short streams, as an encrypted workbook needs them: the
    /// short ones in the mini stream, each found by name at its own size.
    #[test]
    fn storages_and_short_streams_read_back_at_their_size() {
        let long = b"package".repeat(2000);
        let entries: [(&str, &[u8]); 4] = [
            ("EncryptionInfo", b"short info"),
            ("EncryptedPackage", &long),
            ("\u{6}DataSpaces/Version", b"version"),
            (
                "\u{6}DataSpaces/TransformInfo/StrongEncryptionTransform/\u{6}Primary",
                b"primary",
            ),
        ];
        let file = compound(&entries);
        let ole = Ole::new(&file).expect("the container opens");
        assert_eq!(
            ole.stream("EncryptionInfo").as_deref(),
            Some(&b"short info"[..])
        );
        assert_eq!(
            ole.stream("EncryptedPackage").as_deref(),
            Some(long.as_slice())
        );
        assert_eq!(ole.stream("Version").as_deref(), Some(&b"version"[..]));
        assert_eq!(ole.stream("\u{6}Primary").as_deref(), Some(&b"primary"[..]));
    }
}
