//! Adding parts to a zip package, the large ones compressed on several
//! threads.
//!
//! Deflate was half of what writing a large workbook cost: a sheet of a
//! million rows is a 377 MB part compressed on one thread. A part past
//! [`PARALLEL_PART`] is cut into pieces compressed side by side, the way
//! `pigz` does it: each piece starts from the last 32 KB of the one before as
//! its dictionary, so matches reach back across the cut and the stream is as
//! small as one compressor's, and every piece but the last ends on a byte
//! boundary without closing the stream, so the pieces put end to end are one
//! deflate stream. The result goes into the package as a ready entry: a
//! one-entry archive built here, merged raw.

use std::io::{Cursor, Seek, Write};
use zip::write::ZipWriter;

/// Below this a part is compressed on the calling thread: starting threads
/// costs more than it saves, and the bytes are those `zip` writes itself.
const PARALLEL_PART: usize = 4 << 20;

/// What each thread compresses at a time.
const PIECE: usize = 1 << 20;

/// How far back a deflate match reaches, and so how much of the piece before
/// each one needs as its dictionary.
const WINDOW: usize = 32 << 10;

/// A piece compressed, and the CRC of what went in.
type Piece = (Vec<u8>, flate2::Crc);

/// Writes a deflated part, compressing it on up to `threads` threads.
pub(super) fn add<W: Write + Seek>(
    zip: &mut ZipWriter<W>,
    name: &str,
    body: &[u8],
    threads: usize,
) -> zip::result::ZipResult<()> {
    if let Some(entry) = parallel(name, body, threads) {
        return zip.merge_archive(zip::ZipArchive::new(Cursor::new(entry))?);
    }
    zip.start_file::<_, ()>(name, super::zip_options(zip::CompressionMethod::Deflated))?;
    zip.write_all(body)?;
    Ok(())
}

/// The part as a one-entry archive, compressed in pieces on several threads;
/// `None` where that does not pay or cannot be done, and the part takes the
/// ordinary way.
fn parallel(name: &str, body: &[u8], threads: usize) -> Option<Vec<u8>> {
    if cfg!(target_arch = "wasm32") || body.len() < PARALLEL_PART {
        return None;
    }
    // Sizes past four gigabytes need the zip64 fields this does not write.
    let size = u32::try_from(body.len()).ok()?;
    if threads < 2 {
        return None;
    }
    let pieces: Vec<&[u8]> = body.chunks(PIECE).collect();
    let next = std::sync::atomic::AtomicUsize::new(0);
    let work = || {
        let mut done = Vec::new();
        loop {
            let i = next.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
            let Some(piece) = pieces.get(i) else {
                return done;
            };
            let before = &body[(i * PIECE).saturating_sub(WINDOW)..i * PIECE];
            done.push((i, compress(before, piece, i + 1 == pieces.len())));
        }
    };
    let mut done: Vec<(usize, Option<Piece>)> = std::thread::scope(|scope| {
        #[expect(
            clippy::needless_collect,
            reason = "every thread must be spawned before the first join"
        )]
        let handles: Vec<_> = (0..threads).map(|_| scope.spawn(work)).collect();
        handles
            .into_iter()
            .flat_map(|h| h.join().unwrap_or_default())
            .collect()
    });
    done.sort_unstable_by_key(|(i, _)| *i);
    if done.len() != pieces.len() {
        return None;
    }
    let mut data = Vec::with_capacity(done.len());
    let mut crc = flate2::Crc::new();
    for (_, piece) in done {
        let (bytes, piece_crc) = piece?;
        data.push(bytes);
        crc.combine(&piece_crc);
    }
    one_entry(name, data, crc.sum(), size)
}

/// One piece as raw deflate, with the bytes before it as its dictionary. All
/// but the last end with a sync flush: on a byte boundary, the stream left
/// open for the next.
fn compress(before: &[u8], piece: &[u8], last: bool) -> Option<Piece> {
    use flate2::{Compress, Compression, FlushCompress, Status};
    let mut deflate = Compress::new(Compression::default(), false);
    if !before.is_empty() {
        deflate.set_dictionary(before).ok()?;
    }
    let flush = if last {
        FlushCompress::Finish
    } else {
        FlushCompress::Sync
    };
    // Sheet XML deflates seven to ten times; room for half the piece, held
    // by every piece of a 377 MB part until all are done, was 190 MB.
    let mut out = Vec::with_capacity(piece.len() / 8 + 64);
    loop {
        let read = usize::try_from(deflate.total_in()).ok()?;
        let status = deflate.compress_vec(&piece[read..], &mut out, flush).ok()?;
        let finished = if last {
            status == Status::StreamEnd
        } else {
            // Everything taken in and room to spare: the flush is out whole.
            usize::try_from(deflate.total_in()).ok()? == piece.len() && out.len() < out.capacity()
        };
        if finished {
            break;
        }
        out.reserve(out.capacity().max(64 << 10));
    }
    out.shrink_to_fit();
    let mut crc = flate2::Crc::new();
    crc.update(piece);
    Some((out, crc))
}

/// A zip archive of one deflated entry, dated 1980-01-01 like every part
/// [`super::zip_options`] writes. The pieces are let go one by one as they
/// are copied in: held beside the archive, they were the compressed part a
/// second time over, and with the vector they were gathered in, a third.
fn one_entry(name: &str, data: Vec<Vec<u8>>, crc: u32, size: u32) -> Option<Vec<u8>> {
    const DOS_DATE: u16 = (1 << 5) | 1;
    let total: usize = data.iter().map(Vec::len).sum();
    let packed = u32::try_from(total).ok()?;
    let name_len = u16::try_from(name.len()).ok()?;
    // Bit 11: the name is UTF-8.
    let flags: u16 = if name.is_ascii() { 0 } else { 1 << 11 };
    let fields = |out: &mut Vec<u8>| {
        for half in [20u16, flags, 8, 0, DOS_DATE] {
            out.extend_from_slice(&half.to_le_bytes());
        }
        for word in [crc, packed, size] {
            out.extend_from_slice(&word.to_le_bytes());
        }
        out.extend_from_slice(&name_len.to_le_bytes());
        out.extend_from_slice(&0u16.to_le_bytes());
    };
    let mut out = Vec::with_capacity(total + 2 * name.len() + 128);
    out.extend_from_slice(&0x0403_4b50u32.to_le_bytes());
    fields(&mut out);
    out.extend_from_slice(name.as_bytes());
    for piece in data {
        out.extend_from_slice(&piece);
    }
    let directory = u32::try_from(out.len()).ok()?;
    out.extend_from_slice(&0x0201_4b50u32.to_le_bytes());
    // Made by: version 2.0.
    out.extend_from_slice(&20u16.to_le_bytes());
    fields(&mut out);
    // Comment length, disk, internal and external attributes, header offset.
    for half in [0u16, 0, 0] {
        out.extend_from_slice(&half.to_le_bytes());
    }
    for word in [0u32, 0] {
        out.extend_from_slice(&word.to_le_bytes());
    }
    out.extend_from_slice(name.as_bytes());
    let directory_size = u32::try_from(out.len()).ok()? - directory;
    out.extend_from_slice(&0x0605_4b50u32.to_le_bytes());
    for half in [0u16, 0, 1, 1] {
        out.extend_from_slice(&half.to_le_bytes());
    }
    for word in [directory_size, directory] {
        out.extend_from_slice(&word.to_le_bytes());
    }
    out.extend_from_slice(&0u16.to_le_bytes());
    Some(out)
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    /// A part large enough to go in pieces reads back as it went in, and
    /// compresses about as well as on one thread.
    #[test]
    fn a_part_in_pieces_reads_back_whole() {
        let body: Vec<u8> = (0..300_000u32)
            .flat_map(|i| format!("<row r=\"{i}\"><c><v>{}</v></c></row>", i % 977).into_bytes())
            .collect();
        assert!(body.len() > super::PARALLEL_PART);
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        super::add(&mut zip, "xl/worksheets/sheet1.xml", &body, 4).unwrap();
        super::add(&mut zip, "small.xml", b"<a/>", 4).unwrap();
        let bytes = zip.finish().unwrap().into_inner();
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes.clone())).unwrap();
        let mut back = Vec::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_end(&mut back)
            .unwrap();
        assert!(back == body, "the part reads back as written");
        let mut small = String::new();
        archive
            .by_name("small.xml")
            .unwrap()
            .read_to_string(&mut small)
            .unwrap();
        assert_eq!(small, "<a/>");

        let mut one = zip::ZipWriter::new(Cursor::new(Vec::new()));
        one.start_file::<_, ()>(
            "xl/worksheets/sheet1.xml",
            super::super::zip_options(zip::CompressionMethod::Deflated),
        )
        .unwrap();
        std::io::Write::write_all(&mut one, &body).unwrap();
        let single = one.finish().unwrap().into_inner().len();
        assert!(
            bytes.len() < single + single / 50,
            "{} against {single}",
            bytes.len()
        );
    }

    /// A limit of one thread keeps a large part on the calling thread, the
    /// way `zip` writes it.
    #[test]
    fn one_thread_compresses_in_one_piece() {
        let body = vec![b'x'; super::PARALLEL_PART + 1];
        assert!(super::parallel("a.xml", &body, 4).is_some());
        assert!(super::parallel("a.xml", &body, 1).is_none());
    }
}
