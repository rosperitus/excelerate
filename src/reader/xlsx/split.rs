//! Reading one large sheet part, or a large shared string table, on several
//! threads.
//!
//! The rows of `<sheetData>` are most of a big sheet, and each `<row>` can be
//! parsed knowing nothing of the ones before it but the masters of shared
//! formulas. So the part is inflated on the calling thread, cut where a
//! `<row` begins into pieces of a couple of megabytes, and the pieces are
//! parsed side by side, each into a sheet of its own. Everything before the
//! rows, and the rows past the last piece together with whatever follows
//! them, go through the ordinary reader, which sees them as one stream.
//! The shared string table is cut the same way where an `<si` begins; its
//! entries need nothing from each other, so the pieces' strings are simply
//! put one after the other.
//!
//! A cut is found by looking for the bytes `<row`, which may also sit inside
//! a comment or a CDATA section. A piece cut there does not parse (the
//! comment it opens never closes) or meets markup a piece never has; the
//! pieces from the first such one on are then handed to the ordinary reader
//! with the rest, so a strange part is read slower, never wrong.

use super::{Orphan, Recorder, SheetReader, StringsReader, cell_value, parse_part, parse_strings};
use crate::coordinate::{CellRef, shift_references};
use crate::error::Result;
use crate::model::{Cell, Worksheet};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::{BTreeMap, HashMap, VecDeque};
use std::io::{BufReader, Read};
use std::sync::{Arc, Mutex, mpsc};

/// The size of sheet part from which its rows are read on several threads.
/// Below it a part is read in a few milliseconds, less than the threads cost.
const PARALLEL_PART: u64 = if cfg!(test) { 1 << 10 } else { 8 << 20 };

/// The size of a piece, and of a read from the part. Twice this made no
/// difference to the speed and kept 50 MB more in memory.
const PIECE: usize = if cfg!(test) { 1 << 9 } else { 1 << 20 };

/// How far before `<sheetData>` is looked for: past it the part is read
/// whole by the ordinary reader.
const PREFIX_LIMIT: u64 = 16 << 20;

const MAX_THREADS: usize = 16;

/// A piece's masters of shared formulas, by `si`: the last of each.
type Masters = HashMap<String, (CellRef, String)>;

/// The threads a read may use at most: the cores, up to sixteen.
pub(super) fn cores() -> usize {
    std::thread::available_parallelism()
        .map_or(1, std::num::NonZero::get)
        .min(MAX_THREADS)
}

/// How many threads to read a part of `size` bytes on, if more than one, of
/// the `budget` it may use.
pub(super) fn threads_for(size: u64, budget: usize) -> Option<usize> {
    if cfg!(target_arch = "wasm32") || size < PARALLEL_PART {
        return None;
    }
    (budget > 1).then_some(budget)
}

/// What one piece of rows read into.
struct Rows {
    sheet: Worksheet,
    masters: Masters,
    orphans: Vec<Orphan>,
}

/// Reads the sheet part `part` into `state`, its rows on `threads` threads.
pub(super) fn read<P: Read>(
    part: P,
    state: &mut SheetReader<'_>,
    threads: usize,
    path: &str,
) -> Result<()> {
    let (shared, meta, links) = (state.shared, state.meta, state.links);
    let (pieces, rest) = cut_and_read(part, "sheetData", "row", threads, path, |bytes| {
        read_piece(bytes, path, shared, meta, links)
    })?;
    parse_part(rest, state, path)?;
    join(pieces, state);
    Ok(())
}

/// Reads the shared string pool `part` on `threads` threads.
pub(super) fn read_strings<P: Read>(
    part: P,
    threads: usize,
    path: &str,
) -> Result<Vec<crate::model::CellValue>> {
    let (pieces, rest) = cut_and_read(part, "sst", "si", threads, path, read_strings_piece)?;
    let mut state = StringsReader {
        out: pieces.into_iter().flatten().collect(),
        ..StringsReader::default()
    };
    parse_strings(rest, &mut state, path)?;
    Ok(state.out)
}

/// The bytes the ordinary reader reads after the pieces: the part up to its
/// first cut, then whatever followed the last piece that read whole.
type Rest<P> = std::io::Chain<
    std::io::Chain<
        std::io::Chain<std::io::Cursor<Vec<u8>>, std::io::Cursor<Vec<u8>>>,
        std::io::Cursor<Vec<u8>>,
    >,
    P,
>;

/// Cuts the children `child` of the element `container` of `part` into
/// pieces and parses them with `parse` on `threads` threads. The pieces that
/// read whole, in order, and the rest of the part for the ordinary reader.
fn cut_and_read<P: Read, T: Send>(
    part: P,
    container: &str,
    child: &str,
    threads: usize,
    path: &str,
    parse: impl Fn(&[u8]) -> Option<T> + Sync,
) -> Result<(Vec<T>, Rest<P>)> {
    let (found, mut pending, mut inner) = find_children(part, container, child);
    let (prefix, pieces, held) = match found {
        Some((prefix, open)) => {
            let (pieces, held, failure) =
                read_pieces(&mut inner, &mut pending, &open, threads, &parse);
            if let Some(e) = failure {
                return Err(crate::error::Error::Xlsx(format!("{path}: {e}")));
            }
            (
                prefix,
                pieces,
                held.iter().flat_map(|b| b.iter().copied()).collect(),
            )
        }
        // Nothing to cut, or the container not found soon enough.
        None => (Vec::new(), Vec::new(), Vec::new()),
    };
    let rest = std::io::Cursor::new(prefix)
        .chain(std::io::Cursor::new(held))
        .chain(std::io::Cursor::new(pending))
        .chain(inner);
    Ok((pieces, rest))
}

/// Parses the part up to the start of `container`: the bytes up to there
/// with the opening of a `child` as this part spells it, if it was found;
/// the bytes read past it (or all those read, if not); the unread remainder.
#[expect(
    clippy::type_complexity,
    reason = "a private tuple taken apart at once"
)]
fn find_children<P: Read>(
    part: P,
    container: &str,
    child: &str,
) -> (Option<(Vec<u8>, Vec<u8>)>, Vec<u8>, P) {
    let mut reader = Reader::from_reader(BufReader::with_capacity(1 << 16, Recorder::new(part)));
    let mut buf = Vec::new();
    let found = loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if e.local_name().as_ref() == container => {
                let mut open = b"<".to_vec();
                if let Some(prefix) = e.name().prefix() {
                    open.extend_from_slice(prefix.as_ref().as_bytes());
                    open.push(b':');
                }
                open.extend_from_slice(child.as_bytes());
                break Some((reader.buffer_position(), open));
            }
            Ok(Event::Eof) | Err(_) => break None,
            Ok(Event::Empty(e)) if e.local_name().as_ref() == container => break None,
            Ok(_) if reader.buffer_position() > PREFIX_LIMIT => break None,
            Ok(_) => {}
        }
    };
    let Recorder { inner, kept, .. } = reader.into_inner().into_inner();
    match found {
        Some((at, open)) => {
            let at = usize::try_from(at).unwrap_or(usize::MAX).min(kept.len());
            let mut prefix = kept;
            let pending = prefix.split_off(at);
            (Some((prefix, open)), pending, inner)
        }
        None => (None, kept, inner),
    }
}

/// Cuts pieces off the part and reads them on `threads` threads. The pieces
/// read whole, in order, and the bytes of those after them that did not:
/// with `pending` and the unread part, the ordinary reader's share. Last, the
/// error reading the part met, if any.
fn read_pieces<R: Read, T: Send>(
    inner: &mut R,
    pending: &mut Vec<u8>,
    open: &[u8],
    threads: usize,
    parse: &(impl Fn(&[u8]) -> Option<T> + Sync),
) -> (Vec<T>, VecDeque<Arc<Vec<u8>>>, Option<std::io::Error>) {
    // The pieces read whole so far, and the bytes of each piece cut after
    // them: kept until the piece is known to have read whole, since if it
    // did not, it goes to the ordinary reader.
    let mut done: Vec<T> = Vec::new();
    let mut held: VecDeque<Arc<Vec<u8>>> = VecDeque::new();
    let mut failure = None;
    let (jobs, queue) = mpsc::sync_channel::<(usize, Arc<Vec<u8>>)>(threads);
    let queue = Mutex::new(queue);
    let (report, results) = mpsc::channel::<(usize, Option<T>)>();
    std::thread::scope(|scope| {
        for _ in 0..threads {
            let (queue, report) = (&queue, report.clone());
            scope.spawn(move || {
                while let Some((index, bytes)) = queue.lock().ok().and_then(|q| q.recv().ok()) {
                    let rows = parse(&bytes);
                    if report.send((index, rows)).is_err() {
                        break;
                    }
                }
            });
        }
        drop(report);
        let mut arrived: HashMap<usize, Option<T>> = HashMap::new();
        let (mut cut, mut failed) = (0usize, false);
        // Settles the pieces that arrived in order; false once one did not
        // read whole.
        let settle = |arrived: &mut HashMap<usize, Option<T>>,
                      done: &mut Vec<T>,
                      held: &mut VecDeque<Arc<Vec<u8>>>| {
            while let Some(rows) = arrived.remove(&done.len()) {
                let Some(rows) = rows else {
                    return false;
                };
                done.push(rows);
                held.pop_front();
            }
            true
        };
        while !failed {
            while let Ok((index, rows)) = results.try_recv() {
                arrived.insert(index, rows);
            }
            failed = !settle(&mut arrived, &mut done, &mut held);
            if failed {
                break;
            }
            // A piece a thread in flight, and two to spare: what the pieces
            // hold stays under twenty megabytes however large the part.
            if cut - done.len() >= threads + 2 {
                if let Ok((index, rows)) = results.recv() {
                    arrived.insert(index, rows);
                }
                continue;
            }
            let piece = match next_piece(inner, pending, open) {
                Ok(Some(piece)) => piece,
                Ok(None) => break,
                Err(e) => {
                    failure = Some(e);
                    break;
                }
            };
            let piece = Arc::new(piece);
            held.push_back(Arc::clone(&piece));
            if jobs.send((cut, piece)).is_err() {
                break;
            }
            cut += 1;
        }
        drop(jobs);
        for (index, rows) in results {
            arrived.insert(index, rows);
        }
        if !failed {
            settle(&mut arrived, &mut done, &mut held);
        }
    });
    (done, held, failure)
}

/// The next piece cut off `pending`, reading the part as needed: everything
/// before the last `open` (`<row`, say) once a piece's worth is there.
/// `None` at the end of the part, or if no child begins in eight pieces'
/// worth of it.
fn next_piece<R: Read>(
    inner: &mut R,
    pending: &mut Vec<u8>,
    open: &[u8],
) -> std::io::Result<Option<Vec<u8>>> {
    loop {
        if pending.len() >= PIECE {
            if let Some(at) = last_start(pending, open) {
                let rest = pending.split_off(at);
                return Ok(Some(std::mem::replace(pending, rest)));
            }
            if pending.len() > 8 * PIECE {
                return Ok(None);
            }
        }
        let before = pending.len();
        inner.by_ref().take(PIECE as u64).read_to_end(pending)?;
        if pending.len() == before {
            return Ok(None);
        }
    }
}

/// Where the last element of `bytes` opened by `open` begins, if not at the
/// start.
fn last_start(bytes: &[u8], open: &[u8]) -> Option<usize> {
    let mut end = bytes.len();
    while let Some(at) = bytes[..end].iter().rposition(|&b| b == b'<') {
        let rest = &bytes[at..];
        if at > 0
            && rest.starts_with(open)
            && rest
                .get(open.len())
                .is_some_and(|b| matches!(b, b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/'))
        {
            return Some(at);
        }
        end = at;
    }
    None
}

/// Reads one piece of rows. `None` if it does not parse, or holds markup a
/// run of rows never has.
fn read_piece(
    bytes: &[u8],
    path: &str,
    shared: &[crate::model::CellValue],
    meta: &super::CellMetadata,
    links: &HashMap<String, super::Relationship>,
) -> Option<Rows> {
    let mut state = SheetReader::new(Worksheet::default(), path, shared, meta, links, None);
    let mut reader = Reader::from_reader(bytes);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf).ok()? {
            Event::Start(ref e) => state.start(e, false),
            Event::Empty(ref e) => state.start(e, true),
            Event::Text(ref t) => state.text(&t.borrow().into_inner()),
            Event::GeneralRef(ref r) => state.entity(r),
            Event::End(ref e) => {
                // The rows ended inside this piece: what follows them is the
                // ordinary reader's.
                if e.local_name().as_ref() == "sheetData" {
                    return None;
                }
                state.end(e.local_name().as_ref());
            }
            Event::Eof => break,
            _ => return None,
        }
    }
    Some(Rows {
        sheet: state.sheet,
        masters: state.masters,
        orphans: state.orphans,
    })
}

/// Reads one piece of shared strings. `None` if it does not parse, or holds
/// markup a run of `<si>` never has.
fn read_strings_piece(bytes: &[u8]) -> Option<Vec<crate::model::CellValue>> {
    let mut state = StringsReader::default();
    let mut reader = Reader::from_reader(bytes);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf).ok()? {
            Event::Eof => break,
            event => {
                if !state.event(&event) {
                    return None;
                }
            }
        }
    }
    (!state.in_si).then_some(state.out)
}

/// Puts the pieces' rows into the sheet the ordinary reader built, which
/// holds the rows read after them.
fn join(pieces: Vec<Rows>, state: &mut SheetReader<'_>) {
    if pieces.is_empty() {
        return;
    }
    // Each piece's orphans are finished from the masters of the pieces
    // before it, the last master of a group winning, as in one pass.
    let mut masters = Masters::new();
    let mut sheets = Vec::with_capacity(pieces.len());
    for Rows {
        mut sheet,
        masters: own,
        orphans,
    } in pieces
    {
        adopt(&mut sheet, orphans, &masters, state);
        masters.extend(own);
        sheets.push(sheet);
    }
    let orphans = std::mem::take(&mut state.orphans);
    let mut tail = std::mem::take(&mut state.sheet);
    adopt(&mut tail, orphans, &masters, state);

    let mut rows: Vec<_> = Vec::new();
    let mut arrays = Vec::new();
    for sheet in &mut sheets {
        rows.extend(std::mem::take(&mut sheet.rows));
        arrays.append(&mut sheet.array_formulas);
        tail.dynamic_arrays.append(&mut sheet.dynamic_arrays);
    }
    rows.extend(std::mem::take(&mut tail.rows));
    arrays.append(&mut tail.array_formulas);
    // Collected in the order of the file, the last of a row number wins.
    tail.rows = rows.into_iter().collect::<BTreeMap<_, _>>();
    tail.array_formulas = arrays;
    for sheet in sheets.into_iter().rev() {
        tail.absorb_earlier(sheet);
    }
    state.sheet = tail;
}

/// Finishes the orphans of a piece whose masters were read before it.
fn adopt(sheet: &mut Worksheet, orphans: Vec<Orphan>, masters: &Masters, state: &SheetReader<'_>) {
    for orphan in orphans {
        let Some((master, text)) = masters.get(&orphan.si) else {
            continue;
        };
        let text = shift_references(
            text,
            i64::from(orphan.at.col.index()) - i64::from(master.col.index()),
            i64::from(orphan.at.row.index()) - i64::from(master.row.index()),
        );
        let value = cell_value(
            (orphan.kind, &orphan.raw, &text),
            state.shared,
            state.meta,
            orphan.value_mark,
        );
        *sheet.entry(orphan.at) = Cell {
            value,
            style: orphan.style,
        };
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::fmt::Write as _;

    /// A sheet of `rows` rows, its elements under `prefix`, with shared
    /// formulas whose groups run across many pieces, inline rich text,
    /// cells with a style and no value, row heights, an array formula, a
    /// row repeated out of order, and `middle` put halfway down.
    fn sheet_xml(prefix: &str, rows: u32, middle: &str) -> String {
        let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let colon = if prefix.is_empty() { "" } else { ":" };
        let attr = if prefix.is_empty() {
            format!(r#"xmlns="{ns}""#)
        } else {
            format!(r#"xmlns:{prefix}="{ns}""#)
        };
        let tag = |name: &str| format!("{prefix}{colon}{name}");
        let mut xml = format!(
            r#"<{ws} {attr}><{cols}><{col} min="1" max="2" width="12"/></{cols}><{data}>"#,
            ws = tag("worksheet"),
            cols = tag("cols"),
            col = tag("col"),
            data = tag("sheetData"),
        );
        let (row, cell, formula, value) = (tag("row"), tag("c"), tag("f"), tag("v"));
        for r in 1..=rows {
            if r == rows / 2 {
                xml.push_str(middle);
            }
            let height = if r % 7 == 0 {
                r#" ht="30" customHeight="1""#
            } else {
                ""
            };
            let _ = write!(xml, r#"<{row} r="{r}"{height}>"#);
            let _ = write!(xml, r#"<{cell} r="A{r}"><{value}>{r}</{value}></{cell}>"#);
            // A group of forty rows: the master on the first.
            let si = (r - 1) / 40;
            if (r - 1) % 40 == 0 {
                let _ = write!(
                    xml,
                    r#"<{cell} r="B{r}"><{formula} t="shared" ref="B{r}:B{}" si="{si}">A{r}*2</{formula}><{value}>{}</{value}></{cell}>"#,
                    r + 39,
                    r * 2
                );
            } else {
                let _ = write!(
                    xml,
                    r#"<{cell} r="B{r}"><{formula} t="shared" si="{si}"/><{value}>{}</{value}></{cell}>"#,
                    r * 2
                );
            }
            if r % 5 == 0 {
                let _ = write!(
                    xml,
                    r#"<{cell} r="C{r}" t="inlineStr"><{is}><{run}><{rpr}><{b}/></{rpr}><{tt}>bold &amp; </{tt}></{run}><{run}><{tt}>plain {r}</{tt}></{run}></{is}></{cell}>"#,
                    is = tag("is"),
                    run = tag("r"),
                    rpr = tag("rPr"),
                    b = tag("b"),
                    tt = tag("t"),
                );
            }
            if r % 3 == 0 {
                let _ = write!(xml, r#"<{cell} r="D{r}" s="2"/>"#);
            }
            if r == 10 {
                let _ = write!(
                    xml,
                    r#"<{cell} r="E10"><{formula} t="array" ref="E10:E12">A10:A12</{formula}><{value}>10</{value}></{cell}>"#
                );
            }
            let _ = write!(xml, "</{row}>");
        }
        // Row 3 again, out of order: its E3 joins the row, its A3 wins.
        let _ = write!(
            xml,
            r#"<{row} r="3"><{cell} r="A3"><{value}>-3</{value}></{cell}><{cell} r="E3"><{value}>33</{value}></{cell}></{row}>"#
        );
        let _ = write!(
            xml,
            r#"</{data}><{mc} count="1"><{m} ref="F1:G2"/></{mc}></{ws}>"#,
            data = tag("sheetData"),
            mc = tag("mergeCells"),
            m = tag("mergeCell"),
            ws = tag("worksheet"),
        );
        xml
    }

    /// Everything a read puts on the sheet, as text to compare.
    fn read_with(xml: &str, threads: Option<usize>) -> String {
        let meta = super::super::CellMetadata::default();
        let links = HashMap::new();
        let mut state = SheetReader::new(
            Worksheet::default(),
            "xl/worksheets/sheet1.xml",
            &[],
            &meta,
            &links,
            None,
        );
        match threads {
            Some(n) => read(xml.as_bytes(), &mut state, n, "x").expect("reads"),
            None => parse_part(xml.as_bytes(), &mut state, "x").expect("reads"),
        }
        let sheet = &state.sheet;
        let cells: Vec<_> = sheet.iter().collect();
        format!(
            "{} cells {cells:?}\nrows {:?}\narrays {:?} {:?}\nmerges {:?} columns {:?}",
            sheet.len(),
            sheet.rows,
            sheet.array_formulas,
            sheet.dynamic_arrays,
            sheet.merges,
            sheet.columns
        )
    }

    #[test]
    fn rows_read_in_pieces_come_out_as_read_whole() {
        for (prefix, middle) in [
            ("", ""),
            ("x", ""),
            // A cut may fall inside the comment; the reader starts over
            // from the piece that does not parse.
            ("", r#"<!-- <row r="1"><c r="A1"><v>9</v></c></row> -->"#),
            ("", "<![CDATA[ <row r=\"1\"> ]]>"),
        ] {
            let xml = sheet_xml(prefix, 3000, middle);
            let whole = read_with(&xml, None);
            assert!(whole.starts_with("7602 cells"), "{}", &whole[..80]);
            for threads in [2, 4, 7] {
                assert_eq!(
                    read_with(&xml, Some(threads)),
                    whole,
                    "prefix {prefix:?} middle {middle:?}"
                );
            }
        }
    }

    /// A part that breaks off while its rows are being cut is an error, as
    /// it is read whole, not a sheet that ends early.
    #[test]
    fn a_failing_part_is_an_error() {
        /// Fails once where it breaks off, then claims to have ended, as a
        /// decoder that gave up may.
        struct Breaks<'a>(&'a [u8], bool);
        impl Read for Breaks<'_> {
            fn read(&mut self, out: &mut [u8]) -> std::io::Result<usize> {
                if self.0.is_empty() {
                    if std::mem::replace(&mut self.1, true) {
                        return Ok(0);
                    }
                    return Err(std::io::Error::other("invalid deflate stream"));
                }
                let n = out.len().min(self.0.len());
                out[..n].copy_from_slice(&self.0[..n]);
                self.0 = &self.0[n..];
                Ok(n)
            }
        }
        let xml = sheet_xml("", 3000, "");
        // Between two rows: no tag is left open for the parser to notice.
        let at = xml[..xml.len() * 2 / 3].rfind("<row ").expect("rows");
        let cut = &xml.as_bytes()[..at];
        let meta = super::super::CellMetadata::default();
        let links = HashMap::new();
        for threads in [None, Some(4)] {
            let mut state = SheetReader::new(Worksheet::default(), "x", &[], &meta, &links, None);
            let read = match threads {
                Some(n) => read(Breaks(cut, false), &mut state, n, "x"),
                None => parse_part(Breaks(cut, false), &mut state, "x"),
            };
            assert!(read.is_err(), "{threads:?}");
        }
    }

    /// A string pool of `count` entries under `prefix`: plain, rich runs,
    /// an entity and a CRLF, with `middle` put halfway down.
    fn strings_xml(prefix: &str, count: u32, middle: &str) -> String {
        let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let (colon, attr) = if prefix.is_empty() {
            ("", format!(r#"xmlns="{ns}""#))
        } else {
            (":", format!(r#"xmlns:{prefix}="{ns}""#))
        };
        let tag = |name: &str| format!("{prefix}{colon}{name}");
        let (si, t, r, rpr, b) = (tag("si"), tag("t"), tag("r"), tag("rPr"), tag("b"));
        let sst = tag("sst");
        let mut xml = format!(r#"<?xml version="1.0"?><{sst} {attr} count="{count}">"#);
        for n in 0..count {
            if n == count / 2 {
                xml.push_str(middle);
            }
            let _ = match n % 4 {
                0 => write!(xml, "<{si}><{t}>plain {n}</{t}></{si}>"),
                1 => write!(
                    xml,
                    "<{si}><{r}><{rpr}><{b}/></{rpr}><{t}>bold {n}</{t}></{r}><{r}><{t}> &amp; rest</{t}></{r}></{si}>"
                ),
                2 => write!(
                    xml,
                    "<{si}><{t} xml:space=\"preserve\">a\r\nb {n}</{t}></{si}>"
                ),
                _ => write!(xml, "<{si}><{t}/></{si}>"),
            };
        }
        let _ = write!(xml, "</{sst}>");
        xml
    }

    #[test]
    fn strings_read_in_pieces_come_out_as_read_whole() {
        for (prefix, middle) in [
            ("", ""),
            ("x", ""),
            ("", "<!-- <si><t>not a string</t></si> -->"),
            ("", "<si><t><![CDATA[ <si> ]]></t></si>"),
        ] {
            let xml = strings_xml(prefix, 3000, middle);
            let mut whole = StringsReader::default();
            parse_strings(xml.as_bytes(), &mut whole, "x").expect("reads");
            assert!(whole.out.len() >= 3000, "{}", whole.out.len());
            for threads in [2, 4, 7] {
                let pieces = read_strings(xml.as_bytes(), threads, "x").expect("reads");
                assert_eq!(
                    format!("{pieces:?}"),
                    format!("{:?}", whole.out),
                    "prefix {prefix:?} middle {middle:?}"
                );
            }
        }
    }

    #[test]
    fn a_cut_is_made_only_before_a_row() {
        let xml = br#"<row r="1"><c r="A1"/></row><rowBreaks/><row"#;
        assert_eq!(last_start(xml, b"<row"), None, "not yet known to be a row");
        let xml = br#"<row r="1"><c r="A1"/></row><rowBreaks/><row r="2">"#;
        assert_eq!(last_start(xml, b"<row"), Some(40));
        assert_eq!(last_start(br#"<row r="1">"#, b"<row"), None);
    }
}
