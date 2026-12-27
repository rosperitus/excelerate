//! Reading xls (BIFF8 and BIFF5).
//!
//! An xls is a stream of records - a two-byte number, a two-byte length, then
//! that many bytes - kept in the `Workbook` stream of an OLE compound file (see
//! `reader::ole`). The globals come first and hold the shared strings, the
//! formats and the list of sheets; each sheet is a substream that starts where
//! its `BOUNDSHEET` record says.
//!
//! What is read: sheets and their names, every cell value type, the shared
//! string table (with its continuations), the whole cell format - number
//! format, font, fill, borders, alignment and protection, with colours
//! resolved through the file's palette - merges, column widths and row
//! heights, the workbook's base date, formulas and defined names.
//!
//! A formula is stored as tokens rather than text and comes back as text
//! through `reader::xls_formula`, beside the result the file cached for it.
//! Shared formulas (`SHRFMLA`) are expanded onto each cell, the way the xlsx
//! reader expands them. A formula that does not decompile - a data table, an
//! unknown token - keeps only its cached result.
//!
//! Excel 5 and 95 wrote the same records in a narrower shape - one byte per
//! character in the workbook's code page rather than UTF-16, one byte per
//! column, the relative flags of a reference on its row, and sixteen-byte `XF`
//! records - and named the sheet of a 3D reference inside the token instead of
//! in an `EXTERNSHEET` entry. All of that is read; `Biff` is what tells the
//! two apart, from the version in the first `BOF`.
//!
//! What is not read, and why:
//!
//! - **BIFF4 and older, and the XOR obfuscation of Excel 95.** Both are
//!   refused rather than half-read; RC4 encryption is decrypted first
//!   ([`super::encryption::decrypt_biff`]).
//! - **A code page this crate holds no table for.** BIFF5 names its page in a
//!   `CODEPAGE` record and [`crate::shared::codepage`] knows the ones such
//!   files carry - Windows Latin and Cyrillic, Mac Roman, DOS 866 - and reads
//!   anything else as 1252. A workbook with no record at all, or one that
//!   lies, is what [`read_xls_in`] is for.

use super::xls_formula::{self, Base, Book, BookKind, Context};
use crate::error::{Error, Result};
use crate::model::DefinedName;
use crate::model::chart::{Anchor, Marker};
use crate::model::control::{CheckState, ControlKind, FormControl, ScrollValues};
use crate::model::image::{Background, Image};
use crate::model::{
    CellValue, ColumnRun, DrawingRef, ExternalBook, ExternalSheet, Pane, PanePosition, PaneState,
    Selection, SheetVisibility, Spreadsheet, Worksheet,
};
use crate::shared::codepage;
use crate::shared::date::Epoch;
use crate::shared::escher;
use crate::shared::palette;
use crate::style::{
    Alignment, Border, BorderStyle, Borders, Color, DiagonalDirection, DiffFont, Fill, Font,
    HorizontalAlign, NumberFormat, Pattern, Protection, ProtectionState, Script, Style, StyleId,
    StyleTable, Underline, VerticalAlign,
};
use crate::{CellRef, Col, Range, Row};
use std::collections::{BTreeMap, HashMap};

/// Record numbers, in the order the reader meets them.
mod record {
    pub const BOF: u16 = 0x0809;
    pub const EOF: u16 = 0x000A;
    pub const CONTINUE: u16 = 0x003C;
    pub const BOUNDSHEET: u16 = 0x0085;
    pub const SST: u16 = 0x00FC;
    pub const FORMAT: u16 = 0x041E;
    pub const XF: u16 = 0x00E0;
    pub const FONT: u16 = 0x0031;
    pub const PALETTE: u16 = 0x0092;
    pub const DATEMODE: u16 = 0x0022;
    pub const FILEPASS: u16 = 0x002F;
    pub const DIMENSION: u16 = 0x0200;
    pub const ROW: u16 = 0x0208;
    pub const COLINFO: u16 = 0x007D;
    /// Sheet options; the outline says where group summaries sit.
    pub const WSBOOL: u16 = 0x0081;
    pub const MERGEDCELLS: u16 = 0x00E5;
    pub const BLANK: u16 = 0x0201;
    pub const MULBLANK: u16 = 0x00BE;
    pub const NUMBER: u16 = 0x0203;
    pub const RK: u16 = 0x027E;
    pub const MULRK: u16 = 0x00BD;
    pub const LABEL: u16 = 0x0204;
    /// A `LABEL` with formatting runs after it, which BIFF5 writes instead.
    pub const RSTRING: u16 = 0x00D6;
    pub const CODEPAGE: u16 = 0x0042;
    pub const LABELSST: u16 = 0x00FD;
    pub const BOOLERR: u16 = 0x0205;
    pub const FORMULA: u16 = 0x0006;
    pub const STRING: u16 = 0x0207;
    pub const SHRFMLA: u16 = 0x04BC;
    pub const ARRAY: u16 = 0x0221;
    pub const TABLE: u16 = 0x0236;
    pub const NAME: u16 = 0x0018;
    pub const SUPBOOK: u16 = 0x01AE;
    pub const EXTERNNAME: u16 = 0x0023;
    pub const EXTERNSHEET: u16 = 0x0017;
    pub const XCT: u16 = 0x0059;
    pub const CRN: u16 = 0x005A;
    /// Display switches of the sheet window, among them whether it is frozen.
    pub const WINDOW2: u16 = 0x023E;
    /// Where the window is split and which pane is active.
    pub const PANE: u16 = 0x0041;
    /// The cursor and the selected areas of one pane.
    pub const SELECTION: u16 = 0x001D;
    /// The sheet's default column width, in characters without padding.
    pub const DEFCOLWIDTH: u16 = 0x0055;
    /// The sheet's default row height, in twips.
    pub const DEFAULTROWHEIGHT: u16 = 0x0225;
    /// Zoom of the sheet window, as a fraction.
    pub const SCL: u16 = 0x00A0;
    /// Maximum Iterations of a circular reference.
    pub const CALCCOUNT: u16 = 0x000C;
    /// Maximum Change between two iterations.
    pub const DELTA: u16 = 0x0010;
    /// Whether circular references are iterated.
    pub const ITERATION: u16 = 0x0011;
    /// A piece of the sheet's drawing: shape properties and anchors.
    pub const MSODRAWING: u16 = 0x00EC;
    /// The workbook's drawing settings and its store of pictures.
    pub const MSODRAWINGGROUP: u16 = 0x00EB;
    /// What a drawn object is: a control, a note, a picture.
    pub const OBJ: u16 = 0x005D;
    /// The text of a drawn object; the characters follow in `CONTINUE`.
    pub const TXO: u16 = 0x01B6;
    /// The sheet's background picture; the rest follows in `CONTINUE`.
    pub const BITMAP: u16 = 0x00E9;
}

/// Reads a workbook from a file.
///
/// # Errors
/// [`Error::Xls`] if the file cannot be read, is not a compound file, holds no
/// workbook stream, or is encrypted.
pub fn read_xls(path: impl AsRef<std::path::Path>) -> Result<Spreadsheet> {
    let bytes = std::fs::read(path).map_err(|e| Error::Xls(e.to_string()))?;
    read_xls_from(&bytes)
}

/// The same, reading BIFF5 text in the code page you name.
///
/// A BIFF5 workbook says its page in a `CODEPAGE` record and this is not
/// needed; some of them do not, and then the reader falls back to 1252, which
/// turns Cyrillic into mojibake. Name [`codepage::WINDOWS_1251`] and it comes
/// back as Cyrillic. The page named here outranks the record, for a file whose
/// record lies. BIFF8 text is UTF-16 and is not affected.
///
/// # Errors
/// As [`read_xls`].
pub fn read_xls_in(path: impl AsRef<std::path::Path>, page: u16) -> Result<Spreadsheet> {
    let bytes = std::fs::read(path).map_err(|e| Error::Xls(e.to_string()))?;
    read_xls_from_in(&bytes, page)
}

/// The same, from bytes already in memory.
///
/// # Errors
/// As [`read_xls`].
pub fn read_xls_from(bytes: &[u8]) -> Result<Spreadsheet> {
    read_xls_from_with_password(bytes, super::encryption::DEFAULT_PASSWORD)
}

/// The same, opening a workbook encrypted with `password`. Without one,
/// [`read_xls_from`] tries the password Excel uses for a workbook encrypted
/// only to be opened read-only.
///
/// # Errors
/// As [`read_xls`], and [`Error::WrongPassword`] when the password does not
/// open the workbook.
pub fn read_xls_from_with_password(bytes: &[u8], password: &str) -> Result<Spreadsheet> {
    read_ole(bytes, password, None)
}

/// What [`crate::reader::read_bytes_limited_with`] calls: the password and
/// the fallback code page from `options`.
pub(crate) fn read_xls_from_with(
    bytes: &[u8],
    options: &crate::progress::Options<'_>,
) -> Result<Spreadsheet> {
    let password = options
        .given_password()
        .unwrap_or(super::encryption::DEFAULT_PASSWORD);
    read_ole(
        bytes,
        password,
        options.given_codepage().map(Page::Fallback),
    )
}

/// A code page the caller names for BIFF5 text.
#[derive(Clone, Copy)]
enum Page {
    /// Used when the workbook has no `CODEPAGE` record.
    Fallback(u16),
    /// Used whatever the record says.
    Forced(u16),
}

/// Opens the compound file, decrypts the workbook stream if it needs it, and
/// reads it in the code page asked for.
fn read_ole(bytes: &[u8], password: &str, page: Option<Page>) -> Result<Spreadsheet> {
    let ole = super::ole::Ole::new(bytes).map_err(Error::Xls)?;
    let stream = workbook_stream(&ole)?;
    let stream = super::encryption::decrypt_biff(&stream, password)?.unwrap_or(stream);
    let mut reader = Reader::new(&stream);
    match page {
        Some(Page::Fallback(page)) => reader.codepage = page,
        Some(Page::Forced(page)) => {
            reader.codepage = page;
            reader.forced_codepage = Some(page);
        }
        None => {}
    }
    let mut book = reader.read()?;
    book.properties = properties(&ole);
    Ok(book)
}

/// Title, author, dates and the user's fields, from the two property set
/// streams beside the workbook.
fn properties(ole: &super::ole::Ole<'_>) -> crate::model::DocumentProperties {
    super::properties::read_ole_properties(
        ole.stream("\u{5}SummaryInformation").as_deref(),
        ole.stream("\u{5}DocumentSummaryInformation").as_deref(),
    )
}

/// The same as [`read_xls_from`], in the code page you name. See
/// [`read_xls_in`].
///
/// # Errors
/// As [`read_xls`].
pub fn read_xls_from_in(bytes: &[u8], page: u16) -> Result<Spreadsheet> {
    read_ole(
        bytes,
        super::encryption::DEFAULT_PASSWORD,
        Some(Page::Forced(page)),
    )
}

/// The stream a workbook lives in, whatever this writer called it.
fn workbook_stream(ole: &super::ole::Ole<'_>) -> Result<Vec<u8>> {
    // Excel 97 and later call it `Workbook`; Excel 5 and 95 call it `Book`.
    ["Workbook", "Book"]
        .into_iter()
        .find_map(|name| ole.stream(name))
        .ok_or_else(|| {
            Error::Xls(format!(
                "no workbook stream; the file holds {}",
                ole.names().collect::<Vec<_>>().join(", ")
            ))
        })
}

/// Which BIFF the workbook is written in.
///
/// BIFF8 (Excel 97 and later) writes strings as UTF-16 with a width byte and
/// gives a column two bytes; BIFF5 (Excel 5 and 95) writes one byte per
/// character in the workbook's code page and gives a column one byte. The
/// records are otherwise the same ones in the same order.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Biff {
    V5,
    V8,
}

/// One record: its number and its data.
struct Record<'a> {
    id: u16,
    data: &'a [u8],
    /// Where the next record starts.
    next: usize,
}

/// What the drawing records of one sheet have said so far.
#[derive(Default)]
struct Drawing {
    /// The anchor of the shape the next `OBJ` describes, in BIFF units.
    anchor: Option<[u16; 8]>,
    /// The picture that shape shows, if it names one: its 1-based place in
    /// the workbook's store, its name, its alternative text and whether it
    /// is hidden.
    picture: Option<(u32, String, String, bool)>,
    /// Pictures with their anchors still in BIFF units.
    images: Vec<([u16; 8], Image)>,
    /// Controls with their anchors still in BIFF units: they become EMU once
    /// the column widths and row heights are all known.
    controls: Vec<([u16; 8], FormControl)>,
    /// Whether the next `TXO` is the caption of the last control.
    caption: bool,
}

impl Drawing {
    /// The controls and pictures, anchored in EMU against the sheet's
    /// columns and rows.
    fn finish(self, sheet: &mut Worksheet) {
        let controls = self
            .controls
            .into_iter()
            .map(|(place, mut control)| {
                control.anchor = biff_anchor(sheet, place);
                control
            })
            .collect();
        let images = self
            .images
            .into_iter()
            .map(|(place, mut image)| {
                image.anchor = biff_anchor(sheet, place);
                image
            })
            .collect();
        sheet.controls = controls;
        sheet.images = images;
        // The drawing holds its shapes back to front.
        sheet.drawing_order = (0..sheet.images.len()).map(DrawingRef::Image).collect();
    }
}

/// A record's data with that of the `CONTINUE` records after it; `at` moves
/// past them.
fn continued(stream: &[u8], first: &[u8], at: &mut usize) -> Vec<u8> {
    let mut data = first.to_vec();
    while let Some(next) = record_at(stream, *at)
        && next.id == record::CONTINUE
    {
        data.extend_from_slice(next.data);
        *at = next.next;
    }
    data
}

/// The picture a `BITMAP` record and the `CONTINUE` records after it hold,
/// `at` moved past them: its format, two reserved bytes, the
/// length, then the image. A bitmap (format 9) is a DIB without the file
/// header, which is put back; anything else is taken for an image file of
/// its own.
fn background(stream: &[u8], first: &[u8], at: &mut usize) -> Option<Background> {
    let data = continued(stream, first, at);
    let length = usize::try_from(u32_at(&data, 4)).ok()?;
    let image = data.get(8..8usize.checked_add(length)?)?;
    if u16_at(&data, 0) != 0x0009 {
        return Background::new(image.to_vec());
    }
    let header = u32_at(image, 0);
    let (bits, colors, compression) = if header == 12 {
        (u16_at(image, 10), 0, 0)
    } else {
        (u16_at(image, 14), u32_at(image, 32), u32_at(image, 16))
    };
    // A 24-bit core bitmap, which Excel writes, goes out with the 40-byte
    // header every program reads; the pixel rows are the same.
    let (dib, palette) = if header == 12 && bits == 24 {
        let mut info = Vec::with_capacity(40 + image.len());
        info.extend_from_slice(&40u32.to_le_bytes());
        info.extend_from_slice(&i32::from(u16_at(image, 4)).to_le_bytes());
        info.extend_from_slice(&i32::from(u16_at(image, 6)).to_le_bytes());
        info.extend_from_slice(&1u16.to_le_bytes());
        info.extend_from_slice(&24u16.to_le_bytes());
        info.extend_from_slice(&[0; 24]);
        info.extend_from_slice(image.get(12..)?);
        (info, 0)
    } else {
        let entries = match (bits, colors) {
            (1..=8, 0) => 1 << bits,
            (1..=8, n) => n.min(256),
            _ => 0,
        };
        let entry = if header == 12 { 3 } else { 4 };
        let masks = if header == 40 && compression == 3 {
            12
        } else {
            0
        };
        (image.to_vec(), entries * entry + masks)
    };
    let offset = 14u32.checked_add(u32_at(&dib, 0))?.checked_add(palette)?;
    let size = u32::try_from(dib.len()).ok()?.checked_add(14)?;
    let mut bmp = Vec::with_capacity(dib.len() + 14);
    bmp.extend_from_slice(b"BM");
    bmp.extend_from_slice(&size.to_le_bytes());
    bmp.extend_from_slice(&[0; 4]);
    bmp.extend_from_slice(&offset.to_le_bytes());
    bmp.extend_from_slice(&dib);
    Background::new(bmp)
}

/// `DEFCOLWIDTH` as a column width: characters of the 7-pixel digit plus
/// five pixels of padding, which Excel rounds up to a multiple of eight
/// pixels - 8 is the 64 pixels of a new sheet - in 256ths of a character.
fn default_width(chars: u16) -> f64 {
    let pixels = (u32::from(chars) * 7 + 5).div_ceil(8) * 8;
    (f64::from(pixels) / 7.0 * 256.0).trunc() / 256.0
}

/// The zoom an `SCL` record holds as a fraction, in percent; Excel allows 10
/// to 400.
fn zoom(data: &[u8]) -> Option<u32> {
    let (num, den) = (u32::from(u16_at(data, 0)), u32::from(u16_at(data, 2)));
    (num * 100)
        .checked_div(den)
        .filter(|z| (10..=400).contains(z))
}

/// What a piece of drawing says about the shape the next `OBJ` describes:
/// its last `OfficeArtClientAnchor` (left column, its offset, top row, its
/// offset, then the bottom-right corner the same way) and the picture its
/// properties name.
fn shape_of(data: &[u8], drawing: &mut Drawing) {
    escher::walk(data, |kind, instance, body| match kind {
        // Two bytes of flags, then the eight numbers.
        0xF010 if body.len() >= 18 => {
            drawing.anchor = Some(core::array::from_fn(|i| u16_at(body, 2 + 2 * i)));
        }
        0xF00B => {
            let mut picture = (0, String::new(), String::new(), false);
            for (id, value, complex) in escher::properties(instance, body) {
                match (id, complex) {
                    (0x0104, None) => picture.0 = value,
                    (0x0380, Some(text)) => picture.1 = escher::wide_text(text),
                    (0x0381, Some(text)) => picture.2 = escher::wide_text(text),
                    // Group shape booleans: `fHidden` is bit 1, counted
                    // only when its `fUsefHidden` (bit 17) says it is set.
                    (0x03BF, None) => picture.3 = value & 0x0002_0002 == 0x0002_0002,
                    _ => {}
                }
            }
            drawing.picture = (picture.0 > 0).then_some(picture);
        }
        _ => {}
    });
}

/// The pictures of the workbook's store, in the order shapes number them
/// from 1, `None` for one kept outside the record or in a metafile; and
/// where the records after the store start. The store goes on in `CONTINUE`
/// records, and Excel also starts a second `MSODRAWINGGROUP` for the rest.
fn picture_store(stream: &[u8], first: &[u8], mut at: usize) -> (Vec<Option<Vec<u8>>>, usize) {
    let mut data = first.to_vec();
    while let Some(next) = record_at(stream, at)
        && matches!(next.id, record::CONTINUE | record::MSODRAWINGGROUP)
    {
        data.extend_from_slice(next.data);
        at = next.next;
    }
    let mut store = Vec::new();
    escher::walk(&data, |kind, _, body| {
        if kind != 0xF007 {
            return;
        }
        // The `FBSE` fields take 36 bytes; the blip record follows.
        let blip = body.get(36..).and_then(|blip| {
            let word = u16_at(blip, 0);
            let length = usize::try_from(u32_at(blip, 4)).ok()?;
            let payload = blip.get(8..8usize.checked_add(length)?)?;
            escher::blip_file(u16_at(blip, 2), word >> 4, payload)
        });
        store.push(blip);
    });
    (store, at)
}

/// A BIFF anchor in EMU. Column offsets count 1024ths of the column, row
/// offsets 256ths of the row.
///
/// ponytail: a column is its width at the 7-pixel digit of Calibri 11 and
/// Arial 10; a workbook whose default font is wider lands a few pixels off.
fn biff_anchor(sheet: &Worksheet, place: [u16; 8]) -> Anchor {
    const EMU_PER_PIXEL: i32 = 9525;
    // Sixty-four pixels when neither the column nor `DEFCOLWIDTH` says.
    let width = |col: u16| -> f64 {
        column(col)
            .ok()
            .and_then(|c| sheet.column_width(c))
            .map_or(64.0, |chars| (chars * 7.0).round())
    };
    let height = |r: u16| -> f64 {
        let points = row(r)
            .ok()
            .and_then(|r| sheet.row_height(r))
            .unwrap_or(15.0);
        points * 4.0 / 3.0
    };
    // The products are a few thousand pixels at most, well inside `i64`.
    #[expect(clippy::cast_possible_truncation)]
    let emu = |pixels: f64| (pixels * f64::from(EMU_PER_PIXEL)).round() as i64;
    let marker = |col: u16, dx: u16, r: u16, dy: u16| Marker {
        col: column(col).unwrap_or_default(),
        col_offset: emu(width(col) * f64::from(dx.min(1024)) / 1024.0),
        row: row(r).unwrap_or_default(),
        row_offset: emu(height(r) * f64::from(dy.min(256)) / 256.0),
    };
    let [c1, dx1, r1, dy1, c2, dx2, r2, dy2] = place;
    Anchor::TwoCell {
        from: marker(c1, dx1, r1, dy1),
        to: marker(c2, dx2, r2, dy2),
        edit_as: None,
    }
}

/// Reads the record at an offset, `None` past the end of the stream.
fn record_at(stream: &[u8], at: usize) -> Option<Record<'_>> {
    let id = u16::from_le_bytes(stream.get(at..at + 2)?.try_into().ok()?);
    let length = usize::from(u16::from_le_bytes(
        stream.get(at + 2..at + 4)?.try_into().ok()?,
    ));
    let start = at + 4;
    Some(Record {
        id,
        data: stream.get(start..start + length)?,
        next: start + length,
    })
}

/// A little-endian number out of a record, or zero past its end. A record
/// shorter than its layout says is a broken file, not a reason to stop reading
/// the rest of the sheet.
fn u16_at(data: &[u8], at: usize) -> u16 {
    data.get(at..at + 2)
        .and_then(|b| b.try_into().ok())
        .map_or(0, u16::from_le_bytes)
}

/// The same for four bytes.
fn u32_at(data: &[u8], at: usize) -> u32 {
    data.get(at..at + 4)
        .and_then(|b| b.try_into().ok())
        .map_or(0, u32::from_le_bytes)
}

/// The same for a double.
fn f64_at(data: &[u8], at: usize) -> f64 {
    data.get(at..at + 8)
        .and_then(|b| b.try_into().ok())
        .map_or(0.0, f64::from_le_bytes)
}

/// The state the two passes share.
struct Reader<'a> {
    stream: &'a [u8],
    /// Which BIFF the stream is, read from its first `BOF`.
    biff: Biff,
    /// The code page BIFF5 text is written in: what the caller asked for, or
    /// what the `CODEPAGE` record says, or 1252.
    codepage: u16,
    /// A code page the caller named, which outranks the record.
    forced_codepage: Option<u16>,
    book: Spreadsheet,
    /// The calculation settings of the first sheet, which belong to the
    /// workbook and which every sheet repeats: `ITERATION`, `CALCCOUNT` and
    /// `DELTA`, by record number.
    calc: Vec<(u16, &'a [u8])>,
    styles: StyleTable,
    /// The shared string table, indexed by `LABELSST`. Each entry is the
    /// value a cell gets, so cells share one `Arc<str>` instead of copying.
    strings: Vec<CellValue>,
    /// Format code by its index, for the codes the file spells out.
    formats: HashMap<u16, String>,
    /// What each `XF` record says, in record order.
    cell_formats: Vec<Xf>,
    /// The `FONT` records, in record order; colours are resolved once the
    /// palette is known, which may be after them.
    fonts: Vec<FontRecord>,
    /// The palette colour indices resolve through.
    palette: [u32; 56],
    /// The style each `XF` became, filled as cells ask for them.
    style_ids: HashMap<u16, StyleId>,
    /// Name and stream position of each sheet, from `BOUNDSHEET`.
    sheets: Vec<(String, usize, SheetVisibility)>,
    /// The sheet of the last linked book whose cached cells the `CRN`
    /// records are giving, as the last `XCT` named it.
    cached_sheet: Option<usize>,
    /// What formulas refer to: sheets, other books, names.
    context: Context,
    /// `NAME` records, kept whole until every name is known, since one name's
    /// formula may use another.
    name_records: Vec<Vec<u8>>,
    /// The formulas of the sheet being read that other cells point at with an
    /// `Exp` token, by their first cell: tokens, extra data, and whether the
    /// tokens are relative to the cell reading them.
    shared: HashMap<(u16, u16), Group>,
    /// The area of the last `ARRAY` record, until the sheet takes it.
    array: Option<Range>,
    /// The workbook's pictures, from `MSODRAWINGGROUP`.
    pictures: Vec<Option<Vec<u8>>>,
}

/// A shared or array formula: its tokens, their extra data, and whether the
/// tokens are relative to the cell that reads them.
type Group = (Vec<u8>, Vec<u8>, bool);

impl<'a> Reader<'a> {
    fn new(stream: &'a [u8]) -> Self {
        Self {
            stream,
            biff: Biff::V8,
            codepage: codepage::WINDOWS_1252,
            forced_codepage: None,
            book: Spreadsheet::empty(),
            cached_sheet: None,
            calc: Vec::new(),
            styles: StyleTable::default(),
            strings: Vec::new(),
            formats: HashMap::new(),
            cell_formats: Vec::new(),
            fonts: Vec::new(),
            palette: palette::DEFAULT,
            style_ids: HashMap::new(),
            sheets: Vec::new(),
            context: Context::default(),
            name_records: Vec::new(),
            shared: HashMap::new(),
            array: None,
            pictures: Vec::new(),
        }
    }

    /// Reads the globals, then each sheet.
    fn read(mut self) -> Result<Spreadsheet> {
        self.globals()?;
        // Style 0 is the workbook's Normal style: unstyled cells take it, and
        // column widths are counted in digits of its font. The default cell
        // format, XF 15, carries it; a file with fewer XFs, its first one.
        let normal = self
            .cell_formats
            .get(15)
            .or_else(|| self.cell_formats.first());
        if let Some(xf) = normal.copied() {
            self.styles = StyleTable::from_styles(vec![self.style(&xf)]);
        }
        self.context.sheets = self.sheets.iter().map(|(name, ..)| name.clone()).collect();
        self.defined_names();
        let sheets = std::mem::take(&mut self.sheets);
        for (name, at, visibility) in sheets {
            self.shared.clear();
            let mut sheet = self.sheet(&name, at)?;
            sheet.visibility = visibility;
            self.book.add_sheet(sheet)?;
        }
        self.iteration();
        if self.book.sheets().is_empty() {
            return Err(Error::Xls("the workbook has no sheets".to_owned()));
        }
        self.book.styles = self.styles;
        Ok(self.book)
    }

    /// The globals substream: strings, formats, the sheet list.
    #[expect(clippy::too_many_lines, reason = "one arm per record")]
    fn globals(&mut self) -> Result<()> {
        let mut at = 0;
        let Some(bof) = record_at(self.stream, at) else {
            return Err(Error::Xls("the workbook stream is empty".to_owned()));
        };
        if bof.id != record::BOF {
            return Err(Error::Xls(
                "the workbook stream does not start with a BOF".to_owned(),
            ));
        }
        let version = u16_at(bof.data, 0);
        self.biff = match version {
            0x0600 => Biff::V8,
            0x0500 => Biff::V5,
            _ => {
                return Err(Error::Xls(format!(
                    "BIFF version {version:#06x} is not supported; only BIFF5 (Excel 5 and 95) \
                     and BIFF8 (Excel 97 and later) are"
                )));
            }
        };
        if self.biff == Biff::V5 {
            self.context.dialect = xls_formula::Dialect::Biff5;
            // BIFF5 has no `SUPBOOK`: every `EXTERNSHEET` names a sheet
            // directly, so they all belong to one implied internal book.
            self.context.books.push(Book {
                kind: BookKind::Internal,
                names: Vec::new(),
            });
        }
        at = bof.next;

        while let Some(record) = record_at(self.stream, at) {
            at = record.next;
            match record.id {
                record::EOF => break,
                record::FILEPASS => {
                    return Err(Error::Xls("the workbook is encrypted".to_owned()));
                }
                // BIFF8 says 1200 here and means UTF-16, which the reader
                // works out from the strings themselves; only BIFF5 needs it.
                record::CODEPAGE => {
                    if self.forced_codepage.is_none() && self.biff == Biff::V5 {
                        let page = u16_at(record.data, 0);
                        if page != 0 && page != codepage::UTF16 {
                            self.codepage = page;
                        }
                    }
                }
                record::DATEMODE => {
                    if u16_at(record.data, 0) == 1 {
                        self.book.epoch = Epoch::Mac1904;
                    }
                }
                record::MSODRAWINGGROUP => {
                    (self.pictures, at) = picture_store(self.stream, record.data, at);
                }
                record::BOUNDSHEET => {
                    let position = u32_at(record.data, 0) as usize;
                    let name = short_string(record.data, 6, self.biff, self.codepage);
                    let visibility = match record.data.get(4).map_or(0, |b| b & 3) {
                        1 => SheetVisibility::Hidden,
                        2 => SheetVisibility::VeryHidden,
                        _ => SheetVisibility::Visible,
                    };
                    self.sheets.push((name, position, visibility));
                }
                record::FORMAT => {
                    let index = u16_at(record.data, 0);
                    let code = match self.biff {
                        Biff::V5 => short_string(record.data, 2, Biff::V5, self.codepage),
                        Biff::V8 => unicode_string(record.data, 2, Biff::V8, self.codepage).0,
                    };
                    self.formats.insert(index, code);
                }
                record::XF => self.cell_formats.push(Xf::parse(record.data, self.biff)),
                record::FONT => {
                    let font = FontRecord::parse(record.data, self.biff, self.codepage);
                    self.fonts.push(font);
                }
                record::PALETTE => {
                    let count = usize::from(u16_at(record.data, 0)).min(56);
                    for (slot, entry) in self.palette.iter_mut().enumerate().take(count) {
                        // Each entry is red, green, blue and an unused byte.
                        let bytes = record.data.get(2 + slot * 4..5 + slot * 4);
                        if let Some(&[r, g, b]) = bytes {
                            *entry = (u32::from(r) << 16) | (u32::from(g) << 8) | u32::from(b);
                        }
                    }
                }
                record::NAME => self.name_records.push(record.data.to_vec()),
                record::SUPBOOK | record::XCT | record::CRN => {
                    self.link_record(record.id, record.data);
                }
                record::EXTERNNAME => {
                    if let Some(book) = self.context.books.last_mut() {
                        book.names
                            .push(short_string(record.data, 6, self.biff, self.codepage));
                    }
                }
                record::EXTERNSHEET => self.extern_sheet(record.data),
                record::SST => {
                    let (strings, next) = self.shared_strings(&record, at);
                    self.strings = strings;
                    at = next;
                }
                _ => {}
            }
        }
        Ok(())
    }

    /// A record of the workbooks this one links to: a `SUPBOOK` naming one,
    /// then, for another file, the values Excel last saw in it - an `XCT`
    /// names the sheet and the `CRN` records after it hold its cells.
    fn link_record(&mut self, id: u16, data: &[u8]) {
        match id {
            record::SUPBOOK => {
                let (book, link) = supbook(data, self.book.external.len() + 1);
                self.book.external.extend(link);
                self.context.books.push(book);
                self.cached_sheet = None;
            }
            record::XCT => {
                let is_link = matches!(
                    self.context.books.last().map(|b| &b.kind),
                    Some(BookKind::External { .. })
                );
                self.cached_sheet = is_link.then(|| usize::from(u16_at(data, 2)));
            }
            _ => {
                if let (Some(sheet), Some(link)) =
                    (self.cached_sheet, self.book.external.last_mut())
                    && let Some(sheet) = link.sheets.get_mut(sheet)
                {
                    cached_row(data, &mut sheet.cells);
                }
            }
        }
    }

    /// One `EXTERNSHEET` record.
    ///
    /// BIFF8 writes a single record of triples pointing into the `SUPBOOK`
    /// records; BIFF5 writes one record per reference, holding the name it
    /// stands for - a byte count, a byte saying what kind of reference it is
    /// (`0x03` is a sheet of this workbook), then the name.
    fn extern_sheet(&mut self, data: &[u8]) {
        if self.biff == Biff::V5 {
            let count = usize::from(data.first().copied().unwrap_or(0));
            let name = bytes_string(data, 2, count, self.codepage);
            let sheet = self
                .sheets
                .iter()
                .position(|(known, ..)| known == &name)
                .and_then(|i| u16::try_from(i).ok())
                .unwrap_or(u16::MAX);
            self.context.externs.push((0, sheet, sheet));
            return;
        }
        let count = usize::from(u16_at(data, 0));
        for i in 0..count {
            let at = 2 + i * 6;
            if data.len() < at + 6 {
                break;
            }
            self.context.externs.push((
                u16_at(data, at),
                u16_at(data, at + 2),
                u16_at(data, at + 4),
            ));
        }
    }

    /// The shared string table, which is one record plus however many
    /// `CONTINUE` records it needs. Returns where the reader should carry on.
    /// A string with its formatting runs, as the model keeps it.
    fn rich_text(&self, text: String, runs: &[(usize, u16)]) -> CellValue {
        let runs = runs
            .iter()
            .map(|&(at, index)| {
                let font = self.font_record(index);
                (at, font.map(|f| DiffFont::from(&f.font(&self.palette))))
            })
            .collect();
        super::rich_text(text, runs)
    }

    /// A `FONT` record by the index an `XF` or a run gives. Font 4 does not
    /// exist: the numbering skips it, so every index past it is one ahead of
    /// its record.
    fn font_record(&self, index: u16) -> Option<&FontRecord> {
        match index {
            0..4 => self.fonts.get(usize::from(index)),
            4 => None,
            _ => self.fonts.get(usize::from(index) - 1),
        }
    }

    fn shared_strings(&self, sst: &Record<'_>, mut at: usize) -> (Vec<CellValue>, usize) {
        let unique = u32_at(sst.data, 4) as usize;
        let mut data = sst.data[8.min(sst.data.len())..].to_vec();
        // Where each continuation begins: a string may be cut in half there,
        // and the first byte of the rest says how it goes on.
        let mut breaks = Vec::new();
        while let Some(record) = record_at(self.stream, at) {
            if record.id != record::CONTINUE {
                break;
            }
            breaks.push(data.len());
            data.extend_from_slice(record.data);
            at = record.next;
        }

        let mut strings = Vec::with_capacity(unique.min(1 << 20));
        let mut pos = 0;
        for _ in 0..unique {
            if pos >= data.len() {
                break;
            }
            let Some((text, runs, next)) = sst_string(&data, pos, &breaks) else {
                break;
            };
            strings.push(self.rich_text(text, &runs));
            pos = next;
        }
        (strings, at)
    }

    /// One sheet substream.
    #[expect(clippy::too_many_lines, reason = "one arm per record")]
    fn sheet(&mut self, name: &str, start: usize) -> Result<Worksheet> {
        let mut sheet = Worksheet::new(name)?;
        let mut at = start;
        // The substream opens with its own BOF.
        if let Some(bof) = record_at(self.stream, at)
            && bof.id == record::BOF
        {
            // A chart sheet: its cells are the cache of the chart's series.
            // It stays as an empty sheet, for the references count it.
            if u16_at(bof.data, 2) == 0x0020 {
                return Ok(sheet);
            }
            at = bof.next;
        }
        // `PANE` comes after `WINDOW2` and only says where the split is;
        // whether it is frozen is a bit of the window.
        let mut window = 0u16;
        let mut drawing = Drawing::default();
        while let Some(record) = record_at(self.stream, at) {
            at = record.next;
            match record.id {
                record::EOF => break,
                record::SCL => sheet.view.zoom_scale = zoom(record.data),
                record::DEFCOLWIDTH => {
                    sheet.default_column_width = Some(default_width(u16_at(record.data, 0)));
                }
                // Flags first, then the height; bit 1 of the flags hides
                // empty rows, which leaves the height meaningless.
                record::DEFAULTROWHEIGHT if u16_at(record.data, 0) & 2 == 0 => {
                    sheet.default_row_height = Some(f64::from(u16_at(record.data, 2)) / 20.0);
                }
                record::BITMAP => sheet.background = background(self.stream, record.data, &mut at),
                record::MSODRAWING | record::OBJ | record::TXO => {
                    self.drawing_record(&mut drawing, &record, &mut at);
                }
                record::DIMENSION => {}
                // A chart on the sheet is a substream of its own, with cells
                // that are its series' cache and an `EOF` that is not ours.
                record::BOF => at = after_substream(self.stream, at),
                record::WINDOW2 => {
                    window = u16_at(record.data, 0);
                    let view = &mut sheet.view;
                    view.show_grid_lines = window & 0x0002 != 0;
                    view.show_row_col_headers = window & 0x0004 != 0;
                    view.show_zeros = window & 0x0010 != 0;
                    view.right_to_left = window & 0x0040 != 0;
                    view.show_formulas = window & 0x0001 != 0;
                    view.show_outline_symbols = window & 0x0080 != 0;
                    // `icvHdr` counts only when the default colour is off.
                    if window & 0x0020 == 0 {
                        view.grid_color = Some(u32::from(u16_at(record.data, 6)));
                    }
                    let (top, left) = (u16_at(record.data, 2), u16_at(record.data, 4));
                    if (top, left) != (0, 0) {
                        view.top_left_cell = cell_ref(left, top).ok();
                    }
                }
                record::PANE => sheet.view.pane = Some(pane(record.data, window)),
                record::SELECTION => {
                    // Excel writes one for every pane, the untouched ones
                    // included; xlsx leaves out the one that sits on A1 with
                    // nothing else selected, because the default says as much.
                    let selection = selection(record.data, sheet.view.pane.is_some());
                    if !is_corner(&selection) {
                        sheet.view.selections.push(selection);
                    }
                }
                record::WSBOOL => {
                    let flags = u16_at(record.data, 0);
                    sheet.properties.summary_below = flags & 0x40 != 0;
                    sheet.properties.summary_right = flags & 0x80 != 0;
                }
                record::MERGEDCELLS => {
                    let count = usize::from(u16_at(record.data, 0));
                    for i in 0..count {
                        let at = 2 + i * 8;
                        if let (Ok(first), Ok(last)) = (
                            cell_ref(u16_at(record.data, at + 4), u16_at(record.data, at)),
                            cell_ref(u16_at(record.data, at + 6), u16_at(record.data, at + 2)),
                        ) {
                            sheet.merges.push(Range::new(first, last));
                        }
                    }
                }
                record::COLINFO => {
                    let (first, last) = (u16_at(record.data, 0), u16_at(record.data, 2));
                    let width = f64::from(u16_at(record.data, 4)) / 256.0;
                    // Bit 0 hides, bits 8-10 are the outline level, bit 12
                    // collapses the group.
                    let options = u16_at(record.data, 8);
                    if let (Ok(first), Ok(last)) = (column(first), column(last)) {
                        let mut run = ColumnRun::new(first, last);
                        run.width = Some(width);
                        run.custom_width = true;
                        run.hidden = options & 1 != 0;
                        run.outline_level = u8::try_from((options >> 8) & 0x07).unwrap_or_default();
                        run.collapsed = options & 0x1000 != 0;
                        sheet.columns.push(run);
                    }
                }
                record::ROW => {
                    let flags = u32_at(record.data, 12);
                    let height = u16_at(record.data, 6);
                    if let Ok(row) = row(u16_at(record.data, 0)) {
                        let properties = sheet.rows.entry(row).or_default();
                        // Bit 15 of the height says the row uses the default.
                        if height & 0x8000 == 0 {
                            properties.height = Some(f64::from(height) / 20.0);
                            properties.custom_height = true;
                        }
                        properties.hidden = flags & 0x20 != 0;
                        properties.outline_level = u8::try_from(flags & 0x07).unwrap_or_default();
                        properties.collapsed = flags & 0x10 != 0;
                    }
                }
                _ => self.cell_record(&mut sheet, &record, &mut at),
            }
        }
        drawing.finish(&mut sheet);
        Ok(sheet)
    }

    /// Iteration of circular references, from the first sheet's `ITERATION`,
    /// `CALCCOUNT` and `DELTA` in whatever order they came, into the
    /// workbook's calculation settings.
    fn iteration(&mut self) {
        let find = |id| self.calc.iter().find(|r| r.0 == id).map(|r| r.1);
        if find(record::ITERATION).is_none_or(|data| u16_at(data, 0) == 0) {
            return;
        }
        let count = find(record::CALCCOUNT).map(|data| u16_at(data, 0));
        let delta = find(record::DELTA).map(|data| f64_at(data, 0));
        let settings = &mut self.book.calculation_properties;
        settings.push(("iterate".to_owned(), "1".to_owned()));
        if let Some(n) = count.filter(|&n| n > 0) {
            settings.push(("iterateCount".to_owned(), n.to_string()));
        }
        if let Some(d) = delta.filter(|d| d.is_finite() && *d > 0.0) {
            settings.push(("iterateDelta".to_owned(), d.to_string()));
        }
    }

    /// One record of the sheet's drawing: an anchor, an object, its text.
    fn drawing_record(&self, drawing: &mut Drawing, record: &Record<'_>, at: &mut usize) {
        match record.id {
            record::MSODRAWING => shape_of(record.data, drawing),
            record::OBJ => {
                drawing.caption = false;
                let picture = drawing.picture.take();
                let Some(found) = drawing.anchor.take() else {
                    return;
                };
                if let Some(control) = self.control(record.data) {
                    drawing.controls.push((found, control));
                    drawing.caption = true;
                } else if u16_at(record.data, 0) == 0x15
                    && u16_at(record.data, 4) == 0x08
                    && let Some((pib, name, description, hidden)) = picture
                    && let Some(Some(data)) = (pib as usize)
                        .checked_sub(1)
                        .and_then(|i| self.pictures.get(i))
                    && let Some(mut image) = Image::new(data.clone(), Anchor::default())
                {
                    image.name = name;
                    image.description = description;
                    image.hidden = hidden;
                    drawing.images.push((found, image));
                }
            }
            // The `TXO` after a control's `OBJ` is its caption; the
            // characters are in the `CONTINUE` that follows, after a byte
            // saying how wide they are, and the formatting runs in the next:
            // eight bytes each, the font index after the character position.
            _ if drawing.caption => {
                drawing.caption = false;
                let count = usize::from(u16_at(record.data, 10));
                let mut font = u16_at(record.data, 14);
                let mut text = None;
                if let Some(next) = record_at(self.stream, *at)
                    && next.id == record::CONTINUE
                    && count > 0
                {
                    *at = next.next;
                    let wide = next.data.first().is_some_and(|f| f & 1 != 0);
                    text = Some(read_chars(next.data, 1, count, wide).0);
                    if let Some(runs) = record_at(self.stream, *at)
                        && runs.id == record::CONTINUE
                        && runs.data.len() >= 8
                    {
                        *at = runs.next;
                        font = u16_at(runs.data, 2);
                    }
                }
                if let Some((_, control)) = drawing.controls.last_mut() {
                    control.text = text;
                    control.font = self.font_record(font).map(|f| f.font(&self.palette));
                }
            }
            _ => {}
        }
    }

    /// The form control an `OBJ` record describes, `None` for anything else
    /// (notes, pictures, charts).
    fn control(&self, data: &[u8]) -> Option<FormControl> {
        // `ftCmo` always comes first: its id, its length, then the kind.
        // fUIObj marks what Excel draws for itself: the arrows of an auto
        // filter, of a validation list, of a pivot field, which are combo
        // boxes in the file and no one's controls.
        if u16_at(data, 0) != 0x15 || u16_at(data, 8) & 0x0100 != 0 {
            return None;
        }
        let kind = ControlKind::from_biff(u16_at(data, 4))?;
        let mut control = FormControl::new(kind, Anchor::default());
        let mut at = 0;
        while let Some(head) = data.get(at..at + 4) {
            let (ft, cb) = (u16_at(head, 0), usize::from(u16_at(head, 2)));
            let body = data.get(at + 4..).unwrap_or(&[]);
            match ft {
                0x00 => break,
                // ftMacro, the link of a scroll bar or list (0x0E) and of a
                // check box or option button (0x14): the record length
                // serves as the formula's, which follows at once.
                0x04 | 0x0E | 0x14 => {
                    let formula = self.object_formula(body);
                    match ft {
                        0x04 => control.macro_name = formula,
                        _ => control.linked_cell = formula,
                    }
                }
                // ftCblsData: the check state first.
                0x0A => control.checked = Some(CheckState::from_number(u32::from(u16_at(body, 0)))),
                // ftSbs: four unused bytes, then the numbers, signed.
                0x0C => {
                    let n = |i: usize| {
                        i32::from(i16::from_le_bytes(u16_at(body, 4 + 2 * i).to_le_bytes()))
                    };
                    control.scroll = Some(ScrollValues {
                        value: n(0),
                        min: n(1),
                        max: n(2),
                        step: n(3),
                        page: n(4),
                    });
                }
                // ftLbsData runs to the end of the record whatever its
                // length says; its range formula comes first, after a length
                // of its own.
                0x13 => {
                    control.input_range = self.object_formula(body.get(2..).unwrap_or(&[]));
                    break;
                }
                _ => {}
            }
            at += 4 + cb;
        }
        // A combo box carries `ftSbs` for its list's scrolling, not a value
        // anyone sets.
        if !matches!(kind, ControlKind::Spinner | ControlKind::ScrollBar) {
            control.scroll = None;
        }
        Some(control)
    }

    /// The text of an `ObjectParsedFormula`: the token count, four unused
    /// bytes, the tokens.
    fn object_formula(&self, body: &[u8]) -> Option<String> {
        let count = usize::from(u16_at(body, 0) & 0x7FFF);
        let tokens = body.get(6..6 + count)?;
        if tokens.is_empty() {
            return None;
        }
        xls_formula::decompile(tokens, &[], Base::default(), &self.context)
    }

    /// The records that carry a value.
    fn cell_record(&mut self, sheet: &mut Worksheet, record: &Record<'a>, at: &mut usize) {
        let data = record.data;
        let (r, c) = (u16_at(data, 0), u16_at(data, 2));
        match record.id {
            record::CALCCOUNT | record::DELTA | record::ITERATION
                if self.book.sheets().is_empty() =>
            {
                self.calc.push((record.id, data));
            }
            record::BLANK => self.put(sheet, r, c, u16_at(data, 4), CellValue::Empty),
            record::MULBLANK => {
                // The record holds one `XF` per column, then the last column.
                let count = data.len().saturating_sub(6) / 2;
                for i in 0..count {
                    let xf = u16_at(data, 4 + i * 2);
                    // A run that starts near the last column would wrap round
                    // to the first; the file says nothing past the edge.
                    let Some(col) = u16::try_from(i).ok().and_then(|i| c.checked_add(i)) else {
                        break;
                    };
                    self.put(sheet, r, col, xf, CellValue::Empty);
                }
            }
            record::NUMBER => self.put(
                sheet,
                r,
                c,
                u16_at(data, 4),
                CellValue::Number(f64_at(data, 6)),
            ),
            record::RK => self.put(
                sheet,
                r,
                c,
                u16_at(data, 4),
                CellValue::Number(rk(u32_at(data, 6))),
            ),
            record::MULRK => {
                let count = data.len().saturating_sub(6) / 6;
                for i in 0..count {
                    let at = 4 + i * 6;
                    let Some(col) = u16::try_from(i).ok().and_then(|i| c.checked_add(i)) else {
                        break;
                    };
                    self.put(
                        sheet,
                        r,
                        col,
                        u16_at(data, at),
                        CellValue::Number(rk(u32_at(data, at + 2))),
                    );
                }
            }
            record::LABEL => {
                let (text, _) = unicode_string(data, 6, self.biff, self.codepage);
                self.put(sheet, r, c, u16_at(data, 4), CellValue::text(text));
            }
            // A `LABEL` with formatting runs after the text, which is how
            // BIFF5 stores rich text: its strings are not shared.
            record::RSTRING => {
                let (text, end) = unicode_string(data, 6, self.biff, self.codepage);
                let runs = rstring_runs(data, end, self.biff, &text);
                let value = self.rich_text(text, &runs);
                self.put(sheet, r, c, u16_at(data, 4), value);
            }
            record::LABELSST => {
                let index = u32_at(data, 6) as usize;
                let text = self.strings.get(index).cloned();
                let text = text.unwrap_or_else(|| CellValue::text(""));
                self.put(sheet, r, c, u16_at(data, 4), text);
            }
            record::BOOLERR => {
                let value = data.get(6).copied().unwrap_or(0);
                let is_error = data.get(7).copied().unwrap_or(0) == 1;
                let value = if is_error {
                    CellValue::Error(xls_formula::error(value))
                } else {
                    CellValue::Bool(value != 0)
                };
                self.put(sheet, r, c, u16_at(data, 4), value);
            }
            record::FORMULA => {
                let formula = self.formula(data, r, c, at);
                if let Some(area) = self.array.take() {
                    sheet.array_formulas.push(area);
                }
                let cached = self.formula_result(data, at);
                let value = match formula {
                    Some(formula) => CellValue::Formula {
                        formula,
                        cached: Some(Box::new(cached)),
                    },
                    None => cached,
                };
                self.put(sheet, r, c, u16_at(data, 4), value);
            }
            _ => {}
        }
    }

    /// The text of a formula cell, if its tokens decompile.
    ///
    /// A cell that belongs to a shared or an array formula holds a single
    /// `Exp` token naming the group's first cell. The group's own record
    /// follows the first cell's `FORMULA`, so it is picked up here as the
    /// reader passes it.
    fn formula(&mut self, data: &[u8], row: u16, col: u16, at: &mut usize) -> Option<String> {
        if let Some(next) = record_at(self.stream, *at) {
            let group = match next.id {
                record::SHRFMLA => Some((10, true)),
                record::ARRAY => Some((14, false)),
                record::TABLE => Some((0, false)),
                _ => None,
            };
            if let Some((start, relative)) = group {
                *at = next.next;
                let first = (u16_at(next.data, 0), u16::from(next.data.get(4).copied()?));
                if next.id == record::ARRAY {
                    let corner = |r: u16, c: u8| {
                        Some(CellRef::new(column(c.into()).ok()?, self::row(r).ok()?))
                    };
                    self.array = corner(first.0, next.data.get(4).copied()?)
                        .zip(corner(u16_at(next.data, 2), next.data.get(5).copied()?))
                        .map(|(a, b)| Range::new(a, b));
                }
                if next.id != record::TABLE {
                    let length = usize::from(u16_at(next.data, start - 2));
                    let tokens = next.data.get(start..start + length)?.to_vec();
                    let extra = next.data.get(start + length..).unwrap_or(&[]).to_vec();
                    self.shared.insert(first, (tokens, extra, relative));
                }
            }
        }

        let length = usize::from(u16_at(data, 20));
        let tokens = data.get(22..22 + length)?;
        let extra = data.get(22 + length..).unwrap_or(&[]);
        let base = Base {
            row: row.into(),
            col: col.into(),
        };
        if tokens.first() == Some(&0x01) {
            let first = (u16_at(tokens, 1), u16_at(tokens, 3));
            let (tokens, extra, relative) = self.shared.get(&first)?;
            // An array formula lives on its first cell; the other cells of
            // its range show their part of the result and nothing more.
            if !relative && (row, col) != first {
                return None;
            }
            return xls_formula::decompile(tokens, extra, base, &self.context);
        }
        xls_formula::decompile(tokens, extra, base, &self.context)
    }

    /// Turns the `NAME` records into defined names, now that every name is
    /// known and one may refer to another.
    fn defined_names(&mut self) {
        // The names first, since formulas refer to them by position.
        let (biff, page) = (self.biff, self.codepage);
        self.context.names = self
            .name_records
            .iter()
            .map(|data| name_text(data, biff, page))
            .collect();
        for (data, name) in self.name_records.iter().zip(&self.context.names) {
            let flags = u16_at(data, 0);
            let length = usize::from(u16_at(data, 4));
            // A name that is a function (a macro, or a function newer than
            // the format) is not a defined name.
            if flags & 0x02 != 0 || name.starts_with("_xlfn.") || length == 0 {
                continue;
            }
            let count = usize::from(data.get(3).copied().unwrap_or(0));
            // BIFF5 writes the name as bytes straight after the header; BIFF8
            // puts a width byte first and may write it in two-byte characters.
            let start = match biff {
                Biff::V5 => 14 + count,
                Biff::V8 => {
                    let wide = data.get(14).copied().unwrap_or(0) & 1 != 0;
                    15 + count * if wide { 2 } else { 1 }
                }
            };
            let Some(tokens) = data.get(start..start + length) else {
                continue;
            };
            let extra = data.get(start + length..).unwrap_or(&[]);
            let Some(formula) =
                xls_formula::decompile(tokens, extra, Base::default(), &self.context)
            else {
                continue;
            };
            let sheet = u16_at(data, 8);
            self.book.defined_names.push(DefinedName {
                name: name.clone(),
                sheet: sheet.checked_sub(1).map(usize::from),
                formula,
                hidden: flags & 0x01 != 0,
                comment: None,
            });
        }
    }

    /// The result a formula cell carries. A result of `#FFFF` in its top two
    /// bytes means the value is not a number but a flag, and a string result
    /// waits in the `STRING` record that follows.
    fn formula_result(&self, data: &[u8], at: &mut usize) -> CellValue {
        if u16_at(data, 12) != 0xFFFF {
            return CellValue::Number(f64_at(data, 6));
        }
        match data.get(6).copied().unwrap_or(3) {
            0 => {
                let Some(next) = record_at(self.stream, *at) else {
                    return CellValue::text("");
                };
                if next.id != record::STRING {
                    return CellValue::text("");
                }
                *at = next.next;
                let (text, _) = unicode_string(next.data, 0, self.biff, self.codepage);
                CellValue::text(text)
            }
            1 => CellValue::Bool(data.get(8).copied().unwrap_or(0) != 0),
            2 => CellValue::Error(xls_formula::error(data.get(8).copied().unwrap_or(0))),
            _ => CellValue::Empty,
        }
    }

    /// Puts a value on the sheet with the style its `XF` asks for.
    fn put(&mut self, sheet: &mut Worksheet, row: u16, col: u16, xf: u16, value: CellValue) {
        let (Ok(row), Ok(col)) = (self::row(row), column(col)) else {
            return;
        };
        let style = self.style_of(xf);
        let cell = sheet.entry(CellRef::new(col, row));
        cell.value = value;
        cell.style = style;
    }

    /// The style one `XF` record stands for, interned once per record.
    fn style_of(&mut self, xf: u16) -> StyleId {
        if let Some(&id) = self.style_ids.get(&xf) {
            return id;
        }
        let Some(record) = self.cell_formats.get(usize::from(xf)).copied() else {
            return StyleId::default();
        };
        let style = self.style(&record);
        let id = self.styles.intern(style);
        self.style_ids.insert(xf, id);
        id
    }

    /// Builds the style an `XF` record describes.
    fn style(&self, xf: &Xf) -> Style {
        let number_format = match self.formats.get(&xf.format) {
            Some(code) if code == "General" => NumberFormat::General,
            Some(code) => NumberFormat::Custom(code.clone()),
            None if xf.format == 0 => NumberFormat::General,
            None => NumberFormat::Builtin(xf.format),
        };
        let font_record = self.font_record(xf.font);
        let font = font_record.map_or_else(Font::default, |f| f.font(&self.palette));
        let color = |index| palette::resolve(&self.palette, index);
        let border = |style, index| Border {
            style: border_style(style),
            color: if style == 0 {
                Color::Auto
            } else {
                color(index)
            },
        };
        let diagonal_direction = match (xf.diagonal_down, xf.diagonal_up) {
            (false, false) => DiagonalDirection::None,
            (true, false) => DiagonalDirection::Down,
            (false, true) => DiagonalDirection::Up,
            (true, true) => DiagonalDirection::Both,
        };
        let pattern = fill_pattern(xf.pattern);
        Style {
            number_format,
            font,
            fill: Fill {
                pattern,
                foreground: if pattern == Pattern::None {
                    Color::Auto
                } else {
                    color(xf.pattern_foreground)
                },
                background: if pattern == Pattern::None {
                    Color::Auto
                } else {
                    color(xf.pattern_background)
                },
            },
            borders: Borders {
                left: border(xf.left, xf.left_color),
                right: border(xf.right, xf.right_color),
                top: border(xf.top, xf.top_color),
                bottom: border(xf.bottom, xf.bottom_color),
                diagonal: if diagonal_direction == DiagonalDirection::None {
                    Border::default()
                } else {
                    border(xf.diagonal, xf.diagonal_color)
                },
                diagonal_direction,
            },
            alignment: Alignment {
                horizontal: match xf.horizontal {
                    1 => HorizontalAlign::Left,
                    2 => HorizontalAlign::Center,
                    3 => HorizontalAlign::Right,
                    4 => HorizontalAlign::Fill,
                    5 => HorizontalAlign::Justify,
                    6 => HorizontalAlign::CenterContinuous,
                    7 => HorizontalAlign::Distributed,
                    _ => HorizontalAlign::General,
                },
                vertical: match xf.vertical {
                    0 => VerticalAlign::Top,
                    1 => VerticalAlign::Center,
                    3 => VerticalAlign::Justify,
                    4 => VerticalAlign::Distributed,
                    _ => VerticalAlign::Bottom,
                },
                wrap_text: xf.wrap,
                shrink_to_fit: xf.shrink,
                indent: xf.indent,
                // BIFF8 counts rotation exactly the way xlsx does: 0 to 90
                // up, 91 to 180 down, 255 stacked.
                text_rotation: u32::from(xf.rotation),
                reading_order: xf.reading_order,
            },
            protection: Protection {
                // Locked is the default, so only its absence is worth saying.
                locked: if xf.locked {
                    ProtectionState::Inherit
                } else {
                    ProtectionState::Off
                },
                hidden: if xf.hidden {
                    ProtectionState::On
                } else {
                    ProtectionState::Inherit
                },
            },
            checkbox: false,
        }
    }
}

/// An `XF` record, unpacked.
///
/// The record is twenty bytes: the font and format indices, then protection,
/// alignment and a flags byte, then two double words and a word of bitfields
/// for the borders and the fill.
#[derive(Debug, Clone, Copy, Default)]
#[expect(
    clippy::struct_excessive_bools,
    reason = "each bool is one bit of the record, named after it"
)]
struct Xf {
    /// Index into the fonts, with 4 skipped.
    font: u16,
    /// Index into the number formats, spelled out by `FORMAT` or built in.
    format: u16,
    locked: bool,
    hidden: bool,
    horizontal: u8,
    wrap: bool,
    vertical: u8,
    rotation: u8,
    /// Indent in character widths, the low nibble of the alignment byte.
    indent: u32,
    shrink: bool,
    reading_order: u32,
    left: u8,
    right: u8,
    top: u8,
    bottom: u8,
    diagonal: u8,
    left_color: u16,
    right_color: u16,
    top_color: u16,
    bottom_color: u16,
    diagonal_color: u16,
    diagonal_down: bool,
    diagonal_up: bool,
    pattern: u8,
    pattern_foreground: u16,
    pattern_background: u16,
}

impl Xf {
    /// Unpacks the record's data.
    ///
    /// BIFF5 packs the same record into sixteen bytes instead of twenty, and
    /// packs it differently: the font, the format, the protection flags and
    /// the alignment sit where BIFF8 puts them, and everything past that -
    /// the fill and the four borders - moves.
    fn parse(data: &[u8], biff: Biff) -> Self {
        if biff == Biff::V5 {
            return Self::parse_biff5(data);
        }
        let byte = |at: usize| data.get(at).copied().unwrap_or(0);
        let protection = u16_at(data, 4);
        let align = byte(6);
        let options = byte(8);
        let sides = u32_at(data, 10);
        let more = u32_at(data, 14);
        let colors = u16_at(data, 18);
        #[expect(
            clippy::cast_possible_truncation,
            reason = "every field is masked to its width first"
        )]
        let bits = |value: u32, shift: u32, mask: u32| ((value >> shift) & mask) as u16;
        let nibble = |value: u32, shift: u32| ((value >> shift) & 0x0F) as u8;
        Self {
            font: u16_at(data, 0),
            format: u16_at(data, 2),
            locked: protection & 0x01 != 0,
            hidden: protection & 0x02 != 0,
            horizontal: align & 0x07,
            wrap: align & 0x08 != 0,
            vertical: (align >> 4) & 0x07,
            rotation: byte(7),
            // Byte 8 packs the indent into its low four bits, then
            // shrink-to-fit, then the reading order in the top two.
            indent: u32::from(options & 0x0F),
            shrink: options & 0x10 != 0,
            reading_order: u32::from(options >> 6),
            left: nibble(sides, 0),
            right: nibble(sides, 4),
            top: nibble(sides, 8),
            bottom: nibble(sides, 12),
            left_color: bits(sides, 16, 0x7F),
            right_color: bits(sides, 23, 0x7F),
            diagonal_down: sides & (1 << 30) != 0,
            diagonal_up: sides & (1 << 31) != 0,
            top_color: bits(more, 0, 0x7F),
            bottom_color: bits(more, 7, 0x7F),
            diagonal_color: bits(more, 14, 0x7F),
            diagonal: nibble(more, 21),
            pattern: ((more >> 26) & 0x3F) as u8,
            pattern_foreground: colors & 0x7F,
            pattern_background: (colors >> 7) & 0x7F,
        }
    }

    /// The sixteen-byte record Excel 5 and 95 write.
    ///
    /// Two words hold what BIFF8 spreads over three: the fill and the bottom
    /// border in the first, the other three borders in the second. A diagonal
    /// border has no place in it - BIFF5 has none.
    fn parse_biff5(data: &[u8]) -> Self {
        let byte = |at: usize| data.get(at).copied().unwrap_or(0);
        let protection = u16_at(data, 4);
        let align = byte(6);
        let fill = u32_at(data, 8);
        let sides = u32_at(data, 12);
        #[expect(
            clippy::cast_possible_truncation,
            reason = "every field is masked to its width first"
        )]
        let bits = |value: u32, shift: u32, mask: u32| ((value >> shift) & mask) as u16;
        #[expect(
            clippy::cast_possible_truncation,
            reason = "every field is masked to its width first"
        )]
        let small = |value: u32, shift: u32, mask: u32| ((value >> shift) & mask) as u8;
        Self {
            font: u16_at(data, 0),
            format: u16_at(data, 2),
            locked: protection & 0x01 != 0,
            hidden: protection & 0x02 != 0,
            horizontal: align & 0x07,
            wrap: align & 0x08 != 0,
            vertical: (align >> 4) & 0x07,
            rotation: match byte(7) & 0x03 {
                // BIFF5 has four orientations rather than an angle.
                1 => 255,
                2 => 90,
                3 => 180,
                _ => 0,
            },
            indent: 0,
            shrink: false,
            reading_order: 0,
            left: small(sides, 3, 0x07),
            right: small(sides, 6, 0x07),
            top: small(sides, 0, 0x07),
            bottom: small(fill, 22, 0x07),
            diagonal: 0,
            left_color: bits(sides, 16, 0x7F),
            right_color: bits(sides, 23, 0x7F),
            top_color: bits(sides, 9, 0x7F),
            bottom_color: bits(fill, 25, 0x7F),
            diagonal_color: 0,
            diagonal_down: false,
            diagonal_up: false,
            pattern: small(fill, 16, 0x3F),
            pattern_foreground: bits(fill, 0, 0x7F),
            pattern_background: bits(fill, 7, 0x7F),
        }
    }
}

/// A `FONT` record, kept with its colour as a palette index.
#[derive(Debug, Clone, Default)]
struct FontRecord {
    height: u16,
    italic: bool,
    strike: bool,
    color: u16,
    weight: u16,
    escapement: u16,
    underline: u8,
    family: u8,
    charset: u8,
    name: String,
}

impl FontRecord {
    fn parse(data: &[u8], biff: Biff, page: u16) -> Self {
        let flags = u16_at(data, 2);
        Self {
            height: u16_at(data, 0),
            italic: flags & 0x02 != 0,
            strike: flags & 0x08 != 0,
            color: u16_at(data, 4),
            weight: u16_at(data, 6),
            escapement: u16_at(data, 8),
            underline: data.get(10).copied().unwrap_or(0),
            family: data.get(11).copied().unwrap_or(0),
            charset: data.get(12).copied().unwrap_or(0),
            name: short_string(data, 14, biff, page),
        }
    }

    /// The font, with its colour looked up in the palette.
    fn font(&self, palette: &[u32; 56]) -> Font {
        Font {
            name: self.name.clone(),
            // Twips are twentieths of a point; the model keeps hundredths.
            size: u32::from(self.height) * 5,
            // Excel writes 700 for bold and 400 for regular; anything from
            // 600 up reads as bold the way it draws it.
            bold: self.weight >= 600,
            italic: self.italic,
            underline: match self.underline {
                0x01 => Underline::Single,
                0x02 => Underline::Double,
                0x21 => Underline::SingleAccounting,
                0x22 => Underline::DoubleAccounting,
                _ => Underline::None,
            },
            strike: self.strike,
            color: palette::resolve(palette, self.color),
            script: match self.escapement {
                1 => Script::Superscript,
                2 => Script::Subscript,
                _ => Script::Baseline,
            },
            family: (self.family != 0).then_some(u32::from(self.family)),
            charset: (self.charset != 0).then_some(u32::from(self.charset)),
            scheme: None,
        }
    }
}

/// A BIFF line style as the model names it.
fn border_style(value: u8) -> BorderStyle {
    BorderStyle::parse(match value {
        1 => "thin",
        2 => "medium",
        3 => "dashed",
        4 => "dotted",
        5 => "thick",
        6 => "double",
        7 => "hair",
        8 => "mediumDashed",
        9 => "dashDot",
        // `slantDashDot` has no xlsx name of its own in the model; the medium
        // dash-dot is the line that looks most like it.
        10 | 13 => "mediumDashDot",
        11 => "dashDotDot",
        12 => "mediumDashDotDot",
        _ => "none",
    })
}

/// A BIFF fill pattern as the model names it.
fn fill_pattern(value: u8) -> Pattern {
    Pattern::parse(match value {
        1 => "solid",
        2 => "mediumGray",
        3 => "darkGray",
        4 => "lightGray",
        5 => "darkHorizontal",
        6 => "darkVertical",
        7 => "darkDown",
        8 => "darkUp",
        9 => "darkGrid",
        10 => "darkTrellis",
        11 => "lightHorizontal",
        12 => "lightVertical",
        13 => "lightDown",
        14 => "lightUp",
        15 => "lightGrid",
        16 => "lightTrellis",
        17 => "gray125",
        18 => "gray0625",
        _ => "none",
    })
}

/// The cell a row and a column number name.
fn cell_ref(col: u16, row: u16) -> Result<CellRef> {
    Ok(CellRef::new(column(col)?, self::row(row)?))
}

/// A `PANE`: the split in cells when frozen and in twips when not, the first
/// cell of the bottom-right pane and the active one.
fn pane(data: &[u8], window: u16) -> Pane {
    Pane {
        x_split: u32::from(u16_at(data, 0)),
        y_split: u32::from(u16_at(data, 2)),
        top_left_cell: cell_ref(u16_at(data, 6), u16_at(data, 4)).ok(),
        active_pane: pane_position(data.get(8).copied()),
        // Bit 3 freezes, bit 8 takes away the split bar to drag.
        state: match (window & 0x0008 != 0, window & 0x0100 != 0) {
            (false, _) => PaneState::Split,
            (true, false) => PaneState::FrozenSplit,
            (true, true) => PaneState::Frozen,
        },
    }
}

/// Which pane a number names.
fn pane_position(value: Option<u8>) -> PanePosition {
    match value {
        Some(1) => PanePosition::TopRight,
        Some(2) => PanePosition::BottomLeft,
        Some(3) => PanePosition::TopLeft,
        _ => PanePosition::BottomRight,
    }
}

/// A `SELECTION`: the pane, the cursor, then the areas - two rows and two
/// one-byte columns each.
fn selection(data: &[u8], split: bool) -> Selection {
    let count = usize::from(u16_at(data, 7));
    let sqref = (0..count)
        .map_while(|i| {
            let at = 9 + i * 6;
            let (first, last) = (data.get(at + 4)?, data.get(at + 5)?);
            Some(Range::new(
                cell_ref(u16::from(*first), u16_at(data, at)).ok()?,
                cell_ref(u16::from(*last), u16_at(data, at + 2)).ok()?,
            ))
        })
        .collect();
    Selection {
        // An unsplit sheet has one selection, and xlsx names no pane for it.
        pane: split.then(|| pane_position(data.first().copied())),
        active_cell: cell_ref(u16_at(data, 3), u16_at(data, 1)).ok(),
        sqref,
    }
}

/// Whether a selection says no more than the default: the cursor on A1 and
/// that one cell selected.
fn is_corner(selection: &Selection) -> bool {
    let Ok(corner) = cell_ref(0, 0) else {
        return false;
    };
    selection.active_cell == Some(corner)
        && selection
            .sqref
            .iter()
            .all(|range| range.start == corner && range.end == corner)
}

/// A BIFF row number, which is zero-based.
fn row(value: u16) -> Result<Row> {
    Row::from_one_based(u64::from(value) + 1)
}

/// A BIFF column number, which is zero-based.
fn column(value: u16) -> Result<Col> {
    Col::from_one_based(u64::from(value) + 1)
}

/// The name a `NAME` record defines. A built-in name is stored as a single
/// character code and spelled with the `_xlnm.` prefix xlsx gives it.
fn name_text(data: &[u8], biff: Biff, page: u16) -> String {
    let count = usize::from(data.get(3).copied().unwrap_or(0));
    let text = match biff {
        Biff::V5 => bytes_string(data, 14, count, page),
        Biff::V8 => {
            let wide = data.get(14).copied().unwrap_or(0) & 1 != 0;
            read_chars(data, 15, count, wide).0
        }
    };
    if u16_at(data, 0) & 0x20 == 0 {
        return text;
    }
    let builtin = match text.chars().next().map_or(0xFF, u32::from) {
        0x00 => "Consolidate_Area",
        0x01 => "Auto_Open",
        0x02 => "Auto_Close",
        0x03 => "Extract",
        0x04 => "Database",
        0x05 => "Criteria",
        0x06 => "Print_Area",
        0x07 => "Print_Titles",
        0x08 => "Recorder",
        0x09 => "Data_Form",
        0x0A => "Auto_Activate",
        0x0B => "Auto_Deactivate",
        0x0C => "Sheet_Title",
        0x0D => "_FilterDatabase",
        _ => return text,
    };
    format!("_xlnm.{builtin}")
}

/// Where the records go on after a substream whose `BOF` ends at `at`,
/// those inside it included.
fn after_substream(stream: &[u8], mut at: usize) -> usize {
    let mut depth = 1;
    while depth > 0
        && let Some(record) = record_at(stream, at)
    {
        at = record.next;
        match record.id {
            record::BOF => depth += 1,
            record::EOF => depth -= 1,
            _ => {}
        }
    }
    at
}

/// A `SUPBOOK` record: this workbook, an add-in, or another file with the
/// names of its sheets. Another file is also a link of the workbook, the
/// `ordinal`-th, whose cache the `CRN` records after it fill.
fn supbook(data: &[u8], ordinal: usize) -> (Book, Option<ExternalBook>) {
    let sheets = usize::from(u16_at(data, 0));
    let (kind, link) = match u16_at(data, 2) {
        0x0401 => (BookKind::Internal, None),
        0x3A01 => (BookKind::AddIn, None),
        _ => {
            let (path, mut at) = unicode_string(data, 2, Biff::V8, codepage::UTF16);
            let mut names = Vec::with_capacity(sheets.min(1024));
            for _ in 0..sheets {
                if at >= data.len() {
                    break;
                }
                let (name, next) = unicode_string(data, at, Biff::V8, codepage::UTF16);
                names.push(name);
                at = next;
            }
            let link = ExternalBook {
                path: Some(decode_path(&path)),
                sheets: names
                    .iter()
                    .map(|name| ExternalSheet {
                        name: name.clone(),
                        cells: BTreeMap::new(),
                    })
                    .collect(),
            };
            let kind = BookKind::External {
                ordinal,
                sheets: names,
            };
            (kind, Some(link))
        }
    };
    let book = Book {
        kind,
        names: Vec::new(),
    };
    (book, link)
}

/// One `CRN` record: a run of cached cells on one row of a linked sheet,
/// each value tagged as in a constant array.
fn cached_row(data: &[u8], cells: &mut BTreeMap<(Row, Col), CellValue>) {
    let (last, first) = (data.first().copied(), data.get(1).copied());
    let (Some(last), Some(first)) = (last, first) else {
        return;
    };
    let Ok(row) = row(u16_at(data, 2)) else {
        return;
    };
    let mut at = 4;
    for index in first..=last {
        let (Some(&tag), Ok(col)) = (data.get(at), column(u16::from(index))) else {
            return;
        };
        let value = match tag {
            0x01 => CellValue::Number(f64_at(data, at + 1)),
            0x02 => {
                let (text, next) = unicode_string(data, at + 1, Biff::V8, codepage::UTF16);
                at = next;
                cells.insert((row, col), CellValue::text(text));
                continue;
            }
            0x04 => CellValue::Bool(data.get(at + 1).is_some_and(|b| *b != 0)),
            0x10 => CellValue::Error(xls_formula::error(data.get(at + 1).copied().unwrap_or(0))),
            _ => CellValue::Empty,
        };
        at += 9;
        if value != CellValue::Empty {
            cells.insert((row, col), value);
        }
    }
}

/// The path of a linked file, from the way BIFF encodes it. A leading `\x01`
/// says the path is encoded; after it, control characters say where it is
/// rooted (`\x01` and a drive letter, or `@` for a share; `\x02` the root of
/// this file's drive; `\x04` up a folder) and `\x03` separates the folders.
/// What xlsx writes for the same link: `file:///` before a drive or a share,
/// any other path as it stands.
fn decode_path(path: &str) -> String {
    let Some(encoded) = path.strip_prefix('\u{1}') else {
        return path.to_owned();
    };
    let mut chars = encoded.chars();
    let mut out = String::new();
    let mut absolute = false;
    while let Some(c) = chars.next() {
        match c {
            '\u{1}' => match chars.next() {
                Some('@') => out.push_str("\\\\"),
                Some(drive) => {
                    out.push(drive);
                    out.push_str(":\\");
                    absolute = true;
                }
                None => {}
            },
            '\u{2}' | '\u{3}' => out.push('\\'),
            '\u{4}' => out.push_str("..\\"),
            // A URL, after a character that counts it.
            '\u{5}' => {
                chars.next();
            }
            // Excel's own folders (startup, alternate startup, library):
            // nothing outside Excel can say where they are.
            '\u{6}'..='\u{8}' => {}
            c => out.push(c),
        }
    }
    if absolute || out.starts_with("\\\\") {
        format!("file:///{out}")
    } else {
        out
    }
}

/// An `RK` number: a float squeezed into four bytes, either as the top half of
/// a double or as a 30-bit integer, in either case optionally divided by 100.
fn rk(value: u32) -> f64 {
    let number = if value & 0x02 != 0 {
        // A signed 30-bit integer, sign included in the shift.
        #[expect(clippy::cast_possible_wrap)]
        f64::from((value as i32) >> 2)
    } else {
        f64::from_bits(u64::from(value & 0xFFFF_FFFC) << 32)
    };
    if value & 0x01 != 0 {
        number / 100.0
    } else {
        number
    }
}

/// A string with a one-byte character count, as `BOUNDSHEET` writes it.
///
/// BIFF8 puts a width byte between the count and the text; BIFF5 has none,
/// every character being one byte of the workbook's code page.
fn short_string(data: &[u8], at: usize, biff: Biff, page: u16) -> String {
    let count = usize::from(data.get(at).copied().unwrap_or(0));
    match biff {
        Biff::V5 => bytes_string(data, at + 1, count, page),
        Biff::V8 => {
            let wide = data.get(at + 1).copied().unwrap_or(0) & 1 != 0;
            read_chars(data, at + 2, count, wide).0
        }
    }
}

/// A string with a two-byte character count, as `LABEL` and `STRING` write it.
/// Returns the text and where it ends.
fn unicode_string(data: &[u8], at: usize, biff: Biff, page: u16) -> (String, usize) {
    let count = usize::from(u16_at(data, at));
    match biff {
        Biff::V5 => (bytes_string(data, at + 2, count, page), at + 2 + count),
        Biff::V8 => {
            let wide = data.get(at + 2).copied().unwrap_or(0) & 1 != 0;
            read_chars(data, at + 3, count, wide)
        }
    }
}

/// The formatting runs after the text of an `RSTRING`, as (byte offset into
/// the text, font index). BIFF5 counts them in a byte and gives each two
/// bytes; BIFF8 a word and four.
fn rstring_runs(data: &[u8], at: usize, biff: Biff, text: &str) -> Vec<(usize, u16)> {
    let (count, first, width) = match biff {
        Biff::V5 => (usize::from(data.get(at).copied().unwrap_or(0)), at + 1, 2),
        Biff::V8 => (usize::from(u16_at(data, at)), at + 2, 4),
    };
    let chars: Vec<usize> = text
        .char_indices()
        .map(|(i, _)| i)
        .chain([text.len()])
        .collect();
    (0..count)
        .map_while(|i| {
            let at = first + i * width;
            data.get(at + width - 1)?;
            let (ich, font) = match biff {
                Biff::V5 => (usize::from(data[at]), u16::from(data[at + 1])),
                Biff::V8 => (usize::from(u16_at(data, at)), u16_at(data, at + 2)),
            };
            Some((chars.get(ich).copied().unwrap_or(text.len()), font))
        })
        .collect()
}

/// Text one byte per character, the way BIFF5 writes it, in `page`.
fn bytes_string(data: &[u8], at: usize, count: usize, page: u16) -> String {
    let end = at.saturating_add(count).min(data.len());
    codepage::decode(page, data.get(at..end).unwrap_or(&[]))
}

/// Characters, either one byte each in the Latin-1 half of CP1252 or two bytes
/// each in UTF-16. Returns the text and where it ends.
fn read_chars(data: &[u8], at: usize, count: usize, wide: bool) -> (String, usize) {
    let mut units = Vec::with_capacity(count.min(1 << 16));
    let mut pos = at;
    for _ in 0..count {
        if wide {
            units.push(u16_at(data, pos));
            pos += 2;
        } else {
            match data.get(pos) {
                Some(&b) => units.push(u16::from(b)),
                None => break,
            }
            pos += 1;
        }
        if pos > data.len() {
            break;
        }
    }
    let text = char::decode_utf16(units)
        .map(|c| c.unwrap_or(char::REPLACEMENT_CHARACTER))
        .collect();
    (text, pos)
}

/// One string of the shared table, which may be cut in half by a `CONTINUE`
/// record and go on in the other width. Returns the text, its formatting
/// runs as (byte offset into the text, font index), and where it ends.
///
/// The cut lands anywhere, the middle of a character included: the byte after
/// the break says how the rest is written, and a two-byte character whose
/// first half sat in the previous record takes its second half after that
/// byte. Reading a byte at a time rather than a character at a time is what
/// keeps that case straight.
fn sst_string(data: &[u8], at: usize, breaks: &[usize]) -> Option<(String, RunStarts, usize)> {
    let count = usize::from(u16_at(data, at));
    let flags = data.get(at + 2).copied()?;
    let mut pos = at + 3;
    let rich_runs = if flags & 0x08 != 0 {
        let runs = usize::from(u16_at(data, pos));
        pos += 2;
        runs
    } else {
        0
    };
    let extended = if flags & 0x04 != 0 {
        let length = u32_at(data, pos) as usize;
        pos += 4;
        length
    } else {
        0
    };

    let mut wide = flags & 0x01 != 0;
    let mut units = Vec::with_capacity(count.min(1 << 16));
    // The string is read forwards a byte at a time, so the next break to
    // watch for only moves on: one search per string, not one per byte.
    let mut next = breaks.partition_point(|&b| b < pos);
    for _ in 0..count {
        // A break right where a character starts sets the width of that
        // character; one inside it sets the width of the next.
        skip_break(data, &mut pos, breaks, &mut next, &mut wide);
        let here = wide;
        let low = take_byte(data, &mut pos, breaks, &mut next, &mut wide)?;
        let high = if here {
            take_byte(data, &mut pos, breaks, &mut next, &mut wide)?
        } else {
            0
        };
        units.push(u16::from_le_bytes([low, high]));
    }
    let text: String = char::decode_utf16(units)
        .map(|c| c.unwrap_or(char::REPLACEMENT_CHARACTER))
        .collect();
    // The runs follow the characters: where each starts, in characters, and
    // its font. A `CONTINUE` inside them adds no flag byte, so they are read
    // straight through. The far-eastern extras after them are skipped.
    let byte_at = super::utf16_offsets(&text);
    let runs = (0..rich_runs)
        .map(|i| {
            let at = pos + i * 4;
            let ich = usize::from(u16_at(data, at));
            let offset = byte_at.get(ich).copied().unwrap_or(text.len());
            (offset, u16_at(data, at + 2))
        })
        .collect();
    pos = pos.saturating_add(rich_runs * 4).saturating_add(extended);
    Some((text, runs, pos))
}

/// Where the formatting runs of a string start - a byte offset into its text -
/// and the font index of each.
type RunStarts = Vec<(usize, u16)>;

/// Steps over the flag byte a `CONTINUE` record opens with, taking the width
/// from it. `next` is the first break not yet behind `pos`.
fn skip_break(data: &[u8], pos: &mut usize, breaks: &[usize], next: &mut usize, wide: &mut bool) {
    // An empty `CONTINUE` leaves two breaks at one place; the loop steps
    // past whichever are already behind.
    while breaks.get(*next).is_some_and(|&b| b < *pos) {
        *next += 1;
    }
    if breaks.get(*next) == Some(pos) {
        *wide = data.get(*pos).copied().unwrap_or(0) & 1 != 0;
        *pos += 1;
        *next += 1;
    }
}

/// One byte of a shared string, stepping over a flag byte first.
fn take_byte(
    data: &[u8],
    pos: &mut usize,
    breaks: &[usize],
    next: &mut usize,
    wide: &mut bool,
) -> Option<u8> {
    skip_break(data, pos, breaks, next, wide);
    let byte = data.get(*pos).copied()?;
    *pos += 1;
    Some(byte)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The encoded path of a linked book: a drive, the root of this file's
    /// drive, a folder up, a share, and a name that is not encoded at all.
    #[test]
    fn a_linked_book_s_path_is_decoded() {
        assert_eq!(
            decode_path("\u{1}\u{1}Cwork\u{3}prices.xls"),
            "file:///C:\\work\\prices.xls"
        );
        assert_eq!(decode_path("\u{1}\u{2}TCM\u{3}a.xls"), "\\TCM\\a.xls");
        assert_eq!(decode_path("\u{1}\u{4}b\u{3}a.xls"), "..\\b\\a.xls");
        assert_eq!(
            decode_path("\u{1}\u{1}@srv\u{3}share\u{3}a.xls"),
            "file:///\\\\srv\\share\\a.xls"
        );
        assert_eq!(decode_path("a.xls"), "a.xls");
    }

    /// A `CRN` record holds a row of cached cells, each tagged by its type;
    /// an empty one takes its slot and leaves no cell.
    #[test]
    fn a_crn_record_caches_a_row_of_values() {
        let mut data = vec![4, 0, 2, 0]; // columns A..E, row 3
        data.push(0x01);
        data.extend(2.5f64.to_le_bytes());
        data.push(0x02);
        data.extend([2, 0, 0]);
        data.extend(b"hi");
        data.push(0x04);
        data.extend([1, 0, 0, 0, 0, 0, 0, 0]);
        data.push(0x10);
        data.extend([0x17, 0, 0, 0, 0, 0, 0, 0]);
        data.push(0x00);
        data.extend([0; 8]);
        let mut cells = BTreeMap::new();
        cached_row(&data, &mut cells);
        let at = |a: &str| {
            let a = crate::CellRef::parse(a).unwrap();
            (a.row, a.col)
        };
        assert_eq!(cells.len(), 4);
        assert_eq!(cells[&at("A3")], CellValue::Number(2.5));
        assert_eq!(cells[&at("B3")], CellValue::text("hi"));
        assert_eq!(cells[&at("C3")], CellValue::Bool(true));
        assert_eq!(
            cells[&at("D3")],
            CellValue::Error(crate::error::CellError::Ref)
        );
    }

    /// Found by fuzzing: a run of numbers starting at the last column
    /// overflowed the column counter.
    #[test]
    fn a_run_of_cells_past_the_last_column_stops_at_the_edge() {
        let mut globals = Vec::new();
        push(&mut globals, record::BOF, &[0x00, 0x06, 0x05, 0x00]);
        let boundsheet_at = globals.len() + 4;
        push(
            &mut globals,
            record::BOUNDSHEET,
            &[0, 0, 0, 0, 0, 0, 1, 0, b'S'],
        );
        push(&mut globals, record::EOF, &[]);
        let start = u32::try_from(globals.len()).unwrap();
        globals[boundsheet_at..boundsheet_at + 4].copy_from_slice(&start.to_le_bytes());
        push(&mut globals, record::BOF, &[0x00, 0x06, 0x10, 0x00]);
        // MULRK on row 0 from column 0xFFFE, three values, then the last column.
        let mut mulrk = vec![0, 0, 0xFE, 0xFF];
        for _ in 0..3 {
            mulrk.extend_from_slice(&[0, 0, 0x02, 0x01, 0, 0]);
        }
        mulrk.extend_from_slice(&[0x00, 0x01]);
        push(&mut globals, record::MULRK, &mulrk);
        let mut mulblank = vec![1, 0, 0xFE, 0xFF, 0, 0, 0, 0, 0, 0];
        mulblank.extend_from_slice(&[0x00, 0x01]);
        push(&mut globals, record::MULBLANK, &mulblank);
        push(&mut globals, record::EOF, &[]);
        assert!(Reader::new(&globals).read().is_ok());
    }

    #[test]
    fn rk_numbers_decode_all_four_ways() {
        assert!(
            (rk(0x3FF0_0000) - 1.0).abs() < f64::EPSILON,
            "a double's top half"
        );
        assert!(
            (rk(0x3FF0_0001) - 0.01).abs() < f64::EPSILON,
            "the same, hundredths"
        );
        assert!((rk(0x0000_0102) - 64.0).abs() < f64::EPSILON, "an integer");
        assert!(
            (rk(0x0000_0103) - 0.64).abs() < f64::EPSILON,
            "an integer in hundredths"
        );
        assert!(
            (rk(0xFFFF_FFFE) - -1.0).abs() < f64::EPSILON,
            "a negative integer"
        );
    }

    /// The case that a page of documentation does not mention and every real
    /// file contains: a `CONTINUE` record cuts a string in half, and the cut
    /// falls between the two bytes of one character.
    #[test]
    fn a_shared_string_survives_a_break_inside_a_character() {
        // cch 3, flags 1 (wide), then "аб" and the low byte of "в".
        let mut data = vec![3, 0, 0x01, 0x30, 0x04, 0x31, 0x04, 0x32];
        let boundary = data.len();
        // The continuation opens with its own flags byte, then the high byte.
        data.extend_from_slice(&[0x01, 0x04]);
        let (text, _, end) = sst_string(&data, 0, &[boundary]).expect("the string parses");
        assert_eq!(text, "абв");
        assert_eq!(end, data.len());
    }

    #[test]
    fn a_shared_string_can_change_width_at_a_break() {
        // Three wide characters, then a continuation that goes on in one byte.
        let mut data = vec![4, 0, 0x01, 0x30, 0x04, 0x31, 0x04, 0x32, 0x04];
        let boundary = data.len();
        data.extend_from_slice(&[0x00, b'x']);
        let (text, _, _) = sst_string(&data, 0, &[boundary]).expect("the string parses");
        assert_eq!(text, "абвx");
    }

    /// Breaks are tracked forwards, not searched: an empty `CONTINUE` puts
    /// two at one place, and the one after it must still be seen.
    #[test]
    fn a_shared_string_crosses_an_empty_continuation_and_another_break() {
        // "ab" narrow, an empty record, then a wide "в", then narrow "c".
        let mut data = vec![4, 0, 0x00, b'a', b'b'];
        let first = data.len();
        data.extend_from_slice(&[0x01, 0x32, 0x04]);
        let second = data.len();
        data.extend_from_slice(&[0x00, b'c']);
        let breaks = [first, first, second];
        let (text, _, end) = sst_string(&data, 0, &breaks).expect("the string parses");
        assert_eq!(text, "abвc");
        assert_eq!(end, data.len());
    }

    fn push(out: &mut Vec<u8>, id: u16, data: &[u8]) {
        out.extend_from_slice(&id.to_le_bytes());
        out.extend_from_slice(&u16::try_from(data.len()).unwrap().to_le_bytes());
        out.extend_from_slice(data);
    }

    fn formula(row: u8, col: u8, result: f64, tokens: &[u8]) -> Vec<u8> {
        let mut data = vec![row, 0, col, 0, 0, 0];
        data.extend_from_slice(&result.to_le_bytes());
        data.extend_from_slice(&[0x08, 0, 0, 0, 0, 0]);
        data.extend_from_slice(&u16::try_from(tokens.len()).unwrap().to_le_bytes());
        data.extend_from_slice(tokens);
        data
    }

    #[cfg(feature = "write")]
    /// A chart on a sheet is a substream inside the sheet's: the cells in it
    /// are the cache of its series, and its `EOF` does not end the sheet.
    #[test]
    fn a_chart_on_a_sheet_neither_adds_cells_nor_ends_it() {
        let mut globals = Vec::new();
        push(&mut globals, record::BOF, &[0x00, 0x06, 0x05, 0x00]);
        let boundsheet_at = globals.len() + 4;
        // The byte after the position: a hidden sheet.
        let boundsheet = [0, 0, 0, 0, 1, 0, 4, 0, b'M', b'a', b'i', b'n'];
        push(&mut globals, record::BOUNDSHEET, &boundsheet);
        push(&mut globals, record::EOF, &[]);
        let start = u32::try_from(globals.len()).unwrap();
        globals[boundsheet_at..boundsheet_at + 4].copy_from_slice(&start.to_le_bytes());

        let number = |row: u8| {
            let mut data = vec![row, 0, 0, 0, 0, 0];
            data.extend_from_slice(&7.0f64.to_le_bytes());
            data
        };
        push(&mut globals, record::BOF, &[0x00, 0x06, 0x10, 0x00]);
        push(&mut globals, record::NUMBER, &number(0));
        push(&mut globals, record::BOF, &[0x00, 0x06, 0x20, 0x00]);
        push(&mut globals, record::NUMBER, &number(1));
        push(&mut globals, record::EOF, &[]);
        push(
            &mut globals,
            record::MERGEDCELLS,
            &[1, 0, 4, 0, 5, 0, 0, 0, 1, 0],
        );
        push(&mut globals, record::EOF, &[]);

        let book = read_xls_from(&crate::writer::ole::streams(&[("Workbook", &globals)])).unwrap();
        let sheet = book.sheet(0).unwrap();
        assert_eq!(sheet.iter().count(), 1);
        assert_eq!(sheet.merges[0].to_string(), "A5:B6");
        assert_eq!(sheet.visibility, SheetVisibility::Hidden);
    }

    /// A shared formula, an array formula and a defined name, the three
    /// things a formula cell or a name reaches outside its own record for.
    #[test]
    fn shared_and_array_formulas_and_names_read_back_as_text() {
        let mut globals = Vec::new();
        push(&mut globals, record::BOF, &[0x00, 0x06, 0x05, 0x00]);
        push(&mut globals, record::SUPBOOK, &[1, 0, 0x01, 0x04]);
        push(&mut globals, record::EXTERNSHEET, &[1, 0, 0, 0, 0, 0, 0, 0]);
        // NAME "Rate" = Main!$A$1, through a Ref3d.
        let mut name = vec![0, 0, 0, 4, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
        name.extend_from_slice(b"Rate");
        name.extend_from_slice(&[0x3A, 0, 0, 0, 0, 0, 0]);
        push(&mut globals, record::NAME, &name);
        let boundsheet_at = globals.len() + 4;
        push(
            &mut globals,
            record::BOUNDSHEET,
            &[0, 0, 0, 0, 0, 0, 4, 0, b'M', b'a', b'i', b'n'],
        );
        push(&mut globals, record::EOF, &[]);
        let start = u32::try_from(globals.len()).unwrap();
        globals[boundsheet_at..boundsheet_at + 4].copy_from_slice(&start.to_le_bytes());

        let mut sheet = Vec::new();
        push(&mut sheet, record::BOF, &[0x00, 0x06, 0x10, 0x00]);
        let exp = [0x01, 1, 0, 0, 0];
        push(&mut sheet, record::FORMULA, &formula(1, 0, 2.0, &exp));
        // A2:A3 share RefN(row -1, same column) * Int 2.
        let mut shared = vec![1, 0, 2, 0, 0, 0, 0, 2, 9, 0];
        shared.extend_from_slice(&[0x4C, 0xFF, 0xFF, 0x00, 0xC0, 0x1E, 2, 0, 0x05]);
        push(&mut sheet, record::SHRFMLA, &shared);
        push(&mut sheet, record::FORMULA, &formula(2, 0, 4.0, &exp));
        // B1:B2 hold one array formula, `Rate`.
        let array_exp = [0x01, 0, 0, 1, 0];
        push(&mut sheet, record::FORMULA, &formula(0, 1, 1.0, &array_exp));
        let mut array = vec![0, 0, 1, 0, 1, 1, 0, 0, 0, 0, 0, 0, 5, 0];
        array.extend_from_slice(&[0x43, 1, 0, 0, 0]);
        push(&mut sheet, record::ARRAY, &array);
        push(&mut sheet, record::FORMULA, &formula(1, 1, 1.0, &array_exp));
        push(&mut sheet, record::EOF, &[]);
        globals.extend_from_slice(&sheet);

        let book = Reader::new(&globals).read().unwrap();
        let text = |at: &str| match &book.sheets()[0].get(CellRef::parse(at).unwrap())?.value {
            CellValue::Formula { formula, .. } => Some(formula.clone()),
            _ => None,
        };
        assert_eq!(text("A2").as_deref(), Some("A1*2"));
        assert_eq!(text("A3").as_deref(), Some("A2*2"));
        assert_eq!(text("B1").as_deref(), Some("Rate"));
        assert_eq!(text("B2"), None, "the rest of an array keeps its value");
        assert_eq!(
            book.sheets()[0].array_formulas,
            vec![Range::parse("B1:B2").unwrap()]
        );
        assert_eq!(
            book.sheets()[0]
                .get(CellRef::parse("B2").unwrap())
                .map(|c| c.value.clone()),
            Some(CellValue::Number(1.0))
        );
        let rate = &book.defined_names[0];
        assert_eq!(
            (rate.name.as_str(), rate.formula.as_str()),
            ("Rate", "Main!$A$1")
        );
    }

    fn hex(text: &str) -> Vec<u8> {
        (0..text.len())
            .step_by(2)
            .map(|i| u8::from_str_radix(&text[i..i + 2], 16).unwrap())
            .collect()
    }

    /// A drawing piece holding one `OfficeArtClientAnchor`, inside a
    /// container the way Excel nests it.
    fn drawing(place: [u16; 8]) -> Vec<u8> {
        let mut atom = vec![0x00, 0x00, 0x10, 0xF0, 18, 0, 0, 0, 0, 0];
        atom.extend(place.iter().flat_map(|n| n.to_le_bytes()));
        let mut out = vec![0x0F, 0x00, 0x04, 0xF0];
        out.extend_from_slice(&u32::try_from(atom.len()).unwrap().to_le_bytes());
        out.extend(atom);
        out
    }

    /// The zoom (`SCL`) and the form controls (`OBJ` with its anchor and its
    /// `TXO` caption), as Excel 2003 wrote them into a real workbook.
    /// A workbook stream of one sheet, `S`, whose records follow; the globals
    /// hold one font, Arial 10 bold.
    fn one_sheet(sheet: &[u8]) -> Vec<u8> {
        let mut globals = Vec::new();
        push(&mut globals, record::BOF, &[0x00, 0x06, 0x05, 0x00]);
        let mut font = vec![200, 0, 0, 0, 0xFF, 0x7F, 0xBC, 0x02, 0, 0, 0, 0, 0, 0, 5, 0];
        font.extend_from_slice(b"Arial");
        push(&mut globals, 0x0031, &font);
        let boundsheet_at = globals.len() + 4;
        push(
            &mut globals,
            record::BOUNDSHEET,
            &[0, 0, 0, 0, 0, 0, 1, 0, b'S'],
        );
        push(&mut globals, record::EOF, &[]);
        let start = u32::try_from(globals.len()).unwrap();
        globals[boundsheet_at..boundsheet_at + 4].copy_from_slice(&start.to_le_bytes());
        globals.extend_from_slice(sheet);
        globals
    }

    /// `DEFCOLWIDTH` and `DEFAULTROWHEIGHT` are the sheet's defaults, and a
    /// control's offsets are measured against them.
    #[test]
    fn default_sizes_are_read_and_place_controls() {
        let mut sheet = Vec::new();
        push(&mut sheet, record::BOF, &[0x00, 0x06, 0x10, 0x00]);
        // 20 points; ten characters, which Excel draws 80 pixels wide.
        push(&mut sheet, record::DEFAULTROWHEIGHT, &[0, 0, 0x90, 0x01]);
        push(&mut sheet, record::DEFCOLWIDTH, &[10, 0]);
        push(
            &mut sheet,
            record::MSODRAWING,
            &drawing([0, 512, 0, 128, 2, 0, 2, 0]),
        );
        push(
            &mut sheet,
            record::OBJ,
            &hex("1500120007000f00014000000000000000000de53d950000000000"),
        );
        push(&mut sheet, record::EOF, &[]);
        let book = Reader::new(&one_sheet(&sheet)).read().unwrap();
        let sheet = &book.sheets()[0];
        assert_eq!(sheet.default_row_height, Some(20.0));
        assert_eq!(sheet.default_column_width, Some(11.425_781_25));
        let Anchor::TwoCell { from, .. } = sheet.controls[0].anchor else {
            panic!("a BIFF anchor is a two-cell one");
        };
        // Half of 80 pixels, a half of 26 2/3, at 9525 EMU to the pixel.
        assert_eq!((from.col_offset, from.row_offset), (381_000, 127_000));
        // The same records, with the default of a new sheet: 64 pixels.
        assert_eq!(default_width(8), 9.140_625);
    }

    #[test]
    fn zoom_and_form_controls_are_read() {
        let mut sheet = Vec::new();
        push(&mut sheet, record::BOF, &[0x00, 0x06, 0x10, 0x00]);
        // 4/5: 80 percent.
        push(&mut sheet, record::SCL, &[4, 0, 5, 0]);
        // A combo box linked to $C$15, listing $N$3:$N$7.
        push(
            &mut sheet,
            record::MSODRAWING,
            &drawing([0, 689, 14, 0, 3, 768, 14, 244]),
        );
        push(
            &mut sheet,
            record::OBJ,
            &hex(concat!(
                "150012001400070011200000000000000000a5e53d950c001400f5e500000000",
                "000000000100050000001000000004000e000700000000003901002c000000030e",
                "000c00050000000000240e000200021300cc1f100009000000000025020006000d",
                "000d000d050001000800000000000500000000000000"
            )),
        );
        // A button captioned "Go".
        push(
            &mut sheet,
            record::MSODRAWING,
            &drawing([4, 512, 5, 128, 6, 0, 7, 0]),
        );
        push(
            &mut sheet,
            record::OBJ,
            &hex("1500120007000f00014000000000000000000de53d950000000000"),
        );
        push(
            &mut sheet,
            record::MSODRAWING,
            &[0, 0, 0x0D, 0xF0, 0, 0, 0, 0],
        );
        let mut txo = vec![
            0x12, 0x02, 0, 0, 0, 0, 0, 0, 0, 0, 2, 0, 0x10, 0, 0, 0, 0, 0,
        ];
        txo.truncate(18);
        push(&mut sheet, record::TXO, &txo);
        push(&mut sheet, record::CONTINUE, &[0, b'G', b'o']);
        // The runs: from the first character in font 0, then the end.
        push(&mut sheet, record::CONTINUE, &[0; 16]);
        push(&mut sheet, record::EOF, &[]);

        let book = Reader::new(&one_sheet(&sheet)).read().unwrap();
        let sheet = &book.sheets()[0];
        assert_eq!(sheet.view.zoom_scale, Some(80));
        assert_eq!(sheet.controls.len(), 2);
        let combo = &sheet.controls[0];
        assert_eq!(combo.kind, ControlKind::ComboBox);
        assert_eq!(combo.linked_cell.as_deref(), Some("$C$15"));
        assert_eq!(combo.input_range.as_deref(), Some("$N$3:$N$7"));
        assert_eq!(combo.scroll, None, "a combo box has no value of its own");
        let Anchor::TwoCell { from, to, .. } = combo.anchor else {
            panic!("a BIFF anchor is a two-cell one");
        };
        assert_eq!(
            (from.col, from.row),
            (Col::new(0).unwrap(), Row::new(14).unwrap())
        );
        assert_eq!(
            (to.col, to.row),
            (Col::new(3).unwrap(), Row::new(14).unwrap())
        );
        // 244/256 of a 20-pixel row, at 9525 EMU to the pixel.
        assert_eq!(to.row_offset, 181_570);
        let button = &sheet.controls[1];
        assert_eq!(button.kind, ControlKind::Button);
        assert_eq!(button.text.as_deref(), Some("Go"));
        let font = button
            .font
            .as_ref()
            .expect("the caption's run names a font");
        assert_eq!(
            (font.name.as_str(), font.size, font.bold),
            ("Arial", 1000, true)
        );
        assert_eq!(combo.font, None, "a combo box has no caption");
    }

    /// The arrow of an auto filter is a combo box marked as Excel's own
    /// (fUIObj, as in the 1C exports of the corpus), not a control.
    #[test]
    fn an_auto_filter_arrow_is_not_a_form_control() {
        let mut sheet = Vec::new();
        push(&mut sheet, record::BOF, &[0x00, 0x06, 0x10, 0x00]);
        push(
            &mut sheet,
            record::MSODRAWING,
            &drawing([0, 0, 0, 0, 1, 0, 1, 0]),
        );
        push(
            &mut sheet,
            record::OBJ,
            &hex("150012001400010001210000000000000000000000000000000000"),
        );
        push(&mut sheet, record::EOF, &[]);
        let book = Reader::new(&one_sheet(&sheet)).read().unwrap();
        assert_eq!(book.sheets()[0].controls, []);
    }

    #[test]
    fn error_codes_are_the_ones_biff_numbers() {
        use crate::CellError;
        assert_eq!(xls_formula::error(0x07), CellError::Div0);
        assert_eq!(xls_formula::error(0x17), CellError::Ref);
        assert_eq!(xls_formula::error(0x2A), CellError::Na);
    }

    /// A BIFF5 workbook holding one byte of text, so that the code page is
    /// the whole of what the answer depends on. Built with the OLE writer,
    /// which the cut-down build does not have.
    #[cfg(feature = "write")]
    fn biff5_with(page: Option<u16>, byte: u8) -> Vec<u8> {
        let mut globals = Vec::new();
        push(&mut globals, record::BOF, &[0x00, 0x05, 0x05, 0x00]);
        if let Some(page) = page {
            push(&mut globals, record::CODEPAGE, &page.to_le_bytes());
        }
        let boundsheet_at = globals.len() + 4;
        // Position, visibility and type, then the name as bytes: no width byte.
        push(
            &mut globals,
            record::BOUNDSHEET,
            &[0, 0, 0, 0, 0, 0, 1, b'S'],
        );
        push(&mut globals, record::EOF, &[]);
        let start = u32::try_from(globals.len()).unwrap();
        globals[boundsheet_at..boundsheet_at + 4].copy_from_slice(&start.to_le_bytes());
        push(&mut globals, record::BOF, &[0x00, 0x05, 0x10, 0x00]);
        // LABEL at A1: row, column, XF, a two-byte count, then the text.
        push(&mut globals, record::LABEL, &[0, 0, 0, 0, 0, 0, 1, 0, byte]);
        push(&mut globals, record::EOF, &[]);
        crate::writer::ole::streams(&[("Workbook", &globals)])
    }

    /// The same byte is a different letter in each page, and a caller who
    /// names one outranks the record - a file whose record lies, or has none.
    #[cfg(feature = "write")]
    #[test]
    fn biff5_text_is_read_in_the_workbook_code_page() {
        let at = CellRef::parse("A1").unwrap();
        let text = |bytes: &[u8], page: Option<u16>| {
            let book = match page {
                Some(page) => read_xls_from_in(bytes, page),
                None => read_xls_from(bytes),
            }
            .unwrap();
            match &book.sheets()[0].get(at).unwrap().value {
                CellValue::Text(text) => text.to_string(),
                other => panic!("A1 is {other:?}"),
            }
        };

        // 0xC0 is `À` in 1252 and `А` in 1251.
        assert_eq!(
            text(&biff5_with(Some(codepage::WINDOWS_1252), 0xC0), None),
            "À"
        );
        assert_eq!(
            text(&biff5_with(Some(codepage::WINDOWS_1251), 0xC0), None),
            "А"
        );
        // No record at all: 1252, until the caller says otherwise.
        assert_eq!(text(&biff5_with(None, 0xC0), None), "À");
        assert_eq!(
            text(&biff5_with(None, 0xC0), Some(codepage::WINDOWS_1251)),
            "А"
        );
        // And the caller wins over a record that says something else.
        assert_eq!(
            text(
                &biff5_with(Some(codepage::WINDOWS_1252), 0xC0),
                Some(codepage::WINDOWS_1251)
            ),
            "А"
        );
    }

    /// The page in the read options only stands in for a missing record: a
    /// workbook that names its page is read in it.
    #[cfg(feature = "write")]
    #[test]
    fn the_page_in_the_options_is_a_fallback() {
        let at = CellRef::parse("A1").unwrap();
        let text = |bytes: &[u8]| {
            let options = crate::progress::Options::new().codepage(codepage::WINDOWS_1251);
            let book =
                crate::reader::read_bytes_limited_with(bytes, None, u64::MAX, &options).unwrap();
            match &book.sheets()[0].get(at).unwrap().value {
                CellValue::Text(text) => text.to_string(),
                other => panic!("A1 is {other:?}"),
            }
        };
        assert_eq!(text(&biff5_with(None, 0xC0)), "А");
        assert_eq!(text(&biff5_with(Some(codepage::WINDOWS_1252), 0xC0)), "À");
    }
}
