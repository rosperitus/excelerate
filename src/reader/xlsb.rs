//! Reading xlsb (BIFF12).
//!
//! The same package as xlsx, with the XML parts replaced by record streams:
//! `xl/workbook.bin`, `xl/worksheets/sheetN.bin`, `xl/sharedStrings.bin` and
//! `xl/styles.bin`. A record is a number, a length and that many bytes, both
//! numbers written seven bits at a time with the high bit saying "one more
//! byte follows".
//!
//! Formulas are tokens, the same reverse Polish stream xls stores, so
//! `reader::xls_formula` decompiles them; what differs is how wide a row and
//! a column are, which is what its `Dialect` selects.
//!
//! Read-only, and only what a reader is asked for most: values, formulas,
//! shared strings, number formats, column widths, merges, sheet visibility,
//! defined names, hyperlinks, protection and protected ranges, headers and
//! footers, page breaks, margins, page and print setup, data validations,
//! conditional formats and their differential styles, tables, notes, pivot
//! tables and their caches, the theme. Drawings, the VML behind notes,
//! printer settings and threaded comments with their authors are the XML
//! parts xlsx has: charts, pictures and shapes are read from them as the
//! xlsx reader reads them, and the parts are carried. Slicers, which are
//! binary parts here, are left behind.

mod pivot;
mod slicer;

use super::xls_formula::{self, Base, Book, BookKind, Context, Dialect};
use super::xlsx::{find_workbook_part, read_relationships, rels_path_for, resolve};
use super::zipxml;
use crate::error::{Error, Result};
use crate::model::autofilter::{
    AutoFilter, ColumnFilter, CustomFilter, DateGroup, FilterColumn, FilterOperator, SortCondition,
    SortState,
};
use crate::model::{
    CellValue, ColumnRun, DefinedName, Pane, PanePosition, PaneState, RowProperties, Selection,
    SheetView, SheetVisibility, Spreadsheet, Worksheet,
};
use crate::shared::date::Epoch;
use crate::style::{NumberFormat, Style, StyleId, StyleTable};
use crate::{CellRef, Col, Range, Row};
use std::collections::HashMap;
use std::io::{BufReader, Read, Seek};

/// Record numbers this reader knows. The rest go by.
mod record {
    pub const ROW_HDR: u16 = 0;
    pub const CELL_BLANK: u16 = 1;
    pub const CELL_RK: u16 = 2;
    pub const CELL_ERROR: u16 = 3;
    pub const CELL_BOOL: u16 = 4;
    pub const CELL_REAL: u16 = 5;
    pub const CELL_ST: u16 = 6;
    pub const CELL_ISST: u16 = 7;
    pub const FMLA_STRING: u16 = 8;
    pub const FMLA_NUM: u16 = 9;
    pub const FMLA_BOOL: u16 = 10;
    pub const FMLA_ERROR: u16 = 11;
    pub const SST_ITEM: u16 = 19;
    pub const FMT: u16 = 44;
    pub const FONT: u16 = 43;
    pub const FILL: u16 = 45;
    pub const BORDER: u16 = 46;
    pub const XF: u16 = 47;
    pub const COL_INFO: u16 = 60;
    pub const WS_FMT_INFO: u16 = 485;
    pub const WS_VIEW: u16 = 137;
    pub const PANE: u16 = 151;
    pub const SEL: u16 = 152;
    pub const BEGIN_AFILTER: u16 = 161;
    pub const BEGIN_FILTER_COLUMN: u16 = 163;
    pub const BEGIN_CUSTOM_FILTERS: u16 = 172;
    pub const CUSTOM_FILTER: u16 = 174;
    pub const BEGIN_FILTERS: u16 = 165;
    pub const FILTER: u16 = 167;
    pub const COLOR_FILTER: u16 = 168;
    pub const ICON_FILTER: u16 = 169;
    pub const TOP10_FILTER: u16 = 170;
    pub const DYNAMIC_FILTER: u16 = 171;
    pub const DATE_GROUP_ITEM: u16 = 175;
    pub const MERGE_CELL: u16 = 176;
    pub const NAME: u16 = 39;
    pub const BUNDLE_SH: u16 = 156;
    pub const BEGIN_PIVOT_CACHE_ID: u16 = 386;
    pub const END_BOOK: u16 = 132;
    pub const WB_PROP: u16 = 153;
    pub const CALC_PROP: u16 = 157;
    pub const SUP_SELF: u16 = 357;
    pub const SUP_BOOK_SRC: u16 = 355;
    pub const SUP_SAME: u16 = 356;
    pub const EXTERN_SHEET: u16 = 362;
    pub const ARR_FMLA: u16 = 426;
    pub const CELL_META: u16 = 49;
    pub const MDB: u16 = 51;
    pub const BEGIN_FMD: u16 = 52;
    pub const MDTINFO: u16 = 335;
    pub const BEGIN_ESMDB: u16 = 337;
    pub const END_ESMDB: u16 = 338;
    pub const BEGIN_ESFMD: u16 = 339;
    pub const END_ESFMD: u16 = 340;
    pub const END_DYNAMIC_ARRAY_PR: u16 = 4097;
    pub const SHR_FMLA: u16 = 427;
    pub const BEGIN_CELL_XFS: u16 = 617;
    pub const END_CELL_XFS: u16 = 618;
    pub const WS_PROP: u16 = 147;
    pub const BEGIN_RW_BRK: u16 = 392;
    pub const BEGIN_COL_BRK: u16 = 394;
    pub const BRK: u16 = 396;
    pub const BEGIN_HEADER_FOOTER: u16 = 479;
    pub const MARGINS: u16 = 476;
    pub const PRINT_OPTIONS: u16 = 477;
    pub const PAGE_SETUP: u16 = 478;
    pub const HLINK: u16 = 494;
    pub const BK_HIM: u16 = 562;
    pub const SHEET_PROTECTION: u16 = 535;
    pub const SHEET_PROTECTION_ISO: u16 = 678;
    pub const RANGE_PROTECTION: u16 = 536;
    pub const BEGIN_LIST: u16 = 343;
    pub const BEGIN_LIST_COL: u16 = 347;
    pub const LIST_CC_FMLA: u16 = 351;
    pub const TABLE_STYLE_CLIENT: u16 = 513;
    pub const LIST_PART: u16 = 661;
    pub const COMMENT_AUTHOR: u16 = 632;
    pub const BEGIN_COMMENT: u16 = 635;
    pub const COMMENT_TEXT: u16 = 637;
    pub const RANGE_PROTECTION_ISO: u16 = 680;
    pub const DVAL: u16 = 64;
    pub const DVAL14: u16 = 1053;
    pub const CFVO14: u16 = 1050;
    pub const BEGIN_DATABAR14: u16 = 1051;
    pub const BEGIN_ICON_SET14: u16 = 1052;
    pub const COLOR14: u16 = 1055;
    pub const BEGIN_COLOR_SCALE14: u16 = 1157;
    pub const BEGIN_SORT_STATE: u16 = 530;
    pub const BEGIN_SORT_COND: u16 = 532;
    pub const END_AFILTER: u16 = 162;
    pub const BEGIN_CONDITIONAL_FORMATTING14: u16 = 1046;
    pub const BEGIN_CF_RULE14: u16 = 1048;
    pub const DXF: u16 = 507;
    pub const BEGIN_CONDITIONAL_FORMATTING: u16 = 461;
    pub const BEGIN_CF_RULE: u16 = 463;
    pub const BEGIN_ICON_SET: u16 = 465;
    pub const BEGIN_DATABAR: u16 = 467;
    pub const BEGIN_COLOR_SCALE: u16 = 469;
    pub const CFVO: u16 = 471;
    pub const COLOR: u16 = 564;
}

/// Reads an xlsb workbook from a file.
///
/// # Errors
/// [`Error::Xlsb`] if the package cannot be opened or holds no workbook.
pub fn read_xlsb(path: impl AsRef<std::path::Path>) -> Result<Spreadsheet> {
    let file = std::fs::File::open(path).map_err(|e| Error::Xlsb(e.to_string()))?;
    read_xlsb_from(BufReader::new(file))
}

/// The same, from any seekable reader.
///
/// # Errors
/// As [`read_xlsb`].
pub fn read_xlsb_from<R: Read + Seek>(source: R) -> Result<Spreadsheet> {
    read_xlsb_from_limited(source, zipxml::MAX_UNCOMPRESSED_SIZE)
}

/// The same, with the cap on how far the package may expand given explicitly.
///
/// # Errors
/// As [`read_xlsb`].
#[expect(clippy::too_many_lines, reason = "one step per part, in reading order")]
pub fn read_xlsb_from_limited<R: Read + Seek>(source: R, max_expanded: u64) -> Result<Spreadsheet> {
    let mut zip = zip::ZipArchive::new(source).map_err(|e| Error::Xlsb(e.to_string()))?;
    let expanded = zipxml::uncompressed_size(&mut zip);
    let compressed = zipxml::compressed_size(&mut zip);
    if !zipxml::expansion_allowed(expanded, compressed, max_expanded) {
        return Err(Error::Xlsb(format!(
            "package expands to {expanded} bytes from {compressed}, over the {max_expanded} limit"
        )));
    }

    let workbook_path = find_workbook_part(&mut zip).map_err(|e| Error::Xlsb(e.to_string()))?;
    let base = workbook_path.rsplit_once('/').map_or("", |(dir, _)| dir);
    let rels = read_relationships(&mut zip, &rels_path_for(&workbook_path))
        .map_err(|e| Error::Xlsb(e.to_string()))?;

    // The styles come first: a formatted shared string names its fonts.
    let (styles, fonts) = match rels.values().find(|r| r.kind.ends_with("/styles")) {
        Some(r) => styles(&part(&mut zip, &resolve(base, &r.target))?),
        None => (StyleTable::default(), Vec::new()),
    };
    let strings = match rels.values().find(|r| r.kind.ends_with("/sharedStrings")) {
        Some(r) => shared_strings(&part(&mut zip, &resolve(base, &r.target))?, &fonts),
        None => Vec::new(),
    };
    let style_count = styles.len();

    let bytes = part(&mut zip, &workbook_path)?;
    let header = workbook(&bytes)?;
    let mut context = Context {
        dialect: Dialect::Biff12,
        sheets: header.sheets.iter().map(|s| s.name.clone()).collect(),
        externs: header.externs.clone(),
        books: header.books,
        names: header.names.iter().map(|n| n.name.clone()).collect(),
        tables: Vec::new(),
    };
    // A structured reference names a table by its id, and the table may sit
    // on a sheet read later; every table is looked at once before any cell.
    context.tables = table_lists(&mut zip, &header.sheets, &rels, base, &context);

    let mut book = Spreadsheet::empty();
    book.styles = styles;
    book.epoch = header.epoch;
    book.calculation_properties.clone_from(&header.calc);
    // The theme is the same XML part as in xlsx; without it a theme colour
    // would be read against Office's and written back against it too.
    if let Some(r) = rels.values().find(|r| r.kind.ends_with("/theme")) {
        book.theme = zipxml::read_part(&mut zip, &resolve(base, &r.target)).ok();
    }
    let caches = pivot::caches(&mut zip, &header.caches, &rels, base);
    let marks = rels
        .values()
        .find(|r| r.kind.ends_with("/sheetMetadata"))
        .and_then(|r| part(&mut zip, &resolve(base, &r.target)).ok())
        .map(|data| dynamic_array_marks(&data))
        .unwrap_or_default();
    for entry in &header.sheets {
        let Some(rel) = rels.get(&entry.rel_id) else {
            continue;
        };
        let path = resolve(base, &rel.target);
        let bytes = part(&mut zip, &path)?;
        // A sheet with no relationships part is an ordinary one.
        let sheet_rels = read_relationships(&mut zip, &rels_path_for(&path)).unwrap_or_default();
        let mut sheet = worksheet(&bytes, &strings, style_count, &context, &marks);
        if rel.kind.ends_with("/chartsheet") {
            sheet.kind = crate::model::SheetKind::Chart;
        }
        links(&mut sheet, &bytes, &sheet_rels);
        furniture(&mut sheet, &bytes);
        validations(&mut sheet, &bytes, &context);
        conditional_formats(&mut sheet, &bytes, &context);
        let folder = path.rsplit_once('/').map_or("", |(folder, _)| folder);
        sheet.tables = sheet_tables(&mut zip, &bytes, &sheet_rels, folder, &context);
        // `BrtBkHim` names the background's relationship.
        if let Some((_, body)) = records(&bytes).find(|(id, _)| *id == record::BK_HIM)
            && let Some((id, _)) = wide_string(body, 0)
        {
            sheet.background = super::xlsx::read_background(&mut zip, &sheet_rels, folder, &id);
        }
        if let Some(rel) = sheet_rels
            .values()
            .find(|r| !r.external && r.kind.ends_with("/comments"))
            && let Ok(data) = part(&mut zip, &resolve(folder, &rel.target))
        {
            sheet.comments = comments_part(&data, &fonts);
        }
        // Where a note's box sits and whether it shows is in the VML, which
        // is the XML part xlsx has. The form controls that share it are left
        // out: xlsb keeps their properties in records not read here.
        let _ = super::xlsx::read_note_boxes(&mut zip, &sheet_rels, folder, &mut sheet.comments);
        // Charts, pictures and shapes are the same drawing XML as in xlsx,
        // modelled the same way so that writing knows them for its own.
        let drawings = super::xlsx::sheet_drawings(&mut zip, &sheet_rels, folder);
        (sheet.charts, sheet.extended_charts) = super::xlsx::read_sheet_charts(&mut zip, &drawings);
        sheet.images = super::xlsx::read_sheet_images(&mut zip, &drawings);
        sheet.shapes = super::xlsx::read_sheet_shapes(&drawings, book.theme.as_deref());
        sheet.drawing_order = super::drawing_order::read_order(&sheet, &drawings, |d| {
            super::xlsx::drawing_targets(&mut zip, d)
        });
        super::group::read_groups(&mut sheet, &drawings, |d| {
            super::xlsx::drawing_targets(&mut zip, d)
        });
        carry_parts(&mut sheet, &sheet_rels, folder);
        sheet.pivot_tables = pivot::reports(&mut zip, &sheet_rels, folder, &caches);
        sheet.slicers = slicer::slicers(&mut zip, &sheet_rels, folder, &drawings);
        sheet.set_title(&entry.name)?;
        sheet.visibility = entry.visibility;
        sheet.shrink_to_fit();
        book.add_sheet(sheet)?;
    }
    book.defined_names = header
        .names
        .iter()
        .filter_map(|name| name.resolve(&context))
        .collect();
    book.pivot_caches = caches.into_iter().map(|(cache, _)| cache).collect();
    book.slicer_caches = slicer::caches(&mut zip, &rels, base, &header.sheets);
    book.properties = super::xlsx::package_properties(&mut zip);
    carry_book_parts(&mut zip, &rels, base, &mut book);
    Ok(book)
}

/// Carries the XML parts the sheets attach, and the authors of threaded
/// comments, which hang off the workbook: the same parts as in xlsx.
fn carry_book_parts<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    rels: &HashMap<String, super::xlsx::Relationship>,
    base: &str,
    book: &mut Spreadsheet,
) {
    book.attachments = super::xlsx::attachments(rels, base, &[])
        .into_iter()
        .filter(|a| a.role() == "person")
        .collect();
    let roots: Vec<String> = book
        .sheets()
        .iter()
        .flat_map(|s| s.attachments.iter())
        .chain(&book.attachments)
        .map(|a| a.target.clone())
        .collect();
    if !roots.is_empty() {
        let types = super::xlsx::read_content_types(zip);
        super::xlsx::carry(zip, &roots, &types, &mut book.parts);
    }
}

/// The parts a sheet carries: the drawing, the VML, the printer's own
/// settings and the threaded comments, which are the same bytes in xlsx. What else a sheet points at
/// is binary here and means nothing to an xlsx. The page setup's printer
/// settings, read as a relationship id, become the part's path.
fn carry_parts(
    sheet: &mut Worksheet,
    rels: &HashMap<String, super::xlsx::Relationship>,
    folder: &str,
) {
    sheet.attachments = super::xlsx::attachments(rels, folder, &[])
        .into_iter()
        .filter(|a| {
            matches!(
                a.role(),
                "drawing" | "vmlDrawing" | "printerSettings" | "threadedComment"
            )
        })
        .collect();
    sheet.page_setup.printer_settings = sheet
        .page_setup
        .printer_settings
        .take()
        .and_then(|id| rels.get(&id))
        .filter(|rel| !rel.external)
        .map(|rel| super::xlsx::resolve(folder, &rel.target));
}

/// A `BrtPrintOptions`: centring, headings and grid lines on paper.
fn print_options(body: &[u8]) -> crate::model::PrintOptions {
    let flags = u16_at(body, 0).unwrap_or(0);
    crate::model::PrintOptions {
        horizontal_centered: flags & 0x01 != 0,
        vertical_centered: flags & 0x02 != 0,
        headings: flags & 0x04 != 0,
        grid_lines: flags & 0x08 != 0,
    }
}

/// A `BrtMargins`: six inches, left, right, top, bottom, header, footer.
fn margins(body: &[u8]) -> Option<crate::model::PageMargins> {
    let at = |i: usize| f64_at(body, i * 8);
    Some(crate::model::PageMargins {
        left: at(0)?,
        right: at(1)?,
        top: at(2)?,
        bottom: at(3)?,
        header: at(4)?,
        footer: at(5)?,
    })
}

/// A `BrtPageSetup` (MS-XLSB 2.4.722): eight numbers, the flags, and the
/// relationship id of the printer settings, which the caller turns into the
/// part's path. A number equal to the default of `<pageSetup>` in the
/// schema reads as unset, as an absent attribute does in xlsx.
fn page_setup(body: &[u8]) -> crate::model::PageSetup {
    use crate::model::Orientation;
    let number = |i: usize, unset: u32| u32_at(body, i * 4).filter(|&v| v != unset);
    let flags = u16_at(body, 32).unwrap_or(0x40);
    crate::model::PageSetup {
        paper_size: number(0, 1),
        scale: number(1, 100),
        horizontal_dpi: number(2, 600),
        vertical_dpi: number(3, 600),
        first_page_number: number(5, 1),
        fit_to_width: number(6, 1),
        fit_to_height: number(7, 1),
        over_then_down: flags & 0x01 != 0,
        orientation: if flags & 0x40 != 0 {
            Orientation::Default
        } else if flags & 0x02 != 0 {
            Orientation::Landscape
        } else {
            Orientation::Portrait
        },
        black_and_white: flags & 0x08 != 0,
        draft: flags & 0x10 != 0,
        use_first_page_number: flags & 0x80 != 0,
        printer_settings: wide_string(body, 34).map(|(id, _)| id),
    }
}

/// One part as bytes.
fn part<R: Read + Seek>(zip: &mut zip::ZipArchive<R>, path: &str) -> Result<Vec<u8>> {
    zipxml::read_bytes(zip, path).map_err(Error::Xlsb)
}

/// The row height a sheet falls back on, in twips: fifteen points.
const DEFAULT_ROW_HEIGHT: u16 = 300;

/// The records of a stream: each a number and its bytes.
struct Records<'a> {
    data: &'a [u8],
    at: usize,
}

impl<'a> Iterator for Records<'a> {
    type Item = (u16, &'a [u8]);

    fn next(&mut self) -> Option<Self::Item> {
        // The number takes one byte, or two when the first has its high bit
        // set; the length takes up to four, seven bits each.
        let mut id = u16::from(*self.data.get(self.at)?);
        self.at += 1;
        if id & 0x80 != 0 {
            let more = u16::from(*self.data.get(self.at)?);
            self.at += 1;
            id = (id & 0x7F) | ((more & 0x7F) << 7);
        }
        let mut size = 0usize;
        for shift in 0..4 {
            let byte = *self.data.get(self.at)?;
            self.at += 1;
            size |= usize::from(byte & 0x7F) << (shift * 7);
            if byte & 0x80 == 0 {
                break;
            }
        }
        let body = self.data.get(self.at..self.at.checked_add(size)?)?;
        self.at += size;
        Some((id, body))
    }
}

const fn records(data: &[u8]) -> Records<'_> {
    Records { data, at: 0 }
}

fn u16_at(data: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(data.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(data.get(at..at + 4)?.try_into().ok()?))
}

fn f64_at(data: &[u8], at: usize) -> Option<f64> {
    Some(f64::from_le_bytes(data.get(at..at + 8)?.try_into().ok()?))
}

/// An `XLWideString`: a character count and that many UTF-16 code units.
/// Returns the text and where it ends.
fn wide_string(data: &[u8], at: usize) -> Option<(String, usize)> {
    let count = usize::try_from(u32_at(data, at)?).ok()?;
    // A count that cannot fit the part is a lie, not a string.
    let end = at.checked_add(4)?.checked_add(count.checked_mul(2)?)?;
    let bytes = data.get(at + 4..end)?;
    let text = char::decode_utf16(
        bytes
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes(*pair)),
    )
    .map(|c| c.unwrap_or(char::REPLACEMENT_CHARACTER))
    .collect();
    Some((text, end))
}

/// An `RkNumber`: a double with its low bits thrown away, or an integer, and
/// either of them possibly divided by a hundred.
fn rk_number(bits: u32) -> f64 {
    let value = if bits & 0x02 == 0 {
        f64::from_bits(u64::from(bits & 0xFFFF_FFFC) << 32)
    } else {
        #[expect(clippy::cast_possible_wrap, reason = "the field is a signed integer")]
        let integer = (bits as i32) >> 2;
        f64::from(integer)
    };
    if bits & 0x01 == 0 {
        value
    } else {
        value / 100.0
    }
}

/// A cell address from a record's row and column, or `None` when either is out
/// of the sheet.
fn cell_ref(row: u32, col: u32) -> Option<CellRef> {
    Some(CellRef::new(
        Col::from_one_based(u64::from(col) + 1).ok()?,
        Row::from_one_based(u64::from(row) + 1).ok()?,
    ))
}

/// The strings of `sharedStrings.bin`, in the order cells index them.
fn shared_strings(data: &[u8], fonts: &[crate::style::Font]) -> Vec<CellValue> {
    records(data)
        .filter(|(id, _)| *id == record::SST_ITEM)
        .filter_map(|(_, body)| rich_string(body, fonts))
        .collect()
}

/// A `RichStr`: a flag byte, the text, and when the first flag bit is set
/// the formatting runs - a count, then where each starts in UTF-16 units and
/// its font. The phonetic text that may follow is not read.
fn rich_string(body: &[u8], fonts: &[crate::style::Font]) -> Option<CellValue> {
    let (text, end) = wide_string(body, 1)?;
    if body.first().copied().unwrap_or(0) & 0x01 == 0 {
        return Some(CellValue::text(text));
    }
    let count = usize::try_from(u32_at(body, end).unwrap_or(0)).unwrap_or(0);
    let offsets = super::utf16_offsets(&text);
    let runs = (0..count)
        .map_while(|i| {
            let at = end + 4 + i * 4;
            let (ich, font) = (u16_at(body, at)?, u16_at(body, at + 2)?);
            let offset = offsets.get(usize::from(ich)).copied().unwrap_or(text.len());
            let font = fonts
                .get(usize::from(font))
                .map(crate::style::DiffFont::from);
            Some((offset, font))
        })
        .collect();
    Some(super::rich_text(text, runs))
}

/// The style table of `styles.bin`.
///
/// The pieces arrive before the entries that point at them - fonts, fills and
/// borders each in their own run of records, then one `BrtXF` per cell style -
/// so they are collected and resolved at the end, exactly as the xlsx reader
/// does with `<fonts>`, `<fills>` and `<borders>`.
fn styles(data: &[u8]) -> (StyleTable, Vec<crate::style::Font>) {
    let mut custom: HashMap<u16, String> = HashMap::new();
    let (mut fonts, mut fills, mut borders, mut xfs) =
        (Vec::new(), Vec::new(), Vec::new(), Vec::new());
    let mut differential = Vec::new();
    let mut in_cell_xfs = false;
    for (id, body) in records(data) {
        match id {
            record::FMT => {
                if let (Some(index), Some((code, _))) = (u16_at(body, 0), wide_string(body, 2)) {
                    custom.insert(index, code);
                }
            }
            record::FONT => fonts.push(font(body).unwrap_or_default()),
            record::FILL => fills.push(fill(body).unwrap_or_default()),
            record::BORDER => borders.push(cell_borders(body).unwrap_or_default()),
            record::DXF => differential.push(differential_style(body).unwrap_or_default()),
            record::BEGIN_CELL_XFS => in_cell_xfs = true,
            record::END_CELL_XFS => in_cell_xfs = false,
            // The same record spells a named style's entry and a cell's; only
            // the cells' table is indexed by a cell.
            record::XF if in_cell_xfs => xfs.push(body.to_vec()),
            _ => {}
        }
    }

    let mut table = StyleTable::from_styles(
        xfs.iter()
            .map(|xf| {
                let piece = |at: usize, count: usize| {
                    u16_at(xf, at).map(usize::from).filter(|i| *i < count)
                };
                let format = u16_at(xf, 2).unwrap_or(0);
                Style {
                    number_format: match (format, custom.get(&format)) {
                        (_, Some(code)) => NumberFormat::Custom(code.clone()),
                        (0, None) => NumberFormat::General,
                        (id, None) => NumberFormat::Builtin(id),
                    },
                    font: piece(4, fonts.len())
                        .map(|i| fonts[i].clone())
                        .unwrap_or_default(),
                    fill: piece(6, fills.len())
                        .map(|i| fills[i].clone())
                        .unwrap_or_default(),
                    borders: piece(8, borders.len())
                        .map(|i| borders[i].clone())
                        .unwrap_or_default(),
                    alignment: alignment(xf),
                    protection: protection(xf),
                    checkbox: false,
                }
            })
            .collect(),
    );
    table.differential = differential;
    (table, fonts)
}

/// An `LPWideString`: a count of UTF-16 units in a word, then the units.
fn short_wide(blob: &[u8]) -> Option<String> {
    let count = usize::from(u16_at(blob, 0)?);
    let units = blob.get(2..2 + count * 2)?;
    Some(String::from_utf16_lossy(
        &units
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes(*pair))
            .collect::<Vec<_>>(),
    ))
}

/// One font property of a dxf: name, weight, underline, script, italic,
/// strike or size.
fn font_prop(font: &mut crate::style::DiffFont, kind: u16, blob: &[u8]) {
    use crate::style::{Script, Underline};
    let byte = blob.first().copied().unwrap_or(0);
    let word = u16_at(blob, 0).unwrap_or(0);
    match kind {
        0x18 => font.name = short_wide(blob),
        0x19 => font.bold = Some(word >= 700),
        0x1A => {
            font.underline = Some(match word {
                1 => Underline::Single,
                2 => Underline::Double,
                0x21 => Underline::SingleAccounting,
                0x22 => Underline::DoubleAccounting,
                _ => Underline::None,
            });
        }
        0x1B => {
            font.script = Some(match word {
                1 => Script::Superscript,
                2 => Script::Subscript,
                _ => Script::Baseline,
            });
        }
        0x1C => font.italic = Some(byte != 0),
        0x1D => font.strike = Some(byte != 0),
        0x24 => {
            font.size = u32_at(blob, 0).map(|twips| twips * 5);
        }
        _ => {}
    }
}

/// A `BrtDXF`: a flag word, then `XFProps` - a reserved word, a count, and
/// each property as its type, its size (header included) and its data.
fn differential_style(data: &[u8]) -> Option<crate::style::DifferentialStyle> {
    use crate::style::{
        Border, BorderStyle, DiffBorders, DiffFill, DiffFont, DifferentialStyle, Pattern,
        ProtectionState,
    };
    let count = usize::from(u16_at(data, 4)?);
    let mut dxf = DifferentialStyle::default();
    let mut at = 6;
    // The alignment arrives a piece at a time; it is put together as the
    // bits of a `BrtXF` and read the way a cell style's is.
    let mut xf = [0u8; 14];
    let mut aligned = false;
    for _ in 0..count {
        let kind = u16_at(data, at)?;
        let size = usize::from(u16_at(data, at + 2)?);
        let blob = data.get(at + 4..at + size.max(4))?;
        at += size.max(4);
        let byte = blob.first().copied().unwrap_or(0);
        let word = u16_at(blob, 0).unwrap_or(0);
        match kind {
            0x00 => {
                dxf.fill.get_or_insert_with(DiffFill::default).pattern = Some(
                    PATTERNS
                        .get(usize::from(byte))
                        .map_or(Pattern::None, |p| Pattern::parse(p)),
                );
            }
            0x01 => dxf.fill.get_or_insert_with(DiffFill::default).foreground = color(blob, 0),
            0x02 => dxf.fill.get_or_insert_with(DiffFill::default).background = color(blob, 0),
            0x05 => dxf.font.get_or_insert_with(DiffFont::default).color = color(blob, 0),
            0x06..=0x0A => {
                let border = Border {
                    style: LINES
                        .get(usize::from(u16_at(blob, 8).unwrap_or(0)))
                        .map_or(BorderStyle::None, |s| BorderStyle::parse(s)),
                    color: color(blob, 0)?,
                };
                let borders = dxf.borders.get_or_insert_with(DiffBorders::default);
                let slot = match kind {
                    0x06 => &mut borders.top,
                    0x07 => &mut borders.bottom,
                    0x08 => &mut borders.left,
                    0x09 => &mut borders.right,
                    _ => &mut borders.diagonal,
                };
                *slot = Some(border);
            }
            0x0F => {
                xf[12] |= byte & 0x07;
                aligned = true;
            }
            0x10 => {
                xf[12] = (xf[12] & !0x38) | ((byte & 0x07) << 3);
                aligned = true;
            }
            0x11 => {
                xf[10] = byte;
                aligned = true;
            }
            0x12 => {
                xf[11] = u8::try_from(word).unwrap_or(0);
                aligned = true;
            }
            0x14 => {
                xf[12] |= if byte != 0 { 0x40 } else { 0 };
                aligned = true;
            }
            0x16 => {
                xf[13] |= u8::from(byte != 0);
                aligned = true;
            }
            0x18..=0x1D | 0x24 => {
                font_prop(dxf.font.get_or_insert_with(DiffFont::default), kind, blob);
            }
            // The code wins over the number: a custom format's number means
            // nothing outside the file.
            0x26 => dxf.number_format = short_wide(blob).map(NumberFormat::Custom),
            0x29 if !matches!(dxf.number_format, Some(NumberFormat::Custom(_))) => {
                dxf.number_format = Some(match word {
                    0 => NumberFormat::General,
                    id => NumberFormat::Builtin(id),
                });
            }
            0x2B | 0x2C => {
                let protection = dxf.protection.get_or_insert_with(Default::default);
                let state = if byte != 0 {
                    ProtectionState::On
                } else {
                    ProtectionState::Off
                };
                if kind == 0x2B {
                    protection.locked = state;
                } else {
                    protection.hidden = state;
                }
            }
            _ => {}
        }
    }
    if aligned {
        dxf.alignment = Some(alignment(&xf));
    }
    Some(dxf)
}

/// A `BrtColor`: what kind of colour it is, an index into the palette or the
/// theme, a tint, and the colour itself.
fn color(data: &[u8], at: usize) -> Option<crate::style::Color> {
    use crate::style::Color;
    let kind = (data.get(at)? >> 1) & 0x7F;
    let index = u32::from(*data.get(at + 1)?);
    #[expect(clippy::cast_possible_wrap, reason = "the tint is signed")]
    let tint = i32::from(u16_at(data, at + 2)? as i16);
    let (red, green, blue, alpha) = (
        u32::from(*data.get(at + 4)?),
        u32::from(*data.get(at + 5)?),
        u32::from(*data.get(at + 6)?),
        u32::from(*data.get(at + 7)?),
    );
    Some(match kind {
        // Past the 56-entry palette are the system colours - window text,
        // window background, "automatic" - which this crate calls `Auto`, as
        // it does for xls, and which xlsx says by writing no colour at all.
        1 if index >= u32::from(crate::shared::palette::END) => Color::Auto,
        1 => Color::Indexed(index),
        2 => Color::Argb((alpha << 24) | (red << 16) | (green << 8) | blue),
        // The tint runs from -32767 to 32767 where xlsx writes -1.0 to 1.0,
        // and this crate keeps it in millionths.
        3 => Color::Theme {
            id: index,
            // Rounded, so that a tint xlsx writes as a fraction of 32767
            // (-0.249977111117893 is -8191/32767) reads the same from both.
            tint: i32::try_from(
                (i64::from(tint) * 2_000_000 + 32767 * i64::from(tint.signum())) / (2 * 32767),
            )
            .unwrap_or(0),
        },
        _ => Color::Auto,
    })
}

/// A `BrtFont`.
fn font(data: &[u8]) -> Option<crate::style::Font> {
    use crate::style::{Font, FontScheme, Script, Underline};
    let flags = u16_at(data, 2)?;
    let (name, _) = wide_string(data, 21)?;
    Some(Font {
        name,
        // The height is in twips, a twentieth of a point; the model keeps
        // hundredths of one.
        size: u32::from(u16_at(data, 0)?) * 5,
        bold: u16_at(data, 4)? >= 700,
        italic: flags & 0x02 != 0,
        strike: flags & 0x08 != 0,
        script: match u16_at(data, 6)? {
            1 => Script::Superscript,
            2 => Script::Subscript,
            _ => Script::Baseline,
        },
        underline: match data.get(8)? {
            1 => Underline::Single,
            2 => Underline::Double,
            0x21 => Underline::SingleAccounting,
            0x22 => Underline::DoubleAccounting,
            _ => Underline::None,
        },
        // Zero is "not said" for both of these: xlsx leaves the element out
        // rather than writing the zero.
        family: Some(u32::from(*data.get(9)?)).filter(|v| *v != 0),
        charset: Some(u32::from(*data.get(10)?)).filter(|v| *v != 0),
        color: color(data, 12)?,
        scheme: match data.get(20)? {
            1 => Some(FontScheme::Major),
            2 => Some(FontScheme::Minor),
            _ => None,
        },
    })
}

/// The patterns in the order the format numbers them.
pub(crate) const PATTERNS: [&str; 19] = [
    "none",
    "solid",
    "mediumGray",
    "darkGray",
    "lightGray",
    "darkHorizontal",
    "darkVertical",
    "darkDown",
    "darkUp",
    "darkGrid",
    "darkTrellis",
    "lightHorizontal",
    "lightVertical",
    "lightDown",
    "lightUp",
    "lightGrid",
    "lightTrellis",
    "gray125",
    "gray0625",
];

/// The line styles in the order the format numbers them.
pub(crate) const LINES: [&str; 14] = [
    "none",
    "thin",
    "medium",
    "dashed",
    "dotted",
    "thick",
    "double",
    "hair",
    "mediumDashed",
    "dashDot",
    "mediumDashDot",
    "dashDotDot",
    "mediumDashDotDot",
    "slantDashDot",
];

/// A `BrtFill`. Gradient fills are not modelled and read as no fill, which is
/// what the xlsx reader makes of them too.
fn fill(data: &[u8]) -> Option<crate::style::Fill> {
    use crate::style::{Fill, Pattern};
    let index = usize::try_from(u32_at(data, 0)?).ok()?;
    Some(Fill {
        pattern: PATTERNS
            .get(index)
            .map_or(Pattern::None, |p| Pattern::parse(p)),
        foreground: color(data, 4)?,
        background: color(data, 12)?,
    })
}

/// A `BrtBorder`: two bits saying which way a diagonal runs, then five sides.
fn cell_borders(data: &[u8]) -> Option<crate::style::Borders> {
    use crate::style::{Border, BorderStyle, Borders, DiagonalDirection};
    let flags = *data.first()?;
    // Each side is a line style, a byte of nothing, and a colour.
    let side = |index: usize| -> Option<Border> {
        let at = 1 + index * 10;
        let style = usize::from(*data.get(at)?);
        Some(Border {
            style: LINES
                .get(style)
                .map_or(BorderStyle::None, |s| BorderStyle::parse(s)),
            color: color(data, at + 2)?,
        })
    };
    let (down, up) = (flags & 0x01 != 0, flags & 0x02 != 0);
    Some(Borders {
        // The sides come top, bottom, left, right, diagonal - not the order
        // xlsx writes them in.
        top: side(0)?,
        bottom: side(1)?,
        left: side(2)?,
        right: side(3)?,
        diagonal: side(4)?,
        diagonal_direction: match (down, up) {
            (true, true) => DiagonalDirection::Both,
            (true, false) => DiagonalDirection::Down,
            (false, true) => DiagonalDirection::Up,
            (false, false) => DiagonalDirection::None,
        },
    })
}

/// The alignment bits of a `BrtXF`.
fn alignment(xf: &[u8]) -> crate::style::Alignment {
    use crate::style::{Alignment, HorizontalAlign, VerticalAlign};
    let flags = u16_at(xf, 12).unwrap_or(0);
    Alignment {
        horizontal: match flags & 0x07 {
            1 => HorizontalAlign::Left,
            2 => HorizontalAlign::Center,
            3 => HorizontalAlign::Right,
            4 => HorizontalAlign::Fill,
            5 => HorizontalAlign::Justify,
            6 => HorizontalAlign::CenterContinuous,
            7 => HorizontalAlign::Distributed,
            _ => HorizontalAlign::General,
        },
        vertical: match (flags >> 3) & 0x07 {
            0 => VerticalAlign::Top,
            1 => VerticalAlign::Center,
            3 => VerticalAlign::Justify,
            4 => VerticalAlign::Distributed,
            _ => VerticalAlign::Bottom,
        },
        wrap_text: flags & 0x0040 != 0,
        shrink_to_fit: flags & 0x0100 != 0,
        indent: xf.get(11).copied().map_or(0, u32::from),
        text_rotation: xf.get(10).copied().map_or(0, u32::from),
        reading_order: u32::from((flags >> 10) & 0x03),
    }
}

/// The protection bits of a `BrtXF`.
///
/// The record always holds both, while xlsx writes `<protection>` only where
/// a cell departs from the default - locked, not hidden. Saying `Inherit` for
/// the default keeps the two readers agreeing on the same workbook.
fn protection(xf: &[u8]) -> crate::style::Protection {
    use crate::style::{Protection, ProtectionState};
    let flags = u16_at(xf, 12).unwrap_or(0);
    Protection {
        locked: if flags & 0x1000 == 0 {
            ProtectionState::Off
        } else {
            ProtectionState::Inherit
        },
        hidden: if flags & 0x2000 == 0 {
            ProtectionState::Inherit
        } else {
            ProtectionState::On
        },
    }
}

/// A sheet of the workbook: its name, the relationship pointing at its part,
/// and whether it shows up as a tab.
struct SheetEntry {
    name: String,
    /// `iTabID`, the id a slicer cache names the sheet by.
    tab_id: Option<u32>,
    rel_id: String,
    visibility: SheetVisibility,
}

/// A `BrtName` record, held until every name is known: a name's own formula
/// may mention another name.
struct NameRecord {
    name: String,
    sheet: Option<usize>,
    hidden: bool,
    /// Whether this is a name a formula can stand on. Excel keeps the names of
    /// the add-in functions a workbook calls in the same table, and a formula
    /// reaches those by the same index, so they stay in the list and out of
    /// the workbook.
    defined: bool,
    tokens: Vec<u8>,
    extra: Vec<u8>,
}

impl NameRecord {
    /// The defined name this stands for, or `None` when it is not one: Excel
    /// keeps the names of add-in functions in the same table.
    fn resolve(&self, context: &Context) -> Option<DefinedName> {
        if !self.defined || self.tokens.is_empty() {
            return None;
        }
        let formula = xls_formula::decompile(&self.tokens, &self.extra, Base::default(), context)?;
        Some(DefinedName {
            name: self.name.clone(),
            sheet: self.sheet,
            formula,
            hidden: self.hidden,
            comment: None,
        })
    }
}

/// What `workbook.bin` says.
/// A `BrtCalcProp`: the calculation mode, iteration and the flags, as the
/// `<calcPr>` attributes that say the same, each only where it is not the
/// schema's default. The engine id is left out: it names the program that
/// last calculated, and a writer states its own.
fn calc_properties(body: &[u8]) -> Vec<(String, String)> {
    let mut out: Vec<(String, String)> = Vec::new();
    let mut put = |key: &str, value: String| out.push((key.to_owned(), value));
    match u32_at(body, 4) {
        Some(0) => put("calcMode", "manual".into()),
        Some(2) => put("calcMode", "autoNoTable".into()),
        _ => {}
    }
    let flags = u16_at(body, 24).unwrap_or(0x006A);
    if flags & 0x01 != 0 {
        put("fullCalcOnLoad", "1".into());
    }
    if flags & 0x02 == 0 {
        put("refMode", "R1C1".into());
    }
    if flags & 0x04 != 0 {
        put("iterate", "1".into());
        if let Some(n) = u32_at(body, 8).filter(|&n| n > 0 && n != 100) {
            put("iterateCount", n.to_string());
        }
        if let Some(d) = f64_at(body, 12)
            .filter(|d| d.is_finite() && *d > 0.0 && (*d - 0.001).abs() > f64::EPSILON)
        {
            put("iterateDelta", d.to_string());
        }
    }
    if flags & 0x08 == 0 {
        put("fullPrecision", "0".into());
    }
    if flags & 0x40 == 0 {
        put("concurrentCalc", "0".into());
    }
    if flags & 0x80 != 0
        && let Some(n) = u32_at(body, 20)
    {
        put("concurrentManualCount", n.to_string());
    }
    out
}

struct WorkbookHeader {
    epoch: Epoch,
    sheets: Vec<SheetEntry>,
    names: Vec<NameRecord>,
    externs: Vec<(u16, u16, u16)>,
    books: Vec<Book>,
    /// Each pivot cache's id and the relationship to its definition.
    caches: Vec<(u32, String)>,
    /// `BrtCalcProp` as the attributes of `<calcPr>` it means.
    calc: Vec<(String, String)>,
}

fn workbook(data: &[u8]) -> Result<WorkbookHeader> {
    let mut header = WorkbookHeader {
        epoch: Epoch::Windows1900,
        sheets: Vec::new(),
        names: Vec::new(),
        externs: Vec::new(),
        books: Vec::new(),
        caches: Vec::new(),
        calc: Vec::new(),
    };
    for (id, body) in records(data) {
        match id {
            // The book ends here. Past it there is nothing to read, and one
            // converter writes the whole part a second time, which would
            // declare every sheet twice.
            record::END_BOOK => break,
            // The first bit of the workbook's flags is the Mac epoch, which
            // moves every date in the book by 1462 days.
            record::WB_PROP => {
                if u32_at(body, 0).is_some_and(|flags| flags & 1 != 0) {
                    header.epoch = Epoch::Mac1904;
                }
            }
            record::CALC_PROP => header.calc = calc_properties(body),
            record::BEGIN_PIVOT_CACHE_ID => {
                if let (Some(id), Some((rel_id, _))) = (u32_at(body, 0), wide_string(body, 4)) {
                    header.caches.push((id, rel_id));
                }
            }
            record::BUNDLE_SH => {
                let Some((rel_id, at)) = wide_string(body, 8) else {
                    continue;
                };
                let Some((name, _)) = wide_string(body, at) else {
                    continue;
                };
                header.sheets.push(SheetEntry {
                    name,
                    tab_id: u32_at(body, 4),
                    rel_id,
                    visibility: match u32_at(body, 0) {
                        Some(1) => SheetVisibility::Hidden,
                        Some(2) => SheetVisibility::VeryHidden,
                        _ => SheetVisibility::Visible,
                    },
                });
            }
            record::NAME => {
                if let Some(name) = name_record(body) {
                    header.names.push(name);
                }
                // A record that cannot be read still takes its place: the
                // names are numbered by position.
                else {
                    header.names.push(NameRecord {
                        name: String::new(),
                        sheet: None,
                        hidden: false,
                        defined: false,
                        tokens: Vec::new(),
                        extra: Vec::new(),
                    });
                }
            }
            // Only this workbook's own sheets are resolved. An outside book
            // would need its cached parts read; until then its references
            // decompile to nothing and the cached value stands.
            record::SUP_SELF => header.books.push(Book::default()),
            record::SUP_BOOK_SRC | record::SUP_SAME => header.books.push(Book {
                kind: BookKind::AddIn,
                names: Vec::new(),
            }),
            record::EXTERN_SHEET => {
                let count = u32_at(body, 0).unwrap_or(0);
                for i in 0..count as usize {
                    let at = 4 + i * 12;
                    let (Some(book), Some(first), Some(last)) =
                        (u32_at(body, at), u32_at(body, at + 4), u32_at(body, at + 8))
                    else {
                        break;
                    };
                    // The sheet numbers are signed, and -1 marks a sheet that
                    // was deleted, which is what 0xFFFF means to BIFF8.
                    let truncate = |value: u32| u16::try_from(value).unwrap_or(0xFFFF);
                    header
                        .externs
                        .push((truncate(book), truncate(first), truncate(last)));
                }
            }
            _ => {}
        }
    }
    if header.sheets.is_empty() {
        return Err(Error::Xlsb("the workbook has no sheets".to_owned()));
    }
    Ok(header)
}

/// One `BrtName`.
fn name_record(body: &[u8]) -> Option<NameRecord> {
    let flags = u32_at(body, 0)?;
    let tab = u32_at(body, 5)?;
    let (name, at) = wide_string(body, 9)?;
    let (tokens, extra) = parsed_formula(body, at)?;
    Some(NameRecord {
        // A built-in name is stored bare and shown with its prefix.
        name: if flags & 0x20 == 0 {
            name
        } else {
            format!("_xlnm.{name}")
        },
        // The tab is all ones when the name covers the whole workbook.
        sheet: (tab != u32::MAX).then(|| usize::try_from(tab).unwrap_or(0)),
        hidden: flags & 0x01 != 0,
        // fFunc and fProc: this entry names a function, not a range.
        defined: flags & 0x0A == 0,
        tokens: tokens.to_vec(),
        extra: extra.to_vec(),
    })
}

/// A `CellParsedFormula`: the token stream and the data some tokens keep past
/// it. Returns them and where the formula ends.
fn parsed_formula(data: &[u8], at: usize) -> Option<(&[u8], &[u8])> {
    let length = usize::try_from(u32_at(data, at)?).ok()?;
    let tokens = data.get(at + 4..at + 4 + length)?;
    let extra_at = at + 4 + length;
    let extra_length = usize::try_from(u32_at(data, extra_at)?).ok()?;
    let extra = data.get(extra_at + 4..extra_at + 4 + extra_length)?;
    Some((tokens, extra))
}

/// A formula that several cells share, or one that fills an area.
struct GroupFormula<'a> {
    tokens: &'a [u8],
    extra: &'a [u8],
    /// Whether it is an array formula, which only its first cell carries.
    array: bool,
    last: (u32, u32),
}

/// `marks` are the cell metadata blocks that make a formula a dynamic
/// array ([`dynamic_array_marks`]).
fn worksheet(
    data: &[u8],
    strings: &[CellValue],
    style_count: usize,
    context: &Context,
    marks: &[u32],
) -> Worksheet {
    let groups = group_formulas(data);
    // A `BrtCellMeta` stands before the cell it marks.
    let mut mark = None;
    // A sort inside the filter's records is the filter's.
    let mut in_filter = false;
    let mut marked = Vec::new();

    let mut sheet = Worksheet::default();
    let mut row = 0u32;
    // Every row record carries a height, where xlsx writes one only for a row
    // that departs from the sheet default; the default is what tells the two
    // apart.
    let mut default_height = DEFAULT_ROW_HEIGHT;
    for (id, body) in records(data) {
        match id {
            record::WS_FMT_INFO => {
                default_height = u16_at(body, 6).unwrap_or(DEFAULT_ROW_HEIGHT);
            }
            record::ROW_HDR => {
                row = u32_at(body, 0).unwrap_or(0);
                if let Ok(at) = Row::from_one_based(u64::from(row) + 1) {
                    let properties = row_properties(body, default_height);
                    if properties.is_meaningful() {
                        sheet.rows.insert(at, properties);
                    }
                }
            }
            record::WS_VIEW => sheet_view(&mut sheet.view, body),
            record::PANE => sheet.view.pane = pane(body),
            record::SEL => {
                // Excel writes a selection for every pane, the untouched ones
                // included; xlsx leaves out the one that sits on A1 with
                // nothing selected, because the default says as much.
                if let Some(selection) = selection(body, sheet.view.pane.is_some())
                    && !is_corner(&selection)
                {
                    sheet.view.selections.push(selection);
                }
            }
            record::BEGIN_AFILTER..=record::DATE_GROUP_ITEM
            | record::BEGIN_SORT_STATE
            | record::BEGIN_SORT_COND => {
                filter_or_sort(
                    &mut sheet.auto_filter,
                    &mut sheet.sort_state,
                    &mut in_filter,
                    id,
                    body,
                );
            }
            record::COL_INFO => column_info(&mut sheet, body),
            record::MERGE_CELL => {
                if let (Some(first), Some(last)) = (
                    cell_ref(u32_at(body, 0).unwrap_or(0), u32_at(body, 8).unwrap_or(0)),
                    cell_ref(u32_at(body, 4).unwrap_or(0), u32_at(body, 12).unwrap_or(0)),
                ) {
                    sheet.merges.push(Range::new(first, last));
                }
            }
            record::ARR_FMLA => {
                if let (Some(first), Some(last)) = (
                    cell_ref(u32_at(body, 0).unwrap_or(0), u32_at(body, 8).unwrap_or(0)),
                    cell_ref(u32_at(body, 4).unwrap_or(0), u32_at(body, 12).unwrap_or(0)),
                ) {
                    sheet.array_formulas.push(Range::new(first, last));
                }
            }
            record::CELL_META => mark = u32_at(body, 0),
            record::CELL_BLANK..=record::FMLA_ERROR => {
                let cell_mark = mark.take();
                let Some(col) = u32_at(body, 0) else { continue };
                let Some(at) = cell_ref(row, col) else {
                    continue;
                };
                if cell_mark.is_some_and(|m| marks.contains(&m)) {
                    marked.push(at);
                }
                let Some(value) = cell_value(id, body, row, col, strings, &groups, context) else {
                    continue;
                };
                let style = u32_at(body, 4).unwrap_or(0) & 0x00FF_FFFF;
                let cell = sheet.entry(at);
                cell.value = value;
                if (style as usize) < style_count {
                    cell.style = StyleId::from_index(style);
                }
            }
            _ => {}
        }
    }
    for area in &sheet.array_formulas {
        if marked.contains(&area.start) {
            sheet.dynamic_arrays.insert(area.start);
        }
    }
    sheet
}

/// The cell metadata blocks of a metadata part that mark a dynamic array,
/// as the one-based numbers a `BrtCellMeta` gives: the binary twin of
/// `xlsx::dynamic_array_marks`.
fn dynamic_array_marks(data: &[u8]) -> Vec<u32> {
    let mut types: Vec<String> = Vec::new();
    // Each `XLDAPR` future block, in order: whether it is dynamic.
    let mut future: Vec<bool> = Vec::new();
    let mut in_future = false;
    let mut in_cells = false;
    let mut cells: Vec<Vec<(u32, u32)>> = Vec::new();
    for (id, body) in records(data) {
        match id {
            record::MDTINFO => types.push(wide_string(body, 8).map(|(n, _)| n).unwrap_or_default()),
            record::BEGIN_ESFMD => {
                in_future = wide_string(body, 4).is_some_and(|(n, _)| n == "XLDAPR");
            }
            record::END_ESFMD => in_future = false,
            record::BEGIN_FMD if in_future => future.push(false),
            record::END_DYNAMIC_ARRAY_PR if in_future => {
                if let Some(last) = future.last_mut() {
                    *last = body.first().is_some_and(|&b| b != 0);
                }
            }
            record::BEGIN_ESMDB => in_cells = u32_at(body, 4).is_some_and(|f| f & 1 != 0),
            record::END_ESMDB => in_cells = false,
            record::MDB if in_cells => {
                let count = u32_at(body, 0).unwrap_or(0) as usize;
                cells.push(
                    (0..count.min(body.len() / 8))
                        .filter_map(|i| Some((u32_at(body, 4 + i * 8)?, u32_at(body, 8 + i * 8)?)))
                        .collect(),
                );
            }
            _ => {}
        }
    }
    let dynamic = |&(t, v): &(u32, u32)| {
        t.checked_sub(1)
            .and_then(|t| types.get(t as usize))
            .is_some_and(|n| n == "XLDAPR")
            && future.get(v as usize).copied().unwrap_or(false)
    };
    (1..)
        .zip(&cells)
        .filter(|(_, block)| block.iter().any(dynamic))
        .map(|(cm, _)| cm)
        .collect()
}

/// The formulas several cells share and the ones that fill an area, by the
/// cell they hang on.
///
/// Both are records of their own, written after the first cell that uses
/// them, so the sheet is read twice: once for these, once for the cells that
/// point at them.
fn group_formulas(data: &[u8]) -> HashMap<(u32, u32), GroupFormula<'_>> {
    let mut groups = HashMap::new();
    for (id, body) in records(data) {
        if id != record::SHR_FMLA && id != record::ARR_FMLA {
            continue;
        }
        let (Some(first_row), Some(last_row), Some(first_col), Some(last_col)) = (
            u32_at(body, 0),
            u32_at(body, 4),
            u32_at(body, 8),
            u32_at(body, 12),
        ) else {
            continue;
        };
        // An array formula has a flag byte between its area and its tokens.
        let at = if id == record::ARR_FMLA { 17 } else { 16 };
        if let Some((tokens, extra)) = parsed_formula(body, at) {
            groups.insert(
                (first_row, first_col),
                GroupFormula {
                    tokens,
                    extra,
                    array: id == record::ARR_FMLA,
                    last: (last_row, last_col),
                },
            );
        }
    }
    groups
}

/// What a sheet holds past its cells: properties, protection, header and
/// footer, page breaks.
fn furniture(sheet: &mut Worksheet, data: &[u8]) {
    let mut iso = None;
    let mut range_iso = None;
    let mut breaks_of_rows = true;
    for (id, body) in records(data) {
        match id {
            record::WS_PROP => sheet_properties(sheet, body),
            record::SHEET_PROTECTION_ISO => iso = sheet_protection(body, true),
            record::SHEET_PROTECTION => {
                // After an ISO record this one repeats its flags with no
                // password, and the ISO record is the one that counts.
                sheet.protection = iso
                    .take()
                    .or_else(|| sheet_protection(body, false))
                    .unwrap_or_default();
            }
            record::RANGE_PROTECTION_ISO => range_iso = protected_range(body, true),
            record::RANGE_PROTECTION => {
                // The same pairing as the sheet's: the ISO record counts.
                if let Some(range) = range_iso.take().or_else(|| protected_range(body, false)) {
                    sheet.protected_ranges.push(range);
                }
            }
            record::BEGIN_HEADER_FOOTER => sheet.header_footer = header_footer(body),
            record::PRINT_OPTIONS => sheet.print_options = print_options(body),
            record::MARGINS => {
                if let Some(margins) = margins(body) {
                    sheet.margins = margins;
                }
            }
            record::PAGE_SETUP => sheet.page_setup = page_setup(body),
            record::BEGIN_RW_BRK => breaks_of_rows = true,
            record::BEGIN_COL_BRK => breaks_of_rows = false,
            record::BRK => {
                if let Some(b) = page_break(body) {
                    if breaks_of_rows {
                        sheet.row_breaks.push(b);
                    } else {
                        sheet.col_breaks.push(b);
                    }
                }
            }
            _ => {}
        }
    }
}

/// The conditional formats: a block per range, each rule with what follows
/// it - its scale, its stops and their colours.
fn conditional_formats(sheet: &mut Worksheet, data: &[u8], context: &Context) {
    use crate::model::{CfScale, ConditionalFormat};
    let mut corner = Base { row: 0, col: 0 };
    // Which colours of a 2010 data bar are still to come, in their order.
    let mut bar_colours = Vec::new();
    for (id, body) in records(data) {
        match id {
            record::BEGIN_CONDITIONAL_FORMATTING | record::BEGIN_CONDITIONAL_FORMATTING14 => {
                let sqref = cf_block_ranges(id, body);
                if let Some(first) = sqref.first() {
                    corner = Base {
                        row: first.start.row.index(),
                        col: first.start.col.index(),
                    };
                }
                sheet.conditional_formats.push(ConditionalFormat {
                    sqref,
                    rules: Vec::new(),
                });
            }
            record::BEGIN_CF_RULE | record::BEGIN_CF_RULE14 => {
                let rule = if id == record::BEGIN_CF_RULE {
                    cf_rule(body, corner, context)
                } else {
                    cf_rule14(body, corner, context)
                };
                if let (Some(cf), Some(rule)) = (sheet.conditional_formats.last_mut(), rule) {
                    cf.rules.push(rule);
                }
            }
            record::BEGIN_COLOR_SCALE => {
                if let Some(rule) = last_rule(sheet) {
                    rule.scale = Some(CfScale::Color {
                        values: Vec::new(),
                        colors: Vec::new(),
                    });
                }
            }
            record::BEGIN_DATABAR => {
                if let Some(rule) = last_rule(sheet) {
                    let length = |at: usize, default: u8| {
                        body.get(at)
                            .copied()
                            .filter(|l| *l != default)
                            .map(u32::from)
                    };
                    rule.scale = Some(CfScale::DataBar {
                        values: Vec::new(),
                        color: crate::style::Color::default(),
                        min_length: length(0, 10),
                        max_length: length(1, 90),
                        show_value: body.get(2).is_none_or(|v| *v != 0),
                        gradient: true,
                        border_color: None,
                        negative_fill_color: None,
                        negative_border_color: None,
                        axis_position: crate::model::DataBarAxis::Automatic,
                        axis_color: None,
                    });
                }
            }
            record::BEGIN_ICON_SET => {
                if let Some(rule) = last_rule(sheet) {
                    let flags = u16_at(body, 4).unwrap_or(0);
                    rule.scale = Some(CfScale::IconSet {
                        values: Vec::new(),
                        set: u32_at(body, 0)
                            .and_then(|i| ICON_SETS.get(usize::try_from(i).ok()?))
                            .map(|s| (*s).to_owned()),
                        show_value: flags & 0x02 == 0,
                        percent: true,
                        reverse: flags & 0x04 != 0,
                    });
                }
            }
            record::BEGIN_COLOR_SCALE14
            | record::BEGIN_DATABAR14
            | record::BEGIN_ICON_SET14
            | record::CFVO
            | record::CFVO14
            | record::COLOR14 => {
                if let Some(rule) = last_rule(sheet) {
                    scale14_record(rule, id, body, &mut bar_colours, context);
                }
            }
            record::COLOR => match last_rule(sheet).and_then(|r| r.scale.as_mut()) {
                Some(CfScale::Color { colors, .. }) => colors.extend(color(body, 0)),
                Some(CfScale::DataBar { color: bar, .. }) => {
                    if let Some(c) = color(body, 0) {
                        *bar = c;
                    }
                }
                _ => {}
            },
            _ => {}
        }
    }
}

/// A `commentsN.bin`: the authors, then each note - its author by number,
/// its cell, and its text as a `RichStr` whose runs name fonts of
/// `styles.bin`.
fn comments_part(
    data: &[u8],
    fonts: &[crate::style::Font],
) -> std::collections::BTreeMap<CellRef, crate::model::Comment> {
    let mut authors = Vec::new();
    let mut out = std::collections::BTreeMap::new();
    let mut current: Option<(CellRef, String)> = None;
    for (id, body) in records(data) {
        match id {
            record::COMMENT_AUTHOR => authors.push(wide_string(body, 0).unwrap_or_default().0),
            record::BEGIN_COMMENT => {
                let author = u32_at(body, 0)
                    .and_then(|i| authors.get(usize::try_from(i).ok()?))
                    .cloned()
                    .unwrap_or_default();
                current = rfx(body, 4).map(|range| (range.start, author));
            }
            record::COMMENT_TEXT => {
                let Some((at, author)) = current.take() else {
                    continue;
                };
                let text = match rich_string(body, fonts) {
                    Some(CellValue::RichText(runs)) => runs,
                    Some(value) => vec![crate::model::TextRun {
                        text: value.as_str().unwrap_or_default().to_owned(),
                        font: None,
                    }],
                    None => Vec::new(),
                };
                out.insert(
                    at,
                    crate::model::Comment {
                        author,
                        text,
                        ..crate::model::Comment::default()
                    },
                );
            }
            _ => {}
        }
    }
    out
}

/// A `tableN.bin`: the table, its filter, its columns, its style.
/// Every table of the workbook as a structured reference names it, read
/// ahead of the sheets that may refer to it.
fn table_lists<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    sheets: &[SheetEntry],
    rels: &HashMap<String, super::xlsx::Relationship>,
    base: &str,
    context: &Context,
) -> Vec<xls_formula::List> {
    let mut lists = Vec::new();
    for entry in sheets {
        let Some(rel) = rels.get(&entry.rel_id) else {
            continue;
        };
        let path = resolve(base, &rel.target);
        let Ok(bytes) = part(zip, &path) else {
            continue;
        };
        let sheet_rels = read_relationships(zip, &rels_path_for(&path)).unwrap_or_default();
        let folder = path.rsplit_once('/').map_or("", |(folder, _)| folder);
        for table in sheet_tables(zip, &bytes, &sheet_rels, folder, context) {
            lists.push(xls_formula::List {
                id: table.id,
                name: table.display_name,
                columns: table.columns.into_iter().map(|c| c.name).collect(),
            });
        }
    }
    lists
}

/// The tables a sheet's `BrtListPart` records point at. A table part that is
/// missing loses the table, not the book.
fn sheet_tables<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    sheet: &[u8],
    rels: &HashMap<String, super::xlsx::Relationship>,
    folder: &str,
    context: &Context,
) -> Vec<crate::model::table::Table> {
    let mut tables = Vec::new();
    for (_, body) in records(sheet).filter(|(id, _)| *id == record::LIST_PART) {
        let target = wide_string(body, 0).and_then(|(id, _)| rels.get(&id));
        if let Some(rel) = target.filter(|r| !r.external)
            && let Ok(data) = part(zip, &resolve(folder, &rel.target))
        {
            tables.extend(table_part(&data, context));
        }
    }
    tables
}

/// A `BrtBeginListCol`: the column's id, its total and its three texts
/// (name, caption, the total row's label).
fn list_column(body: &[u8]) -> Option<crate::model::table::TableColumn> {
    /// The aggregate functions of a total row, numbered from 1.
    const TOTALS: [&str; 9] = [
        "average",
        "count",
        "countNums",
        "max",
        "min",
        "sum",
        "stdDev",
        "var",
        "custom",
    ];
    let index = usize::try_from(u32_at(body, 4)?).ok()?;
    let mut at = 24;
    let mut texts = [None, None, None];
    for text in &mut texts {
        if u32_at(body, at)? == u32::MAX {
            at += 4;
        } else {
            let (value, end) = wide_string(body, at)?;
            *text = Some(value);
            at = end;
        }
    }
    let [name, caption, total] = texts;
    Some(crate::model::table::TableColumn {
        id: u32_at(body, 0)?,
        name: caption.or(name).unwrap_or_default(),
        totals_row_function: index
            .checked_sub(1)
            .and_then(|i| TOTALS.get(i))
            .map(|f| (*f).to_owned()),
        totals_row_label: total.filter(|_| index == 0),
        calculated_formula: None,
    })
}

fn table_part(data: &[u8], context: &Context) -> Option<crate::model::table::Table> {
    use crate::model::table::{Table, TableStyle};
    let mut table: Option<Table> = None;
    // A sort inside the filter's records is the filter's.
    let mut in_filter = false;
    for (id, body) in records(data) {
        if id == record::BEGIN_LIST {
            let range = rfx(body, 0)?;
            let (name, at) = wide_string(body, 64)?;
            let (display_name, _) = wide_string(body, at)?;
            // xlsx writes either count only when it is not the default.
            let header = u32_at(body, 24)?;
            let totals = u32_at(body, 28)?;
            table = Some(Table {
                id: u32_at(body, 20)?,
                name,
                display_name,
                range,
                header_row_count: (header == 0).then_some(0),
                totals_row_count: (totals != 0).then_some(1),
                auto_filter: None,
                sort_state: None,
                columns: Vec::new(),
                style: None,
                extensions: None,
            });
            continue;
        }
        let Some(table) = table.as_mut() else {
            continue;
        };
        match id {
            record::BEGIN_AFILTER..=record::DATE_GROUP_ITEM
            | record::BEGIN_SORT_STATE
            | record::BEGIN_SORT_COND => {
                filter_or_sort(
                    &mut table.auto_filter,
                    &mut table.sort_state,
                    &mut in_filter,
                    id,
                    body,
                );
            }
            record::BEGIN_LIST_COL => table.columns.push(list_column(body)?),
            record::LIST_CC_FMLA => {
                // A flag byte, then the formula; its references carry their
                // own coordinates, so the base is only a formality.
                let corner = Base {
                    row: table.range.start.row.index(),
                    col: table.range.start.col.index(),
                };
                let formula = parsed_formula(body, 1).and_then(|(tokens, extra)| {
                    xls_formula::decompile(tokens, extra, corner, context)
                });
                if let Some(column) = table.columns.last_mut() {
                    column.calculated_formula = formula;
                }
            }
            record::TABLE_STYLE_CLIENT => {
                let flags = u16_at(body, 0)?;
                let name = wide_string(body, 2).map(|(name, _)| name);
                if flags != 0 || name.is_some() {
                    table.style = Some(TableStyle {
                        name,
                        show_first_column: flags & 0x01 != 0,
                        show_last_column: flags & 0x02 != 0,
                        show_row_stripes: flags & 0x04 != 0,
                        show_column_stripes: flags & 0x08 != 0,
                    });
                }
            }
            _ => {}
        }
    }
    table
}

/// A record of a scale in the records of 2010, or a stop of either year.
/// `bar_colours` keeps which
/// colours of a data bar are still to come: the bar, then its outline, the
/// negative fill and outline and the axis, each only when its flag says so.
fn scale14_record(
    rule: &mut crate::model::CfRule,
    id: u16,
    body: &[u8],
    bar_colours: &mut Vec<u8>,
    context: &Context,
) {
    use crate::model::CfScale;
    match id {
        record::BEGIN_COLOR_SCALE14 => {
            rule.scale = Some(CfScale::Color {
                values: Vec::new(),
                colors: Vec::new(),
            });
        }
        record::BEGIN_DATABAR14 => rule.scale = Some(data_bar14(body, bar_colours)),
        record::BEGIN_ICON_SET14 => {
            let flags = u16_at(body, 8).unwrap_or(0);
            rule.scale = Some(CfScale::IconSet {
                values: Vec::new(),
                set: u32_at(body, 4)
                    .and_then(|i| {
                        ICON_SETS
                            .iter()
                            .chain(&ICON_SETS14)
                            .nth(usize::try_from(i).ok()?)
                    })
                    .map(|s| (*s).to_owned()),
                show_value: flags & 0x02 == 0,
                percent: true,
                reverse: flags & 0x04 != 0,
            });
        }
        record::CFVO | record::CFVO14 => {
            let value = if id == record::CFVO {
                cf_value(body, context)
            } else {
                cf_value14(body, context)
            };
            if let (
                Some(value),
                Some(
                    CfScale::Color { values, .. }
                    | CfScale::DataBar { values, .. }
                    | CfScale::IconSet { values, .. },
                ),
            ) = (value, rule.scale.as_mut())
            {
                values.push(value);
            }
        }
        _ => match (rule.scale.as_mut(), color(body, 4)) {
            (Some(CfScale::Color { colors, .. }), Some(c)) => colors.push(c),
            (
                Some(CfScale::DataBar {
                    color: bar,
                    border_color,
                    negative_fill_color,
                    negative_border_color,
                    axis_color,
                    ..
                }),
                Some(c),
            ) => match bar_colours.pop() {
                Some(0) => *bar = c,
                Some(1) => *border_color = Some(c),
                Some(2) => *negative_fill_color = Some(c),
                Some(3) => *negative_border_color = Some(c),
                Some(4) => *axis_color = Some(c),
                _ => {}
            },
            _ => {}
        },
    }
}

/// A `BrtBeginDatabar14`: the bar's look, and which of its colours follow.
fn data_bar14(body: &[u8], bar_colours: &mut Vec<u8>) -> crate::model::CfScale {
    use crate::model::{CfScale, DataBarAxis};
    let byte = |at: usize| body.get(at).copied().unwrap_or(0);
    let length =
        |at: usize, default: u8| Some(u32::from(byte(at))).filter(|l| *l != u32::from(default));
    let flags = u16_at(body, 9).unwrap_or(0);
    let axis = match byte(8) {
        1 => DataBarAxis::Middle,
        2 => DataBarAxis::None,
        _ => DataBarAxis::Automatic,
    };
    let border = flags & 1 != 0;
    *bar_colours = [
        (true, 0),
        (border, 1),
        (flags & 4 != 0, 2),
        (border && flags & 8 != 0, 3),
        (axis != DataBarAxis::None, 4),
    ]
    .into_iter()
    .filter_map(|(on, slot)| on.then_some(slot))
    .rev()
    .collect();
    CfScale::DataBar {
        values: Vec::new(),
        color: crate::style::Color::default(),
        min_length: length(4, 10),
        max_length: length(5, 90),
        show_value: byte(6) != 0,
        gradient: flags & 2 != 0,
        border_color: None,
        negative_fill_color: None,
        negative_border_color: None,
        axis_position: axis,
        axis_color: None,
    }
}

/// The rule the records that follow it fill in: the last one read.
fn last_rule(sheet: &mut Worksheet) -> Option<&mut crate::model::CfRule> {
    sheet.conditional_formats.last_mut()?.rules.last_mut()
}

/// The icon sets in the order the format numbers them.
pub(crate) const ICON_SETS: [&str; 17] = [
    "3Arrows",
    "3ArrowsGray",
    "3Flags",
    "3TrafficLights1",
    "3TrafficLights2",
    "3Signs",
    "3Symbols",
    "3Symbols2",
    "4Arrows",
    "4ArrowsGray",
    "4RedToBlack",
    "4Rating",
    "4TrafficLights",
    "5Arrows",
    "5ArrowsGray",
    "5Rating",
    "5Quarters",
];

/// The icon sets Excel 2010 added, numbered on from `ICON_SETS` in the
/// records of 2010 (`KPISets14`).
pub(crate) const ICON_SETS14: [&str; 3] = ["3Stars", "3Triangles", "5Boxes"];

/// A `BrtBeginCFRule`: the kind, template and parameter say what the rule
/// tests; the formulas are relative to the first cell of the block.
fn cf_rule(body: &[u8], corner: Base, context: &Context) -> Option<crate::model::CfRule> {
    let (text, mut at) = nullable_string(body, 42)?;
    let mut raw = Vec::new();
    for at_size in [30, 34, 38] {
        if u32_at(body, at_size)? == 0 {
            continue;
        }
        let (tokens, extra) = parsed_formula(body, at)?;
        at += 8 + tokens.len() + extra.len();
        raw.push((tokens, extra));
    }
    cf_rule_fields(body, text, &raw, corner, context)
}

/// The ranges a block of rules covers; the 2010 block keeps them in an
/// `FRTHeader`.
fn cf_block_ranges(id: u16, body: &[u8]) -> Vec<Range> {
    if id == record::BEGIN_CONDITIONAL_FORMATTING {
        let count = usize::try_from(u32_at(body, 8).unwrap_or(0)).unwrap_or(0);
        (0..count).map_while(|i| rfx(body, 12 + i * 16)).collect()
    } else {
        frt_header(body)
            .map(|(sqref, _, _)| sqref)
            .unwrap_or_default()
    }
}

/// A `BrtBeginCFRule14`: the same fields after an `FRTHeader` that holds the
/// formulas, then a GUID and the text.
fn cf_rule14(body: &[u8], corner: Base, context: &Context) -> Option<crate::model::CfRule> {
    let (_, raw, at) = frt_header(body)?;
    let fields = body.get(at..)?;
    // Past the shared fields: unused1, the GUID and fGuid.
    let (text, _) = nullable_string(fields, 42 + 4 + 16 + 4)?;
    cf_rule_fields(fields, text, &raw, corner, context)
}

/// An `XLNullableWideString`: the text, or none for a count of all ones.
fn nullable_string(body: &[u8], at: usize) -> Option<(Option<String>, usize)> {
    if u32_at(body, at)? == u32::MAX {
        Some((None, at + 4))
    } else {
        let (text, end) = wide_string(body, at)?;
        Some((Some(text), end))
    }
}

/// What both rule records share, from the kind to the formula sizes, with
/// the text and the formulas read from wherever the record keeps them.
fn cf_rule_fields(
    body: &[u8],
    text: Option<String>,
    raw: &[RawFormula<'_>],
    corner: Base,
    context: &Context,
) -> Option<crate::model::CfRule> {
    use crate::model::{CfRule, CfRuleType};
    let (kind, template, dxf, priority, param) = (
        u32_at(body, 0)?,
        u32_at(body, 4)?,
        u32_at(body, 8)?,
        u32_at(body, 12)?,
        u32_at(body, 16)?,
    );
    let flags = u16_at(body, 28)?;
    let mut formulas = Vec::new();
    for (tokens, extra) in raw {
        formulas.push(xls_formula::decompile(tokens, extra, corner, context)?);
    }
    let mut rule = CfRule {
        kind: CfRuleType::Expression,
        priority: i32::try_from(priority).unwrap_or(i32::MAX),
        dxf: (dxf != u32::MAX).then_some(dxf),
        stop_if_true: flags & 0x02 != 0,
        // xlsx says `aboveAverage` only when false, so a rule of any other
        // kind reads as true there too.
        above_average: true,
        formulas,
        ..CfRule::default()
    };
    classify(&mut rule, [kind, template, param], flags, text);
    Some(rule)
}

/// What a rule tests, from its kind, template and parameter.
fn classify(
    rule: &mut crate::model::CfRule,
    [kind, template, param]: [u32; 3],
    flags: u16,
    text: Option<String>,
) {
    use crate::model::{CfOperator, CfRuleType as T};
    match (kind, template) {
        (1, _) => {
            rule.kind = T::CellIs;
            rule.operator = Some(match param {
                2 => CfOperator::NotBetween,
                3 => CfOperator::Equal,
                4 => CfOperator::NotEqual,
                5 => CfOperator::GreaterThan,
                6 => CfOperator::LessThan,
                7 => CfOperator::GreaterThanOrEqual,
                8 => CfOperator::LessThanOrEqual,
                _ => CfOperator::Between,
            });
        }
        (3, _) => rule.kind = T::ColorScale,
        (4, _) => rule.kind = T::DataBar,
        (6, _) => rule.kind = T::IconSet,
        (5, _) => {
            rule.kind = T::Top10;
            rule.rank = Some(param);
            rule.bottom = flags & 0x08 != 0;
            rule.percent = flags & 0x10 != 0;
        }
        (_, 7) => rule.kind = T::UniqueValues,
        (_, 8) => {
            rule.kind = match param {
                1 => T::NotContainsText,
                2 => T::BeginsWith,
                3 => T::EndsWith,
                _ => T::ContainsText,
            };
            rule.operator = Some(match param {
                1 => CfOperator::NotContains,
                2 => CfOperator::BeginsWith,
                3 => CfOperator::EndsWith,
                _ => CfOperator::ContainsText,
            });
            rule.text = text;
        }
        (_, 9) => rule.kind = T::ContainsBlanks,
        (_, 0x0A) => rule.kind = T::NotContainsBlanks,
        (_, 0x0B) => rule.kind = T::ContainsErrors,
        (_, 0x0C) => rule.kind = T::NotContainsErrors,
        (_, 0x0F..=0x18) => {
            rule.kind = T::TimePeriod;
            rule.time_period = Some(
                match template {
                    0x10 => "tomorrow",
                    0x11 => "yesterday",
                    0x12 => "last7Days",
                    0x13 => "lastMonth",
                    0x14 => "nextMonth",
                    0x15 => "thisWeek",
                    0x16 => "nextWeek",
                    0x17 => "lastWeek",
                    0x18 => "thisMonth",
                    _ => "today",
                }
                .to_owned(),
            );
        }
        (_, 0x19 | 0x1A | 0x1D | 0x1E) => {
            rule.kind = T::AboveAverage;
            rule.above_average = matches!(template, 0x19 | 0x1D);
            rule.equal_average = matches!(template, 0x1D | 0x1E);
            rule.std_dev = (param != 0).then(|| i32::try_from(param).unwrap_or(0));
        }
        (_, 0x1B) => rule.kind = T::DuplicateValues,
        _ => {}
    }
}

/// A `BrtCFVO`: what a stop is measured in, its number, whether it is
/// inclusive, and its formula when it has one.
fn cf_value(body: &[u8], context: &Context) -> Option<crate::model::CfValue> {
    let raw = if u32_at(body, 20)? == 0 {
        None
    } else {
        Some(parsed_formula(body, 24)?)
    };
    cf_value_fields(body, raw, context)
}

/// A `BrtCFVO14`: the fields of `BrtCFVO` behind an `FRTHeader` that holds
/// the formula.
fn cf_value14(body: &[u8], context: &Context) -> Option<crate::model::CfValue> {
    let (_, formulas, at) = frt_header(body)?;
    let fields = body.get(at..)?;
    let raw = formulas
        .first()
        .copied()
        .filter(|_| u32_at(fields, 20) != Some(0));
    cf_value_fields(fields, raw, context)
}

/// What both stop records share: the kind, the number, whether the stop is
/// inclusive; the formula, when there is one, stands for the number.
fn cf_value_fields(
    body: &[u8],
    raw: Option<RawFormula>,
    context: &Context,
) -> Option<crate::model::CfValue> {
    use crate::model::{CfValue, CfValueType};
    let kind = match u32_at(body, 0)? {
        // Excel 2010's automatic ends (8 and 9) are the model's min and max.
        2 | 8 => CfValueType::Min,
        3 | 9 => CfValueType::Max,
        4 => CfValueType::Percent,
        5 => CfValueType::Percentile,
        7 => CfValueType::Formula,
        _ => CfValueType::Number,
    };
    let value = if let Some((tokens, extra)) = raw {
        xls_formula::decompile(tokens, extra, Base { row: 0, col: 0 }, context)?
    } else if matches!(kind, CfValueType::Min | CfValueType::Max) {
        String::new()
    } else {
        f64_at(body, 4)?.to_string()
    };
    Some(CfValue {
        kind,
        value,
        greater_or_equal: u32_at(body, 16)? != 0,
    })
}

/// The data validations: each a `BrtDVal` with its flags, ranges, four
/// strings and two formulas.
fn validations(sheet: &mut Worksheet, data: &[u8], context: &Context) {
    for (id, body) in records(data) {
        let dv = match id {
            record::DVAL => validation(body, context),
            record::DVAL14 => validation14(body, context),
            _ => continue,
        };
        sheet.data_validations.extend(dv);
    }
}

/// A formula's tokens and the data some of them keep past it.
type RawFormula<'a> = (&'a [u8], &'a [u8]);

/// A `BrtDVal`: flags, ranges, texts, then both formulas.
fn validation(body: &[u8], context: &Context) -> Option<crate::model::DataValidation> {
    let flags = u32_at(body, 0)?;
    let (sqref, at) = ranges(body, 4)?;
    let (texts, mut at) = validation_texts(body, at)?;
    let mut formulas = [None, None];
    for slot in &mut formulas {
        let (tokens, extra) = parsed_formula(body, at)?;
        at += 8 + tokens.len() + extra.len();
        *slot = Some((tokens, extra)).filter(|(t, _)| !t.is_empty());
    }
    assemble_validation(flags, sqref, texts, formulas, context)
}

/// A `BrtDVal14`, the record of 2010 for what `BrtDVal` cannot hold: the
/// ranges and formulas sit in its `FRTHeader` (MS-XLSB 2.5.61), the flags
/// and texts after it.
fn validation14(body: &[u8], context: &Context) -> Option<crate::model::DataValidation> {
    let (sqref, found, at) = frt_header(body)?;
    let flags = u32_at(body, at)?;
    let (texts, _) = validation_texts(body, at + 4)?;
    // The bits say which of the two the formulas are, in order.
    let mut found = found.into_iter();
    let formulas = [24, 25].map(|bit| (flags & 1 << bit != 0).then(|| found.next()).flatten());
    assemble_validation(flags, sqref, texts, formulas, context)
}

/// An `FRTHeader` (MS-XLSB 2.5.61): the ranges and formulas a future
/// record carries, and where the record's own fields start.
fn frt_header(body: &[u8]) -> Option<(Vec<Range>, Vec<RawFormula<'_>>, usize)> {
    let header = u32_at(body, 0)?;
    let mut at = 4;
    if header & 1 != 0 {
        // FRTRefs: each an FRTRef of flags and a range.
        at += 4 + usize::try_from(u32_at(body, at)?).ok()? * 20;
    }
    let mut sqref = Vec::new();
    if header & 2 != 0 {
        let count = u32_at(body, at)?;
        at += 4;
        for _ in 0..count {
            let (mut more, end) = ranges(body, at + 4)?;
            sqref.append(&mut more);
            at = end;
        }
    }
    let mut formulas = Vec::new();
    if header & 4 != 0 {
        let count = u32_at(body, at)?;
        at += 4;
        for _ in 0..count {
            // `FRTFormula`: flags, then an `FRTParsedFormula`, whose two
            // lengths both come before the tokens, unlike a cell's.
            let tokens_len = usize::try_from(u32_at(body, at + 4)?).ok()?;
            let extra_len = usize::try_from(u32_at(body, at + 8)?).ok()?;
            let tokens = body.get(at + 12..at + 12 + tokens_len)?;
            let extra = body.get(at + 12 + tokens_len..at + 12 + tokens_len + extra_len)?;
            formulas.push((tokens, extra));
            at += 12 + tokens_len + extra_len;
        }
    }
    if header & 8 != 0 {
        at = wide_string(body, at)?.1;
    }
    Some((sqref, formulas, at))
}

/// An `UncheckedSqRfX`: a count of ranges, then the ranges. Returns them
/// and where they end.
fn ranges(body: &[u8], at: usize) -> Option<(Vec<Range>, usize)> {
    let count = usize::try_from(u32_at(body, at)?).ok()?;
    let mut out = Vec::new();
    let mut at = at + 4;
    for _ in 0..count {
        out.push(rfx(body, at)?);
        at += 16;
    }
    Some((out, at))
}

/// `DValStrings`: the error title and text, then the prompt's, each absent
/// as a count of all ones.
fn validation_texts(body: &[u8], mut at: usize) -> Option<([String; 4], usize)> {
    let mut texts = [const { String::new() }; 4];
    for text in &mut texts {
        if u32_at(body, at)? == u32::MAX {
            at += 4;
        } else {
            let (value, end) = wide_string(body, at)?;
            *text = value;
            at = end;
        }
    }
    Some((texts, at))
}

/// What both validation records hold, as the model's validation.
fn assemble_validation(
    flags: u32,
    sqref: Vec<Range>,
    texts: [String; 4],
    raw: [Option<RawFormula<'_>>; 2],
    context: &Context,
) -> Option<crate::model::DataValidation> {
    use crate::model::{DataValidation, ValidationErrorStyle, ValidationOperator, ValidationType};
    let kind = match flags & 0x0F {
        1 => ValidationType::Whole,
        2 => ValidationType::Decimal,
        3 => ValidationType::List,
        4 => ValidationType::Date,
        5 => ValidationType::Time,
        6 => ValidationType::TextLength,
        7 => ValidationType::Custom,
        _ => ValidationType::None,
    };
    // References that move with the cell are relative to the first cell of
    // the first range.
    let corner = sqref.first().map_or(Base { row: 0, col: 0 }, |r| Base {
        row: r.start.row.index(),
        col: r.start.col.index(),
    });
    let mut bounds = [String::new(), String::new()];
    for (text, raw) in bounds.iter_mut().zip(raw) {
        let Some((tokens, extra)) = raw else {
            continue;
        };
        let mut decompiled = xls_formula::decompile(tokens, extra, corner, context)?;
        // A list's own items are apart by U+0000, as in BIFF8.
        if kind == ValidationType::List {
            decompiled = decompiled.replace('\0', ",");
        }
        *text = decompiled;
    }
    let [error_title, error, prompt_title, prompt] = texts;
    let [formula1, formula2] = bounds;
    Some(DataValidation {
        sqref,
        kind,
        operator: match (flags >> 20) & 0x0F {
            1 => ValidationOperator::NotBetween,
            2 => ValidationOperator::Equal,
            3 => ValidationOperator::NotEqual,
            4 => ValidationOperator::GreaterThan,
            5 => ValidationOperator::LessThan,
            6 => ValidationOperator::GreaterThanOrEqual,
            7 => ValidationOperator::LessThanOrEqual,
            _ => ValidationOperator::Between,
        },
        formula1,
        formula2,
        allow_blank: flags & (1 << 8) != 0,
        hide_drop_down: flags & (1 << 9) != 0,
        show_input_message: flags & (1 << 18) != 0,
        show_error_message: flags & (1 << 19) != 0,
        error_title,
        error,
        prompt_title,
        prompt,
        error_style: match (flags >> 4) & 0x07 {
            1 => ValidationErrorStyle::Warning,
            2 => ValidationErrorStyle::Information,
            _ => ValidationErrorStyle::Stop,
        },
    })
}

/// The hyperlinks: an empty relationship id means a place in this workbook,
/// any other names the address in the sheet's relationships.
fn links(sheet: &mut Worksheet, data: &[u8], rels: &HashMap<String, super::xlsx::Relationship>) {
    use crate::model::{Hyperlink, LinkTarget};
    for (_, body) in records(data).filter(|(id, _)| *id == record::HLINK) {
        let Some(range) = rfx(body, 0) else { continue };
        let Some((rel_id, at)) = wide_string(body, 16) else {
            continue;
        };
        let Some((location, at)) = wide_string(body, at) else {
            continue;
        };
        let (tooltip, at) = wide_string(body, at).unwrap_or_default();
        let (display, _) = wide_string(body, at).unwrap_or_default();
        let target = if rel_id.is_empty() {
            LinkTarget::Inside(location)
        } else {
            let Some(rel) = rels.get(&rel_id) else {
                continue;
            };
            // A fragment rides in the location, as xlsx keeps it.
            if location.is_empty() {
                LinkTarget::Outside(rel.target.clone())
            } else {
                LinkTarget::Outside(format!("{}#{location}", rel.target))
            }
        };
        sheet.hyperlinks.push(Hyperlink {
            range,
            target,
            display: Some(display).filter(|d| !d.is_empty()),
            tooltip: Some(tooltip).filter(|t| !t.is_empty()),
        });
    }
}

/// An `RfX` at `at`: first row, last row, first column, last column.
fn rfx(body: &[u8], at: usize) -> Option<Range> {
    Some(Range::new(
        cell_ref(u32_at(body, at)?, u32_at(body, at + 8)?)?,
        cell_ref(u32_at(body, at + 4)?, u32_at(body, at + 12)?)?,
    ))
}

/// A `BrtWsProp`: the outline and fit-to-page flags, the tab colour and the
/// code name.
fn sheet_properties(sheet: &mut Worksheet, body: &[u8]) {
    let (Some(&low), Some(&high)) = (body.first(), body.get(1)) else {
        return;
    };
    let own = &mut sheet.properties;
    own.summary_below = low & 0x40 != 0;
    own.summary_right = low & 0x80 != 0;
    own.fit_to_page = high & 0x01 != 0;
    // No colour is the system's, which reads as automatic.
    own.tab_color = color(body, 3).filter(|c| *c != crate::style::Color::Auto);
    own.code_name = wide_string(body, 19)
        .map(|(name, _)| name)
        .filter(|n| !n.is_empty());
}

/// A `BrtRangeProtection` (a verifier first) or its ISO twin (a spin count
/// first, the hash, salt and algorithm last); between them the ranges, the
/// title and a security descriptor, which is skipped.
fn protected_range(body: &[u8], iso: bool) -> Option<crate::model::ProtectedRange> {
    use crate::model::{PasswordHash, ProtectedRange};
    let start = if iso { 4 } else { 2 };
    let count = usize::try_from(u32_at(body, start)?).ok()?;
    let sqref: Vec<Range> = (0..count)
        .map_while(|i| rfx(body, start + 4 + i * 16))
        .collect();
    let (name, at) = wide_string(body, start + 4 + count * 16)?;
    let descriptor = usize::try_from(u32_at(body, at)?).ok()?;
    let at = at + 4 + descriptor;
    let password = if iso {
        let buffer = |at: usize| -> Option<(Vec<u8>, usize)> {
            let size = usize::try_from(u32_at(body, at)?).ok()?;
            let end = at.checked_add(4)?.checked_add(size)?;
            Some((body.get(at + 4..end)?.to_vec(), end))
        };
        let (hash, at) = buffer(at)?;
        let (salt, at) = buffer(at)?;
        let (algorithm, _) = wide_string(body, at).unwrap_or_default();
        Some(PasswordHash::Iso {
            algorithm,
            hash: crate::model::protection::base64(&hash),
            salt: crate::model::protection::base64(&salt),
            spin_count: u32_at(body, 0)?,
        })
    } else {
        u16_at(body, 0)
            .filter(|v| *v != 0)
            .map(|v| PasswordHash::Legacy(format!("{v:X}")))
    };
    Some(ProtectedRange {
        name,
        sqref,
        password,
        security_descriptor: String::new(),
    })
}

/// A `BrtSheetProtection`, or with `iso` a `BrtSheetProtectionIso`. A flag
/// is kept only where it differs from what xlsx leaves unsaid.
fn sheet_protection(body: &[u8], iso: bool) -> Option<crate::model::SheetProtection> {
    use crate::model::{PasswordHash, SheetProtection};
    let start = if iso { 4 } else { 2 };
    let mut protection = SheetProtection::default();
    for (i, (name, default)) in SheetProtection::BINARY_ORDER.iter().enumerate() {
        let stored = u32_at(body, start + i * 4)? != 0;
        let locked = if *name == "sheet" { stored } else { !stored };
        if locked != *default
            && let Some((_, slot)) = protection.slots().into_iter().find(|(n, _)| n == name)
        {
            *slot = Some(locked);
        }
    }
    protection.password = if iso {
        let buffer = |at: usize| -> Option<(Vec<u8>, usize)> {
            let size = usize::try_from(u32_at(body, at)?).ok()?;
            let end = at.checked_add(4)?.checked_add(size)?;
            Some((body.get(at + 4..end)?.to_vec(), end))
        };
        let (hash, at) = buffer(start + 64)?;
        let (salt, at) = buffer(at)?;
        let (algorithm, _) = wide_string(body, at).unwrap_or_default();
        Some(PasswordHash::Iso {
            algorithm,
            hash: crate::model::protection::base64(&hash),
            salt: crate::model::protection::base64(&salt),
            spin_count: u32_at(body, 0)?,
        })
    } else {
        u16_at(body, 0)
            .filter(|v| *v != 0)
            .map(|v| PasswordHash::Legacy(format!("{v:X}")))
    };
    Some(protection)
}

/// A `BrtBeginHeaderFooter`: four flags and six strings, a null one empty.
fn header_footer(body: &[u8]) -> crate::model::HeaderFooter {
    let flags = u16_at(body, 0).unwrap_or(0x0C);
    let mut texts = [const { String::new() }; 6];
    let mut at = 2;
    for text in &mut texts {
        if u32_at(body, at) == Some(u32::MAX) {
            at += 4;
        } else if let Some((value, end)) = wide_string(body, at) {
            *text = value;
            at = end;
        } else {
            break;
        }
    }
    let [
        odd_header,
        odd_footer,
        even_header,
        even_footer,
        first_header,
        first_footer,
    ] = texts;
    crate::model::HeaderFooter {
        different_odd_even: flags & 0x01 != 0,
        different_first: flags & 0x02 != 0,
        scale_with_doc: flags & 0x04 != 0,
        align_with_margins: flags & 0x08 != 0,
        odd_header,
        odd_footer,
        even_header,
        even_footer,
        first_header,
        first_footer,
    }
}

/// A `BrtBrk`: where the break sits, how far it reaches, and whether the
/// user put it there.
fn page_break(body: &[u8]) -> Option<crate::model::PageBreak> {
    Some(crate::model::PageBreak {
        at: u32_at(body, 0)?,
        max: Some(u32_at(body, 8)?),
        manual: u32_at(body, 12)? != 0,
    })
}

/// One record of an auto filter, the sheet's or a table's: the range, a
/// column, its custom conditions.
fn filter_record(filter: &mut Option<AutoFilter>, id: u16, body: &[u8]) {
    // As the shortest text that reads back as the same number, which is how
    // xlsx spells the attribute.
    let number = |at: usize| f64_at(body, at).map(|n| format!("{n}"));
    let mut set = |criteria: ColumnFilter| {
        if let Some(column) = filter.as_mut().and_then(|f| f.columns.last_mut()) {
            column.filter = Some(criteria);
        }
    };
    match id {
        record::BEGIN_AFILTER => {
            if let Some(range) = rfx(body, 0) {
                *filter = Some(AutoFilter::new(range));
            }
        }
        record::BEGIN_FILTER_COLUMN => {
            if let (Some(filter), Some(col_id)) = (filter.as_mut(), u32_at(body, 0)) {
                let mut column = FilterColumn::new(col_id);
                column.hidden_button = u16_at(body, 4).is_some_and(|f| f & 1 != 0);
                filter.columns.push(column);
            }
        }
        record::BEGIN_FILTERS => set(ColumnFilter::Values {
            blank: u32_at(body, 0).is_some_and(|b| b != 0),
            values: Vec::new(),
            date_groups: Vec::new(),
        }),
        record::FILTER | record::DATE_GROUP_ITEM => {
            if let Some(ColumnFilter::Values {
                values,
                date_groups,
                ..
            }) = filter
                .as_mut()
                .and_then(|f| f.columns.last_mut())
                .and_then(|c| c.filter.as_mut())
            {
                if id == record::FILTER {
                    values.extend(wide_string(body, 0).map(|(v, _)| v));
                } else {
                    date_groups.extend(date_group(body));
                }
            }
        }
        record::TOP10_FILTER => {
            let flags = body.first().copied().unwrap_or(0);
            set(ColumnFilter::Top10 {
                value: number(1),
                percent: flags & 2 != 0,
                top: flags & 1 != 0,
                filter_value: number(9).filter(|_| flags & 4 != 0),
            });
        }
        record::DYNAMIC_FILTER => {
            let applied = body.get(4).is_some_and(|f| f & 1 != 0);
            let cft = u32_at(body, 0).unwrap_or(0);
            if let Some((_, kind)) = DYNAMIC_FILTERS.iter().find(|(c, _)| *c == cft) {
                // The boundaries mean something only for the kinds that have
                // them, and only once the filter was applied.
                let bounded = applied && (1..=0x17).contains(&cft);
                set(ColumnFilter::Dynamic {
                    kind: (*kind).to_owned(),
                    value: number(5).filter(|_| bounded),
                    max_value: number(13).filter(|_| bounded && cft >= 8),
                });
            }
        }
        record::COLOR_FILTER => set(ColumnFilter::Color {
            dxf: u32_at(body, 0).filter(|d| *d != u32::MAX),
            cell_color: u32_at(body, 4).is_none_or(|c| c != 0),
        }),
        record::ICON_FILTER => {
            if let Some(set_name) = u32_at(body, 0).and_then(|s| ICON_SETS.get(s as usize)) {
                set(ColumnFilter::Icon {
                    icon_set: (*set_name).to_owned(),
                    icon_id: u32_at(body, 4).filter(|i| *i != u32::MAX),
                });
            }
        }
        record::BEGIN_CUSTOM_FILTERS => {
            if let Some(column) = filter.as_mut().and_then(|f| f.columns.last_mut()) {
                column.filter = Some(ColumnFilter::Custom {
                    and: u32_at(body, 0) == Some(1),
                    rules: Vec::new(),
                });
            }
        }
        record::CUSTOM_FILTER => {
            if let Some(rule) = custom_filter(body)
                && let Some(ColumnFilter::Custom { rules, .. }) = filter
                    .as_mut()
                    .and_then(|f| f.columns.last_mut())
                    .and_then(|c| c.filter.as_mut())
            {
                rules.push(rule);
            }
        }
        _ => {}
    }
}

/// A record of an auto filter or a sort. A sort belongs to the filter
/// while the filter's records are open, else to the sheet or the table.
fn filter_or_sort(
    filter: &mut Option<AutoFilter>,
    own: &mut Option<SortState>,
    in_filter: &mut bool,
    id: u16,
    body: &[u8],
) {
    if id != record::BEGIN_SORT_STATE && id != record::BEGIN_SORT_COND {
        *in_filter = id != record::END_AFILTER;
        filter_record(filter, id, body);
        return;
    }
    let sort = match filter {
        Some(filter) if *in_filter => &mut filter.sort_state,
        _ => own,
    };
    sort_record(sort, id, body);
}

/// A `BrtBeginSortState` opens a sort; each `BrtBeginSortCond` adds a key.
fn sort_record(sort: &mut Option<SortState>, id: u16, body: &[u8]) {
    if id == record::BEGIN_SORT_STATE {
        let (Some(flags), Some(range)) = (u16_at(body, 0), rfx(body, 2)) else {
            return;
        };
        let mut state = SortState::new(range);
        state.column_sort = flags & 1 != 0;
        state.case_sensitive = flags & 2 != 0;
        state.sort_method = (flags & 4 != 0).then(|| "stroke".to_owned());
        *sort = Some(state);
        return;
    }
    let (Some(state), Some(flags), Some(range)) = (sort.as_mut(), u16_at(body, 0), rfx(body, 2))
    else {
        return;
    };
    let mut key = SortCondition::new(range);
    key.descending = flags & 1 != 0;
    let (first, second) = (u32_at(body, 18), u32_at(body, 22));
    match (flags >> 1) & 0x0F {
        1 | 2 => {
            key.sort_by = Some(
                if flags >> 1 & 0x0F == 1 {
                    "cellColor"
                } else {
                    "fontColor"
                }
                .to_owned(),
            );
            key.dxf = first;
        }
        3 => {
            key.sort_by = Some("icon".to_owned());
            key.icon_set = first
                .and_then(|s| ICON_SETS.get(s as usize))
                .map(|s| (*s).to_owned());
            key.icon_id = second.filter(|i| *i != u32::MAX);
        }
        _ => {}
    }
    key.custom_list = nullable_string(body, 26).and_then(|(text, _)| text);
    state.conditions.push(key);
}

/// A `BrtAFilterDateGroupItem`: a date down to the part `dntChecked` names.
fn date_group(body: &[u8]) -> Option<DateGroup> {
    let depth = usize::try_from(u32_at(body, 20)?).ok()?;
    let grouping = DATE_GROUPINGS.get(depth)?;
    let part = |level: usize, value: Option<u32>| value.filter(|_| depth >= level);
    let short = |at: usize| u16_at(body, at).map(u32::from);
    Some(DateGroup {
        year: short(0),
        month: part(1, short(2)),
        day: part(2, u32_at(body, 4)),
        hour: part(3, short(8)),
        minute: part(4, short(10)),
        second: part(5, short(12)),
        grouping: (*grouping).to_owned(),
    })
}

/// The parts a date filter groups by, in the order `dntChecked` numbers
/// them.
pub(crate) const DATE_GROUPINGS: [&str; 6] = ["year", "month", "day", "hour", "minute", "second"];

/// The criteria of a dynamic filter by their number (`cft`, MS-XLSB 2.4.362)
/// and the name xlsx gives them.
pub(crate) const DYNAMIC_FILTERS: [(u32, &str); 35] = [
    (0x00, "null"),
    (0x01, "aboveAverage"),
    (0x02, "belowAverage"),
    (0x08, "tomorrow"),
    (0x09, "today"),
    (0x0A, "yesterday"),
    (0x0B, "nextWeek"),
    (0x0C, "thisWeek"),
    (0x0D, "lastWeek"),
    (0x0E, "nextMonth"),
    (0x0F, "thisMonth"),
    (0x10, "lastMonth"),
    (0x11, "nextQuarter"),
    (0x12, "thisQuarter"),
    (0x13, "lastQuarter"),
    (0x14, "nextYear"),
    (0x15, "thisYear"),
    (0x16, "lastYear"),
    (0x17, "yearToDate"),
    (0x18, "Q1"),
    (0x19, "Q2"),
    (0x1A, "Q3"),
    (0x1B, "Q4"),
    (0x1C, "M1"),
    (0x1D, "M2"),
    (0x1E, "M3"),
    (0x1F, "M4"),
    (0x20, "M5"),
    (0x21, "M6"),
    (0x22, "M7"),
    (0x23, "M8"),
    (0x24, "M9"),
    (0x25, "M10"),
    (0x26, "M11"),
    (0x27, "M12"),
];

/// A `BrtRowHdr`, past the row number: its height and what is done to it.
fn row_properties(body: &[u8], default_height: u16) -> RowProperties {
    let flags = body.get(11).copied().unwrap_or(0);
    RowProperties {
        // The height is in twips, a twentieth of a point, and is kept only
        // where it says something the sheet default does not.
        height: u16_at(body, 8)
            .filter(|twips| *twips != default_height)
            .map(|twips| f64::from(twips) / 20.0),
        custom_height: flags & 0x20 != 0,
        hidden: flags & 0x10 != 0,
        // `fGhostDirty` says `ixfe` is the row's own format rather than
        // whatever the field happened to hold.
        style: (flags & 0x40 != 0)
            .then(|| u32_at(body, 4))
            .flatten()
            .map(StyleId::from_index),
        outline_level: flags & 0x07,
        collapsed: flags & 0x08 != 0,
    }
}

/// A `BrtBeginWsView`: what the sheet shows, where it is scrolled to, and
/// its zoom - current, normal and page layout, at 18, 20 and 24. A zoom of
/// 100 % is the default xlsx leaves unsaid, so it reads as none.
fn sheet_view(view: &mut SheetView, body: &[u8]) {
    let zoom = |at: usize| {
        u16_at(body, at)
            .filter(|z| ![0, 100].contains(z))
            .map(u32::from)
    };
    view.zoom_scale = zoom(18);
    view.zoom_scale_normal = zoom(20);
    view.zoom_scale_page_layout = zoom(24);
    let Some(flags) = u16_at(body, 0) else {
        return;
    };
    view.show_grid_lines = flags & 0x0004 != 0;
    view.show_row_col_headers = flags & 0x0008 != 0;
    view.show_zeros = flags & 0x0010 != 0;
    view.right_to_left = flags & 0x0020 != 0;
    view.tab_selected = flags & 0x0040 != 0;
    view.window_protection = flags & 0x0001 != 0;
    view.show_formulas = flags & 0x0002 != 0;
    view.show_ruler = flags & 0x0080 != 0;
    view.show_outline_symbols = flags & 0x0100 != 0;
    view.show_white_space = flags & 0x0400 == 0;
    if let (Some(row), Some(col)) = (u32_at(body, 6), u32_at(body, 10))
        && (row, col) != (0, 0)
    {
        view.top_left_cell = cell_ref(row, col);
    }
}

/// A `BrtPane`: where the sheet is split and whether the split is frozen.
fn pane(body: &[u8]) -> Option<Pane> {
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "a split is a small count of rows or columns, written as a double"
    )]
    let split = |at: usize| f64_at(body, at).unwrap_or(0.0).max(0.0) as u32;
    let flags = *body.get(28)?;
    Some(Pane {
        x_split: split(0),
        y_split: split(8),
        top_left_cell: cell_ref(u32_at(body, 16)?, u32_at(body, 20)?),
        active_pane: pane_position(u32_at(body, 24)?),
        // The two bits are "frozen" and "frozen without a split to drag".
        state: if flags & 0x01 == 0 {
            PaneState::Split
        } else if flags & 0x02 == 0 {
            PaneState::FrozenSplit
        } else {
            PaneState::Frozen
        },
    })
}

/// A `BrtSel`: which pane, where the cursor is, and what is selected.
fn selection(body: &[u8], split: bool) -> Option<Selection> {
    let position = pane_position(u32_at(body, 0)?);
    let count = usize::try_from(u32_at(body, 16)?).ok()?;
    let mut sqref = Vec::with_capacity(count.min(1024));
    for i in 0..count {
        let at = 20 + i * 16;
        let (Some(first), Some(last)) = (
            cell_ref(u32_at(body, at)?, u32_at(body, at + 8)?),
            cell_ref(u32_at(body, at + 4)?, u32_at(body, at + 12)?),
        ) else {
            break;
        };
        sqref.push(Range::new(first, last));
    }
    Some(Selection {
        // An unsplit sheet has one selection, and which pane it belongs to is
        // then not worth saying - xlsx writes no `pane` attribute for it.
        pane: split.then_some(position),
        active_cell: cell_ref(u32_at(body, 4)?, u32_at(body, 8)?),
        sqref,
    })
}

/// Whether a selection says no more than the default does: the cursor on A1
/// and that one cell selected.
fn is_corner(selection: &Selection) -> bool {
    let Some(corner) = cell_ref(0, 0) else {
        return false;
    };
    selection.active_cell == Some(corner)
        && selection
            .sqref
            .iter()
            .all(|range| range.start == corner && range.end == corner)
}

/// Which pane a number names.
fn pane_position(value: u32) -> PanePosition {
    match value {
        1 => PanePosition::TopRight,
        2 => PanePosition::BottomLeft,
        3 => PanePosition::TopLeft,
        _ => PanePosition::BottomRight,
    }
}

/// A `BrtCustomFilter`: how to compare, and against what.
fn custom_filter(body: &[u8]) -> Option<CustomFilter> {
    let operator = match body.get(1)? {
        1 => FilterOperator::LessThan,
        3 => FilterOperator::LessThanOrEqual,
        4 => FilterOperator::GreaterThan,
        5 => FilterOperator::NotEqual,
        6 => FilterOperator::GreaterThanOrEqual,
        _ => FilterOperator::Equal,
    };
    // The value is a number or a string, by the byte before the operator.
    let value = match body.first()? {
        // As the shortest text that reads back as the same number, which is
        // how xlsx spells the attribute.
        0x04 => format!("{}", f64_at(body, 2)?),
        0x06 => wide_string(body, 2)?.0,
        _ => return None,
    };
    Some(CustomFilter { operator, value })
}

/// What one cell record holds.
fn cell_value(
    id: u16,
    body: &[u8],
    row: u32,
    col: u32,
    strings: &[CellValue],
    groups: &HashMap<(u32, u32), GroupFormula<'_>>,
    context: &Context,
) -> Option<CellValue> {
    // Every cell record opens with its column and style; the value follows.
    let at = 8;
    Some(match id {
        record::CELL_BLANK => CellValue::Empty,
        record::CELL_RK => CellValue::Number(rk_number(u32_at(body, at)?)),
        record::CELL_ERROR => CellValue::Error(xls_formula::error(*body.get(at)?)),
        record::CELL_BOOL => CellValue::Bool(*body.get(at)? != 0),
        record::CELL_REAL => CellValue::Number(f64_at(body, at)?),
        record::CELL_ST => CellValue::text(wide_string(body, at)?.0),
        record::CELL_ISST => strings
            .get(usize::try_from(u32_at(body, at)?).ok()?)?
            .clone(),
        record::FMLA_STRING | record::FMLA_NUM | record::FMLA_BOOL | record::FMLA_ERROR => {
            let (cached, after) = match id {
                record::FMLA_NUM => (CellValue::Number(f64_at(body, at)?), at + 8),
                record::FMLA_BOOL => (CellValue::Bool(*body.get(at)? != 0), at + 1),
                record::FMLA_ERROR => {
                    (CellValue::Error(xls_formula::error(*body.get(at)?)), at + 1)
                }
                _ => {
                    let (text, end) = wide_string(body, at)?;
                    (CellValue::text(text), end)
                }
            };
            // Two flag bytes sit between the cached result and the formula.
            let (tokens, extra) = parsed_formula(body, after + 2)?;
            let formula = formula_text(tokens, extra, row, col, groups, context);
            match formula {
                Some(formula) => CellValue::Formula {
                    formula,
                    cached: Some(Box::new(cached)),
                },
                // A formula whose tokens this crate cannot read leaves the
                // value it last came out as, which is true as far as it goes.
                None => cached,
            }
        }
        _ => return None,
    })
}

/// The text of a cell's formula, following `PtgExp` to the group formula it
/// points at.
fn formula_text(
    tokens: &[u8],
    extra: &[u8],
    row: u32,
    col: u32,
    groups: &HashMap<(u32, u32), GroupFormula<'_>>,
    context: &Context,
) -> Option<String> {
    let base = Base { row, col };
    if tokens.first() == Some(&0x01) {
        // `PtgExp` names the first cell of a shared or array formula: the row
        // in the token, the column in the data that follows the stream.
        let anchor = (u32_at(tokens, 1)?, u32_at(extra, 0)?);
        let group = groups.get(&anchor)?;
        // An array formula belongs to its first cell; the others show their
        // part of its result and say nothing themselves.
        if group.array && (row, col) != anchor {
            return None;
        }
        if (row, col) > group.last {
            return None;
        }
        return xls_formula::decompile(group.tokens, group.extra, base, context);
    }
    xls_formula::decompile(tokens, extra, base, context)
}

/// A `BrtColInfo`: the width and flags of a run of columns.
fn column_info(sheet: &mut Worksheet, body: &[u8]) {
    let (Some(first), Some(last), Some(width), Some(flags)) = (
        u32_at(body, 0),
        u32_at(body, 4),
        u32_at(body, 8),
        u16_at(body, 16),
    ) else {
        return;
    };
    let (Ok(first), Ok(last)) = (
        Col::from_one_based(u64::from(first) + 1),
        Col::from_one_based(u64::from(last) + 1),
    ) else {
        return;
    };
    let mut run = ColumnRun::new(first, last);
    // The width is in two hundred fifty-sixths of a character.
    run.width = Some(f64::from(width) / 256.0);
    run.custom_width = flags & 0x0002 != 0;
    run.hidden = flags & 0x0001 != 0;
    run.best_fit = flags & 0x0004 != 0;
    run.outline_level = u8::try_from((flags >> 8) & 0x07).unwrap_or(0);
    run.collapsed = flags & 0x1000 != 0;
    if run.is_meaningful() {
        sheet.columns.push(run);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// One converter writes `workbook.bin` twice over; the book ends at its
    /// first `BrtEndBook`, and the sheets after it are not sheets.
    #[test]
    fn the_workbook_ends_at_its_end_record() {
        let wide = |text: &str| {
            let units: Vec<u16> = text.encode_utf16().collect();
            let mut out = u32::try_from(units.len())
                .unwrap_or(0)
                .to_le_bytes()
                .to_vec();
            for u in units {
                out.extend_from_slice(&u.to_le_bytes());
            }
            out
        };
        let mut sheet = vec![0u8; 8];
        sheet.extend(wide("rId1"));
        sheet.extend(wide("Лист1"));
        let mut book = record(record::BUNDLE_SH, &sheet);
        book.extend(record(record::END_BOOK, &[]));
        let twice = [book.clone(), book].concat();
        let header = workbook(&twice).unwrap_or_else(|e| unreachable!("{e}"));
        assert_eq!(header.sheets.len(), 1);
    }

    /// A `RichStr` laid out as MS-XLSB 2.5.121 has it: flags, the text,
    /// then the runs with where each starts in UTF-16 units and its font.
    /// No file with one was at hand, so the layout is the specification's.
    #[test]
    fn a_rich_shared_string_keeps_its_runs() {
        use crate::model::TextRun;
        let text = "a𝄞bc";
        let units: Vec<u16> = text.encode_utf16().collect();
        let mut body = vec![0x01];
        body.extend_from_slice(&u32::try_from(units.len()).unwrap_or(0).to_le_bytes());
        for u in &units {
            body.extend_from_slice(&u.to_le_bytes());
        }
        body.extend_from_slice(&2u32.to_le_bytes());
        // "𝄞b" in font 1 (the clef is two units), "c" in font 0.
        for (ich, font) in [(1u16, 1u16), (4, 0)] {
            body.extend_from_slice(&ich.to_le_bytes());
            body.extend_from_slice(&font.to_le_bytes());
        }
        let bold = crate::style::Font {
            bold: true,
            ..crate::style::Font::default()
        };
        let fonts = [crate::style::Font::default(), bold.clone()];
        let Some(CellValue::RichText(runs)) = rich_string(&body, &fonts) else {
            unreachable!("a rich string")
        };
        assert_eq!(
            runs,
            [
                TextRun {
                    text: "a".into(),
                    font: None
                },
                TextRun {
                    text: "𝄞b".into(),
                    font: Some((&bold).into())
                },
                TextRun {
                    text: "c".into(),
                    font: Some((&fonts[0]).into())
                },
            ]
        );
        // Without the flag, the same text is plain.
        body[0] = 0;
        assert_eq!(rich_string(&body, &fonts), Some(CellValue::text(text)));
    }

    /// Builds a record: its number and length, both seven bits at a time.
    fn record(id: u16, body: &[u8]) -> Vec<u8> {
        let mut out = Vec::new();
        if id < 0x80 {
            out.push(u8::try_from(id).unwrap_or(0));
        } else {
            out.push(u8::try_from(id & 0x7F).unwrap_or(0) | 0x80);
            out.push(u8::try_from(id >> 7).unwrap_or(0));
        }
        let mut size = body.len();
        loop {
            let byte = u8::try_from(size & 0x7F).unwrap_or(0);
            size >>= 7;
            out.push(if size == 0 { byte } else { byte | 0x80 });
            if size == 0 {
                break;
            }
        }
        out.extend_from_slice(body);
        out
    }

    #[test]
    fn records_carry_their_number_and_length_in_seven_bit_pieces() {
        let mut stream = record(7, &[1, 2, 3]);
        stream.extend(record(427, &[0; 200]));
        let read: Vec<_> = records(&stream)
            .map(|(id, body)| (id, body.len()))
            .collect();
        assert_eq!(read, [(7, 3), (427, 200)]);
    }

    #[test]
    fn a_stream_cut_short_stops_rather_than_inventing_a_record() {
        let mut stream = record(7, &[1, 2, 3]);
        stream.truncate(stream.len() - 1);
        assert_eq!(records(&stream).count(), 0, "the body is not all there");
        assert_eq!(records(&[0x80]).count(), 0, "the number is not all there");
    }

    #[test]
    fn rk_numbers_come_in_four_shapes() {
        // The top thirty bits of a double, the same divided by a hundred, an
        // integer, and an integer divided by a hundred.
        assert!((rk_number(0x4059_0000) - 100.0).abs() < 1e-9);
        assert!((rk_number(0x4059_0001) - 1.0).abs() < 1e-9);
        assert!((rk_number((100 << 2) | 0x02) - 100.0).abs() < 1e-9);
        assert!((rk_number((100 << 2) | 0x03) - 1.0).abs() < 1e-9);
        // Negative integers keep their sign.
        #[expect(clippy::cast_sign_loss, reason = "the field holds the bits")]
        let negative = ((-25i32 << 2) as u32) | 0x02;
        assert!((rk_number(negative) + 25.0).abs() < 1e-9);
    }

    #[test]
    fn a_string_that_claims_more_than_the_part_holds_is_refused() {
        let mut body = vec![0xFF, 0xFF, 0xFF, 0xFF];
        body.extend_from_slice(b"ab");
        assert_eq!(wide_string(&body, 0), None);
        let mut good = 2u32.to_le_bytes().to_vec();
        good.extend_from_slice(&[b'h', 0, b'i', 0]);
        assert_eq!(wide_string(&good, 0), Some(("hi".to_owned(), 8)));
    }
}
