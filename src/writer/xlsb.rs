//! Writing xlsb (BIFF12): the mirror of `reader::xlsb`.
//!
//! The package is xlsx's with the workbook, its sheets, styles and shared
//! strings as record streams. The records and their order follow what Excel
//! writes for a plain workbook, minus the "future record" wrappers
//! (`BrtACBegin`/`BrtACEnd`) a reader may skip.
//!
//! What is written: values, shared strings with their runs, formulas as
//! tokens with their cached results (array formulas included), defined names,
//! the whole cell style, column widths, row heights and outline, merges, the
//! sheet view with panes and selections, the auto filter with every kind
//! of column criteria, sheet visibility and properties, hyperlinks, sheet
//! protection and protected ranges, print options, margins, page setup,
//! headers and footers, page breaks, data validations, conditional formats
//! with their differential styles, tables, notes, the active tab, the epoch,
//! the theme and the document properties. The records and their order
//! follow MS-XLSB (the `WORKSHEET` grammar of 2.1.7.62) where no Excel file
//! shows them.
//!
//! Drawings - charts, pictures, shapes - and the VML boxes behind notes are
//! the same XML parts in xlsb as in xlsx, and go through the same
//! preparation; the sheet points at them with `BrtDrawing` and
//! `BrtLegacyDrawing`.
//!
//! Pivot tables are written from the model in every case, binary parts of
//! their own (`pivot`): the cache without records, refreshed on load.
//!
//! A dynamic array is an array formula whose anchor cell carries a
//! `BrtCellMeta` pointing at the one block of `xl/metadata.bin`, the binary
//! form of the `XLDAPR` mark xlsx keeps in `xl/metadata.xml`.

mod pivot;

use super::xls_formula::{self, Compiled, Links, Place};
use super::xmlesc::escape;
use crate::error::{Error, Result};
use crate::formula::eval::{Engine, Origin};
use crate::formula::value::Value as FormulaValue;
use crate::model::{
    CellValue, PanePosition, PaneState, Selection, SheetVisibility, Spreadsheet, TextRun, Worksheet,
};
use crate::reader::xlsb::{
    DATE_GROUPINGS, DYNAMIC_FILTERS, ICON_SETS, ICON_SETS14, LINES, PATTERNS,
};
use crate::shared::date::Epoch;
use crate::style::{
    Alignment, Borders, Color, DiagonalDirection, Fill, Font, FontScheme, HorizontalAlign,
    NumberFormat, Pattern, Protection, ProtectionState, Script, Style, Underline, VerticalAlign,
};
use crate::{CellRef, Range};
use std::collections::{BTreeSet, HashMap};
use std::fmt::Write as _;
use std::io::{Seek, Write};

/// Something of a workbook [`write_xlsb`] leaves out or writes as less
/// than it is, as [`losses`] lists it. Sheets are by index, and the rest by
/// their place in the sheet's list.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum XlsbLoss {
    /// A sheet's form controls, all of them: xlsb keeps them in records
    /// this writer does not make.
    Controls {
        /// The sheet.
        sheet: usize,
    },
    /// A sheet's sparklines, all of them, for the same reason.
    Sparklines {
        /// The sheet.
        sheet: usize,
    },
    /// A sheet's slicers, all of them: xlsb keeps them, and their caches,
    /// in binary parts this writer does not make. Their frames stay in the
    /// drawing.
    Slicers {
        /// The sheet.
        sheet: usize,
    },
    /// A sheet's scenarios, all of them.
    Scenarios {
        /// The sheet.
        sheet: usize,
    },
    /// The workbook's custom views and each sheet's part in them
    /// (`Spreadsheet::custom_views`, `Worksheet::custom_views`), all of
    /// them: `BrtUserBookView` and `BrtBeginUserShView` are not written.
    CustomViews,
    /// A sheet's skipped error-checking rules (`ignored_errors`), all of
    /// them: `BrtCellIgnoreEC` is not written.
    IgnoredErrors {
        /// The sheet.
        sheet: usize,
    },
    /// A chart sheet, written as a worksheet holding its chart: xlsb's
    /// chart sheet is a stream of records this writer does not make.
    ChartSheet {
        /// The sheet.
        sheet: usize,
    },
    /// A cell formula no BIFF12 formula holds, as a `LAMBDA` called in
    /// place: the cell is written as the value it came out as.
    Formula {
        /// The sheet.
        sheet: usize,
        /// The cell.
        cell: CellRef,
    },
    /// A data validation whose formula neither record holds, as one calling
    /// `LAMBDA`: it is not written.
    Validation {
        /// The sheet.
        sheet: usize,
        /// Its place in `data_validations`.
        index: usize,
    },
    /// A conditional format rule whose formula neither record holds: it is
    /// not written.
    ConditionalRule {
        /// The sheet.
        sheet: usize,
        /// The block's place in `conditional_formats`.
        format: usize,
        /// The rule's place in the block.
        rule: usize,
    },
    /// A table's calculated column formula the format cannot hold: the
    /// column is written without it.
    CalculatedColumn {
        /// The sheet.
        sheet: usize,
        /// The table's place in `tables`.
        table: usize,
        /// The column's place in the table.
        column: usize,
    },
    /// A defined name whose formula the format cannot hold: it is written
    /// as `#REF!`.
    Name {
        /// Its place in `defined_names`.
        index: usize,
    },
}

/// What [`write_xlsb`] would leave out of `book`, in sheet order; empty when
/// it writes everything the model holds. The formulas are compiled by the
/// code that writes them, so a rule is listed exactly when writing drops it.
///
/// It costs about what working out the parts of a write does: every
/// formula is parsed and compiled.
///
/// ponytail: the carried parts a sheet reaches that xlsb keeps in binary
/// records of its own (a timeline) and an `<extLst>` read from xlsx are not
/// listed; telling them from what the model rewrites anyway
/// takes the list of parts per role.
#[must_use]
pub fn losses(book: &Spreadsheet) -> Vec<XlsbLoss> {
    let plan = Plan::new(book, crate::progress::Options::default().thread_budget());
    let mut out = Vec::new();
    for (index, sheet) in book.sheets().iter().enumerate() {
        let whole = [
            (
                !sheet.controls.is_empty(),
                XlsbLoss::Controls { sheet: index },
            ),
            (
                !sheet.sparklines.is_empty(),
                XlsbLoss::Sparklines { sheet: index },
            ),
            (
                !sheet.slicers.is_empty(),
                XlsbLoss::Slicers { sheet: index },
            ),
            (
                !sheet.scenarios.list.is_empty(),
                XlsbLoss::Scenarios { sheet: index },
            ),
            (
                !sheet.ignored_errors.is_empty(),
                XlsbLoss::IgnoredErrors { sheet: index },
            ),
            (
                sheet.kind == crate::model::SheetKind::Chart,
                XlsbLoss::ChartSheet { sheet: index },
            ),
        ];
        out.extend(
            whole
                .into_iter()
                .filter_map(|(lost, loss)| lost.then_some(loss)),
        );
        let mut cells: Vec<CellRef> = plan
            .values
            .keys()
            .filter(|(s, _)| *s == index)
            .map(|(_, at)| *at)
            .collect();
        cells.sort_unstable_by_key(|at| (at.row, at.col));
        out.extend(
            cells
                .into_iter()
                .map(|cell| XlsbLoss::Formula { sheet: index, cell }),
        );
        out.extend(
            (0..sheet.data_validations.len())
                .filter(|at| !plan.validations.contains_key(&(index, *at)))
                .map(|at| XlsbLoss::Validation {
                    sheet: index,
                    index: at,
                }),
        );
        for (format, cf) in sheet.conditional_formats.iter().enumerate() {
            out.extend(
                (0..cf.rules.len())
                    .filter(|rule| !plan.cf_rules.contains_key(&(index, format, *rule)))
                    .map(|rule| XlsbLoss::ConditionalRule {
                        sheet: index,
                        format,
                        rule,
                    }),
            );
        }
        for (t, table) in sheet.tables.iter().enumerate() {
            for (c, column) in table.columns.iter().enumerate() {
                if column.calculated_formula.is_some()
                    && !plan.calculated.contains_key(&(index, t, c))
                {
                    out.push(XlsbLoss::CalculatedColumn {
                        sheet: index,
                        table: t,
                        column: c,
                    });
                }
            }
        }
    }
    out.extend(
        plan.names
            .iter()
            .enumerate()
            .filter(|(_, compiled)| compiled.is_none())
            .map(|(index, _)| XlsbLoss::Name { index }),
    );
    if !book.custom_views.is_empty() || book.sheets().iter().any(|s| !s.custom_views.is_empty()) {
        out.push(XlsbLoss::CustomViews);
    }
    out
}

/// Record numbers this writer uses.
mod record {
    pub const ROW_HDR: u16 = 0;
    pub const CELL_BLANK: u16 = 1;
    pub const CELL_ERROR: u16 = 3;
    pub const CELL_BOOL: u16 = 4;
    pub const CELL_REAL: u16 = 5;
    pub const CELL_ISST: u16 = 7;
    pub const FMLA_STRING: u16 = 8;
    pub const FMLA_NUM: u16 = 9;
    pub const FMLA_BOOL: u16 = 10;
    pub const FMLA_ERROR: u16 = 11;
    pub const SST_ITEM: u16 = 19;
    pub const NAME: u16 = 39;
    pub const FONT: u16 = 43;
    pub const FMT: u16 = 44;
    pub const FILL: u16 = 45;
    pub const BORDER: u16 = 46;
    pub const XF: u16 = 47;
    pub const STYLE: u16 = 48;
    pub const COL_INFO: u16 = 60;
    pub const FILE_VERSION: u16 = 128;
    pub const BEGIN_SHEET: u16 = 129;
    pub const END_SHEET: u16 = 130;
    pub const BEGIN_BOOK: u16 = 131;
    pub const END_BOOK: u16 = 132;
    pub const BEGIN_WS_VIEWS: u16 = 133;
    pub const END_WS_VIEWS: u16 = 134;
    pub const BEGIN_BOOK_VIEWS: u16 = 135;
    pub const END_BOOK_VIEWS: u16 = 136;
    pub const BEGIN_WS_VIEW: u16 = 137;
    pub const END_WS_VIEW: u16 = 138;
    pub const BEGIN_BUNDLE_SHS: u16 = 143;
    pub const END_BUNDLE_SHS: u16 = 144;
    pub const BEGIN_SHEET_DATA: u16 = 145;
    pub const END_SHEET_DATA: u16 = 146;
    pub const WS_PROP: u16 = 147;
    pub const WS_DIM: u16 = 148;
    pub const PANE: u16 = 151;
    pub const SEL: u16 = 152;
    pub const WB_PROP: u16 = 153;
    pub const BUNDLE_SH: u16 = 156;
    pub const CALC_PROP: u16 = 157;
    pub const BOOK_VIEW: u16 = 158;
    pub const BEGIN_SST: u16 = 159;
    pub const END_SST: u16 = 160;
    pub const BEGIN_AFILTER: u16 = 161;
    pub const END_AFILTER: u16 = 162;
    pub const BEGIN_FILTER_COLUMN: u16 = 163;
    pub const END_FILTER_COLUMN: u16 = 164;
    pub const BEGIN_CUSTOM_FILTERS: u16 = 172;
    pub const END_CUSTOM_FILTERS: u16 = 173;
    pub const BEGIN_FILTERS: u16 = 165;
    pub const END_FILTERS: u16 = 166;
    pub const FILTER: u16 = 167;
    pub const COLOR_FILTER: u16 = 168;
    pub const ICON_FILTER: u16 = 169;
    pub const TOP10_FILTER: u16 = 170;
    pub const DYNAMIC_FILTER: u16 = 171;
    pub const DATE_GROUP_ITEM: u16 = 175;
    pub const CUSTOM_FILTER: u16 = 174;
    pub const MERGE_CELL: u16 = 176;
    pub const BEGIN_MERGE_CELLS: u16 = 177;
    pub const END_MERGE_CELLS: u16 = 178;
    pub const BEGIN_STYLE_SHEET: u16 = 278;
    pub const END_STYLE_SHEET: u16 = 279;
    pub const PRINT_OPTIONS: u16 = 477;
    pub const MARGINS: u16 = 476;
    pub const PAGE_SETUP: u16 = 478;
    pub const BEGIN_EXTERNALS: u16 = 353;
    pub const END_EXTERNALS: u16 = 354;
    pub const SUP_SELF: u16 = 357;
    pub const EXTERN_SHEET: u16 = 362;
    pub const BEGIN_COL_INFOS: u16 = 390;
    pub const END_COL_INFOS: u16 = 391;
    pub const ARR_FMLA: u16 = 426;
    pub const CELL_META: u16 = 49;
    pub const WS_FMT_INFO: u16 = 485;
    pub const BEGIN_DXFS: u16 = 505;
    pub const END_DXFS: u16 = 506;
    pub const BEGIN_TABLE_STYLES: u16 = 508;
    pub const END_TABLE_STYLES: u16 = 509;
    pub const BEGIN_FILLS: u16 = 603;
    pub const END_FILLS: u16 = 604;
    pub const BEGIN_FONTS: u16 = 611;
    pub const END_FONTS: u16 = 612;
    pub const BEGIN_BORDERS: u16 = 613;
    pub const END_BORDERS: u16 = 614;
    pub const BEGIN_FMTS: u16 = 615;
    pub const END_FMTS: u16 = 616;
    pub const BEGIN_CELL_XFS: u16 = 617;
    pub const END_CELL_XFS: u16 = 618;
    pub const BEGIN_STYLES: u16 = 619;
    pub const END_STYLES: u16 = 620;
    pub const BEGIN_CELL_STYLE_XFS: u16 = 626;
    pub const END_CELL_STYLE_XFS: u16 = 627;
    pub const BEGIN_RW_BRK: u16 = 392;
    pub const END_RW_BRK: u16 = 393;
    pub const BEGIN_COL_BRK: u16 = 394;
    pub const END_COL_BRK: u16 = 395;
    pub const BRK: u16 = 396;
    pub const BEGIN_HEADER_FOOTER: u16 = 479;
    pub const END_HEADER_FOOTER: u16 = 480;
    pub const HLINK: u16 = 494;
    pub const SHEET_PROTECTION: u16 = 535;
    pub const SHEET_PROTECTION_ISO: u16 = 678;
    pub const RANGE_PROTECTION: u16 = 536;
    pub const BEGIN_LIST: u16 = 343;
    pub const END_LIST: u16 = 344;
    pub const BEGIN_LIST_COLS: u16 = 345;
    pub const END_LIST_COLS: u16 = 346;
    pub const BEGIN_LIST_COL: u16 = 347;
    pub const END_LIST_COL: u16 = 348;
    pub const LIST_CC_FMLA: u16 = 351;
    pub const DRAWING: u16 = 550;
    pub const LEGACY_DRAWING: u16 = 551;
    pub const BK_HIM: u16 = 562;
    pub const BEGIN_COMMENTS: u16 = 628;
    pub const END_COMMENTS: u16 = 629;
    pub const BEGIN_COMMENT_AUTHORS: u16 = 630;
    pub const END_COMMENT_AUTHORS: u16 = 631;
    pub const COMMENT_AUTHOR: u16 = 632;
    pub const BEGIN_COMMENT_LIST: u16 = 633;
    pub const END_COMMENT_LIST: u16 = 634;
    pub const BEGIN_COMMENT: u16 = 635;
    pub const END_COMMENT: u16 = 636;
    pub const COMMENT_TEXT: u16 = 637;
    pub const BEGIN_PIVOT_CACHE_IDS: u16 = 384;
    pub const END_PIVOT_CACHE_IDS: u16 = 385;
    pub const BEGIN_PIVOT_CACHE_ID: u16 = 386;
    pub const END_PIVOT_CACHE_ID: u16 = 387;
    pub const TABLE_STYLE_CLIENT: u16 = 513;
    pub const BEGIN_LIST_PARTS: u16 = 660;
    pub const LIST_PART: u16 = 661;
    pub const END_LIST_PARTS: u16 = 662;
    pub const RANGE_PROTECTION_ISO: u16 = 680;
    pub const DVAL: u16 = 64;
    pub const DXF: u16 = 507;
    pub const BEGIN_CONDITIONAL_FORMATTING: u16 = 461;
    pub const END_CONDITIONAL_FORMATTING: u16 = 462;
    pub const BEGIN_CF_RULE: u16 = 463;
    pub const END_CF_RULE: u16 = 464;
    pub const BEGIN_ICON_SET: u16 = 465;
    pub const END_ICON_SET: u16 = 466;
    pub const BEGIN_DATABAR: u16 = 467;
    pub const END_DATABAR: u16 = 468;
    pub const BEGIN_COLOR_SCALE: u16 = 469;
    pub const END_COLOR_SCALE: u16 = 470;
    pub const CFVO: u16 = 471;
    pub const COLOR: u16 = 564;
    pub const BEGIN_DVALS: u16 = 573;
    pub const DVAL14: u16 = 1053;
    pub const BEGIN_DVALS14: u16 = 1054;
    pub const END_DVALS14: u16 = 1154;
    pub const FRT_BEGIN: u16 = 35;
    pub const BEGIN_SORT_STATE: u16 = 530;
    pub const END_SORT_STATE: u16 = 531;
    pub const BEGIN_SORT_COND: u16 = 532;
    pub const END_SORT_COND: u16 = 533;
    pub const BEGIN_CONDITIONAL_FORMATTING14: u16 = 1046;
    pub const END_CONDITIONAL_FORMATTING14: u16 = 1047;
    pub const BEGIN_CF_RULE14: u16 = 1048;
    pub const CFVO14: u16 = 1050;
    pub const BEGIN_DATABAR14: u16 = 1051;
    pub const BEGIN_ICON_SET14: u16 = 1052;
    pub const COLOR14: u16 = 1055;
    pub const END_ICON_SET14: u16 = 1155;
    pub const END_DATABAR14: u16 = 1156;
    pub const BEGIN_COLOR_SCALE14: u16 = 1157;
    pub const END_COLOR_SCALE14: u16 = 1158;
    pub const END_CF_RULE14: u16 = 1049;
    pub const BEGIN_CONDITIONAL_FORMATTINGS: u16 = 1135;
    pub const END_CONDITIONAL_FORMATTINGS: u16 = 1136;
    pub const FRT_END: u16 = 36;
    pub const END_DVALS: u16 = 574;
}

/// The first number a custom number format takes, past the built-in ones.
const FIRST_CUSTOM_FORMAT: u16 = 164;

/// Writes a workbook to an xlsb file.
///
/// # Errors
/// [`Error::Xlsb`] if the file cannot be written or the workbook has no sheets.
pub fn write_xlsb(book: &Spreadsheet, path: impl AsRef<std::path::Path>) -> Result<()> {
    let file = std::fs::File::create(path).map_err(|e| Error::Xlsb(e.to_string()))?;
    write_xlsb_to(book, std::io::BufWriter::new(file))
}

/// The same, to any seekable sink.
///
/// # Errors
/// As [`write_xlsb`].
pub fn write_xlsb_to<W: Write + Seek>(book: &Spreadsheet, sink: W) -> Result<()> {
    write_xlsb_to_with(book, sink, &crate::progress::Options::default())
}

/// The same, on at most the threads `options` allows
/// ([`crate::progress::Options::threads`]). Progress is not reported: the
/// parts are worked out before the first is written.
///
/// # Errors
/// As [`write_xlsb`].
pub fn write_xlsb_to_with<W: Write + Seek>(
    book: &Spreadsheet,
    sink: W,
    options: &crate::progress::Options<'_>,
) -> Result<()> {
    let threads = options.thread_budget();
    if book.sheets().is_empty() {
        return Err(Error::Xlsb("cannot write a workbook with no sheets".into()));
    }
    // Drawings, pictures, shapes and the boxes behind notes are the same XML
    // in xlsb as in xlsx, so they are brought in line with the model the
    // same way.
    let prepared = super::comment::prepare(super::order::prepare(super::shape::prepare(
        super::image::backgrounds(super::image::prepare(super::chart_ex::prepare(
            super::chart::prepare(book)?,
        )?)),
    )));
    let prepared = super::properties::prepare(prepared);
    let book: &Spreadsheet = &prepared;
    check_pivots(book)?;
    let plan = Plan::new(book, threads);

    let mut parts: Vec<(String, Vec<u8>)> = vec![
        (
            "[Content_Types].xml".into(),
            content_types(book).into_bytes(),
        ),
        ("_rels/.rels".into(), root_rels(book).into_bytes()),
        ("xl/workbook.bin".into(), workbook(book, &plan)),
        (
            "xl/_rels/workbook.bin.rels".into(),
            workbook_rels(book).into_bytes(),
        ),
        (
            "xl/styles.bin".into(),
            styles(&plan.styles, &book.styles.differential),
        ),
        (
            "xl/theme/theme1.xml".into(),
            book.theme
                .as_deref()
                .unwrap_or(super::xlsx::THEME)
                .as_bytes()
                .to_vec(),
        ),
        ("xl/sharedStrings.bin".into(), shared_strings(&plan)),
    ];
    for (i, cache) in book.pivot_caches.iter().enumerate() {
        parts.push((
            format!("xl/pivotCache/pivotCacheDefinition{}.bin", i + 1),
            pivot::cache_part(cache),
        ));
    }
    // Tables and pivot tables are numbered across the workbook, sheet after
    // sheet.
    let mut first_table = 1;
    let mut first_pivot = 1;
    for (index, sheet) in book.sheets().iter().enumerate() {
        parts.push((
            format!("xl/worksheets/sheet{}.bin", index + 1),
            worksheet(sheet, index, &plan),
        ));
        for (i, table) in sheet.tables.iter().enumerate() {
            let calculated = |c: usize| plan.calculated.get(&(index, i, c));
            parts.push((
                format!("xl/tables/table{}.bin", first_table + i),
                table_part(table, calculated),
            ));
        }
        if let Some(notes) = plan.notes.get(&index) {
            parts.push((
                format!("xl/comments{}.bin", index + 1),
                comments_part(sheet, notes),
            ));
        }
        parts.extend(pivot::sheet_parts(book, sheet, first_pivot));
        let rels = sheet_rels(sheet, index, [first_table, first_pivot]);
        first_table += sheet.tables.len();
        first_pivot += sheet.pivot_tables.len();
        if let Some(rels) = rels {
            parts.push((
                format!("xl/worksheets/_rels/sheet{}.bin.rels", index + 1),
                rels.into_bytes(),
            ));
        }
    }
    for doc in &book.doc_props {
        if let Some(part) = book.parts.iter().find(|p| p.path == doc.target) {
            parts.push((part.path.clone(), part.data.clone()));
        }
    }
    for part in carried_parts(book) {
        parts.push((part.path.clone(), part.data.clone()));
    }
    if has_dynamic_arrays(book) {
        parts.push(("xl/metadata.bin".into(), metadata_part()));
    }

    let mut zip = zip::ZipWriter::new(sink);
    for (name, body) in parts {
        super::package::add(&mut zip, &name, &body, threads)
            .map_err(|e| Error::Xlsb(e.to_string()))?;
    }
    zip.finish().map_err(|e| Error::Xlsb(e.to_string()))?;
    Ok(())
}

/// Refuses a pivot table that cannot be written: one reading a cache the
/// workbook does not have, or one with no place on its sheet.
fn check_pivots(book: &Spreadsheet) -> Result<()> {
    for table in book.sheets().iter().flat_map(|s| &s.pivot_tables) {
        if !book.pivot_caches.iter().any(|c| c.id == table.cache_id) {
            return Err(Error::Xlsb(format!(
                "pivot table {:?} reads cache {}, which the workbook does not have",
                table.name, table.cache_id
            )));
        }
        if table.location.is_none() {
            return Err(Error::Xlsb(format!(
                "pivot table {:?} has no location",
                table.name
            )));
        }
    }
    Ok(())
}

/// Appends a record: its number and its length seven bits at a time, then
/// the body.
fn record(out: &mut Vec<u8>, id: u16, body: &[u8]) {
    let low = u8::try_from(id & 0x7F).unwrap_or(0);
    if id < 0x80 {
        out.push(low);
    } else {
        out.push(low | 0x80);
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
}

/// An `XLWideString`: a count of UTF-16 units, then the units.
fn wide(out: &mut Vec<u8>, text: &str) {
    let units: Vec<u16> = text.encode_utf16().collect();
    out.extend_from_slice(&u32::try_from(units.len()).unwrap_or(0).to_le_bytes());
    for unit in units {
        out.extend_from_slice(&unit.to_le_bytes());
    }
}

fn u32_of(value: usize) -> [u8; 4] {
    u32::try_from(value).unwrap_or(u32::MAX).to_le_bytes()
}

/// A rectangle as `RfX` lays it out: first row, last row, first column, last
/// column.
fn rfx(out: &mut Vec<u8>, range: Range) {
    for value in [
        range.start.row.index(),
        range.end.row.index(),
        range.start.col.index(),
        range.end.col.index(),
    ] {
        out.extend_from_slice(&value.to_le_bytes());
    }
}

/// What is worked out before anything is written: the formulas compiled (they
/// decide what the workbook part declares), the shared strings and the style
/// tables.
struct Plan {
    links: Links,
    compiled: HashMap<(usize, CellRef), (Compiled, CellValue)>,
    /// The values formulas BIFF12 cannot hold are written as.
    values: HashMap<(usize, CellRef), CellValue>,
    names: Vec<Option<Compiled>>,
    /// The two formulas of each validation the format can hold, by sheet
    /// and position; one it cannot is not written.
    /// A validation's formulas, and whether it needs the 2010 record.
    validations: HashMap<(usize, usize), ValidationFormulas>,
    /// The formulas of each conditional format rule the format can hold, by
    /// sheet, block and rule.
    cf_rules: HashMap<(usize, usize, usize), RuleFormulas>,
    /// The calculated column formulas the compiler can make, by sheet,
    /// table and column.
    calculated: HashMap<(usize, usize, usize), Compiled>,
    /// The text of each sheet's notes, in the sheet's order, with the fonts
    /// of its runs in the font table.
    notes: HashMap<usize, Vec<Pooled>>,
    strings: Vec<Pooled>,
    string_index: HashMap<Pooled, u32>,
    string_uses: usize,
    styles: StylePlan,
}

/// A shared string: its text and, for rich text, where each run starts in
/// UTF-16 units with the font it is drawn in.
#[derive(Clone, PartialEq, Eq, Hash)]
struct Pooled {
    text: String,
    runs: Vec<(u16, u16)>,
}

/// How many cells [`Plan::cells`] parses at a time.
const PARSE_BATCH: usize = 1 << 15;

impl Plan {
    /// Compiles every cell's formula and pools every string, in sheet and
    /// cell order: compiling numbers the sheets and names it meets, and the
    /// strings are numbered as they come.
    ///
    /// Parsing was most of what writing a workbook of formulas cost, and
    /// each formula parses on its own, so a batch of cells is parsed on
    /// several threads first. A batch at a time, not the whole book: the
    /// trees of 650,000 formulas held at once are a gigabyte.
    fn cells(&mut self, book: &Spreadsheet, styles: &mut StylePlan, threads: usize) {
        let mut engine = Engine::new(book);
        let mut cells = book
            .sheets()
            .iter()
            .enumerate()
            .flat_map(|(index, sheet)| sheet.iter().map(move |(at, cell)| (index, at, cell)))
            .peekable();
        let mut batch = Vec::with_capacity(PARSE_BATCH);
        while cells.peek().is_some() {
            batch.clear();
            batch.extend(cells.by_ref().take(PARSE_BATCH));
            let trees =
                crate::formula::eval::map_chunks(threads, &batch, |(_, _, cell)| {
                    match &cell.value {
                        CellValue::Formula { formula, .. } => {
                            crate::formula::parser::parse(formula).ok()
                        }
                        _ => None,
                    }
                });
            for (&(index, at, cell), tree) in batch.iter().zip(trees) {
                let value = match &cell.value {
                    CellValue::Formula { formula, cached } => {
                        let value = match cached {
                            Some(cached) => (**cached).clone(),
                            None => from_formula(engine.eval(Origin::new(index, at), formula)),
                        };
                        let compiled = tree.and_then(|expr| {
                            xls_formula::compile(&expr, Place::Cell(index), &mut self.links)
                        });
                        if let Some(compiled) = compiled {
                            self.compiled.insert((index, at), (compiled, value));
                            continue;
                        }
                        // A formula BIFF12 cannot hold is written as the
                        // value it came out as.
                        self.values.insert((index, at), value.clone());
                        std::borrow::Cow::Owned(value)
                    }
                    other => std::borrow::Cow::Borrowed(other),
                };
                // Only rich text needs the cell's font, as the base its runs
                // change.
                let pooled = match &*value {
                    CellValue::RichText(_) => {
                        let base = book
                            .styles
                            .get(cell.style)
                            .map(|s| s.font.clone())
                            .unwrap_or_default();
                        pooled(&value, &base, styles)
                    }
                    other => pooled(other, &Font::default(), styles),
                };
                if let Some(pooled) = pooled {
                    self.string_uses += 1;
                    if !self.string_index.contains_key(&pooled) {
                        let next = u32::try_from(self.strings.len()).unwrap_or(u32::MAX);
                        self.string_index.insert(pooled.clone(), next);
                        self.strings.push(pooled);
                    }
                }
            }
        }
    }

    fn new(book: &Spreadsheet, threads: usize) -> Self {
        let mut styles = StylePlan::new(book.styles.all());
        let mut plan = Self {
            links: Links::biff12(
                book.sheets().iter().map(|s| s.title().to_owned()).collect(),
                book.defined_names
                    .iter()
                    .map(|n| (n.name.clone(), n.sheet))
                    .collect(),
            ),
            compiled: HashMap::new(),
            values: HashMap::new(),
            names: Vec::new(),
            validations: HashMap::new(),
            cf_rules: HashMap::new(),
            calculated: HashMap::new(),
            notes: HashMap::new(),
            strings: Vec::new(),
            string_index: HashMap::new(),
            string_uses: 0,
            styles: StylePlan::default(),
        };
        plan.links.tables = lists(book);
        plan.cells(book, &mut styles, threads);
        // A note run that changes nothing is in the workbook's own font.
        let base = book
            .styles
            .get(crate::style::StyleId::default())
            .map(|s| s.font.clone())
            .unwrap_or_default();
        for (index, sheet) in book.sheets().iter().enumerate() {
            if !sheet.comments.is_empty() {
                let notes = sheet
                    .comments
                    .values()
                    .map(|note| match &note.text[..] {
                        [] => Pooled {
                            text: String::new(),
                            runs: Vec::new(),
                        },
                        [one] if one.font.is_none() => Pooled {
                            text: one.text.clone(),
                            runs: Vec::new(),
                        },
                        runs => rich(runs, &base, |font| styles.add_font(font)),
                    })
                    .collect();
                plan.notes.insert(index, notes);
            }
            plan.sheet_rules(index, sheet);
        }
        for name in &book.defined_names {
            let compiled = crate::formula::parser::parse(&name.formula)
                .ok()
                .and_then(|expr| {
                    xls_formula::compile(&expr, Place::Name(name.sheet), &mut plan.links)
                });
            plan.names.push(compiled);
        }
        plan.styles = styles;
        plan
    }

    /// The formulas of a sheet's validations, calculated columns and
    /// conditional formats, compiled where the format can hold them.
    fn sheet_rules(&mut self, index: usize, sheet: &Worksheet) {
        for (at, dv) in sheet.data_validations.iter().enumerate() {
            if let Some(compiled) = validation_formulas(dv, index, &mut self.links) {
                self.validations.insert((index, at), compiled);
            }
        }
        for (t, table) in sheet.tables.iter().enumerate() {
            for (c, column) in table.columns.iter().enumerate() {
                // `ListParsedFormula` takes what a cell formula takes, a
                // structured reference included; it is not a rule.
                let compiled = column.calculated_formula.as_deref().and_then(|text| {
                    let expr = crate::formula::parser::parse(text).ok()?;
                    xls_formula::compile_column(&expr, index, table.id.max(1), &mut self.links)
                });
                if let Some(compiled) = compiled {
                    self.calculated.insert((index, t, c), compiled);
                }
            }
        }
        for (block, cf) in sheet.conditional_formats.iter().enumerate() {
            for (at, rule) in cf.rules.iter().enumerate() {
                if let Some(formulas) = rule_formulas(rule, index, &mut self.links) {
                    self.cf_rules.insert((index, block, at), formulas);
                }
            }
        }
    }

    /// The shared string a value is stored as, if it is text.
    fn string(&self, value: &CellValue, base: &Font, styles: &StylePlan) -> Option<u32> {
        let key = match value {
            CellValue::Text(text) => Pooled {
                text: text.to_string(),
                runs: Vec::new(),
            },
            CellValue::RichText(runs) => rich(runs, base, |font| styles.font_index(font)),
            _ => return None,
        };
        self.string_index.get(&key).copied()
    }
}

/// A validation's two formulas, and whether they need the record of 2010.
type ValidationFormulas = ([Option<Compiled>; 2], bool);

/// The formulas of a validation and whether they need the record of 2010
/// (`BrtDVal14`): one reaching another sheet (but for a list's lone range)
/// or calling a function newer than the format does. `None` when neither
/// record can hold them.
///
/// A list's own items are a string with the items apart by U+0000, as BIFF8
/// stores them.
///
/// ponytail: the separator of a list's items is BIFF8's, not checked against
/// an Excel xlsb, which none at hand has.
fn validation_formulas(
    dv: &crate::model::DataValidation,
    sheet: usize,
    links: &mut Links,
) -> Option<ValidationFormulas> {
    use crate::formula::parser::Expr;
    use crate::model::ValidationType;
    let list = dv.kind == ValidationType::List;
    let mut out = [None, None];
    let mut future = false;
    for (slot, (text, first)) in out
        .iter_mut()
        .zip([(&dv.formula1, true), (&dv.formula2, false)])
    {
        if text.is_empty() {
            continue;
        }
        let mut expr = crate::formula::parser::parse(text).ok()?;
        let lone_range = list && first && matches!(expr, Expr::Range { .. });
        if !lone_range && !fits_rule(&expr) {
            fits_future(&expr).then_some(())?;
            future = true;
        }
        if list && let Expr::Text(items) = &mut expr {
            *items = items.replace(',', "\0");
        }
        *slot = Some(if lone_range {
            xls_formula::compile_reference(&expr, Place::Cell(sheet), links)?
        } else {
            xls_formula::compile(&expr, Place::Cell(sheet), links)?
        });
    }
    Some((out, future))
}

/// The compiled formulas of a conditional format rule: its own, and the
/// value of each stop of its scale that is a formula.
#[derive(Default)]
struct RuleFormulas {
    formulas: Vec<Compiled>,
    stops: Vec<Option<Compiled>>,
    /// Whether the rule's formulas need the record of 2010.
    future: bool,
}

/// The formulas of a rule, or `None` when no record can hold them. A rule
/// goes in the records of 2010 (`BrtBeginCFRule14` and the scale's own)
/// when a formula of it reaches another sheet or calls a function newer
/// than the format, when its icons are a set Excel 2010 added, and when its
/// data bar has the look Excel 2010 gave them.
///
/// ponytail: the icons of a set picked one by one (`BrtCFIcon`) are not in
/// the model, so they are neither read nor written.
fn rule_formulas(
    rule: &crate::model::CfRule,
    sheet: usize,
    links: &mut Links,
) -> Option<RuleFormulas> {
    use crate::model::{CfScale, CfValueType};
    let mut out = RuleFormulas {
        future: match &rule.scale {
            Some(CfScale::IconSet { set, .. }) => set
                .as_deref()
                .is_some_and(|name| ICON_SETS14.contains(&name)),
            Some(CfScale::DataBar {
                gradient,
                border_color,
                negative_fill_color,
                negative_border_color,
                axis_position,
                axis_color,
                ..
            }) => {
                !gradient
                    || border_color.is_some()
                    || negative_fill_color.is_some()
                    || negative_border_color.is_some()
                    || *axis_position != crate::model::DataBarAxis::Automatic
                    || axis_color.is_some()
            }
            _ => false,
        },
        ..RuleFormulas::default()
    };
    let mut compile = |text: &str| {
        let expr = crate::formula::parser::parse(text).ok()?;
        if !fits_rule(&expr) {
            fits_future(&expr).then_some(())?;
            out.future = true;
        }
        xls_formula::compile(&expr, Place::Cell(sheet), links)
    };
    // Three formulas at most; a rule from xlsx carries no more.
    let mut own = Vec::new();
    for text in rule.formulas.iter().take(3) {
        own.push(compile(text)?);
    }
    let values = match &rule.scale {
        Some(
            CfScale::Color { values, .. }
            | CfScale::DataBar { values, .. }
            | CfScale::IconSet { values, .. },
        ) => &values[..],
        None => &[],
    };
    let mut stops = Vec::new();
    for value in values {
        let formula = value.kind == CfValueType::Formula
            || (!value.value.is_empty() && value.value.parse::<f64>().is_err());
        stops.push(if formula {
            Some(compile(&value.value)?)
        } else {
            None
        });
    }
    out.formulas = own;
    out.stops = stops;
    Some(out)
}

/// Whether a rule's formula (a validation's, a conditional format's) keeps
/// to what the records of 2007 allow: no other sheet, no function past the
/// format's own numbers, nothing that only a cell formula may hold.
fn fits_rule(expr: &crate::formula::parser::Expr) -> bool {
    use crate::formula::parser::Expr;
    use crate::shared::biff_functions;
    match expr {
        Expr::Range { sheet, .. } => sheet.is_none(),
        Expr::Unary(_, inner) => fits_rule(inner),
        Expr::Binary(_, left, right) => fits_rule(left) && fits_rule(right),
        Expr::Call { name, args } => {
            (biff_functions::by_name(name).is_some()
                || biff_functions::extended_index(name).is_some())
                && args.iter().all(fits_rule)
        }
        Expr::Number(_)
        | Expr::Text(_)
        | Expr::Bool(_)
        | Expr::Error(_)
        | Expr::Name(_)
        | Expr::Missing => true,
        _ => false,
    }
}

/// Whether a validation's formula keeps to what the record of 2010 allows
/// (`FRTDVParsedFormula14`): any sheet and any function, LAMBDA aside, but
/// still nothing that only a cell formula may hold.
fn fits_future(expr: &crate::formula::parser::Expr) -> bool {
    use crate::formula::parser::Expr;
    match expr {
        Expr::Range { .. }
        | Expr::Number(_)
        | Expr::Text(_)
        | Expr::Bool(_)
        | Expr::Error(_)
        | Expr::Name(_)
        | Expr::Missing => true,
        Expr::Unary(_, inner) => fits_future(inner),
        Expr::Binary(_, left, right) => fits_future(left) && fits_future(right),
        Expr::Call { name, args } => {
            !name.eq_ignore_ascii_case("LAMBDA") && args.iter().all(fits_future)
        }
        _ => false,
    }
}

/// Every table as a structured reference names it, with the same `idList`
/// as `table_part` gives its part.
fn lists(book: &Spreadsheet) -> Vec<xls_formula::List> {
    book.sheets()
        .iter()
        .enumerate()
        .flat_map(|(sheet, s)| {
            s.tables.iter().map(move |t| xls_formula::List {
                id: t.id.max(1),
                sheet,
                name: t.display_name.clone(),
                columns: t.columns.iter().map(|c| c.name.clone()).collect(),
            })
        })
        .collect()
}

/// The shared string of a text value, adding the fonts of its runs to the
/// font table.
fn pooled(value: &CellValue, base: &Font, styles: &mut StylePlan) -> Option<Pooled> {
    match value {
        CellValue::Text(text) => Some(Pooled {
            text: text.to_string(),
            runs: Vec::new(),
        }),
        CellValue::RichText(runs) => Some(rich(runs, base, |font| styles.add_font(font))),
        _ => None,
    }
}

/// Rich text as the string table keeps it. A run's font is the cell's with
/// what the run changes laid over it: a run names a whole font record.
fn rich(runs: &[TextRun], base: &Font, mut font_index: impl FnMut(&Font) -> u16) -> Pooled {
    let mut text = String::new();
    let mut starts = Vec::new();
    for run in runs {
        let at = u16::try_from(text.encode_utf16().count()).unwrap_or(u16::MAX);
        let font = run
            .font
            .as_ref()
            .map_or_else(|| base.clone(), |diff| base.with(diff));
        starts.push((at, font_index(&font)));
        text.push_str(&run.text);
    }
    Pooled { text, runs: starts }
}

/// A computed result as a cell value.
fn from_formula(value: FormulaValue) -> CellValue {
    match value {
        FormulaValue::Number(n) => CellValue::Number(n),
        FormulaValue::Text(t) => CellValue::Text(t.into()),
        FormulaValue::Bool(b) => CellValue::Bool(b),
        FormulaValue::Error(e) => CellValue::Error(e),
        FormulaValue::Lambda(_) => CellValue::Error(crate::error::CellError::Calc),
        FormulaValue::Array(rows) => rows
            .first()
            .and_then(|line| line.first())
            .cloned()
            .map_or(CellValue::Empty, from_formula),
        FormulaValue::Blank => CellValue::Empty,
    }
}

/// The style tables: each cell style split into the pieces the format keeps
/// apart, every piece once.
#[derive(Default)]
struct StylePlan {
    formats: Vec<String>,
    fonts: Vec<Font>,
    fills: Vec<Fill>,
    borders: Vec<Borders>,
    /// Per cell style: format, font, fill and border numbers, and the style.
    xfs: Vec<([u16; 4], Style)>,
}

impl StylePlan {
    fn new(all: &[Style]) -> Self {
        let mut plan = Self {
            // Excel reserves the first two fills, and wants a font and a
            // border at index 0 even where nothing uses one.
            fills: vec![
                Fill::default(),
                Fill {
                    pattern: Pattern::Named("gray125"),
                    ..Fill::default()
                },
            ],
            fonts: vec![all.first().map(|s| s.font.clone()).unwrap_or_default()],
            borders: vec![Borders::default()],
            ..Self::default()
        };
        for style in all {
            let format = match &style.number_format {
                NumberFormat::General => 0,
                NumberFormat::Builtin(id) => *id,
                NumberFormat::Custom(code) => {
                    let at = plan
                        .formats
                        .iter()
                        .position(|c| c == code)
                        .unwrap_or_else(|| {
                            plan.formats.push(code.clone());
                            plan.formats.len() - 1
                        });
                    FIRST_CUSTOM_FORMAT + u16::try_from(at).unwrap_or(0)
                }
            };
            let font = plan.add_font(&style.font);
            let fill = index_of(&mut plan.fills, &style.fill);
            let border = index_of(&mut plan.borders, &style.borders);
            plan.xfs.push(([format, font, fill, border], style.clone()));
        }
        if plan.xfs.is_empty() {
            plan.xfs.push(([0; 4], Style::default()));
        }
        plan
    }

    fn add_font(&mut self, font: &Font) -> u16 {
        index_of(&mut self.fonts, font)
    }

    fn font_index(&self, font: &Font) -> u16 {
        self.fonts
            .iter()
            .position(|f| f == font)
            .and_then(|i| u16::try_from(i).ok())
            .unwrap_or(0)
    }
}

/// Where `value` sits in `table`, added at the end when it is not there.
fn index_of<T: Clone + PartialEq>(table: &mut Vec<T>, value: &T) -> u16 {
    let at = table.iter().position(|t| t == value).unwrap_or_else(|| {
        table.push(value.clone());
        table.len() - 1
    });
    u16::try_from(at).unwrap_or(0)
}

/// A `BrtColor`: the kind (and whether the RGB is meaningful) in the first
/// byte, an index, a tint, then red, green, blue and alpha.
fn color(out: &mut Vec<u8>, color: &Color) {
    match color {
        Color::Auto => out.extend_from_slice(&[0x01, 0, 0, 0, 0, 0, 0, 0]),
        Color::Indexed(index) => {
            out.extend_from_slice(&[0x02, u8::try_from(*index).unwrap_or(0), 0, 0, 0, 0, 0, 0]);
        }
        Color::Argb(argb) => {
            let [alpha, red, green, blue] = argb.to_be_bytes();
            out.extend_from_slice(&[0x05, 0, 0, 0, red, green, blue, alpha]);
        }
        Color::Theme { id, tint } => {
            // The tint runs from -32767 to 32767 where the model keeps
            // millionths of -1.0 to 1.0.
            let scaled =
                (i64::from(*tint) * 2 * 32767 + 1_000_000 * i64::from(tint.signum())) / 2_000_000;
            let tint = i16::try_from(scaled.clamp(-32767, 32767)).unwrap_or(0);
            out.extend_from_slice(&[0x06, u8::try_from(*id).unwrap_or(0)]);
            out.extend_from_slice(&tint.to_le_bytes());
            out.extend_from_slice(&[0, 0, 0, 0xFF]);
        }
    }
}

fn font_record(font: &Font) -> Vec<u8> {
    let mut out = Vec::with_capacity(32 + font.name.len() * 2);
    // The height in twips; the model keeps hundredths of a point.
    out.extend_from_slice(&u16::try_from(font.size / 5).unwrap_or(220).to_le_bytes());
    let mut flags = 0u16;
    if font.italic {
        flags |= 0x02;
    }
    if font.strike {
        flags |= 0x08;
    }
    out.extend_from_slice(&flags.to_le_bytes());
    out.extend_from_slice(&(if font.bold { 700u16 } else { 400 }).to_le_bytes());
    out.extend_from_slice(
        &(match font.script {
            Script::Superscript => 1u16,
            Script::Subscript => 2,
            Script::Baseline => 0,
        })
        .to_le_bytes(),
    );
    out.push(match font.underline {
        Underline::Single => 1,
        Underline::Double => 2,
        Underline::SingleAccounting => 0x21,
        Underline::DoubleAccounting => 0x22,
        Underline::None => 0,
    });
    out.push(font.family.and_then(|v| u8::try_from(v).ok()).unwrap_or(0));
    out.push(font.charset.and_then(|v| u8::try_from(v).ok()).unwrap_or(0));
    out.push(0);
    color(&mut out, &font.color);
    out.push(match font.scheme {
        Some(FontScheme::Major) => 1,
        Some(FontScheme::Minor) => 2,
        _ => 0,
    });
    wide(&mut out, &font.name);
    out
}

fn fill_record(fill: &Fill) -> Vec<u8> {
    let mut out = Vec::with_capacity(68);
    let pattern = PATTERNS
        .iter()
        .position(|p| *p == fill.pattern.as_str())
        .unwrap_or(0);
    out.extend_from_slice(&u32_of(pattern));
    color(&mut out, &fill.foreground);
    color(&mut out, &fill.background);
    // No gradient: its kind, five angles and edges, and no stops.
    out.extend_from_slice(&[0; 4 + 5 * 8 + 4]);
    out
}

fn border_record(borders: &Borders) -> Vec<u8> {
    let mut out = Vec::with_capacity(51);
    out.push(match borders.diagonal_direction {
        DiagonalDirection::Down => 0x01,
        DiagonalDirection::Up => 0x02,
        DiagonalDirection::Both => 0x03,
        DiagonalDirection::None => 0,
    });
    // Top, bottom, left, right, diagonal: not the order xlsx writes them in.
    for side in [
        &borders.top,
        &borders.bottom,
        &borders.left,
        &borders.right,
        &borders.diagonal,
    ] {
        let line = LINES
            .iter()
            .position(|l| *l == side.style.as_str())
            .unwrap_or(0);
        out.push(u8::try_from(line).unwrap_or(0));
        out.push(0);
        color(&mut out, &side.color);
    }
    out
}

/// The alignment and protection bits of a `BrtXF`.
fn xf_flags(alignment: &Alignment, protection: Protection) -> u16 {
    let horizontal = match alignment.horizontal {
        HorizontalAlign::Left => 1,
        HorizontalAlign::Center => 2,
        HorizontalAlign::Right => 3,
        HorizontalAlign::Fill => 4,
        HorizontalAlign::Justify => 5,
        HorizontalAlign::CenterContinuous => 6,
        HorizontalAlign::Distributed => 7,
        HorizontalAlign::General => 0,
    };
    let vertical: u16 = match alignment.vertical {
        VerticalAlign::Top => 0,
        VerticalAlign::Center => 1,
        VerticalAlign::Justify => 3,
        VerticalAlign::Distributed => 4,
        VerticalAlign::Bottom => 2,
    };
    let mut flags = horizontal | (vertical << 3);
    if alignment.wrap_text {
        flags |= 0x0040;
    }
    if alignment.shrink_to_fit {
        flags |= 0x0100;
    }
    flags |= u16::try_from(alignment.reading_order & 0x03).unwrap_or(0) << 10;
    if protection.locked != ProtectionState::Off {
        flags |= 0x1000;
    }
    if protection.hidden == ProtectionState::On {
        flags |= 0x2000;
    }
    flags
}

fn xf_record(parent: u16, pieces: [u16; 4], style: &Style) -> Vec<u8> {
    let [format, font, fill, border] = pieces;
    let mut out = Vec::with_capacity(16);
    for value in [parent, format, font, fill, border] {
        out.extend_from_slice(&value.to_le_bytes());
    }
    out.push(u8::try_from(style.alignment.text_rotation).unwrap_or(0));
    out.push(u8::try_from(style.alignment.indent).unwrap_or(0));
    out.extend_from_slice(&xf_flags(&style.alignment, style.protection).to_le_bytes());
    // Which parts differ from the named style: alignment and protection
    // always, as Excel marks them, the rest where they are not the first.
    let mut differs = 0x0004 | 0x0020;
    for (bit, piece) in [(0x01, format), (0x02, font), (0x08, border), (0x10, fill)] {
        if piece != 0 {
            differs |= bit;
        }
    }
    out.extend_from_slice(&u16::to_le_bytes(differs));
    out
}

fn styles(plan: &StylePlan, differential: &[crate::style::DifferentialStyle]) -> Vec<u8> {
    let mut out = Vec::new();
    record(&mut out, record::BEGIN_STYLE_SHEET, &[]);
    record(&mut out, record::BEGIN_FMTS, &u32_of(plan.formats.len()));
    for (i, code) in plan.formats.iter().enumerate() {
        let mut body = (FIRST_CUSTOM_FORMAT + u16::try_from(i).unwrap_or(0))
            .to_le_bytes()
            .to_vec();
        wide(&mut body, code);
        record(&mut out, record::FMT, &body);
    }
    record(&mut out, record::END_FMTS, &[]);
    record(&mut out, record::BEGIN_FONTS, &u32_of(plan.fonts.len()));
    for font in &plan.fonts {
        record(&mut out, record::FONT, &font_record(font));
    }
    record(&mut out, record::END_FONTS, &[]);
    record(&mut out, record::BEGIN_FILLS, &u32_of(plan.fills.len()));
    for fill in &plan.fills {
        record(&mut out, record::FILL, &fill_record(fill));
    }
    record(&mut out, record::END_FILLS, &[]);
    record(&mut out, record::BEGIN_BORDERS, &u32_of(plan.borders.len()));
    for borders in &plan.borders {
        record(&mut out, record::BORDER, &border_record(borders));
    }
    record(&mut out, record::END_BORDERS, &[]);
    // One named style, Normal, which every cell style hangs from.
    record(&mut out, record::BEGIN_CELL_STYLE_XFS, &u32_of(1));
    record(
        &mut out,
        record::XF,
        &xf_record(0xFFFF, [0; 4], &Style::default()),
    );
    record(&mut out, record::END_CELL_STYLE_XFS, &[]);
    record(&mut out, record::BEGIN_CELL_XFS, &u32_of(plan.xfs.len()));
    for (pieces, style) in &plan.xfs {
        record(&mut out, record::XF, &xf_record(0, *pieces, style));
    }
    record(&mut out, record::END_CELL_XFS, &[]);
    record(&mut out, record::BEGIN_STYLES, &u32_of(1));
    // Normal: the named style 0, built in, at no outline level.
    let mut normal = vec![0, 0, 0, 0, 0x01, 0x00, 0x00, 0xFF];
    wide(&mut normal, "Normal");
    record(&mut out, record::STYLE, &normal);
    record(&mut out, record::END_STYLES, &[]);
    record(&mut out, record::BEGIN_DXFS, &u32_of(differential.len()));
    for dxf in differential {
        record(&mut out, record::DXF, &dxf_record(dxf));
    }
    record(&mut out, record::END_DXFS, &[]);
    let mut tables = u32_of(0).to_vec();
    wide(&mut tables, "TableStyleMedium2");
    wide(&mut tables, "PivotStyleLight16");
    record(&mut out, record::BEGIN_TABLE_STYLES, &tables);
    record(&mut out, record::END_TABLE_STYLES, &[]);
    record(&mut out, record::END_STYLE_SHEET, &[]);
    out
}

/// The properties of a `BrtDXF`, each its type and its data.
type Props = Vec<(u16, Vec<u8>)>;

/// An `XFPropColor`, laid out as a `BrtColor` is.
fn prop_color(c: &Color) -> Vec<u8> {
    let mut body = Vec::with_capacity(8);
    color(&mut body, c);
    body
}

/// An `LPWideString`: a count of UTF-16 units in a word, then the units.
fn short_wide(text: &str) -> Vec<u8> {
    let units: Vec<u16> = text.encode_utf16().collect();
    let mut body = u16::try_from(units.len())
        .unwrap_or(0)
        .to_le_bytes()
        .to_vec();
    for unit in units {
        body.extend_from_slice(&unit.to_le_bytes());
    }
    body
}

/// A `BrtDXF`: a flag word, then `XFProps` - a reserved word, a count, and
/// each property as its type, its size (header included) and its data, in
/// the order of their types.
fn dxf_record(dxf: &crate::style::DifferentialStyle) -> Vec<u8> {
    let mut props: Props = Vec::new();
    if let Some(fill) = &dxf.fill {
        if let Some(pattern) = &fill.pattern {
            let index = PATTERNS
                .iter()
                .position(|p| *p == pattern.as_str())
                .unwrap_or(0);
            props.push((0x00, vec![u8::try_from(index).unwrap_or(0)]));
        }
        if let Some(c) = &fill.foreground {
            props.push((0x01, prop_color(c)));
        }
        if let Some(c) = &fill.background {
            props.push((0x02, prop_color(c)));
        }
    }
    if let Some(c) = dxf.font.as_ref().and_then(|f| f.color.as_ref()) {
        props.push((0x05, prop_color(c)));
    }
    if let Some(borders) = &dxf.borders {
        for (kind, side) in [
            (0x06, &borders.top),
            (0x07, &borders.bottom),
            (0x08, &borders.left),
            (0x09, &borders.right),
            (0x0A, &borders.diagonal),
        ] {
            let Some(border) = side else { continue };
            let mut body = prop_color(&border.color);
            let line = LINES
                .iter()
                .position(|l| *l == border.style.as_str())
                .unwrap_or(0);
            body.extend_from_slice(&u16::try_from(line).unwrap_or(0).to_le_bytes());
            props.push((kind, body));
        }
    }
    if let Some(alignment) = &dxf.alignment {
        let flags = xf_flags(alignment, Protection::default());
        props.push((0x0F, vec![u8::try_from(flags & 0x07).unwrap_or(0)]));
        props.push((0x10, vec![u8::try_from((flags >> 3) & 0x07).unwrap_or(0)]));
        props.push((
            0x11,
            vec![u8::try_from(alignment.text_rotation).unwrap_or(0)],
        ));
        props.push((
            0x12,
            u16::try_from(alignment.indent)
                .unwrap_or(0)
                .to_le_bytes()
                .to_vec(),
        ));
        props.push((0x14, vec![u8::from(alignment.wrap_text)]));
        props.push((0x16, vec![u8::from(alignment.shrink_to_fit)]));
    }
    if let Some(font) = &dxf.font {
        font_props(&mut props, font);
    }
    match &dxf.number_format {
        Some(NumberFormat::Builtin(id)) => props.push((0x29, id.to_le_bytes().to_vec())),
        Some(NumberFormat::Custom(code)) => {
            // A dxf names its code itself, so the number only has to be one
            // past the built-in ones.
            props.push((0x29, FIRST_CUSTOM_FORMAT.to_le_bytes().to_vec()));
            props.push((0x26, short_wide(code)));
        }
        Some(NumberFormat::General) => props.push((0x29, 0u16.to_le_bytes().to_vec())),
        None => {}
    }
    if let Some(protection) = dxf.protection {
        props.push((
            0x2B,
            vec![u8::from(protection.locked != ProtectionState::Off)],
        ));
        props.push((
            0x2C,
            vec![u8::from(protection.hidden == ProtectionState::On)],
        ));
    }
    props.sort_by_key(|(kind, _)| *kind);
    // fNewBorder, as the samples have it, then the reserved word.
    let mut out = vec![0x00, 0x80, 0, 0];
    out.extend_from_slice(&u16::try_from(props.len()).unwrap_or(0).to_le_bytes());
    for (kind, data) in props {
        out.extend_from_slice(&kind.to_le_bytes());
        out.extend_from_slice(&u16::try_from(data.len() + 4).unwrap_or(0).to_le_bytes());
        out.extend_from_slice(&data);
    }
    out
}

/// The font properties of a dxf, its colour aside.
fn font_props(props: &mut Props, font: &crate::style::DiffFont) {
    if let Some(name) = &font.name {
        props.push((0x18, short_wide(name)));
    }
    if let Some(bold) = font.bold {
        props.push((
            0x19,
            (if bold { 700u16 } else { 400 }).to_le_bytes().to_vec(),
        ));
    }
    if let Some(underline) = font.underline {
        let value: u16 = match underline {
            Underline::Single => 1,
            Underline::Double => 2,
            Underline::SingleAccounting => 0x21,
            Underline::DoubleAccounting => 0x22,
            Underline::None => 0,
        };
        props.push((0x1A, value.to_le_bytes().to_vec()));
    }
    if let Some(script) = font.script {
        let value: u16 = match script {
            Script::Superscript => 1,
            Script::Subscript => 2,
            Script::Baseline => 0,
        };
        props.push((0x1B, value.to_le_bytes().to_vec()));
    }
    if let Some(italic) = font.italic {
        props.push((0x1C, vec![u8::from(italic)]));
    }
    if let Some(strike) = font.strike {
        props.push((0x1D, vec![u8::from(strike)]));
    }
    if let Some(size) = font.size {
        props.push((0x24, (size / 5).to_le_bytes().to_vec()));
    }
}

fn shared_strings(plan: &Plan) -> Vec<u8> {
    let mut out = Vec::new();
    let mut head = u32_of(plan.string_uses).to_vec();
    head.extend_from_slice(&u32_of(plan.strings.len()));
    record(&mut out, record::BEGIN_SST, &head);
    for string in &plan.strings {
        record(&mut out, record::SST_ITEM, &rich_str(string));
    }
    record(&mut out, record::END_SST, &[]);
    out
}

/// A `CellParsedFormula` (or the formula of a name or an array): the tokens
/// and the data past them, each with its length.
fn formula(out: &mut Vec<u8>, compiled: &Compiled) {
    out.extend_from_slice(&u32_of(compiled.tokens.len()));
    out.extend_from_slice(&compiled.tokens);
    out.extend_from_slice(&u32_of(compiled.extra.len()));
    out.extend_from_slice(&compiled.extra);
}

fn workbook(book: &Spreadsheet, plan: &Plan) -> Vec<u8> {
    let mut out = Vec::new();
    record(&mut out, record::BEGIN_BOOK, &[]);
    // The application that wrote the file, as Excel 2010 and later say it.
    let mut version = vec![0u8; 16];
    for text in ["xl", "7", "7", "27328"] {
        wide(&mut version, text);
    }
    record(&mut out, record::FILE_VERSION, &version);
    let mut properties = (0x0001_0020u32 | u32::from(book.epoch == Epoch::Mac1904))
        .to_le_bytes()
        .to_vec();
    properties.extend_from_slice(&164_011u32.to_le_bytes());
    wide(&mut properties, "");
    record(&mut out, record::WB_PROP, &properties);
    record(&mut out, record::BEGIN_BOOK_VIEWS, &[]);
    let mut view = Vec::with_capacity(29);
    for value in [0u32, 0, 0x5A00, 0x22B0, 600] {
        view.extend_from_slice(&value.to_le_bytes());
    }
    view.extend_from_slice(&0u32.to_le_bytes());
    view.extend_from_slice(&u32_of(book.active_index()));
    view.push(0x78);
    record(&mut out, record::BOOK_VIEW, &view);
    record(&mut out, record::END_BOOK_VIEWS, &[]);
    record(&mut out, record::BEGIN_BUNDLE_SHS, &[]);
    for (i, sheet) in book.sheets().iter().enumerate() {
        let mut body = u32_of(match sheet.visibility {
            SheetVisibility::Hidden => 1,
            SheetVisibility::VeryHidden => 2,
            SheetVisibility::Visible => 0,
        })
        .to_vec();
        body.extend_from_slice(&u32_of(i + 1));
        wide(&mut body, &format!("rId{}", i + 1));
        wide(&mut body, sheet.title());
        record(&mut out, record::BUNDLE_SH, &body);
    }
    record(&mut out, record::END_BUNDLE_SHS, &[]);
    if !plan.links.externs.is_empty() {
        record(&mut out, record::BEGIN_EXTERNALS, &[]);
        record(&mut out, record::SUP_SELF, &[]);
        let mut body = u32_of(plan.links.externs.len()).to_vec();
        for &(book, first, last) in &plan.links.externs {
            // The sheet numbers are signed: BIFF8's 0xFFFE and 0xFFFF are -2
            // and -1 here.
            for value in [book, first, last] {
                let wide = if value >= 0xFFFE {
                    i32::from(value) - 0x1_0000
                } else {
                    i32::from(value)
                };
                body.extend_from_slice(&wide.to_le_bytes());
            }
        }
        record(&mut out, record::EXTERN_SHEET, &body);
        record(&mut out, record::END_EXTERNALS, &[]);
    }
    for (name, compiled) in book.defined_names.iter().zip(&plan.names) {
        record(
            &mut out,
            record::NAME,
            &name_record(name, compiled.as_ref()),
        );
    }
    for function in &plan.links.add_ins {
        record(&mut out, record::NAME, &function_name(function));
    }
    record(&mut out, record::CALC_PROP, &calc_prop(book));
    // Each pivot cache by its id and the relationship `workbook_rels` gives
    // it: after the sheets and the three fixed parts.
    if !book.pivot_caches.is_empty() {
        record(&mut out, record::BEGIN_PIVOT_CACHE_IDS, &[]);
        for (i, cache) in book.pivot_caches.iter().enumerate() {
            let mut body = cache.id.to_le_bytes().to_vec();
            wide(&mut body, &format!("rId{}", book.sheets().len() + 4 + i));
            record(&mut out, record::BEGIN_PIVOT_CACHE_ID, &body);
            record(&mut out, record::END_PIVOT_CACHE_ID, &[]);
        }
        record(&mut out, record::END_PIVOT_CACHE_IDS, &[]);
    }
    record(&mut out, record::END_BOOK, &[]);
    out
}

/// A `BrtName`. A built-in name is stored bare with a flag; a name whose
/// formula BIFF12 cannot hold keeps its place - formulas reach names by
/// position - with `#REF!` for a formula.
fn name_record(name: &crate::model::DefinedName, compiled: Option<&Compiled>) -> Vec<u8> {
    let builtin = name.name.strip_prefix("_xlnm.");
    let mut flags = u32::from(name.hidden);
    if builtin.is_some() {
        flags |= 0x20;
    }
    let mut out = flags.to_le_bytes().to_vec();
    out.push(0);
    out.extend_from_slice(
        &name
            .sheet
            .map_or(u32::MAX, |s| u32::try_from(s).unwrap_or(0))
            .to_le_bytes(),
    );
    wide(&mut out, builtin.unwrap_or(&name.name));
    let broken = Compiled {
        tokens: vec![0x1C, xls_formula::error_code(crate::error::CellError::Ref)],
        extra: Vec::new(),
    };
    formula(&mut out, compiled.unwrap_or(&broken));
    match &name.comment {
        Some(comment) => wide(&mut out, comment),
        None => out.extend_from_slice(&u32::MAX.to_le_bytes()),
    }
    out
}

/// The name a function with no number is called through, as Excel writes
/// one. A function newer than the format (`_xlfn.`) is hidden, a function, a
/// future function, with `#NAME?` for a formula and five empty strings; one
/// Excel does not know is a hidden name with no formula at all.
fn function_name(name: &str) -> Vec<u8> {
    if !name.starts_with("_xlfn.") {
        let mut out = 0x0000_0001u32.to_le_bytes().to_vec();
        out.push(0);
        out.extend_from_slice(&u32::MAX.to_le_bytes());
        wide(&mut out, name);
        out.extend_from_slice(&[0; 8]);
        out.extend_from_slice(&u32::MAX.to_le_bytes());
        return out;
    }
    let mut out = 0x0002_000Bu32.to_le_bytes().to_vec();
    out.push(0);
    out.extend_from_slice(&u32::MAX.to_le_bytes());
    wide(&mut out, name);
    out.extend_from_slice(&2u32.to_le_bytes());
    out.extend_from_slice(&[0x1C, xls_formula::error_code(crate::error::CellError::Name)]);
    out.extend_from_slice(&0u32.to_le_bytes());
    for _ in 0..5 {
        out.extend_from_slice(&u32::MAX.to_le_bytes());
    }
    out
}

/// The row height a sheet falls back on, in twips: fifteen points.
const DEFAULT_ROW_HEIGHT: u16 = 300;

fn twips(points: f64) -> u16 {
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "a row height is at most 409 points"
    )]
    let twips = (points * 20.0).round().clamp(0.0, 8190.0) as u16;
    twips
}

fn worksheet(sheet: &Worksheet, index: usize, plan: &Plan) -> Vec<u8> {
    let mut out = Vec::new();
    record(&mut out, record::BEGIN_SHEET, &[]);
    sheet_properties(&mut out, sheet);
    let mut dimension = Vec::with_capacity(16);
    rfx(
        &mut dimension,
        sheet.dimension().unwrap_or_else(|| {
            let corner = CellRef::from_row_col(1, 1).unwrap_or_default();
            Range::new(corner, corner)
        }),
    );
    record(&mut out, record::WS_DIM, &dimension);
    sheet_view(&mut out, sheet);

    let default_height = sheet.default_row_height.map_or(DEFAULT_ROW_HEIGHT, twips);
    let mut format = Vec::with_capacity(12);
    format.extend_from_slice(&u32::MAX.to_le_bytes());
    format.extend_from_slice(&8u16.to_le_bytes());
    format.extend_from_slice(&default_height.to_le_bytes());
    format.extend_from_slice(&0u16.to_le_bytes());
    let row_levels = sheet
        .rows
        .values()
        .map(|r| r.outline_level)
        .max()
        .unwrap_or(0);
    let col_levels = sheet
        .columns
        .iter()
        .map(|c| c.outline_level)
        .max()
        .unwrap_or(0);
    format.push(row_levels);
    format.push(col_levels);
    record(&mut out, record::WS_FMT_INFO, &format);

    if !sheet.columns.is_empty() {
        record(&mut out, record::BEGIN_COL_INFOS, &[]);
        for run in &sheet.columns {
            record(&mut out, record::COL_INFO, &column_info(run));
        }
        record(&mut out, record::END_COL_INFOS, &[]);
    }

    record(&mut out, record::BEGIN_SHEET_DATA, &[]);
    sheet_data(&mut out, sheet, index, plan, default_height);
    record(&mut out, record::END_SHEET_DATA, &[]);

    sheet_protection(&mut out, &sheet.protection);

    protected_ranges(&mut out, sheet);
    if let Some(filter) = &sheet.auto_filter {
        auto_filter(&mut out, filter);
    }
    if let Some(sort) = &sheet.sort_state {
        sort_state(&mut out, sort);
    }
    if !sheet.merges.is_empty() {
        record(
            &mut out,
            record::BEGIN_MERGE_CELLS,
            &u32_of(sheet.merges.len()),
        );
        for merge in &sheet.merges {
            let mut body = Vec::with_capacity(16);
            rfx(&mut body, *merge);
            record(&mut out, record::MERGE_CELL, &body);
        }
        record(&mut out, record::END_MERGE_CELLS, &[]);
    }
    conditional_formats(&mut out, sheet, index, plan);
    validations(&mut out, sheet, index, plan);
    hyperlinks(&mut out, sheet);
    print_setup(&mut out, sheet);
    header_footer(&mut out, &sheet.header_footer);
    page_breaks(&mut out, sheet);
    drawings(&mut out, sheet);
    list_parts(&mut out, sheet);
    conditional_formats14(&mut out, sheet, index, plan);
    validations14(&mut out, sheet, index, plan);
    record(&mut out, record::END_SHEET, &[]);
    out
}

/// A `BrtWsProp`.
fn sheet_properties(out: &mut Vec<u8>, sheet: &Worksheet) {
    // Flags as Excel sets them: automatic breaks shown, published, outline
    // symbols shown, conditional formats calculated; then the tab colour, no
    // sync, the code name.
    let own = &sheet.properties;
    let mut flags = 0x0002_0409u32;
    for (on, bit) in [
        (own.summary_below, 0x40),
        (own.summary_right, 0x80),
        (own.fit_to_page, 0x100),
    ] {
        if on {
            flags |= bit;
        }
    }
    let mut properties = flags.to_le_bytes()[..3].to_vec();
    match &own.tab_color {
        Some(tab) => color(&mut properties, tab),
        // No colour: the system's, index 64.
        None => properties.extend_from_slice(&[0x00, 0x40, 0, 0, 0, 0, 0, 0]),
    }
    properties.extend_from_slice(&u32::MAX.to_le_bytes());
    properties.extend_from_slice(&u32::MAX.to_le_bytes());
    wide(
        &mut properties,
        sheet.properties.code_name.as_deref().unwrap_or(""),
    );
    record(out, record::WS_PROP, &properties);
}

/// The sheet's protection: the ISO hash, when the password has one, goes in
/// a record of its own that the plain record must follow with no password
/// and the same flags.
fn sheet_protection(out: &mut Vec<u8>, protection: &crate::model::SheetProtection) {
    use crate::model::PasswordHash;
    if protection.is_empty() {
        return;
    }
    let values: HashMap<&str, Option<bool>> = protection.flags().into_iter().collect();
    let mut flags = Vec::with_capacity(64);
    for (name, default) in crate::model::SheetProtection::BINARY_ORDER {
        let locked = values.get(name).copied().flatten().unwrap_or(default);
        let stored = if name == "sheet" { locked } else { !locked };
        flags.extend_from_slice(&u32::from(stored).to_le_bytes());
    }
    let mut verifier = 0u16;
    match &protection.password {
        Some(PasswordHash::Legacy(hex)) => {
            verifier = u16::from_str_radix(hex, 16).unwrap_or(0);
        }
        Some(PasswordHash::Iso {
            algorithm,
            hash,
            salt,
            spin_count,
        }) => {
            let mut body = spin_count.to_le_bytes().to_vec();
            body.extend_from_slice(&flags);
            for bytes in [hash, salt] {
                let bytes = crate::model::protection::unbase64(bytes).unwrap_or_default();
                body.extend_from_slice(&u32_of(bytes.len()));
                body.extend_from_slice(&bytes);
            }
            wide(&mut body, algorithm);
            record(out, record::SHEET_PROTECTION_ISO, &body);
        }
        None => {}
    }
    let mut body = verifier.to_le_bytes().to_vec();
    body.extend_from_slice(&flags);
    record(out, record::SHEET_PROTECTION, &body);
}

/// The ranges a password unlocks on a protected sheet. One with an ISO hash
/// goes out twice: the ISO record, then the plain one with no verifier.
///
/// ponytail: the security descriptor (who may edit without the password) is
/// an SDDL string in xlsx and a binary `SECURITY_DESCRIPTOR` here; the two
/// are not translated, so it is dropped. Translate when someone relies on
/// Windows accounts in an xlsb.
fn protected_ranges(out: &mut Vec<u8>, sheet: &Worksheet) {
    use crate::model::PasswordHash;
    for range in &sheet.protected_ranges {
        if range.sqref.is_empty() || range.name.is_empty() {
            continue;
        }
        let mut shared = u32_of(range.sqref.len()).to_vec();
        for r in &range.sqref {
            rfx(&mut shared, *r);
        }
        wide(&mut shared, &range.name);
        shared.extend_from_slice(&0u32.to_le_bytes());
        let mut verifier = 0u16;
        match &range.password {
            Some(PasswordHash::Legacy(hex)) => verifier = u16::from_str_radix(hex, 16).unwrap_or(0),
            Some(PasswordHash::Iso {
                algorithm,
                hash,
                salt,
                spin_count,
            }) => {
                let mut body = spin_count.to_le_bytes().to_vec();
                body.extend_from_slice(&shared);
                for bytes in [hash, salt] {
                    let bytes = crate::model::protection::unbase64(bytes).unwrap_or_default();
                    body.extend_from_slice(&u32_of(bytes.len()));
                    body.extend_from_slice(&bytes);
                }
                wide(&mut body, algorithm);
                record(out, record::RANGE_PROTECTION_ISO, &body);
            }
            None => {}
        }
        let mut body = verifier.to_le_bytes().to_vec();
        body.extend_from_slice(&shared);
        record(out, record::RANGE_PROTECTION, &body);
    }
}

/// The sheet's pointers to its drawing and its VML, by the relationship ids
/// `sheet_rels` gives them.
fn drawings(out: &mut Vec<u8>, sheet: &Worksheet) {
    let first = RelIds::of(sheet).carried;
    // `BrtDrawing` comes before `BrtLegacyDrawing`, whatever order the
    // relationships are in.
    // `BrtBkHim`, the background, follows them.
    for (role, id) in [
        ("drawing", record::DRAWING),
        ("vmlDrawing", record::LEGACY_DRAWING),
        ("image", record::BK_HIM),
    ] {
        if let Some(i) = carried_of(sheet).position(|a| a.role() == role) {
            let mut body = Vec::new();
            wide(&mut body, &format!("rId{}", first + i));
            record(out, id, &body);
        }
    }
}

/// A `commentsN.bin`: the authors, then each note with its author, its cell
/// and its text. `notes` holds the text of each, in the sheet's order.
fn comments_part(sheet: &Worksheet, notes: &[Pooled]) -> Vec<u8> {
    let mut authors: Vec<&str> = Vec::new();
    for comment in sheet.comments.values() {
        if !authors.contains(&comment.author.as_str()) {
            authors.push(&comment.author);
        }
    }
    let mut out = Vec::new();
    record(&mut out, record::BEGIN_COMMENTS, &[]);
    record(&mut out, record::BEGIN_COMMENT_AUTHORS, &[]);
    for author in &authors {
        let mut body = Vec::new();
        wide(&mut body, author);
        record(&mut out, record::COMMENT_AUTHOR, &body);
    }
    record(&mut out, record::END_COMMENT_AUTHORS, &[]);
    record(&mut out, record::BEGIN_COMMENT_LIST, &[]);
    for ((at, comment), text) in sheet.comments.iter().zip(notes) {
        let author = authors
            .iter()
            .position(|a| *a == comment.author)
            .unwrap_or(0);
        let mut body = u32_of(author).to_vec();
        rfx(&mut body, Range::new(*at, *at));
        // The GUID that ties a note to a threaded comment; none here.
        body.extend_from_slice(&[0; 16]);
        record(&mut out, record::BEGIN_COMMENT, &body);
        record(&mut out, record::COMMENT_TEXT, &rich_str(text));
        record(&mut out, record::END_COMMENT, &[]);
    }
    record(&mut out, record::END_COMMENT_LIST, &[]);
    record(&mut out, record::END_COMMENTS, &[]);
    out
}

/// A `RichStr`: a flag byte, the text, and its runs when it has any.
fn rich_str(string: &Pooled) -> Vec<u8> {
    let mut body = vec![u8::from(!string.runs.is_empty())];
    wide(&mut body, &string.text);
    if !string.runs.is_empty() {
        body.extend_from_slice(&u32_of(string.runs.len()));
        for (at, font) in &string.runs {
            body.extend_from_slice(&at.to_le_bytes());
            body.extend_from_slice(&font.to_le_bytes());
        }
    }
    body
}

/// The sheet's pointers to its table parts, by the relationship ids
/// `sheet_rels` gives them.
fn list_parts(out: &mut Vec<u8>, sheet: &Worksheet) {
    if sheet.tables.is_empty() {
        return;
    }
    let first = RelIds::of(sheet).tables;
    record(out, record::BEGIN_LIST_PARTS, &u32_of(sheet.tables.len()));
    for i in 0..sheet.tables.len() {
        let mut body = Vec::new();
        wide(&mut body, &format!("rId{}", first + i));
        record(out, record::LIST_PART, &body);
    }
    record(out, record::END_LIST_PARTS, &[]);
}

/// The aggregate functions of a total row, in the order the format numbers
/// them from 1.
const TOTALS_FUNCTIONS: [&str; 8] = [
    "average",
    "count",
    "countNums",
    "max",
    "min",
    "sum",
    "stdDev",
    "var",
];

/// A `tableN.bin`: the table's range, names and row counts, its filter, its
/// columns and its style, laid out as Excel lays them.
///
/// `calculated` gives the compiled formula of a calculated column by its
/// position.
///
/// A custom total keeps its formula in the totals cell, as in xlsx; the
/// model has no `BrtListTrFmla` to write.
fn table_part<'a>(
    table: &crate::model::table::Table,
    calculated: impl Fn(usize) -> Option<&'a Compiled>,
) -> Vec<u8> {
    let mut out = Vec::new();
    let mut body = Vec::with_capacity(128);
    rfx(&mut body, table.range);
    let totals = table.totals_row_count.unwrap_or(0) != 0;
    for value in [
        0,
        table.id.max(1),
        u32::from(table.header_row_count.unwrap_or(1) != 0),
        u32::from(totals),
        // fShownTotalRow: Excel sets it whatever the counts say.
        1,
    ] {
        body.extend_from_slice(&value.to_le_bytes());
    }
    for _ in 0..6 {
        body.extend_from_slice(&u32::MAX.to_le_bytes());
    }
    body.extend_from_slice(&0u32.to_le_bytes());
    wide(&mut body, &table.name);
    wide(&mut body, &table.display_name);
    for _ in 0..4 {
        body.extend_from_slice(&u32::MAX.to_le_bytes());
    }
    record(&mut out, record::BEGIN_LIST, &body);
    if let Some(filter) = &table.auto_filter {
        auto_filter(&mut out, filter);
    }
    if let Some(sort) = &table.sort_state {
        sort_state(&mut out, sort);
    }
    record(
        &mut out,
        record::BEGIN_LIST_COLS,
        &u32_of(table.columns.len()),
    );
    for (c, column) in table.columns.iter().enumerate() {
        let function = column.totals_row_function.as_deref();
        let index = function
            .and_then(|f| TOTALS_FUNCTIONS.iter().position(|t| *t == f))
            .map_or(0, |i| i + 1);
        let mut body = column.id.to_le_bytes().to_vec();
        body.extend_from_slice(&u32_of(index));
        for _ in 0..3 {
            body.extend_from_slice(&u32::MAX.to_le_bytes());
        }
        body.extend_from_slice(&0u32.to_le_bytes());
        // The name goes in the caption; Excel leaves the identifier null.
        body.extend_from_slice(&u32::MAX.to_le_bytes());
        wide(&mut body, &column.name);
        match &column.totals_row_label {
            Some(label) if index == 0 => wide(&mut body, label),
            _ => body.extend_from_slice(&u32::MAX.to_le_bytes()),
        }
        for _ in 0..3 {
            body.extend_from_slice(&u32::MAX.to_le_bytes());
        }
        record(&mut out, record::BEGIN_LIST_COL, &body);
        if let Some(compiled) = calculated(c) {
            let mut body = vec![0u8];
            formula(&mut body, compiled);
            record(&mut out, record::LIST_CC_FMLA, &body);
        }
        record(&mut out, record::END_LIST_COL, &[]);
    }
    record(&mut out, record::END_LIST_COLS, &[]);
    let style = table.style.clone().unwrap_or_default();
    let mut flags = 0u16;
    for (on, bit) in [
        (style.show_first_column, 0x01),
        (style.show_last_column, 0x02),
        (style.show_row_stripes, 0x04),
        (style.show_column_stripes, 0x08),
    ] {
        if on {
            flags |= bit;
        }
    }
    let mut body = flags.to_le_bytes().to_vec();
    match &style.name {
        Some(name) => wide(&mut body, name),
        None => body.extend_from_slice(&u32::MAX.to_le_bytes()),
    }
    record(&mut out, record::TABLE_STYLE_CLIENT, &body);
    record(&mut out, record::END_LIST, &[]);
    out
}

/// The conditional formats: a block per range, a rule after another, each
/// with its scale, its stops and their colours.
fn conditional_formats(out: &mut Vec<u8>, sheet: &Worksheet, index: usize, plan: &Plan) {
    for (block, cf) in sheet.conditional_formats.iter().enumerate() {
        let rules: Vec<_> = cf
            .rules
            .iter()
            .enumerate()
            .filter_map(|(at, rule)| Some((rule, plan.cf_rules.get(&(index, block, at))?)))
            .filter(|(_, formulas)| !formulas.future)
            .collect();
        if rules.is_empty() || cf.sqref.is_empty() {
            continue;
        }
        let mut head = u32_of(rules.len()).to_vec();
        head.extend_from_slice(&0u32.to_le_bytes());
        head.extend_from_slice(&u32_of(cf.sqref.len()));
        for range in &cf.sqref {
            rfx(&mut head, *range);
        }
        record(out, record::BEGIN_CONDITIONAL_FORMATTING, &head);
        for (rule, formulas) in rules {
            record(out, record::BEGIN_CF_RULE, &cf_rule(rule, formulas));
            cf_scale(out, rule, formulas);
            record(out, record::END_CF_RULE, &[]);
        }
        record(out, record::END_CONDITIONAL_FORMATTING, &[]);
    }
}

/// The rules that need the record of 2010, in the future-record block at
/// the end of the sheet (`CONDITIONALFORMATTINGS`, MS-XLSB 2.1.7.62): a
/// `BrtBeginConditionalFormatting14` for each block that has any, its
/// ranges and each rule's formulas in the records' `FRTHeader`.
fn conditional_formats14(out: &mut Vec<u8>, sheet: &Worksheet, index: usize, plan: &Plan) {
    let blocks: Vec<_> = sheet
        .conditional_formats
        .iter()
        .enumerate()
        .filter(|(_, cf)| !cf.sqref.is_empty())
        .map(|(block, cf)| {
            let rules: Vec<_> = cf
                .rules
                .iter()
                .enumerate()
                .filter_map(|(at, rule)| Some((rule, plan.cf_rules.get(&(index, block, at))?)))
                .filter(|(_, formulas)| formulas.future)
                .collect();
            (cf, rules)
        })
        .filter(|(_, rules)| !rules.is_empty())
        .collect();
    if blocks.is_empty() {
        return;
    }
    record(out, record::FRT_BEGIN, &[0; 4]);
    record(out, record::BEGIN_CONDITIONAL_FORMATTINGS, &[]);
    for (cf, rules) in blocks {
        let mut head = frt_header(&cf.sqref, &[]);
        head.extend_from_slice(&u32_of(rules.len()));
        head.extend_from_slice(&0u32.to_le_bytes()); // fPivot
        record(out, record::BEGIN_CONDITIONAL_FORMATTING14, &head);
        for (rule, formulas) in rules {
            let own: Vec<&Compiled> = formulas.formulas.iter().collect();
            let mut body = frt_header(&[], &own);
            let (fields, text) = cf_rule_fields(rule, formulas);
            body.extend_from_slice(&fields);
            body.extend_from_slice(&[0; 4 + 16 + 4]); // unused1, guid, fGuid
            nullable_text(&mut body, text);
            record(out, record::BEGIN_CF_RULE14, &body);
            cf_scale14(out, rule, formulas);
            record(out, record::END_CF_RULE14, &[]);
        }
        record(out, record::END_CONDITIONAL_FORMATTING14, &[]);
    }
    record(out, record::END_CONDITIONAL_FORMATTINGS, &[]);
    record(out, record::FRT_END, &[]);
}

/// An `XLNullableWideString`: the text, or a count of all ones for none.
fn nullable_text(out: &mut Vec<u8>, text: Option<&str>) {
    match text {
        Some(text) => wide(out, text),
        None => out.extend_from_slice(&u32::MAX.to_le_bytes()),
    }
}

/// A `BrtBeginCFRule`: what kind of rule, its template and parameter, its
/// style, priority, flags, text and formulas.
fn cf_rule(rule: &crate::model::CfRule, formulas: &RuleFormulas) -> Vec<u8> {
    let (mut body, text) = cf_rule_fields(rule, formulas);
    nullable_text(&mut body, text);
    for compiled in &formulas.formulas {
        formula(&mut body, compiled);
    }
    body
}

/// What both rule records share, from the kind to the sizes of the
/// formulas, and the text a text rule searches for.
fn cf_rule_fields<'a>(
    rule: &'a crate::model::CfRule,
    formulas: &RuleFormulas,
) -> (Vec<u8>, Option<&'a str>) {
    use crate::model::{CfOperator, CfRuleType as T};
    // CFType: 1 cell value, 2 expression, 3 colour scale, 4 data bar, 5 top
    // or bottom, 6 icon set.
    let (kind, template, param): (u32, u32, u32) = match rule.kind {
        T::CellIs => (
            1,
            0,
            match rule.operator {
                Some(CfOperator::NotBetween) => 2,
                Some(CfOperator::Equal) => 3,
                Some(CfOperator::NotEqual) => 4,
                Some(CfOperator::GreaterThan) => 5,
                Some(CfOperator::LessThan) => 6,
                Some(CfOperator::GreaterThanOrEqual) => 7,
                Some(CfOperator::LessThanOrEqual) => 8,
                _ => 1,
            },
        ),
        T::Expression => (2, 1, 0),
        T::ColorScale => (3, 2, 0),
        T::DataBar => (4, 3, 0),
        T::IconSet => (6, 4, 0),
        T::Top10 => (5, 5, rule.rank.unwrap_or(10)),
        T::UniqueValues => (2, 7, 0),
        T::ContainsText => (2, 8, 0),
        T::NotContainsText => (2, 8, 1),
        T::BeginsWith => (2, 8, 2),
        T::EndsWith => (2, 8, 3),
        T::ContainsBlanks => (2, 9, 0),
        T::NotContainsBlanks => (2, 0x0A, 0),
        T::ContainsErrors => (2, 0x0B, 0),
        T::NotContainsErrors => (2, 0x0C, 0),
        T::TimePeriod => {
            // The template and the parameter name the same span twice.
            let (template, param) = match rule.time_period.as_deref() {
                Some("tomorrow") => (0x10, 6),
                Some("yesterday") => (0x11, 1),
                Some("last7Days") => (0x12, 2),
                Some("lastMonth") => (0x13, 5),
                Some("nextMonth") => (0x14, 8),
                Some("thisWeek") => (0x15, 3),
                Some("nextWeek") => (0x16, 7),
                Some("lastWeek") => (0x17, 4),
                Some("thisMonth") => (0x18, 9),
                _ => (0x0F, 0),
            };
            (2, template, param)
        }
        T::AboveAverage => {
            let deviations = u32::try_from(rule.std_dev.unwrap_or(0)).unwrap_or(0);
            match (rule.above_average, rule.equal_average) {
                (true, false) => (2, 0x19, deviations),
                (false, false) => (2, 0x1A, deviations),
                (true, true) => (2, 0x1D, 0),
                (false, true) => (2, 0x1E, 0),
            }
        }
        T::DuplicateValues => (2, 0x1B, 0),
    };
    let scaled = matches!(kind, 3 | 4 | 6);
    let mut body = Vec::new();
    for value in [kind, template] {
        body.extend_from_slice(&value.to_le_bytes());
    }
    let dxf = if scaled { None } else { rule.dxf };
    body.extend_from_slice(&dxf.unwrap_or(u32::MAX).to_le_bytes());
    body.extend_from_slice(&rule.priority.max(1).to_le_bytes());
    body.extend_from_slice(&param.to_le_bytes());
    body.extend_from_slice(&[0; 8]);
    let mut flags = 0u16;
    // fAbove only on the two templates above the average, fBottom and
    // fPercent only on top and bottom.
    for (on, bit) in [
        (rule.stop_if_true && !scaled, 0x02),
        (matches!(template, 0x19 | 0x1D), 0x04),
        (rule.bottom && kind == 5, 0x08),
        (rule.percent && kind == 5, 0x10),
    ] {
        if on {
            flags |= bit;
        }
    }
    body.extend_from_slice(&flags.to_le_bytes());
    for i in 0..3 {
        let present = formulas.formulas.get(i).map_or(0, |f| f.tokens.len());
        body.extend_from_slice(&u32_of(present));
    }
    (body, rule.text.as_deref().filter(|_| template == 8))
}

/// The graphical half of a rule: the scale's own record, its stops, the
/// colours of a colour scale or a data bar.
fn cf_scale(out: &mut Vec<u8>, rule: &crate::model::CfRule, formulas: &RuleFormulas) {
    use crate::model::CfScale;
    let Some(scale) = &rule.scale else { return };
    let (end, values, icons) = match scale {
        CfScale::Color { values, .. } => {
            record(out, record::BEGIN_COLOR_SCALE, &[]);
            (record::END_COLOR_SCALE, values, false)
        }
        CfScale::DataBar {
            values,
            min_length,
            max_length,
            show_value,
            ..
        } => {
            let length = |l: Option<u32>, default: u8| {
                l.and_then(|l| u8::try_from(l).ok()).unwrap_or(default)
            };
            let body = [
                length(*min_length, 10),
                length(*max_length, 90),
                u8::from(*show_value),
            ];
            record(out, record::BEGIN_DATABAR, &body);
            (record::END_DATABAR, values, false)
        }
        CfScale::IconSet {
            values,
            set,
            show_value,
            reverse,
            ..
        } => {
            let index = set
                .as_deref()
                .and_then(|name| ICON_SETS.iter().position(|s| *s == name))
                .unwrap_or(3);
            let mut body = u32_of(index).to_vec();
            let mut flags = 0u16;
            if !show_value {
                flags |= 0x02;
            }
            if *reverse {
                flags |= 0x04;
            }
            body.extend_from_slice(&flags.to_le_bytes());
            record(out, record::BEGIN_ICON_SET, &body);
            (record::END_ICON_SET, values, true)
        }
    };
    for (i, value) in values.iter().enumerate() {
        let compiled = formulas.stops.get(i).and_then(Option::as_ref);
        record(out, record::CFVO, &cf_value(value, compiled, icons));
    }
    match scale {
        CfScale::Color { colors, .. } => {
            for c in colors {
                let mut body = Vec::with_capacity(8);
                color(&mut body, c);
                record(out, record::COLOR, &body);
            }
        }
        CfScale::DataBar { color: c, .. } => {
            let mut body = Vec::with_capacity(8);
            color(&mut body, c);
            record(out, record::COLOR, &body);
        }
        CfScale::IconSet { .. } => {}
    }
    record(out, end, &[]);
}

/// The graphical half of a rule in the records of 2010: like `cf_scale`,
/// with each record behind an `FRTBlank` or an `FRTHeader`, the icon sets
/// Excel 2010 added, and the whole look of a data bar.
fn cf_scale14(out: &mut Vec<u8>, rule: &crate::model::CfRule, formulas: &RuleFormulas) {
    use crate::model::{CfScale, DataBarAxis};
    let Some(scale) = &rule.scale else { return };
    let (end, values, icons) = match scale {
        CfScale::Color { values, .. } => {
            record(out, record::BEGIN_COLOR_SCALE14, &[]);
            (record::END_COLOR_SCALE14, values, false)
        }
        CfScale::DataBar {
            values,
            min_length,
            max_length,
            show_value,
            gradient,
            border_color,
            negative_fill_color,
            negative_border_color,
            axis_position,
            ..
        } => {
            let length = |l: Option<u32>, default: u8| {
                l.and_then(|l| u8::try_from(l).ok()).unwrap_or(default)
            };
            let axis = match axis_position {
                DataBarAxis::Automatic => 0,
                DataBarAxis::Middle => 1,
                DataBarAxis::None => 2,
            };
            let flags = u16::from(border_color.is_some())
                | u16::from(*gradient) << 1
                | u16::from(negative_fill_color.is_some()) << 2
                | u16::from(negative_border_color.is_some() && border_color.is_some()) << 3;
            let mut body = vec![0; 4];
            body.extend_from_slice(&[
                length(*min_length, 10),
                length(*max_length, 90),
                u8::from(*show_value),
                0, // bDirection: from the context
                axis,
            ]);
            body.extend_from_slice(&flags.to_le_bytes());
            record(out, record::BEGIN_DATABAR14, &body);
            (record::END_DATABAR14, values, false)
        }
        CfScale::IconSet {
            values,
            set,
            show_value,
            reverse,
            ..
        } => {
            let index = set
                .as_deref()
                .and_then(|name| {
                    ICON_SETS
                        .iter()
                        .chain(&ICON_SETS14)
                        .position(|s| *s == name)
                })
                .unwrap_or(3);
            let mut body = vec![0; 4];
            body.extend_from_slice(&u32_of(index));
            let flags = u16::from(!show_value) << 1 | u16::from(*reverse) << 2;
            body.extend_from_slice(&flags.to_le_bytes());
            record(out, record::BEGIN_ICON_SET14, &body);
            (record::END_ICON_SET14, values, true)
        }
    };
    for (i, value) in values.iter().enumerate() {
        let compiled = formulas.stops.get(i).and_then(Option::as_ref);
        // The same fields as `BrtCFVO`, the formula moved to the header.
        let full = cf_value(value, None, icons);
        let mut body = frt_header(&[], &compiled.into_iter().collect::<Vec<_>>());
        body.extend_from_slice(&full[..20]);
        body.extend_from_slice(&u32_of(compiled.map_or(0, |c| c.tokens.len())));
        record(out, record::CFVO14, &body);
    }
    scale_colours14(out, scale);
    record(out, end, &[]);
}

/// The colours of a scale in the records of 2010, each a `BrtColor14`: a
/// colour scale's, or a data bar's in their order, each only when its
/// flag says so.
fn scale_colours14(out: &mut Vec<u8>, scale: &crate::model::CfScale) {
    use crate::model::{CfScale, DataBarAxis};
    let colour = |out: &mut Vec<u8>, c: &crate::style::Color| {
        let mut body = vec![0; 4];
        color(&mut body, c);
        record(out, record::COLOR14, &body);
    };
    match scale {
        CfScale::Color { colors, .. } => colors.iter().for_each(|c| colour(out, c)),
        CfScale::DataBar {
            color: bar,
            border_color,
            negative_fill_color,
            negative_border_color,
            axis_position,
            axis_color,
            ..
        } => {
            // The axis colour is there whenever there is an axis.
            let black = crate::style::Color::from_argb_str("FF000000").unwrap_or_default();
            let axis = (*axis_position != DataBarAxis::None)
                .then(|| axis_color.as_ref().unwrap_or(&black));
            [
                Some(bar),
                border_color.as_ref(),
                negative_fill_color.as_ref(),
                border_color.as_ref().and(negative_border_color.as_ref()),
                axis,
            ]
            .into_iter()
            .flatten()
            .for_each(|c| colour(out, c));
        }
        CfScale::IconSet { .. } => {}
    }
}

/// A `BrtCFVO`: what a stop is measured in, its number, whether an icon's
/// stop is inclusive, and its formula when it has one.
fn cf_value(value: &crate::model::CfValue, compiled: Option<&Compiled>, icons: bool) -> Vec<u8> {
    use crate::model::CfValueType;
    let kind: u32 = match value.kind {
        CfValueType::Min => 2,
        CfValueType::Max => 3,
        CfValueType::Percent => 4,
        CfValueType::Percentile => 5,
        CfValueType::Formula => 7,
        CfValueType::Number => 1,
    };
    // A stop that is a formula though measured otherwise keeps its kind, as
    // Excel writes `percent` with `=$A$1`.
    let number = if compiled.is_some() {
        0.0
    } else {
        value.value.parse::<f64>().unwrap_or(0.0)
    };
    let mut body = kind.to_le_bytes().to_vec();
    body.extend_from_slice(&number.to_le_bytes());
    body.extend_from_slice(&u32::from(icons).to_le_bytes());
    body.extend_from_slice(&u32::from(value.greater_or_equal).to_le_bytes());
    match compiled {
        Some(compiled) => {
            body.extend_from_slice(&u32_of(compiled.tokens.len()));
            formula(&mut body, compiled);
        }
        None => body.extend_from_slice(&0u32.to_le_bytes()),
    }
    body
}

/// The data validations the records of 2007 can hold.
fn validations(out: &mut Vec<u8>, sheet: &Worksheet, index: usize, plan: &Plan) {
    let written = planned_validations(sheet, index, plan, false);
    if written.is_empty() {
        return;
    }
    // No prompt window position, then the count.
    let mut head = vec![0u8; 14];
    head.extend_from_slice(&u32_of(written.len()));
    record(out, record::BEGIN_DVALS, &head);
    for (dv, formulas) in written {
        let mut body = validation_flags(dv).to_le_bytes().to_vec();
        body.extend_from_slice(&u32_of(dv.sqref.len()));
        for range in &dv.sqref {
            rfx(&mut body, *range);
        }
        validation_texts(&mut body, dv);
        let empty = Compiled::default();
        for compiled in formulas {
            formula(&mut body, compiled.as_ref().unwrap_or(&empty));
        }
        record(out, record::DVAL, &body);
    }
    record(out, record::END_DVALS, &[]);
}

/// The data validations that need the record of 2010, in the future-record
/// block at the end of the sheet (`DVALS14`, MS-XLSB 2.1.7.62): the ranges
/// and formulas go in the record's `FRTHeader`, the rest as in `BrtDVal`.
fn validations14(out: &mut Vec<u8>, sheet: &Worksheet, index: usize, plan: &Plan) {
    let written = planned_validations(sheet, index, plan, true);
    if written.is_empty() {
        return;
    }
    record(out, record::FRT_BEGIN, &[0; 4]);
    let mut head = vec![0u8; 18];
    head[14..].copy_from_slice(&u32_of(written.len()));
    let mut begin = vec![0u8; 4];
    begin.extend_from_slice(&head);
    record(out, record::BEGIN_DVALS14, &begin);
    for (dv, formulas) in written {
        let present: Vec<&Compiled> = formulas.iter().flatten().collect();
        let mut body = frt_header(&dv.sqref, &present);
        let mut flags = validation_flags(dv);
        for (compiled, bit) in formulas.iter().zip([24, 25]) {
            if compiled.is_some() {
                flags |= 1 << bit;
            }
        }
        body.extend_from_slice(&flags.to_le_bytes());
        validation_texts(&mut body, dv);
        record(out, record::DVAL14, &body);
    }
    record(out, record::END_DVALS14, &[]);
    record(out, record::FRT_END, &[]);
}

/// An `FRTHeader` (MS-XLSB 2.5.61) with the ranges a future record covers,
/// when there are any, and its formulas, when there are any.
fn frt_header(sqref: &[Range], formulas: &[&Compiled]) -> Vec<u8> {
    let flags: u32 =
        if sqref.is_empty() { 0 } else { 0b010 } | if formulas.is_empty() { 0 } else { 0b100 };
    let mut out = flags.to_le_bytes().to_vec();
    if !sqref.is_empty() {
        out.extend_from_slice(&1u32.to_le_bytes());
        out.extend_from_slice(&2u32.to_le_bytes()); // fDoAdjust
        out.extend_from_slice(&u32_of(sqref.len()));
        for range in sqref {
            rfx(&mut out, *range);
        }
    }
    if !formulas.is_empty() {
        out.extend_from_slice(&u32_of(formulas.len()));
        for compiled in formulas {
            out.extend_from_slice(&2u32.to_le_bytes()); // reserved2
            // `FRTParsedFormula`: both lengths first, unlike a cell's.
            out.extend_from_slice(&u32_of(compiled.tokens.len()));
            out.extend_from_slice(&u32_of(compiled.extra.len()));
            out.extend_from_slice(&compiled.tokens);
            out.extend_from_slice(&compiled.extra);
        }
    }
    out
}

/// A sheet's validations that have their formulas planned, of one record
/// kind: those of 2010 when `future`.
fn planned_validations<'a>(
    sheet: &'a Worksheet,
    index: usize,
    plan: &'a Plan,
    future: bool,
) -> Vec<(&'a crate::model::DataValidation, &'a [Option<Compiled>; 2])> {
    sheet
        .data_validations
        .iter()
        .enumerate()
        .filter_map(|(at, dv)| {
            let (formulas, needs) = plan.validations.get(&(index, at))?;
            (*needs == future && !dv.sqref.is_empty()).then_some((dv, formulas))
        })
        .collect()
}

/// The flags both validation records share: type, error style, the
/// switches and the operator.
fn validation_flags(dv: &crate::model::DataValidation) -> u32 {
    use crate::model::{ValidationErrorStyle, ValidationOperator, ValidationType};
    let mut flags: u32 = match dv.kind {
        ValidationType::Whole => 1,
        ValidationType::Decimal => 2,
        ValidationType::List => 3,
        ValidationType::Date => 4,
        ValidationType::Time => 5,
        ValidationType::TextLength => 6,
        ValidationType::Custom => 7,
        ValidationType::None => 0,
    };
    flags |= match dv.error_style {
        ValidationErrorStyle::Warning => 1,
        ValidationErrorStyle::Information => 2,
        ValidationErrorStyle::Stop => 0,
    } << 4;
    for (on, bit) in [
        (dv.allow_blank, 8),
        (dv.hide_drop_down, 9),
        (dv.show_input_message, 18),
        (dv.show_error_message, 19),
    ] {
        if on {
            flags |= 1 << bit;
        }
    }
    flags
        | match dv.operator {
            ValidationOperator::Between => 0,
            ValidationOperator::NotBetween => 1,
            ValidationOperator::Equal => 2,
            ValidationOperator::NotEqual => 3,
            ValidationOperator::GreaterThan => 4,
            ValidationOperator::LessThan => 5,
            ValidationOperator::GreaterThanOrEqual => 6,
            ValidationOperator::LessThanOrEqual => 7,
        } << 20
}

/// `DValStrings`: the error title and text, then the prompt's.
fn validation_texts(out: &mut Vec<u8>, dv: &crate::model::DataValidation) {
    for text in [&dv.error_title, &dv.error, &dv.prompt_title, &dv.prompt] {
        nullable(out, text);
    }
}

/// The hyperlinks: an address outside the workbook lives in the sheet's
/// relationships, numbered as `sheet_rels` numbers them; a place inside it
/// is the location alone.
fn hyperlinks(out: &mut Vec<u8>, sheet: &Worksheet) {
    use crate::model::LinkTarget;
    let mut outside = 0;
    for link in &sheet.hyperlinks {
        let mut body = Vec::new();
        rfx(&mut body, link.range);
        match &link.target {
            LinkTarget::Outside(_) => {
                outside += 1;
                wide(&mut body, &format!("rId{outside}"));
                wide(&mut body, "");
            }
            LinkTarget::Inside(location) => {
                wide(&mut body, "");
                wide(&mut body, location);
            }
        }
        wide(&mut body, link.tooltip.as_deref().unwrap_or(""));
        wide(&mut body, link.display.as_deref().unwrap_or(""));
        record(out, record::HLINK, &body);
    }
}

/// An `XLNullableWideString`: empty text is written as the null string.
fn nullable(out: &mut Vec<u8>, text: &str) {
    if text.is_empty() {
        out.extend_from_slice(&u32::MAX.to_le_bytes());
    } else {
        wide(out, text);
    }
}

fn header_footer(out: &mut Vec<u8>, hf: &crate::model::HeaderFooter) {
    if !hf.is_meaningful() {
        return;
    }
    let mut flags = 0u16;
    for (on, bit) in [
        (hf.different_odd_even, 0x01),
        (hf.different_first, 0x02),
        (hf.scale_with_doc, 0x04),
        (hf.align_with_margins, 0x08),
    ] {
        if on {
            flags |= bit;
        }
    }
    let mut body = flags.to_le_bytes().to_vec();
    for text in [
        &hf.odd_header,
        &hf.odd_footer,
        &hf.even_header,
        &hf.even_footer,
        &hf.first_header,
        &hf.first_footer,
    ] {
        nullable(&mut body, text);
    }
    record(out, record::BEGIN_HEADER_FOOTER, &body);
    record(out, record::END_HEADER_FOOTER, &[]);
}

/// The page breaks, rows first.
fn page_breaks(out: &mut Vec<u8>, sheet: &Worksheet) {
    for (begin, end, breaks, extent) in [
        (
            record::BEGIN_RW_BRK,
            record::END_RW_BRK,
            &sheet.row_breaks,
            crate::coordinate::MAX_COL - 1,
        ),
        (
            record::BEGIN_COL_BRK,
            record::END_COL_BRK,
            &sheet.col_breaks,
            crate::coordinate::MAX_ROW - 1,
        ),
    ] {
        breaks_of(out, [begin, end], breaks, extent);
    }
}

/// The page breaks of one direction. A break with no extent of its own runs
/// across the whole sheet, `extent` being its last row or column.
fn breaks_of(
    out: &mut Vec<u8>,
    [begin, end]: [u16; 2],
    breaks: &[crate::model::PageBreak],
    extent: u32,
) {
    if breaks.is_empty() {
        return;
    }
    // The format counts every break as manual; `fMan` on each says which
    // really is.
    let mut head = u32_of(breaks.len()).to_vec();
    head.extend_from_slice(&u32_of(breaks.len()));
    record(out, begin, &head);
    for b in breaks {
        let mut body = Vec::with_capacity(20);
        for value in [b.at, 0, b.max.unwrap_or(extent), u32::from(b.manual), 0] {
            body.extend_from_slice(&value.to_le_bytes());
        }
        record(out, record::BRK, &body);
    }
    record(out, end, &[]);
}

/// What goes on paper: the print options, the margins and the page setup,
/// in the order Excel writes them.
///
/// The flags of `BrtPageSetup` follow MS-XLSB 2.4.722; the errors are
/// printed as displayed (`iErrors` 0). ONLYOFFICE prints the scale and the
/// orientation back as set.
///
fn print_setup(out: &mut Vec<u8>, sheet: &Worksheet) {
    let options = &sheet.print_options;
    // Bit 4 is set in every file Excel writes.
    let mut flags = 0x0010u16;
    for (on, bit) in [
        (options.horizontal_centered, 0x01),
        (options.vertical_centered, 0x02),
        (options.headings, 0x04),
        (options.grid_lines, 0x08),
    ] {
        if on {
            flags |= bit;
        }
    }
    record(out, record::PRINT_OPTIONS, &flags.to_le_bytes());
    let margins = &sheet.margins;
    let mut body = Vec::with_capacity(48);
    for inches in [
        margins.left,
        margins.right,
        margins.top,
        margins.bottom,
        margins.header,
        margins.footer,
    ] {
        body.extend_from_slice(&inches.to_le_bytes());
    }
    record(out, record::MARGINS, &body);
    let setup = &sheet.page_setup;
    let mut body = Vec::with_capacity(38);
    // What is unset takes the default of `<pageSetup>` in the schema, so
    // that it means the same in both formats and reads back as unset.
    for value in [
        setup.paper_size.unwrap_or(1),
        setup.scale.unwrap_or(100),
        setup.horizontal_dpi.unwrap_or(600),
        setup.vertical_dpi.unwrap_or(600),
        1,
        setup.first_page_number.unwrap_or(1),
        setup.fit_to_width.unwrap_or(1),
        setup.fit_to_height.unwrap_or(1),
    ] {
        body.extend_from_slice(&value.to_le_bytes());
    }
    let mut flags = 0u16;
    for (on, bit) in [
        (setup.over_then_down, 0x01),
        (
            setup.orientation == crate::model::Orientation::Landscape,
            0x02,
        ),
        (setup.black_and_white, 0x08),
        (setup.draft, 0x10),
        (
            setup.orientation == crate::model::Orientation::Default,
            0x40,
        ),
        (setup.use_first_page_number, 0x80),
    ] {
        if on {
            flags |= bit;
        }
    }
    body.extend_from_slice(&flags.to_le_bytes());
    // The printer settings by the relationship `sheet_rels` gives the part,
    // or none.
    let printer = setup.printer_settings.as_ref().and_then(|part| {
        carried_of(sheet)
            .position(|a| &a.target == part)
            .map(|i| format!("rId{}", RelIds::of(sheet).carried + i))
    });
    match printer {
        Some(id) => wide(&mut body, &id),
        None => body.extend_from_slice(&u32::MAX.to_le_bytes()),
    }
    record(out, record::PAGE_SETUP, &body);
}

fn column_info(run: &crate::model::ColumnRun) -> Vec<u8> {
    let mut out = Vec::with_capacity(18);
    out.extend_from_slice(&run.first.index().to_le_bytes());
    out.extend_from_slice(&run.last.index().to_le_bytes());
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "a column is at most 255 characters wide"
    )]
    let width = (run.width.unwrap_or(8.43).clamp(0.0, 255.0) * 256.0).round() as u32;
    out.extend_from_slice(&width.to_le_bytes());
    out.extend_from_slice(
        &run.style
            .map_or(0, crate::style::StyleId::index)
            .to_le_bytes(),
    );
    let mut flags = u16::from(run.outline_level.min(7)) << 8;
    if run.hidden {
        flags |= 0x0001;
    }
    if run.custom_width {
        flags |= 0x0002;
    }
    if run.best_fit {
        flags |= 0x0004;
    }
    if run.collapsed {
        flags |= 0x1000;
    }
    out.extend_from_slice(&flags.to_le_bytes());
    out
}

fn sheet_view(out: &mut Vec<u8>, sheet: &Worksheet) {
    let view = &sheet.view;
    record(out, record::BEGIN_WS_VIEWS, &[]);
    let mut flags = 0x0200u16;
    for (on, bit) in [
        (view.window_protection, 0x0001),
        (view.show_formulas, 0x0002),
        (view.show_grid_lines, 0x0004),
        (view.show_row_col_headers, 0x0008),
        (view.show_zeros, 0x0010),
        (view.right_to_left, 0x0020),
        (view.tab_selected, 0x0040),
        (view.show_ruler, 0x0080),
        (view.show_outline_symbols, 0x0100),
        (!view.show_white_space, 0x0400),
    ] {
        if on {
            flags |= bit;
        }
    }
    let mut body = flags.to_le_bytes().to_vec();
    // Normal view, then the top left cell.
    body.extend_from_slice(&0u32.to_le_bytes());
    let corner = view
        .top_left_cell
        .map_or((0, 0), |c| (c.row.index(), c.col.index()));
    body.extend_from_slice(&corner.0.to_le_bytes());
    body.extend_from_slice(&corner.1.to_le_bytes());
    // The grid colour, then the zooms: current, normal, page break preview,
    // page layout.
    body.extend_from_slice(&0x40u32.to_le_bytes());
    let zoom = |z: Option<u32>| u16::try_from(z.unwrap_or(100)).unwrap_or(100);
    body.extend_from_slice(&zoom(view.zoom_scale).to_le_bytes());
    body.extend_from_slice(&zoom(view.zoom_scale_normal).to_le_bytes());
    body.extend_from_slice(&0u16.to_le_bytes());
    body.extend_from_slice(&zoom(view.zoom_scale_page_layout).to_le_bytes());
    body.extend_from_slice(&0u32.to_le_bytes());
    record(out, record::BEGIN_WS_VIEW, &body);
    if let Some(pane) = &view.pane {
        let mut body = Vec::with_capacity(29);
        body.extend_from_slice(&f64::from(pane.x_split).to_le_bytes());
        body.extend_from_slice(&f64::from(pane.y_split).to_le_bytes());
        let top = pane
            .top_left_cell
            .map_or((0, 0), |c| (c.row.index(), c.col.index()));
        body.extend_from_slice(&top.0.to_le_bytes());
        body.extend_from_slice(&top.1.to_le_bytes());
        body.extend_from_slice(&pane_number(pane.active_pane).to_le_bytes());
        body.push(match pane.state {
            PaneState::Split => 0,
            PaneState::FrozenSplit => 0x01,
            PaneState::Frozen => 0x03,
        });
        record(out, record::PANE, &body);
    }
    let corner = CellRef::from_row_col(1, 1).unwrap_or_default();
    let default = [Selection {
        pane: None,
        active_cell: Some(corner),
        sqref: vec![Range::new(corner, corner)],
    }];
    let selections = if view.selections.is_empty() {
        &default[..]
    } else {
        &view.selections[..]
    };
    for selection in selections {
        let active = selection.active_cell.unwrap_or(corner);
        let mut body = pane_number(selection.pane.unwrap_or(PanePosition::TopLeft))
            .to_le_bytes()
            .to_vec();
        body.extend_from_slice(&active.row.index().to_le_bytes());
        body.extend_from_slice(&active.col.index().to_le_bytes());
        body.extend_from_slice(&0u32.to_le_bytes());
        let ranges: Vec<Range> = if selection.sqref.is_empty() {
            vec![Range::new(active, active)]
        } else {
            selection.sqref.clone()
        };
        body.extend_from_slice(&u32_of(ranges.len()));
        for range in ranges {
            rfx(&mut body, range);
        }
        record(out, record::SEL, &body);
    }
    record(out, record::END_WS_VIEW, &[]);
    record(out, record::END_WS_VIEWS, &[]);
}

/// The number the format gives a pane.
const fn pane_number(position: PanePosition) -> u32 {
    match position {
        PanePosition::BottomRight => 0,
        PanePosition::TopRight => 1,
        PanePosition::BottomLeft => 2,
        PanePosition::TopLeft => 3,
    }
}

fn sheet_data(
    out: &mut Vec<u8>,
    sheet: &Worksheet,
    index: usize,
    plan: &Plan,
    default_height: u16,
) {
    let mut rows: BTreeSet<crate::Row> = sheet.rows.keys().copied().collect();
    let mut last_row = None;
    for (at, _) in sheet.iter() {
        if last_row != Some(at.row) {
            rows.insert(at.row);
            last_row = Some(at.row);
        }
    }
    // Every cell of an array area points at the area's top left cell.
    let mut array_of: HashMap<CellRef, Range> = HashMap::new();
    for area in &sheet.array_formulas {
        if plan.compiled.contains_key(&(index, area.start)) {
            for cell in area.cells() {
                array_of.insert(cell, *area);
            }
        }
    }
    for row in rows {
        let cells: Vec<_> = sheet.row_cells(row).collect();
        let span = cells
            .first()
            .zip(cells.last())
            .map(|((a, _), (b, _))| (*a, *b));
        let header = row_header(row, sheet.rows.get(&row), span, default_height);
        record(out, record::ROW_HDR, &header);
        for (col, cell) in cells {
            let at = CellRef::new(col, row);
            let mut head = col.index().to_le_bytes().to_vec();
            head.extend_from_slice(&cell.style.index().to_le_bytes());
            let base = plan
                .styles
                .xfs
                .get(usize::try_from(cell.style.index()).unwrap_or(0))
                .map(|(_, s)| s.font.clone())
                .unwrap_or_default();
            if let Some(area) = array_of.get(&at) {
                let anchor = plan.compiled.get(&(index, area.start));
                let value = if area.start == at {
                    anchor.map(|(_, v)| v.clone()).unwrap_or_default()
                } else {
                    cell.value.clone()
                };
                let mut pointer = Compiled {
                    tokens: vec![0x01],
                    extra: area.start.col.index().to_le_bytes().to_vec(),
                };
                pointer
                    .tokens
                    .extend_from_slice(&area.start.row.index().to_le_bytes());
                if area.start == at && sheet.dynamic_arrays.contains(&at) {
                    // The first and only block of `metadata_part`.
                    record(out, record::CELL_META, &1u32.to_le_bytes());
                }
                formula_cell(out, head, &value, &pointer);
                if area.start == at
                    && let Some((compiled, _)) = anchor
                {
                    let mut body = Vec::new();
                    rfx(&mut body, *area);
                    body.push(0);
                    formula(&mut body, compiled);
                    record(out, record::ARR_FMLA, &body);
                }
                continue;
            }
            if let Some((compiled, value)) = plan.compiled.get(&(index, at)) {
                formula_cell(out, head, value, compiled);
                continue;
            }
            let value = plan.values.get(&(index, at)).unwrap_or(&cell.value);
            value_cell(out, head, value, plan.string(value, &base, &plan.styles));
        }
    }
}

/// A `BrtRowHdr`: the row, its style, height and flags, and the span of
/// columns its cells take.
fn row_header(
    row: crate::Row,
    properties: Option<&crate::model::RowProperties>,
    span: Option<(crate::Col, crate::Col)>,
    default_height: u16,
) -> Vec<u8> {
    let mut header = row.index().to_le_bytes().to_vec();
    let style = properties.and_then(|p| p.style);
    header.extend_from_slice(&style.map_or(0, crate::style::StyleId::index).to_le_bytes());
    let height = properties
        .and_then(|p| p.height)
        .map_or(default_height, twips);
    header.extend_from_slice(&height.to_le_bytes());
    header.push(0);
    let mut flags = properties.map_or(0, |p| p.outline_level.min(7));
    if let Some(p) = properties {
        if p.collapsed {
            flags |= 0x08;
        }
        if p.hidden {
            flags |= 0x10;
        }
        if p.custom_height {
            flags |= 0x20;
        }
    }
    if style.is_some() {
        flags |= 0x40;
    }
    header.push(flags);
    header.push(0);
    match span {
        Some((first, last)) => {
            header.extend_from_slice(&1u32.to_le_bytes());
            header.extend_from_slice(&first.index().to_le_bytes());
            header.extend_from_slice(&last.index().to_le_bytes());
        }
        None => header.extend_from_slice(&0u32.to_le_bytes()),
    }
    header
}

/// A cell holding a value; `string` is its place in the shared strings when
/// it is text.
fn value_cell(out: &mut Vec<u8>, mut body: Vec<u8>, value: &CellValue, string: Option<u32>) {
    let id = match value {
        CellValue::Number(n) => {
            body.extend_from_slice(&n.to_le_bytes());
            record::CELL_REAL
        }
        CellValue::Bool(b) => {
            body.push(u8::from(*b));
            record::CELL_BOOL
        }
        CellValue::Error(e) => {
            body.push(xls_formula::error_code(*e));
            record::CELL_ERROR
        }
        CellValue::Text(_) | CellValue::RichText(_) => match string {
            Some(index) => {
                body.extend_from_slice(&index.to_le_bytes());
                record::CELL_ISST
            }
            None => record::CELL_BLANK,
        },
        _ => record::CELL_BLANK,
    };
    record(out, id, &body);
}

/// A cell holding a formula, its cached result first.
fn formula_cell(out: &mut Vec<u8>, mut body: Vec<u8>, value: &CellValue, compiled: &Compiled) {
    let id = match value {
        CellValue::Number(n) => {
            body.extend_from_slice(&n.to_le_bytes());
            record::FMLA_NUM
        }
        CellValue::Bool(b) => {
            body.push(u8::from(*b));
            record::FMLA_BOOL
        }
        CellValue::Error(e) => {
            body.push(xls_formula::error_code(*e));
            record::FMLA_ERROR
        }
        CellValue::Text(text) => {
            wide(&mut body, text);
            record::FMLA_STRING
        }
        CellValue::RichText(runs) => {
            let text: String = runs.iter().map(|r| r.text.as_str()).collect();
            wide(&mut body, &text);
            record::FMLA_STRING
        }
        // An empty result is the empty string Excel shows for it.
        _ => {
            wide(&mut body, "");
            record::FMLA_STRING
        }
    };
    body.extend_from_slice(&0u16.to_le_bytes());
    formula(&mut body, compiled);
    record(out, id, &body);
}

/// The auto filter and what each of its columns keeps.
///
/// ponytail: an icon filter on a set Excel 2010 added (`3Stars`,
/// `3Triangles`, `5Boxes`) needs `BrtIconFilter14` in a future record
/// block and goes out as unfiltered, as does a colour filter with no dxf.
fn auto_filter(out: &mut Vec<u8>, filter: &crate::model::AutoFilter) {
    let mut body = Vec::with_capacity(16);
    rfx(&mut body, filter.range);
    record(out, record::BEGIN_AFILTER, &body);
    for column in &filter.columns {
        let criteria = column.filter.as_ref().and_then(column_filter);
        if criteria.is_none() && !column.hidden_button {
            continue;
        }
        let mut head = column.col_id.to_le_bytes().to_vec();
        head.extend_from_slice(&u16::from(column.hidden_button).to_le_bytes());
        record(out, record::BEGIN_FILTER_COLUMN, &head);
        out.extend_from_slice(&criteria.unwrap_or_default());
        record(out, record::END_FILTER_COLUMN, &[]);
    }
    if let Some(sort) = &filter.sort_state {
        sort_state(out, sort);
    }
    record(out, record::END_AFILTER, &[]);
}

/// A sort and its keys (`SORTSTATE`, MS-XLSB 2.4.227 and 2.4.225).
///
/// ponytail: a key sorting by an icon of a set Excel 2010 added needs
/// `BrtBeginSortCond14` and is left out, and any East Asian method reads
/// back as `stroke`: the record keeps one bit for "not character order".
fn sort_state(out: &mut Vec<u8>, sort: &crate::model::autofilter::SortState) {
    let flags = u16::from(sort.column_sort)
        | u16::from(sort.case_sensitive) << 1
        | u16::from(sort.sort_method.is_some()) << 2;
    let mut body = flags.to_le_bytes().to_vec();
    rfx(&mut body, sort.range);
    record(out, record::BEGIN_SORT_STATE, &body);
    for key in &sort.conditions {
        let (on, union): (u16, [u32; 2]) = match key.sort_by.as_deref() {
            Some("cellColor") => (1, [key.dxf.unwrap_or(0), 0]),
            Some("fontColor") => (2, [key.dxf.unwrap_or(0), 0]),
            Some("icon") => {
                let Some(set) = key
                    .icon_set
                    .as_deref()
                    .and_then(|name| ICON_SETS.iter().position(|s| *s == name))
                else {
                    continue;
                };
                (
                    3,
                    [
                        u32::try_from(set).unwrap_or(0),
                        key.icon_id.unwrap_or(u32::MAX),
                    ],
                )
            }
            _ => (0, [0, 0]),
        };
        let mut body = (u16::from(key.descending) | on << 1).to_le_bytes().to_vec();
        rfx(&mut body, key.range);
        for value in union {
            body.extend_from_slice(&value.to_le_bytes());
        }
        nullable_text(&mut body, key.custom_list.as_deref());
        record(out, record::BEGIN_SORT_COND, &body);
        record(out, record::END_SORT_COND, &[]);
    }
    record(out, record::END_SORT_STATE, &[]);
}

/// A list of values and dates: `BrtBeginFilters` and what it holds.
fn values_filter(
    out: &mut Vec<u8>,
    blank: bool,
    values: &[String],
    date_groups: &[crate::model::autofilter::DateGroup],
) {
    let mut head = u32::from(blank).to_le_bytes().to_vec();
    head.extend_from_slice(&0u32.to_le_bytes());
    record(out, record::BEGIN_FILTERS, &head);
    for value in values {
        let mut body = Vec::new();
        wide(&mut body, value);
        record(out, record::FILTER, &body);
    }
    for group in date_groups {
        let part = |p: Option<u32>| p.unwrap_or(0);
        let short = |p: Option<u32>| u16::try_from(part(p)).unwrap_or(0).to_le_bytes();
        let mut body = Vec::with_capacity(24);
        body.extend_from_slice(&short(group.year));
        body.extend_from_slice(&short(group.month));
        body.extend_from_slice(&part(group.day).to_le_bytes());
        body.extend_from_slice(&short(group.hour));
        body.extend_from_slice(&short(group.minute));
        body.extend_from_slice(&short(group.second));
        body.extend_from_slice(&[0; 6]);
        let grouping = DATE_GROUPINGS
            .iter()
            .position(|g| *g == group.grouping)
            .unwrap_or(0);
        body.extend_from_slice(&u32_of(grouping));
        record(out, record::DATE_GROUP_ITEM, &body);
    }
    record(out, record::END_FILTERS, &[]);
}

/// The records of one column's criteria, `None` for what xlsb cannot say.
fn column_filter(filter: &crate::model::autofilter::ColumnFilter) -> Option<Vec<u8>> {
    use crate::model::autofilter::{ColumnFilter, FilterOperator};
    // A number the model keeps as text; what does not parse counts as none.
    let number = |text: &Option<String>| {
        text.as_deref()
            .and_then(|t| t.parse::<f64>().ok())
            .unwrap_or(0.0)
    };
    let mut out = Vec::new();
    match filter {
        ColumnFilter::Values {
            blank,
            values,
            date_groups,
        } => values_filter(&mut out, *blank, values, date_groups),
        ColumnFilter::Custom { and, rules } => {
            record(
                &mut out,
                record::BEGIN_CUSTOM_FILTERS,
                &u32::from(*and).to_le_bytes(),
            );
            for rule in rules {
                let operator = match rule.operator {
                    FilterOperator::LessThan => 1,
                    FilterOperator::LessThanOrEqual => 3,
                    FilterOperator::GreaterThan => 4,
                    FilterOperator::NotEqual => 5,
                    FilterOperator::GreaterThanOrEqual => 6,
                    FilterOperator::Equal => 2,
                };
                let mut body = Vec::new();
                if let Ok(n) = rule.value.parse::<f64>() {
                    body.extend_from_slice(&[0x04, operator]);
                    body.extend_from_slice(&n.to_le_bytes());
                } else {
                    body.extend_from_slice(&[0x06, operator]);
                    wide(&mut body, &rule.value);
                }
                record(&mut out, record::CUSTOM_FILTER, &body);
            }
            record(&mut out, record::END_CUSTOM_FILTERS, &[]);
        }
        ColumnFilter::Dynamic {
            kind,
            value,
            max_value,
        } => {
            let (cft, _) = DYNAMIC_FILTERS.iter().find(|(_, name)| name == kind)?;
            let mut body = cft.to_le_bytes().to_vec();
            // fApplied: the stored boundaries are the ones the filter used.
            body.push(u8::from(value.is_some()));
            body.extend_from_slice(&number(value).to_le_bytes());
            body.extend_from_slice(&number(max_value).to_le_bytes());
            record(&mut out, record::DYNAMIC_FILTER, &body);
        }
        ColumnFilter::Top10 {
            value,
            percent,
            top,
            filter_value,
        } => {
            let flags =
                u8::from(*top) | u8::from(*percent) << 1 | u8::from(filter_value.is_some()) << 2;
            let mut body = vec![flags];
            body.extend_from_slice(&number(value).to_le_bytes());
            body.extend_from_slice(&number(filter_value).to_le_bytes());
            record(&mut out, record::TOP10_FILTER, &body);
        }
        ColumnFilter::Color { dxf, cell_color } => {
            let mut body = (*dxf)?.to_le_bytes().to_vec();
            body.extend_from_slice(&u32::from(*cell_color).to_le_bytes());
            record(&mut out, record::COLOR_FILTER, &body);
        }
        ColumnFilter::Icon { icon_set, icon_id } => {
            let set = ICON_SETS.iter().position(|s| s == icon_set)?;
            let mut body = u32_of(set).to_vec();
            body.extend_from_slice(&icon_id.unwrap_or(u32::MAX).to_le_bytes());
            record(&mut out, record::ICON_FILTER, &body);
        }
    }
    Some(out)
}

const XML_DECL: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn content_types(book: &Spreadsheet) -> String {
    let mut s = format!(
        concat!(
            "{decl}",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
            r#"<Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>"#,
            r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
            r#"<Default Extension="xml" ContentType="application/xml"/>"#,
            r#"<Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/>"#,
            r#"<Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>"#,
            r#"<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>"#,
        ),
        decl = XML_DECL
    );
    for i in 1..=book.sheets().len() {
        let _ = write!(
            s,
            r#"<Override PartName="/xl/worksheets/sheet{i}.bin" ContentType="application/vnd.ms-excel.worksheet"/>"#
        );
    }
    for (i, sheet) in book.sheets().iter().enumerate() {
        if !sheet.comments.is_empty() {
            let _ = write!(
                s,
                r#"<Override PartName="/xl/comments{}.bin" ContentType="application/vnd.ms-excel.comments"/>"#,
                i + 1
            );
        }
    }
    for part in carried_parts(book) {
        let rels = std::path::Path::new(&part.path)
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("rels"));
        if let Some(kind) = part.content_type.as_deref().filter(|_| !rels) {
            let _ = write!(
                s,
                r#"<Override PartName="/{}" ContentType="{}"/>"#,
                escape(&part.path),
                escape(kind)
            );
        }
    }
    for i in 1..=book.pivot_caches.len() {
        let _ = write!(
            s,
            r#"<Override PartName="/xl/pivotCache/pivotCacheDefinition{i}.bin" ContentType="application/vnd.ms-excel.pivotCacheDefinition"/>"#
        );
    }
    let pivots: usize = book
        .sheets()
        .iter()
        .map(|sheet| sheet.pivot_tables.len())
        .sum();
    for i in 1..=pivots {
        let _ = write!(
            s,
            r#"<Override PartName="/xl/pivotTables/pivotTable{i}.bin" ContentType="application/vnd.ms-excel.pivotTable"/>"#
        );
    }
    let tables: usize = book.sheets().iter().map(|sheet| sheet.tables.len()).sum();
    for i in 1..=tables {
        let _ = write!(
            s,
            r#"<Override PartName="/xl/tables/table{i}.bin" ContentType="application/vnd.ms-excel.table"/>"#
        );
    }
    if has_dynamic_arrays(book) {
        s.push_str(r#"<Override PartName="/xl/metadata.bin" ContentType="application/vnd.ms-excel.sheetMetadata"/>"#);
    }
    for doc in &book.doc_props {
        if let Some(kind) = book
            .parts
            .iter()
            .find(|p| p.path == doc.target)
            .and_then(|p| p.content_type.as_deref())
        {
            let _ = write!(
                s,
                r#"<Override PartName="/{}" ContentType="{}"/>"#,
                escape(&doc.target),
                escape(kind)
            );
        }
    }
    s.push_str("</Types>");
    s
}

fn root_rels(book: &Spreadsheet) -> String {
    let mut s = format!(
        concat!(
            "{decl}",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
            r#"<Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.bin"/>"#
        ),
        decl = XML_DECL,
        rel = REL
    );
    for (i, doc) in book.doc_props.iter().enumerate() {
        if book.parts.iter().any(|p| p.path == doc.target) {
            let _ = write!(
                s,
                r#"<Relationship Id="rId{}" Type="{}" Target="{}"/>"#,
                i + 2,
                escape(&doc.kind),
                escape(&doc.target)
            );
        }
    }
    s.push_str("</Relationships>");
    s
}

/// The relationship ids of a sheet's parts: the external hyperlinks take
/// the first ones, in the order `hyperlinks` numbers them; then come the
/// carried parts, the notes and the tables.
struct RelIds {
    carried: usize,
    notes: usize,
    tables: usize,
    pivots: usize,
}

impl RelIds {
    fn of(sheet: &Worksheet) -> Self {
        let carried = super::xlsx::external_links(sheet).len() + 1;
        let notes = carried + carried_of(sheet).count();
        let tables = notes + usize::from(!sheet.comments.is_empty());
        Self {
            carried,
            notes,
            tables,
            pivots: tables + sheet.tables.len(),
        }
    }
}

/// The parts of a sheet that xlsb keeps as xlsx does: its drawing, the VML
/// that places its notes, the printer's own settings, which are bytes of
/// the printer driver in both, and the threaded comments, which xlsb keeps
/// as XML (their legacy notes are the comments part this writer makes).
/// Everything they point at comes along.
///
/// ponytail: the rest of what a sheet carries (a slicer, a timeline) is
/// binary in xlsb and hangs off records this writer does not make, and is
/// left out; translating Excel 2010's slicer records takes a sample saved
/// by Excel to check against.
fn carried_of(sheet: &Worksheet) -> impl Iterator<Item = &crate::model::Attachment> {
    sheet.attachments.iter().filter(|a| {
        matches!(
            a.role(),
            "drawing" | "vmlDrawing" | "printerSettings" | "threadedComment" | "image"
        )
    })
}

/// The workbook's carried attachments: the authors of threaded comments.
fn carried_of_book(book: &Spreadsheet) -> impl Iterator<Item = &crate::model::Attachment> {
    book.attachments.iter().filter(|a| a.role() == "person")
}

/// Every carried part the sheets reach, their relationship parts included,
/// each once.
fn carried_parts(book: &Spreadsheet) -> Vec<&crate::model::OpaquePart> {
    let mut queue: Vec<String> = book
        .sheets()
        .iter()
        .flat_map(carried_of)
        .chain(carried_of_book(book))
        .map(|a| a.target.clone())
        .collect();
    let mut out: Vec<&crate::model::OpaquePart> = Vec::new();
    while let Some(path) = queue.pop() {
        if out.iter().any(|p| p.path == path) {
            continue;
        }
        let Some(part) = book.parts.iter().find(|p| p.path == path) else {
            continue;
        };
        out.push(part);
        let rels = super::chart::rels_path(&path);
        if let Some(part) = book.parts.iter().find(|p| p.path == rels) {
            out.push(part);
        }
        queue.extend(
            super::chart::relationships(book, &path)
                .into_iter()
                .map(|r| r.target),
        );
    }
    out
}

/// The relationships of a sheet, numbered as [`RelIds`] says: external
/// hyperlinks, carried parts, notes, tables, then pivot tables; the last
/// two are numbered across the workbook from `first`. `None` when there are
/// none.
fn sheet_rels(sheet: &Worksheet, index: usize, first: [usize; 2]) -> Option<String> {
    let [first_table, first_pivot] = first;
    let outside = super::xlsx::external_links(sheet);
    let ids = RelIds::of(sheet);
    if outside.is_empty()
        && ids.tables == ids.carried
        && sheet.tables.is_empty()
        && sheet.pivot_tables.is_empty()
    {
        return None;
    }
    let mut s = format!(
        concat!(
            "{decl}",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#
        ),
        decl = XML_DECL
    );
    for (i, link) in outside.iter().enumerate() {
        if let crate::model::LinkTarget::Outside(target) = &link.target {
            let _ = write!(
                s,
                r#"<Relationship Id="rId{}" Type="{REL}/hyperlink" Target="{}" TargetMode="External"/>"#,
                i + 1,
                escape(target)
            );
        }
    }
    for (i, attached) in carried_of(sheet).enumerate() {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{}" Target="{}"/>"#,
            ids.carried + i,
            escape(&attached.kind),
            escape(&super::xlsx::relative_target(
                "xl/worksheets",
                &attached.target
            ))
        );
    }
    if !sheet.comments.is_empty() {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{REL}/comments" Target="../comments{}.bin"/>"#,
            ids.notes,
            index + 1
        );
    }
    for i in 0..sheet.tables.len() {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{REL}/table" Target="../tables/table{}.bin"/>"#,
            ids.tables + i,
            first_table + i
        );
    }
    for i in 0..sheet.pivot_tables.len() {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{REL}/pivotTable" Target="../pivotTables/pivotTable{}.bin"/>"#,
            ids.pivots + i,
            first_pivot + i
        );
    }
    s.push_str("</Relationships>");
    Some(s)
}

fn workbook_rels(book: &Spreadsheet) -> String {
    let mut s = format!(
        concat!(
            "{decl}",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#
        ),
        decl = XML_DECL
    );
    let sheets = book.sheets().len();
    for i in 1..=sheets {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{i}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.bin"/>"#
        );
    }
    for (offset, (kind, target)) in [
        ("styles", "styles.bin"),
        ("theme", "theme/theme1.xml"),
        ("sharedStrings", "sharedStrings.bin"),
    ]
    .iter()
    .enumerate()
    {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{REL}/{kind}" Target="{target}"/>"#,
            sheets + offset + 1
        );
    }
    for i in 0..book.pivot_caches.len() {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{REL}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition{}.bin"/>"#,
            sheets + 4 + i,
            i + 1
        );
    }
    if has_dynamic_arrays(book) {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{REL}/sheetMetadata" Target="metadata.bin"/>"#,
            sheets + 4 + book.pivot_caches.len()
        );
    }
    let next = sheets + 4 + book.pivot_caches.len() + usize::from(has_dynamic_arrays(book));
    for (i, attached) in carried_of_book(book).enumerate() {
        let _ = write!(
            s,
            r#"<Relationship Id="rId{}" Type="{}" Target="{}"/>"#,
            next + i,
            escape(&attached.kind),
            escape(&super::xlsx::relative_target("xl", &attached.target))
        );
    }
    s.push_str("</Relationships>");
    s
}

/// `BrtCalcProp` from the `<calcPr>` attributes, Excel's own where the
/// book states none: automatic, a hundred iterations of 0.001 when they
/// are on, A1 references, full precision, calculation on every processor.
/// The engine id stays 0, so Excel recalculates the book when it opens it.
fn calc_prop(book: &Spreadsheet) -> Vec<u8> {
    let get = |key: &str| {
        book.calculation_properties
            .iter()
            .find(|(k, _)| k == key)
            .map(|(_, v)| v.as_str())
    };
    let on = |key: &str| matches!(get(key), Some("1" | "true"));
    let off = |key: &str| matches!(get(key), Some("0" | "false"));
    let mode: u32 = match get("calcMode") {
        Some("manual") => 0,
        Some("autoNoTable") => 2,
        _ => 1,
    };
    let iteration = super::iteration(book);
    let (count, delta) = iteration.unwrap_or((100, 0.001));
    let threads = get("concurrentManualCount").and_then(|v| v.parse::<u32>().ok());
    let mut flags: u16 = 0x02 | 0x08 | 0x20 | 0x40;
    for (set, bit) in [
        (on("fullCalcOnLoad"), 0x01),
        (iteration.is_some(), 0x04),
        (threads.is_some(), 0x80),
    ] {
        if set {
            flags |= bit;
        }
    }
    for (clear, bit) in [
        (get("refMode") == Some("R1C1"), 0x02),
        (off("fullPrecision"), 0x08),
        (off("concurrentCalc"), 0x40),
    ] {
        if clear {
            flags &= !bit;
        }
    }
    let mut calc = Vec::with_capacity(26);
    calc.extend_from_slice(&0u32.to_le_bytes());
    calc.extend_from_slice(&mode.to_le_bytes());
    calc.extend_from_slice(&u32::from(count).to_le_bytes());
    calc.extend_from_slice(&delta.to_le_bytes());
    calc.extend_from_slice(&threads.unwrap_or(1).to_le_bytes());
    calc.extend_from_slice(&flags.to_le_bytes());
    calc
}

fn has_dynamic_arrays(book: &Spreadsheet) -> bool {
    book.sheets().iter().any(|s| !s.dynamic_arrays.is_empty())
}

/// `xl/metadata.bin` with one cell metadata block, the dynamic array mark:
/// the records of `metadata::PART` in the order of the `METADATA` grammar
/// (MS-XLSB 2.1.7.34).
fn metadata_part() -> Vec<u8> {
    const NAME: &str = "XLDAPR";
    // The flags Excel's `metadataType` for `XLDAPR` sets: copy, paste all,
    // paste values, merge, split first, row and column shift, clear formats,
    // clear comments, assign, coerce, cell metadata; the top bit is one by
    // the spec (MS-XLSB 2.5.95).
    const FLAGS: u32 = 1 << 4
        | 1 << 5
        | 1 << 7
        | 1 << 14
        | 1 << 15
        | 1 << 17
        | 1 << 19
        | 1 << 21
        | 1 << 22
        | 1 << 28
        | 1 << 30
        | 1 << 31;
    let mut out = Vec::new();
    record(&mut out, 332, &[]); // BrtBeginMetadata
    record(&mut out, 334, &1u32.to_le_bytes()); // BrtBeginEsmdtinfo
    let mut info = FLAGS.to_le_bytes().to_vec();
    info.extend_from_slice(&120_000u32.to_le_bytes()); // minSupportedVersion
    wide(&mut info, NAME);
    record(&mut out, 335, &info); // BrtMdtinfo
    record(&mut out, 336, &[]); // BrtEndEsmdtinfo
    let mut store = 1u32.to_le_bytes().to_vec();
    wide(&mut store, NAME);
    record(&mut out, 339, &store); // BrtBeginEsfmd
    record(&mut out, 52, &[]); // BrtBeginFmd
    record(&mut out, 35, &[0; 4]); // BrtFRTBegin, no product version
    record(&mut out, 4096, &[0; 4]); // BrtBeginDynamicArrayPr
    record(&mut out, 4097, &[1, 0]); // BrtEndDynamicArrayPr: fDynamic
    record(&mut out, 36, &[]); // BrtFRTEnd
    record(&mut out, 53, &[]); // BrtEndFmd
    record(&mut out, 340, &[]); // BrtEndEsfmd
    let mut blocks = 1u32.to_le_bytes().to_vec();
    blocks.extend_from_slice(&1u32.to_le_bytes()); // fCellMeta
    record(&mut out, 337, &blocks); // BrtBeginEsmdb
    let mut block = 1u32.to_le_bytes().to_vec();
    block.extend_from_slice(&1u32.to_le_bytes()); // the first type
    block.extend_from_slice(&0u32.to_le_bytes()); // its first future block
    record(&mut out, 51, &block); // BrtMdb
    record(&mut out, 338, &[]); // BrtEndEsmdb
    record(&mut out, 333, &[]); // BrtEndMetadata
    out
}
