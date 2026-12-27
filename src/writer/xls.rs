//! Writing xls (BIFF8).
//!
//! The records are the ones [`crate::reader::xls`] reads: the globals carry the
//! fonts, the number formats, the cell formats and the shared strings, and each
//! sheet is a substream of its own whose position the `BOUNDSHEET` record
//! names - which is why the sheets are laid out first and their positions
//! patched in afterwards.
//!
//! What is written: values of every type, shared strings (split over
//! `CONTINUE` records where they do not fit), the whole cell format - number
//! format, font, fill, borders, alignment and protection - merges, column
//! widths and row heights, and the workbook's base date. Pictures and form
//! controls go out through `writer::xls_drawing`, pictures stacked in
//! [`Worksheet::drawings_in_order`] order, and the sheet background as a
//! `BITMAP` record (`writer::xls_background`).
//!
//! Colours go through the 56-entry palette (`shared::palette`): a
//! colour the default palette has keeps its entry, one it lacks takes over an
//! entry no other colour of the workbook uses and a `PALETTE` record is
//! written, and past 56 distinct colours the rest get the nearest entry. Theme
//! colours are resolved through the workbook's theme first.
//!
//! Formulas are compiled into tokens (`writer::xls_formula`) and written
//! with their result, and defined names go out as `NAME` records. A formula
//! BIFF8 cannot hold - a structured reference, a reference past row 65536 or
//! column IV - is written as its result, so the file still says what the sheet
//! showed.
//!
//! What is not:
//!
//! - Everything the model carries for xlsx and the old format has no room for:
//!   conditional formatting, data validation, rich text inside a cell, opaque
//!   parts.

use super::xls_drawing::Art;
use super::xls_formula::{self, Compiled, Links, Place};
use crate::error::{Error, Result};
use crate::model::{
    CellValue, Orientation, PanePosition, PaneState, SheetView, SheetVisibility, Spreadsheet,
    Worksheet,
};
use crate::shared::date::Epoch;
use crate::shared::palette;
use crate::style::format::builtin_code;
use crate::style::{
    BorderStyle, Color, DiagonalDirection, HorizontalAlign, NumberFormat, Pattern, ProtectionState,
    Script, Style, VerticalAlign,
};
use crate::{CellRef, Col, Row};
use std::collections::HashMap;
use std::io::Write;

/// The largest payload one record may carry; anything longer continues in a
/// `CONTINUE` record.
pub(super) const MAX_PAYLOAD: usize = 8224;

/// The first index a format of our own may take; below it the format numbers
/// are Excel's own.
const FIRST_CUSTOM_FORMAT: u16 = 164;

/// Writes a workbook as an xls file.
///
/// # Errors
/// [`Error::Xls`] if the workbook has no sheets or the file cannot be written.
pub fn write_xls(book: &Spreadsheet, path: impl AsRef<std::path::Path>) -> Result<()> {
    let file = std::fs::File::create(path).map_err(|e| Error::Xls(e.to_string()))?;
    write_xls_to(book, std::io::BufWriter::new(file))
}

/// The same, to any sink.
///
/// # Errors
/// As [`write_xls`].
pub fn write_xls_to<W: Write>(book: &Spreadsheet, mut sink: W) -> Result<()> {
    let bytes = workbook_stream(book)?;
    // The workbook, then the title, author and the user's fields beside it.
    let properties = super::properties::ole_streams(&book.properties);
    let named: Vec<(&str, &[u8])> = std::iter::once(("Workbook", bytes.as_slice()))
        .chain(
            properties
                .iter()
                .map(|(name, data)| (*name, data.as_slice())),
        )
        .collect();
    let container = super::ole::streams(&named);
    sink.write_all(&container)
        .map_err(|e| Error::Xls(e.to_string()))?;
    sink.flush().map_err(|e| Error::Xls(e.to_string()))
}

/// Builds the whole `Workbook` stream: globals first, then one substream per
/// sheet.
fn workbook_stream(book: &Spreadsheet) -> Result<Vec<u8>> {
    if book.sheets().is_empty() {
        return Err(Error::Xls("a workbook needs at least one sheet".to_owned()));
    }
    let mut plan = Plan::new(book);

    // The sheets are built first: the globals name where each one starts, and
    // that is only known once the globals have their own length.
    let sheets: Vec<Vec<u8>> = (0..book.sheets().len())
        .filter_map(|i| book.sheet(i).map(|sheet| substream(sheet, i, &plan)))
        .collect();

    let mut globals = plan.globals(book);
    // `BOUNDSHEET` holds a position each; the placeholders are patched once the
    // globals are as long as they are going to be.
    let mut at = globals.len() + 4;
    let mut positions = Vec::with_capacity(sheets.len());
    for sheet in &sheets {
        positions.push(at);
        at += sheet.len();
    }
    for (offset, position) in plan.boundsheet_offsets.iter().zip(&positions) {
        let value = u32::try_from(*position).unwrap_or(0);
        globals[*offset..*offset + 4].copy_from_slice(&value.to_le_bytes());
    }
    record(&mut globals, 0x000A, &[]);

    let mut out = globals;
    for sheet in sheets {
        out.extend_from_slice(&sheet);
    }
    Ok(out)
}

/// What the globals hold, worked out before anything is written.
struct Plan {
    /// The palette every colour index refers to.
    palette: Colors,
    /// Every font of the style table, in the order they are written.
    fonts: Vec<crate::style::Font>,
    /// The font index of each style, by style id.
    font_of: Vec<u16>,
    /// The format index of each style, by style id.
    format_of: Vec<u16>,
    /// Format codes to spell out, with the index each takes.
    formats: Vec<(u16, String)>,
    /// Every distinct string, in the order the table holds them, with its
    /// formatting runs: (first character, font index).
    strings: Vec<(String, Vec<(u16, u16)>)>,
    /// Where each plain string sits in the table.
    string_index: HashMap<String, u32>,
    /// Where each rich string sits, keyed by its text and runs: the same text
    /// in two cells of different fonts is two strings.
    rich_index: HashMap<(String, Vec<(u16, u16)>), u32>,
    /// The rich string of each rich cell.
    rich_of: HashMap<(usize, CellRef), u32>,
    /// How many string cells there are altogether.
    string_uses: u32,
    /// What each formula cell works out to. A formula is written as its
    /// result, so the result has to be known before the string table is, and
    /// working it out twice would mean two passes of the engine.
    resolved: HashMap<(usize, CellRef), CellValue>,
    /// The formulas that compiled, by cell.
    compiled: HashMap<(usize, CellRef), Compiled>,
    /// Each defined name's tokens, in book order; `None` for one that did not
    /// compile, which is still declared so the numbering holds.
    names: Vec<Option<Compiled>>,
    /// The sheets, books and names the formulas refer to.
    links: Links,
    /// Where in the globals each `BOUNDSHEET` keeps its sheet's position.
    boundsheet_offsets: Vec<usize>,
    /// Maximum Iterations and Maximum Change, when the workbook iterates its
    /// circular references.
    iteration: Option<(u16, f64)>,
    /// The pictures and form controls.
    art: Art,
    /// The sheets whose tabs are selected.
    selected: Vec<usize>,
}

impl Plan {
    /// Walks the workbook once, collecting what the globals have to declare.
    fn new(book: &Spreadsheet) -> Self {
        let mut results = super::Results::new(book);
        let mut plan = Self {
            palette: Colors::plan(book),
            fonts: Vec::new(),
            font_of: Vec::new(),
            format_of: Vec::new(),
            formats: Vec::new(),
            strings: Vec::new(),
            string_index: HashMap::new(),
            rich_index: HashMap::new(),
            rich_of: HashMap::new(),
            string_uses: 0,
            resolved: HashMap::new(),
            compiled: HashMap::new(),
            names: Vec::new(),
            links: Links::new(
                book.sheets().iter().map(|s| s.title().to_owned()).collect(),
                book.defined_names
                    .iter()
                    .map(|n| (n.name.clone(), n.sheet))
                    .collect(),
            ),
            boundsheet_offsets: Vec::new(),
            iteration: super::iteration(book),
            art: Art::default(),
            selected: (0..book.sheets().len())
                .filter(|&i| book.sheet(i).is_some_and(|s| is_selected(book, i, s)))
                .collect(),
        };
        for style in book.styles.all() {
            plan.font_of.push(plan_font(&mut plan.fonts, &style.font));
            plan.format_of.push(plan_format(&mut plan.formats, style));
        }
        // Excel treats font 4 as absent, so a workbook needs four fonts before
        // the numbering can skip it.
        while plan.fonts.len() < 4 {
            let first = plan.fonts.first().cloned().unwrap_or_default();
            plan.fonts.push(first);
        }
        let fonts = &mut plan.fonts;
        plan.art = Art::plan(book, &mut plan.links, |font| plan_font(fonts, font));
        for (index, sheet) in book.sheets().iter().enumerate() {
            for (at, cell) in sheet.iter() {
                let value = match &cell.value {
                    CellValue::Formula { formula, cached } => {
                        let value = match cached {
                            Some(cached) => (**cached).clone(),
                            None => results.of(index, at, formula),
                        };
                        plan.resolved.insert((index, at), value.clone());
                        let compiled =
                            crate::formula::parser::parse(formula)
                                .ok()
                                .and_then(|expr| {
                                    xls_formula::compile(&expr, Place::Cell(index), &mut plan.links)
                                });
                        if let Some(compiled) = compiled {
                            // A formula's text result waits in a `STRING`
                            // record, not in the shared table.
                            plan.compiled.insert((index, at), compiled);
                            continue;
                        }
                        value
                    }
                    other => other.clone(),
                };
                if let CellValue::RichText(runs) = &value {
                    let base = book
                        .styles
                        .get(cell.style)
                        .map(|s| s.font.clone())
                        .unwrap_or_default();
                    let key = plan.rich_string(runs, &base);
                    let next = u32::try_from(plan.strings.len()).unwrap_or(0);
                    let slot = *plan.rich_index.entry(key.clone()).or_insert_with(|| {
                        plan.strings.push(key);
                        next
                    });
                    plan.rich_of.insert((index, at), slot);
                    plan.string_uses += 1;
                } else if let Some(text) = string_of(&value) {
                    plan.string_uses += 1;
                    if !plan.string_index.contains_key(&text) {
                        let index = u32::try_from(plan.strings.len()).unwrap_or(0);
                        plan.string_index.insert(text.clone(), index);
                        plan.strings.push((text, Vec::new()));
                    }
                }
            }
        }
        for name in &book.defined_names {
            let compiled = crate::formula::parser::parse(&name.formula)
                .ok()
                .and_then(|expr| xls_formula::compile_name(&expr, name.sheet, &mut plan.links));
            plan.names.push(compiled);
        }
        plan
    }

    /// A rich string as the table keeps it: the text, and where each run
    /// starts in UTF-16 units with the font it is drawn in. A run's font is
    /// the cell's own with what the run changes laid over it, since BIFF gives
    /// a run a whole font record.
    fn rich_string(
        &mut self,
        runs: &[crate::model::TextRun],
        base: &crate::style::Font,
    ) -> (String, Vec<(u16, u16)>) {
        let mut text = String::new();
        let mut starts = Vec::with_capacity(runs.len());
        let mut units = 0usize;
        for run in runs.iter().filter(|r| !r.text.is_empty()) {
            let font = run
                .font
                .as_ref()
                .map_or_else(|| base.clone(), |f| base.with(f));
            // A string holds 65535 characters at most; a run past that has
            // nothing left to format.
            if let Ok(first) = u16::try_from(units) {
                starts.push((first, plan_font(&mut self.fonts, &font)));
            }
            units += run.text.encode_utf16().count();
            text.push_str(&run.text);
        }
        (text, starts)
    }

    /// What the globals hold before the fonts. None of it says anything about
    /// this workbook but the window and the base date; the grammar of the
    /// substream (MS-XLS 2.1.7.20.3) makes every record obligatory, and Excel
    /// 2024 offered to repair a file without them.
    fn preamble(&self, book: &Spreadsheet, out: &mut Vec<u8>) {
        const ZERO: &[u8] = &[0, 0];
        const ONE: &[u8] = &[1, 0];
        // The strings are Unicode, which is what this code page says.
        const UNICODE: &[u8] = &0x04B0u16.to_le_bytes();
        record(out, 0x00E1, UNICODE); // INTERFACEHDR
        record(out, 0x00C1, ZERO); // MMS
        record(out, 0x00E2, &[]); // INTERFACEEND
        // WRITEACCESS: two spaces say no user is named, spaces to the end.
        let mut user = vec![b' '; 112];
        user[..3].copy_from_slice(&[2, 0, 0]);
        record(out, 0x005C, &user);
        record(out, 0x0042, UNICODE); // CODEPAGE
        record(out, 0x0161, ZERO); // DSF
        // RRTABID: the id of each sheet.
        let ids = (1..=u16::MAX).take(book.sheets().len().min(MAX_PAYLOAD / 2));
        record(
            out,
            0x013D,
            &ids.flat_map(u16::to_le_bytes).collect::<Vec<u8>>(),
        );
        // WINDOWPROTECT, PROTECT, PASSWORD, PROT4REV, PROT4REVPASS.
        for id in [0x0019, 0x0012, 0x0013, 0x01AF, 0x01BC] {
            record(out, id, ZERO);
        }
        // WINDOW1: place and size in twips, scroll bars and tabs shown, the
        // sheet on top, the first tab, one tab selected, the tabs' share.
        let word = |n: usize| u16::try_from(n).unwrap_or(0);
        let window = [
            360,
            315,
            15360,
            8250,
            0x0038,
            word(book.active_index()),
            0,
            word(self.selected.len()),
            600,
        ];
        record(out, 0x003D, &window.map(u16::to_le_bytes).concat());
        record(out, 0x0040, ZERO); // BACKUP
        record(out, 0x008D, ZERO); // HIDEOBJ
        let mode = u16::from(book.epoch == Epoch::Mac1904);
        record(out, 0x0022, &mode.to_le_bytes()); // DATEMODE
        record(out, 0x000E, ONE); // PRECISION, the full one
        record(out, 0x01B7, ZERO); // REFRESHALL
        record(out, 0x00DA, ZERO); // BOOKBOOL
    }

    /// The globals substream, up to but not including its `EOF`.
    fn globals(&mut self, book: &Spreadsheet) -> Vec<u8> {
        let mut out = Vec::new();
        record(
            &mut out,
            0x0809,
            &[
                0x00, 0x06, // BIFF8
                0x05, 0x00, // the globals substream
                0xF2, 0x15, 0xCC, 0x07, // build and year, as Excel 2000 writes them
                0xC9, 0x00, 0x00, 0x00, 0x06, 0x00, 0x00, 0x00,
            ],
        );
        self.preamble(book, &mut out);

        for font in &self.fonts {
            record(&mut out, 0x0031, &font_record(font, &self.palette));
        }
        // The eight formats with a currency or a dash that Excel spells out in
        // every file, in its order.
        let fixed = [5, 6, 7, 8, 42, 41, 44, 43].map(|id| (id, builtin_code(id)));
        let own = self.formats.iter().map(|(id, code)| (*id, code.as_str()));
        for (index, code) in fixed.into_iter().chain(own) {
            let mut data = index.to_le_bytes().to_vec();
            data.extend_from_slice(&unicode_string(code));
            record(&mut out, 0x041E, &data);
        }
        // Excel wants fifteen style formats before the first cell one, and a
        // cell format's parent is the first of them.
        for _ in 0..15 {
            record(
                &mut out,
                0x00E0,
                &xf_record(&Style::default(), 0, 0, true, &self.palette),
            );
        }
        for (id, style) in book.styles.all().iter().enumerate() {
            let font = self.font_of.get(id).copied().unwrap_or(0);
            let format = self.format_of.get(id).copied().unwrap_or(0);
            record(
                &mut out,
                0x00E0,
                &xf_record(style, font, format, false, &self.palette),
            );
        }
        // The `Normal` style, which every cell format hangs off.
        record(&mut out, 0x0293, &[0x00, 0x80, 0x00, 0xFF]);
        if let Some(colors) = self.palette.builder.custom() {
            let mut data = 56u16.to_le_bytes().to_vec();
            for rgb in colors {
                let [_, r, g, b] = rgb.to_be_bytes();
                data.extend_from_slice(&[r, g, b, 0]);
            }
            record(&mut out, 0x0092, &data);
        }
        record(&mut out, 0x0160, &[0, 0]); // USESELFS

        for sheet in book.sheets() {
            let state = match sheet.visibility {
                SheetVisibility::Visible => 0,
                SheetVisibility::Hidden => 1,
                SheetVisibility::VeryHidden => 2,
            };
            let mut data = vec![0, 0, 0, 0, state, 0];
            data.extend_from_slice(&short_string(sheet.title()));
            // The position sits four bytes past the record's own header, and
            // is patched once the globals are complete.
            self.boundsheet_offsets.push(out.len() + 4);
            record(&mut out, 0x0085, &data);
        }
        record(&mut out, 0x008C, &[1, 0, 1, 0]); // COUNTRY
        self.links_and_names(book, &mut out);
        self.art.group(book, &mut out);
        self.shared_strings(&mut out);
        out
    }

    /// The books references go through, the table of them, and the defined
    /// names, in the order the format wants them: `SUPBOOK` records with their
    /// `EXTERNNAME`s, then `EXTERNSHEET`, then `NAME`.
    fn links_and_names(&self, book: &Spreadsheet, out: &mut Vec<u8>) {
        let links = &self.links;
        if !links.externs.is_empty() {
            let sheets = u16::try_from(book.sheets().len()).unwrap_or(u16::MAX);
            let mut data = sheets.to_le_bytes().to_vec();
            data.extend_from_slice(&[0x01, 0x04]);
            record(out, 0x01AE, &data);
        }
        if !links.add_ins.is_empty() {
            record(out, 0x01AE, &[0x01, 0x00, 0x01, 0x3A]);
            for name in &links.add_ins {
                let mut data = vec![0, 0, 0, 0, 0, 0];
                data.extend_from_slice(&short_string(name));
                // The name's own formula, which for a function is `#REF!`.
                data.extend_from_slice(&[0x02, 0x00, 0x1C, 0x17]);
                record(out, 0x0023, &data);
            }
        }
        if !links.externs.is_empty() {
            let count = u16::try_from(links.externs.len()).unwrap_or(u16::MAX);
            let mut data = count.to_le_bytes().to_vec();
            for (book, first, last) in &links.externs {
                data.extend_from_slice(&book.to_le_bytes());
                data.extend_from_slice(&first.to_le_bytes());
                data.extend_from_slice(&last.to_le_bytes());
            }
            record(out, 0x0017, &data);
        }
        for (name, compiled) in book.defined_names.iter().zip(&self.names) {
            record(out, 0x0018, &name_record(name, compiled.as_ref()));
        }
    }

    /// The shared string table, split across `CONTINUE` records where a record
    /// cannot hold it all.
    fn shared_strings(&self, out: &mut Vec<u8>) {
        let mut chunks: Vec<Vec<u8>> = vec![Vec::new()];
        // The first chunk carries the two counts before any string.
        let unique = u32::try_from(self.strings.len()).unwrap_or(0);
        if let Some(first) = chunks.first_mut() {
            first.extend_from_slice(&self.string_uses.to_le_bytes());
            first.extend_from_slice(&unique.to_le_bytes());
        }
        let mut places = Vec::new();
        // Excel finds a string through `EXTSST`, which says where each set of
        // this many starts.
        let set = (self.strings.len() / 128 + 1).max(8);
        for (i, (text, runs)) in self.strings.iter().enumerate() {
            let place = write_sst_string(&mut chunks, text, runs);
            if i % set == 0 {
                places.push(place);
            }
        }
        let mut starts = Vec::with_capacity(chunks.len());
        for (i, chunk) in chunks.iter().enumerate() {
            starts.push(out.len());
            record(out, if i == 0 { 0x00FC } else { 0x003C }, chunk);
        }
        let mut index = u16::try_from(set)
            .unwrap_or(u16::MAX)
            .to_le_bytes()
            .to_vec();
        for (chunk, offset) in places {
            // From the start of the stream, then from the start of the record.
            let offset = offset + 4;
            let at = starts.get(chunk).map_or(0, |start| start + offset);
            index.extend_from_slice(&u32::try_from(at).unwrap_or(0).to_le_bytes());
            index.extend_from_slice(&u16::try_from(offset).unwrap_or(0).to_le_bytes());
            index.extend_from_slice(&[0, 0]);
        }
        record(out, 0x00FF, &index);
    }
}

/// Adds a font to the list if it is new, and returns the index a cell format
/// refers to it by. Index 4 is skipped: Excel has never used it.
fn plan_font(fonts: &mut Vec<crate::style::Font>, font: &crate::style::Font) -> u16 {
    let position = fonts.iter().position(|f| f == font).unwrap_or_else(|| {
        fonts.push(font.clone());
        fonts.len() - 1
    });
    let position = u16::try_from(position).unwrap_or(0);
    if position < 4 { position } else { position + 1 }
}

/// The number format index of a style, spelling the code out if Excel has no
/// number of its own for it.
fn plan_format(formats: &mut Vec<(u16, String)>, style: &Style) -> u16 {
    match &style.number_format {
        NumberFormat::General => 0,
        NumberFormat::Builtin(id) => *id,
        NumberFormat::Custom(code) => {
            if let Some((index, _)) = formats.iter().find(|(_, known)| known == code) {
                return *index;
            }
            let index = FIRST_CUSTOM_FORMAT + u16::try_from(formats.len()).unwrap_or(0);
            formats.push((index, code.clone()));
            index
        }
    }
}

/// The text a cell is stored as a shared string for. Rich text loses its runs
/// on the way: the old format keeps them in the string table, and the model
/// keeps them on the cell.
fn string_of(value: &CellValue) -> Option<String> {
    match value {
        CellValue::Text(text) => Some(text.to_string()),
        CellValue::RichText(runs) => Some(runs.iter().map(|run| run.text.as_str()).collect()),
        _ => None,
    }
}

/// COLINFO: width, visibility and outline of each run of columns.
fn column_records(out: &mut Vec<u8>, sheet: &Worksheet) {
    for run in &sheet.columns {
        let mut data = Vec::with_capacity(12);
        data.extend_from_slice(&run.first.index_u16().to_le_bytes());
        data.extend_from_slice(&run.last.index_u16().to_le_bytes());
        // The width is in 256ths of a character.
        #[expect(
            clippy::cast_possible_truncation,
            clippy::cast_sign_loss,
            reason = "a column width is a small positive number"
        )]
        let width = (run.width.unwrap_or(8.43) * 256.0).round().max(0.0) as u32;
        data.extend_from_slice(&u16::try_from(width).unwrap_or(u16::MAX).to_le_bytes());
        // A cell format, which the first fifteen are not.
        data.extend_from_slice(&15u16.to_le_bytes());
        let options = u16::from(run.hidden)
            | (u16::from(run.width.is_some()) << 1)
            | (u16::from(run.outline_level.min(7)) << 8)
            | (u16::from(run.collapsed) << 12);
        data.extend_from_slice(&options.to_le_bytes());
        data.extend_from_slice(&0u16.to_le_bytes());
        record(out, 0x007D, &data);
    }
}

/// GUTS and WSBOOL: the outline depths and where group summaries sit.
fn outline_records(out: &mut Vec<u8>, sheet: &Worksheet) {
    // GUTS: without the outline depths Excel draws no outline bar; the
    // widths are left for it to work out.
    let depth = |levels: &mut dyn Iterator<Item = u8>| {
        levels
            .max()
            .filter(|&l| l > 0)
            .map_or(0, |l| u16::from(l) + 1)
    };
    let mut guts = [0u8; 8];
    guts[4..6]
        .copy_from_slice(&depth(&mut sheet.rows.values().map(|r| r.outline_level)).to_le_bytes());
    guts[6..8]
        .copy_from_slice(&depth(&mut sheet.columns.iter().map(|c| c.outline_level)).to_le_bytes());
    record(out, 0x0080, &guts);
    // DEFAULTROWHEIGHT, between the two.
    let height = row_twips(sheet.default_row_height).to_le_bytes();
    record(out, 0x0225, &[0, 0, height[0], height[1]]);

    // WSBOOL: automatic page breaks and the outline symbols shown, and where
    // group summaries sit.
    let mut wsbool = 0x0401u16;
    if sheet.properties.summary_below {
        wsbool |= 0x40;
    }
    if sheet.properties.summary_right {
        wsbool |= 0x80;
    }
    if sheet.properties.fit_to_page {
        wsbool |= 0x100;
    }
    record(out, 0x0081, &wsbool.to_le_bytes());
}

/// One sheet substream.
fn substream(sheet: &Worksheet, index: usize, plan: &Plan) -> Vec<u8> {
    let mut out = Vec::new();
    record(
        &mut out,
        0x0809,
        &[
            0x00, 0x06, // BIFF8
            0x10, 0x00, // a worksheet substream
            0xF2, 0x15, 0xCC, 0x07, 0xC9, 0x00, 0x00, 0x00, 0x06, 0x00, 0x00, 0x00,
        ],
    );

    let used = sheet.dimension();
    let (first_row, last_row, first_col, last_col) = used.map_or((0, 0, 0, 0), |range| {
        (
            range.start.row.index(),
            range.end.row.index() + 1,
            range.start.col.index(),
            range.end.col.index() + 1,
        )
    });
    let mut dimension = Vec::with_capacity(14);
    dimension.extend_from_slice(&first_row.to_le_bytes());
    dimension.extend_from_slice(&last_row.to_le_bytes());
    dimension.extend_from_slice(&u16::try_from(first_col).unwrap_or(0).to_le_bytes());
    dimension.extend_from_slice(&u16::try_from(last_col).unwrap_or(0).to_le_bytes());
    dimension.extend_from_slice(&0u16.to_le_bytes());
    // ponytail: no INDEX and no DBCELL, though the grammar lists them. They
    // only speed up finding a row, and xlwt has never written an INDEX; add
    // both if Excel turns out to want them.
    //
    calculation_records(&mut out, sheet, plan.iteration);
    outline_records(&mut out, sheet);
    page_records(&mut out, sheet);
    // The background comes after the page setup, before the columns.
    if let Some(background) = &sheet.background {
        super::xls_background::write(background, &mut out);
    }

    // DEFCOLWIDTH in whole characters, 8 being Excel's own; the reader's
    // `default_width` turned around.
    let characters = sheet.default_column_width.map_or(8, |width| {
        let characters = ((width * 7.0 - 5.0) / 7.0).floor().clamp(0.0, 255.0);
        #[expect(
            clippy::cast_possible_truncation,
            clippy::cast_sign_loss,
            reason = "clamped to a byte"
        )]
        let characters = characters as u16;
        characters
    });
    record(&mut out, 0x0055, &characters.to_le_bytes());
    column_records(&mut out, sheet);

    record(&mut out, 0x0200, &dimension);

    for (row, properties) in &sheet.rows {
        let mut data = Vec::with_capacity(16);
        data.extend_from_slice(&row.index_u16().to_le_bytes());
        // The first column with a cell, and one past the last.
        let columns = sheet
            .row_cells(*row)
            .map(|(col, _)| col.index_u16().min(255));
        let (first, last) = columns.fold((255, 0), |(first, last), col| {
            (col.min(first), (col + 1).max(last))
        });
        data.extend_from_slice(&first.min(last).to_le_bytes());
        data.extend_from_slice(&last.to_le_bytes());
        let height = properties.height.or(sheet.default_row_height);
        data.extend_from_slice(&row_twips(height).to_le_bytes());
        data.extend_from_slice(&0u32.to_le_bytes());
        let mut flags = 0x0000_0100u32;
        if properties.hidden {
            flags |= 0x20;
        }
        if properties.height.is_some() {
            flags |= 0x40;
        }
        if properties.collapsed {
            flags |= 0x10;
        }
        flags |= u32::from(properties.outline_level) & 0x07;
        data.extend_from_slice(&flags.to_le_bytes());
        record(&mut out, 0x0208, &data);
    }

    cells(&mut out, sheet, index, plan);
    plan.art.sheet(index, sheet, &mut out);
    window(&mut out, &sheet.view, plan.selected.contains(&index));

    // A record holds 1027 merges at most.
    for chunk in sheet.merges.chunks(1027) {
        let mut data = u16::try_from(chunk.len())
            .unwrap_or(0)
            .to_le_bytes()
            .to_vec();
        for range in chunk {
            data.extend_from_slice(&range.start.row.index_u16().to_le_bytes());
            data.extend_from_slice(&range.end.row.index_u16().to_le_bytes());
            data.extend_from_slice(&range.start.col.index_u16().to_le_bytes());
            data.extend_from_slice(&range.end.col.index_u16().to_le_bytes());
        }
        record(&mut out, 0x00E5, &data);
    }

    record(&mut out, 0x000A, &[]);
    out
}

/// A row height in twips, within what a record may say; 15 points when the
/// model gives none.
fn row_twips(points: Option<f64>) -> u16 {
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "clamped to the range the format allows"
    )]
    let twips = (points.unwrap_or(15.0) * 20.0).round().clamp(2.0, 8192.0) as u16;
    twips
}

/// Whether a sheet's tab is selected: the one on top always is.
fn is_selected(book: &Spreadsheet, index: usize, sheet: &Worksheet) -> bool {
    index == book.active_index() || sheet.view.tab_selected
}

/// The calculation settings, which Excel repeats in every sheet, and what is
/// printed around the cells.
fn calculation_records(out: &mut Vec<u8>, sheet: &Worksheet, iteration: Option<(u16, f64)>) {
    let (count, delta) = iteration.unwrap_or((100, 0.001));
    let iterate = u16::from(iteration.is_some());
    record(out, 0x000D, &1u16.to_le_bytes()); // CALCMODE, automatic
    record(out, 0x000C, &count.to_le_bytes()); // CALCCOUNT
    record(out, 0x000F, &1u16.to_le_bytes()); // REFMODE, A1
    record(out, 0x0011, &iterate.to_le_bytes()); // ITERATION
    record(out, 0x0010, &delta.to_le_bytes()); // DELTA
    record(out, 0x005F, &1u16.to_le_bytes()); // SAVERECALC
    let print = &sheet.print_options;
    record(out, 0x002A, &u16::from(print.headings).to_le_bytes());
    record(out, 0x002B, &u16::from(print.grid_lines).to_le_bytes());
    record(out, 0x0082, &1u16.to_le_bytes()); // GRIDSET
}

/// From `HEADER` to `SETUP`: how the sheet is printed.
fn page_records(out: &mut Vec<u8>, sheet: &Worksheet) {
    let texts = &sheet.header_footer;
    for (id, text) in [(0x0014, &texts.odd_header), (0x0015, &texts.odd_footer)] {
        // An empty one is a record with nothing in it.
        let text: String = text.chars().take(255).collect();
        let data = if text.is_empty() {
            Vec::new()
        } else {
            unicode_string(&text)
        };
        record(out, id, &data);
    }
    let print = &sheet.print_options;
    for (id, on) in [
        (0x0083, print.horizontal_centered),
        (0x0084, print.vertical_centered),
    ] {
        record(out, id, &u16::from(on).to_le_bytes());
    }
    let margins = &sheet.margins;
    for (id, inches) in [
        (0x0026, margins.left),
        (0x0027, margins.right),
        (0x0028, margins.top),
        (0x0029, margins.bottom),
    ] {
        record(out, id, &inches.to_le_bytes());
    }
    let setup = &sheet.page_setup;
    let word = |value: Option<u32>, default: u16| {
        value
            .and_then(|v| u16::try_from(v).ok())
            .unwrap_or(default)
            .to_le_bytes()
    };
    let mut flags = 0u16;
    // `fNoPls`: paper, scale and orientation mean nothing, the printer's hold.
    let silent = setup.paper_size.is_none()
        && setup.scale.is_none()
        && setup.orientation == Orientation::Default;
    for (on, bit) in [
        (setup.over_then_down, 0x01),
        (setup.orientation != Orientation::Landscape, 0x02),
        (silent, 0x04),
        (setup.black_and_white, 0x08),
        (setup.draft, 0x10),
        (setup.use_first_page_number, 0x80),
    ] {
        if on {
            flags |= bit;
        }
    }
    let mut data = Vec::with_capacity(34);
    data.extend_from_slice(&word(setup.paper_size, 1));
    data.extend_from_slice(&word(setup.scale, 100));
    data.extend_from_slice(&word(setup.first_page_number, 1));
    data.extend_from_slice(&word(setup.fit_to_width, 1));
    data.extend_from_slice(&word(setup.fit_to_height, 1));
    data.extend_from_slice(&flags.to_le_bytes());
    data.extend_from_slice(&word(setup.horizontal_dpi, 600));
    data.extend_from_slice(&word(setup.vertical_dpi, 600));
    data.extend_from_slice(&margins.header.to_le_bytes());
    data.extend_from_slice(&margins.footer.to_le_bytes());
    data.extend_from_slice(&1u16.to_le_bytes()); // copies
    record(out, 0x00A1, &data);
}

/// `WINDOW2`, and `PANE` after it when the sheet is split. Without the window
/// record Excel opens the sheet with no gridlines and no headings, which is
/// not what the model said.
fn window(out: &mut Vec<u8>, view: &SheetView, selected: bool) {
    // `fSelected` and `fPaged`: a sheet that says so when it is not the one
    // shown is grouped with it, and typing changes both.
    let mut flags = if selected { 0x0600u16 } else { 0 };
    for (on, bit) in [
        (view.show_formulas, 0x0001),
        (view.grid_color.is_none(), 0x0020),
        (view.show_outline_symbols, 0x0080),
        (view.show_grid_lines, 0x0002),
        (view.show_row_col_headers, 0x0004),
        (view.show_zeros, 0x0010),
        (view.right_to_left, 0x0040),
    ] {
        if on {
            flags |= bit;
        }
    }
    match view.pane.as_ref().map(|pane| pane.state) {
        Some(PaneState::Frozen) => flags |= 0x0108,
        Some(PaneState::FrozenSplit) => flags |= 0x0008,
        Some(PaneState::Split) | None => {}
    }
    let (top, left) = view
        .top_left_cell
        .map_or((0, 0), |at| (at.row.index_u16(), at.col.index_u16()));
    let mut data = flags.to_le_bytes().to_vec();
    data.extend_from_slice(&top.to_le_bytes());
    data.extend_from_slice(&left.to_le_bytes());
    // `icvHdr`, the grid colour: 64 is the system window-text colour the
    // default flag stands for.
    let icv = view
        .grid_color
        .and_then(|c| u16::try_from(c).ok())
        .unwrap_or(0x40);
    data.extend_from_slice(&icv.to_le_bytes());
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(&0u32.to_le_bytes());
    record(out, 0x023E, &data);
    // `SCL`, the zoom as a fraction, between the window and the panes.
    if let Some(zoom) = view
        .zoom_scale
        .filter(|z| (10..=400).contains(z) && *z != 100)
        .and_then(|z| u16::try_from(z).ok())
    {
        record(
            out,
            0x00A0,
            &[zoom.to_le_bytes(), 100u16.to_le_bytes()].concat(),
        );
    }

    let Some(pane) = &view.pane else {
        selections(out, view);
        return;
    };
    let (top, left) = pane
        .top_left_cell
        .map_or((0, 0), |at| (at.row.index_u16(), at.col.index_u16()));
    let mut data = u16::try_from(pane.x_split)
        .unwrap_or(u16::MAX)
        .to_le_bytes()
        .to_vec();
    data.extend_from_slice(
        &u16::try_from(pane.y_split)
            .unwrap_or(u16::MAX)
            .to_le_bytes(),
    );
    data.extend_from_slice(&top.to_le_bytes());
    data.extend_from_slice(&left.to_le_bytes());
    data.push(pane_number(pane.active_pane));
    data.push(0);
    record(out, 0x0041, &data);
    selections(out, view);
}

/// One `SELECTION` per selection the model holds. BIFF8 has one byte for a
/// column, so an area past column IV is cut at it.
fn selections(out: &mut Vec<u8>, view: &SheetView) {
    for selection in &view.selections {
        let areas = &selection.sqref[..selection.sqref.len().min(1000)];
        let (row, col) = selection
            .active_cell
            .map_or((0, 0), |at| (at.row.index_u16(), at.col.index_u16()));
        let mut data = vec![pane_number(selection.pane.unwrap_or_default())];
        data.extend_from_slice(&row.to_le_bytes());
        data.extend_from_slice(&col.to_le_bytes());
        // Which area holds the cursor: the first one that does.
        let holding = selection
            .active_cell
            .and_then(|at| areas.iter().position(|r| r.contains(at)));
        data.extend_from_slice(
            &u16::try_from(holding.unwrap_or(0))
                .unwrap_or(0)
                .to_le_bytes(),
        );
        data.extend_from_slice(&u16::try_from(areas.len()).unwrap_or(0).to_le_bytes());
        for range in areas {
            data.extend_from_slice(&range.start.row.index_u16().to_le_bytes());
            data.extend_from_slice(&range.end.row.index_u16().to_le_bytes());
            data.push(u8::try_from(range.start.col.index_u16()).unwrap_or(u8::MAX));
            data.push(u8::try_from(range.end.col.index_u16()).unwrap_or(u8::MAX));
        }
        record(out, 0x001D, &data);
    }
}

/// The number BIFF gives a pane.
const fn pane_number(pane: PanePosition) -> u8 {
    match pane {
        PanePosition::BottomRight => 0,
        PanePosition::TopRight => 1,
        PanePosition::BottomLeft => 2,
        PanePosition::TopLeft => 3,
    }
}

/// Every cell of the sheet, in the order the records go out.
fn cells(out: &mut Vec<u8>, sheet: &Worksheet, index: usize, plan: &Plan) {
    for (at, cell) in sheet.iter() {
        // Every cell of an array holds a formula record pointing at the top
        // left of it; the expression itself is said once, in the `ARRAY`
        // record beside that first cell. A value record inside the area
        // instead - which is what this wrote at first - crashes Excel 2019.
        let area = sheet
            .array_formulas
            .iter()
            .find(|r| r.contains(at))
            .copied();
        cell_record(out, index, at, cell, plan, area);
    }
}

/// One cell, as whichever record carries its kind of value.
fn cell_record(
    out: &mut Vec<u8>,
    sheet: usize,
    at: CellRef,
    cell: &crate::model::Cell,
    plan: &Plan,
    array: Option<crate::coordinate::Range>,
) {
    let xf = cell_format(plan, cell.style);
    let head = |data: &mut Vec<u8>| {
        data.extend_from_slice(&at.row.index_u16().to_le_bytes());
        data.extend_from_slice(&at.col.index_u16().to_le_bytes());
        data.extend_from_slice(&xf.to_le_bytes());
    };

    let inside = array.filter(|area| area.start != at);
    if let Some(compiled) = plan.compiled.get(&(sheet, at)).filter(|_| inside.is_none()) {
        let result = plan.resolved.get(&(sheet, at)).unwrap_or(&CellValue::Empty);
        formula_record(out, at, xf, result, compiled, array);
        return;
    }
    if let Some(area) = inside {
        // Inside the area: the same pointer, no expression of its own.
        let result = plan
            .resolved
            .get(&(sheet, at))
            .cloned()
            .unwrap_or_else(|| cell.value.clone());
        formula_record(out, at, xf, &result, &Compiled::default(), Some(area));
        return;
    }

    // A formula that did not compile is written as what it worked out to. The
    // result was worked out while the string table was being planned.
    let value = match &cell.value {
        CellValue::Formula { .. } => plan
            .resolved
            .get(&(sheet, at))
            .cloned()
            .unwrap_or(CellValue::Empty),
        other => other.clone(),
    };

    let mut data = Vec::with_capacity(16);
    match &value {
        CellValue::Number(n) => {
            head(&mut data);
            data.extend_from_slice(&n.to_le_bytes());
            record(out, 0x0203, &data);
        }
        CellValue::Text(text) => {
            head(&mut data);
            let index = plan.string_index.get(text.as_ref()).copied().unwrap_or(0);
            data.extend_from_slice(&index.to_le_bytes());
            record(out, 0x00FD, &data);
        }
        CellValue::Bool(b) => {
            head(&mut data);
            data.push(u8::from(*b));
            data.push(0);
            record(out, 0x0205, &data);
        }
        CellValue::Error(e) => {
            head(&mut data);
            data.push(xls_formula::error_code(*e));
            data.push(1);
            record(out, 0x0205, &data);
        }
        // The runs live in the string table, not on the cell.
        CellValue::RichText(_) => {
            head(&mut data);
            let index = plan.rich_of.get(&(sheet, at)).copied().unwrap_or(0);
            data.extend_from_slice(&index.to_le_bytes());
            record(out, 0x00FD, &data);
        }
        CellValue::Empty | CellValue::Formula { .. } => {
            head(&mut data);
            record(out, 0x0201, &data);
        }
    }
}

/// A `FORMULA` record, and the `STRING` record after it when the result is
/// text.
fn formula_record(
    out: &mut Vec<u8>,
    at: CellRef,
    xf: u16,
    result: &CellValue,
    compiled: &Compiled,
    array: Option<crate::coordinate::Range>,
) {
    let mut data = Vec::with_capacity(22 + compiled.tokens.len() + compiled.extra.len());
    data.extend_from_slice(&at.row.index_u16().to_le_bytes());
    data.extend_from_slice(&at.col.index_u16().to_le_bytes());
    data.extend_from_slice(&xf.to_le_bytes());
    // A result that is not a number says what it is in its first byte and
    // marks itself with 0xFFFF in its last two.
    let special = |kind: u8, value: u8| [kind, 0, value, 0, 0, 0, 0xFF, 0xFF];
    let text = match result {
        CellValue::Number(n) => {
            data.extend_from_slice(&n.to_le_bytes());
            None
        }
        CellValue::Text(_) | CellValue::RichText(_) => {
            data.extend_from_slice(&special(0, 0));
            string_of(result)
        }
        CellValue::Bool(b) => {
            data.extend_from_slice(&special(1, u8::from(*b)));
            None
        }
        CellValue::Error(e) => {
            data.extend_from_slice(&special(2, xls_formula::error_code(*e)));
            None
        }
        CellValue::Empty | CellValue::Formula { .. } => {
            data.extend_from_slice(&special(3, 0));
            None
        }
    };
    // Options, then the chain cookie Excel fills in itself.
    data.extend_from_slice(&[0, 0, 0, 0, 0, 0]);
    // An array formula does not hold its own expression: the cell points at
    // the top left of the array, and the expression follows in an `ARRAY`
    // record, which is how BIFF says what xlsx says with `<f t="array" ref>`.
    let pointer = array.map(|area| {
        let mut tokens = vec![0x01];
        tokens.extend_from_slice(&area.start.row.index_u16().to_le_bytes());
        tokens.extend_from_slice(&area.start.col.index_u16().to_le_bytes());
        tokens
    });
    let tokens = pointer.as_ref().unwrap_or(&compiled.tokens);
    let length = u16::try_from(tokens.len()).unwrap_or(0);
    data.extend_from_slice(&length.to_le_bytes());
    data.extend_from_slice(tokens);
    if pointer.is_none() {
        data.extend_from_slice(&compiled.extra);
    }
    record(out, 0x0006, &data);
    // The expression is said once, beside the cell the array starts in.
    if let Some(area) = array.filter(|area| area.start == at) {
        record(out, 0x0221, &array_record(area, compiled));
    }
    if let Some(text) = text {
        record(out, 0x0207, &unicode_string(&text));
    }
}

/// An `ARRAY` record: the area the formula fills, and the expression itself.
fn array_record(area: crate::coordinate::Range, compiled: &Compiled) -> Vec<u8> {
    let mut data = Vec::with_capacity(14 + compiled.tokens.len() + compiled.extra.len());
    data.extend_from_slice(&area.start.row.index_u16().to_le_bytes());
    data.extend_from_slice(&area.end.row.index_u16().to_le_bytes());
    data.push(u8::try_from(area.start.col.index()).unwrap_or(u8::MAX));
    data.push(u8::try_from(area.end.col.index()).unwrap_or(u8::MAX));
    // Flags and the chain cookie Excel fills in itself.
    data.extend_from_slice(&[0, 0, 0, 0, 0, 0]);
    let length = u16::try_from(compiled.tokens.len()).unwrap_or(0);
    data.extend_from_slice(&length.to_le_bytes());
    data.extend_from_slice(&compiled.tokens);
    data.extend_from_slice(&compiled.extra);
    data
}

/// A `NAME` record. A built-in name (`_xlnm.Print_Area`) is stored as a
/// single character code rather than spelled out.
fn name_record(name: &crate::model::DefinedName, compiled: Option<&Compiled>) -> Vec<u8> {
    const BUILTIN: [&str; 14] = [
        "Consolidate_Area",
        "Auto_Open",
        "Auto_Close",
        "Extract",
        "Database",
        "Criteria",
        "Print_Area",
        "Print_Titles",
        "Recorder",
        "Data_Form",
        "Auto_Activate",
        "Auto_Deactivate",
        "Sheet_Title",
        "_FilterDatabase",
    ];
    let builtin = name
        .name
        .strip_prefix("_xlnm.")
        .and_then(|rest| BUILTIN.iter().position(|b| b.eq_ignore_ascii_case(rest)));
    let mut flags = u16::from(name.hidden);
    let units: Vec<u16> = match builtin {
        Some(code) => {
            flags |= 0x20;
            vec![u16::try_from(code).unwrap_or(0)]
        }
        None => name.name.encode_utf16().take(255).collect(),
    };
    let wide = units.iter().any(|&u| u > 0xFF);
    let (tokens, extra): (&[u8], &[u8]) = compiled.map_or((&[], &[]), |c| (&c.tokens, &c.extra));
    let mut data = flags.to_le_bytes().to_vec();
    data.push(0);
    data.push(u8::try_from(units.len()).unwrap_or(0));
    data.extend_from_slice(&u16::try_from(tokens.len()).unwrap_or(0).to_le_bytes());
    data.extend_from_slice(&[0, 0]);
    let sheet = name.sheet.map_or(0, |s| s + 1);
    data.extend_from_slice(&u16::try_from(sheet).unwrap_or(0).to_le_bytes());
    data.extend_from_slice(&[0, 0, 0, 0]);
    data.push(u8::from(wide));
    push_units(&mut data, &units, wide);
    data.extend_from_slice(tokens);
    data.extend_from_slice(extra);
    data
}

/// The `XF` index of a style: the fifteen style formats come first.
fn cell_format(plan: &Plan, style: crate::style::StyleId) -> u16 {
    let index = u16::try_from(style.index()).unwrap_or(0);
    if usize::from(index) < plan.format_of.len() {
        15 + index
    } else {
        15
    }
}

/// A `FONT` record.
fn font_record(font: &crate::style::Font, palette: &Colors) -> Vec<u8> {
    let mut data = Vec::with_capacity(24);
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "a font size in twips is a small positive number"
    )]
    let height = (font.size_points() * 20.0).round().max(0.0) as u32;
    data.extend_from_slice(&u16::try_from(height).unwrap_or(220).to_le_bytes());
    // Bit 0 says bold beside the weight; older readers look only at it.
    let mut flags = u16::from(font.bold);
    if font.italic {
        flags |= 0x0002;
    }
    if font.strike {
        flags |= 0x0008;
    }
    data.extend_from_slice(&flags.to_le_bytes());
    data.extend_from_slice(&palette.index(&font.color, 0x7FFF).to_le_bytes());
    data.extend_from_slice(&if font.bold { 700u16 } else { 400u16 }.to_le_bytes());
    let escapement: u16 = match font.script {
        Script::Baseline => 0,
        Script::Superscript => 1,
        Script::Subscript => 2,
    };
    data.extend_from_slice(&escapement.to_le_bytes());
    data.push(match font.underline {
        crate::style::Underline::None => 0x00,
        crate::style::Underline::Double => 0x02,
        crate::style::Underline::SingleAccounting => 0x21,
        crate::style::Underline::DoubleAccounting => 0x22,
        crate::style::Underline::Single => 0x01,
    });
    let small = |value: Option<u32>| value.and_then(|v| u8::try_from(v).ok()).unwrap_or(0);
    data.extend_from_slice(&[small(font.family), small(font.charset), 0]);
    // The one string of the format that may not be stored a byte a character
    // (MS-XLS 2.4.122).
    let units: Vec<u16> = font.name.encode_utf16().take(31).collect();
    data.extend_from_slice(&[u8::try_from(units.len()).unwrap_or(0), 1]);
    push_units(&mut data, &units, true);
    data
}

/// An `XF` record: which font, which format, how the text sits, and the
/// borders, fill and protection.
fn xf_record(style: &Style, font: u16, format: u16, is_style: bool, palette: &Colors) -> Vec<u8> {
    let mut data = Vec::with_capacity(20);
    data.extend_from_slice(&font.to_le_bytes());
    data.extend_from_slice(&format.to_le_bytes());
    // Bit 0 locks the cell, bit 1 hides its formula, bit 2 marks a style
    // format; a style format has no parent and says so with 0xFFF, a cell
    // format points at the first style format.
    let mut protection: u16 = if is_style { 0xFFF4 } else { 0x0000 };
    if style.protection.locked != ProtectionState::Off {
        protection |= 0x01;
    }
    if style.protection.hidden == ProtectionState::On {
        protection |= 0x02;
    }
    data.extend_from_slice(&protection.to_le_bytes());

    let mut align = match style.alignment.horizontal {
        HorizontalAlign::General => 0u8,
        HorizontalAlign::Left => 1,
        HorizontalAlign::Center => 2,
        HorizontalAlign::Right => 3,
        HorizontalAlign::Fill => 4,
        HorizontalAlign::Justify => 5,
        HorizontalAlign::CenterContinuous => 6,
        HorizontalAlign::Distributed => 7,
    };
    if style.alignment.wrap_text {
        align |= 0x08;
    }
    align |= match style.alignment.vertical {
        VerticalAlign::Top => 0u8,
        VerticalAlign::Center => 1,
        VerticalAlign::Bottom => 2,
        VerticalAlign::Justify => 3,
        VerticalAlign::Distributed => 4,
    } << 4;
    data.push(align);
    // The rotation byte counts the way the model does: 0 to 180, 255 stacked.
    data.push(u8::try_from(style.alignment.text_rotation).unwrap_or(0));
    let mut options = u8::try_from(style.alignment.indent & 0x0F).unwrap_or(0);
    if style.alignment.shrink_to_fit {
        options |= 0x10;
    }
    options |= u8::try_from(style.alignment.reading_order & 0x03).unwrap_or(0) << 6;
    data.push(options);

    let borders = &style.borders;
    let fill = &style.fill;
    let has_borders = [&borders.left, &borders.right, &borders.top, &borders.bottom]
        .iter()
        .any(|side| side.style != BorderStyle::None)
        || borders.diagonal_direction != DiagonalDirection::None;
    let has_alignment = style.alignment != crate::style::Alignment::default();
    // Which groups of attributes this format sets, rather than inheriting.
    let mut used = 0u8;
    if format != 0 {
        used |= 0x04;
    }
    if font != 0 {
        used |= 0x08;
    }
    if has_alignment {
        used |= 0x10;
    }
    if has_borders {
        used |= 0x20;
    }
    if fill.pattern != Pattern::None {
        used |= 0x40;
    }
    if style.protection != crate::style::Protection::default() {
        used |= 0x80;
    }
    data.push(used);

    data.extend_from_slice(&borders_and_fill(style, palette));
    data
}

/// The last ten bytes of an `XF` record: line styles and colours of the four
/// sides and the diagonal, then the fill pattern and its two colours.
fn borders_and_fill(style: &Style, palette: &Colors) -> Vec<u8> {
    let borders = &style.borders;
    let fill = &style.fill;
    let mut data = Vec::with_capacity(10);
    // A side with no line keeps colour 0, which is what Excel writes.
    let side = |border: &crate::style::Border| {
        let line = border_code(border.style);
        let color = if line == 0 {
            0
        } else {
            palette.index(&border.color, 0x40)
        };
        (u32::from(line), u32::from(color))
    };
    let (left, left_color) = side(&borders.left);
    let (right, right_color) = side(&borders.right);
    let (top, top_color) = side(&borders.top);
    let (bottom, bottom_color) = side(&borders.bottom);
    let (diagonal, diagonal_color) = if borders.diagonal_direction == DiagonalDirection::None {
        (0, 0)
    } else {
        side(&borders.diagonal)
    };
    let mut sides = left | (right << 4) | (top << 8) | (bottom << 12);
    sides |= (left_color << 16) | (right_color << 23);
    if matches!(
        borders.diagonal_direction,
        DiagonalDirection::Down | DiagonalDirection::Both
    ) {
        sides |= 1 << 30;
    }
    if matches!(
        borders.diagonal_direction,
        DiagonalDirection::Up | DiagonalDirection::Both
    ) {
        sides |= 1 << 31;
    }
    data.extend_from_slice(&sides.to_le_bytes());

    let pattern = pattern_code(fill.pattern);
    let more = top_color
        | (bottom_color << 7)
        | (diagonal_color << 14)
        | (diagonal << 21)
        | (u32::from(pattern) << 26);
    data.extend_from_slice(&more.to_le_bytes());
    // An unfilled cell keeps the system foreground and background.
    let (foreground, background) = if pattern == 0 {
        (0x40, 0x41)
    } else {
        (
            palette.index(&fill.foreground, 0x40),
            palette.index(&fill.background, 0x41),
        )
    };
    data.extend_from_slice(&((foreground & 0x7F) | ((background & 0x7F) << 7)).to_le_bytes());
    data
}

/// A line style as BIFF numbers it.
fn border_code(style: BorderStyle) -> u8 {
    match style.as_str() {
        "thin" => 1,
        "medium" => 2,
        "dashed" => 3,
        "dotted" => 4,
        "thick" => 5,
        "double" => 6,
        "hair" => 7,
        "mediumDashed" => 8,
        "dashDot" => 9,
        "mediumDashDot" => 10,
        "dashDotDot" => 11,
        "mediumDashDotDot" => 12,
        _ => 0,
    }
}

/// A fill pattern as BIFF numbers it.
fn pattern_code(pattern: Pattern) -> u8 {
    match pattern.as_str() {
        "solid" => 1,
        "mediumGray" => 2,
        "darkGray" => 3,
        "lightGray" => 4,
        "darkHorizontal" => 5,
        "darkVertical" => 6,
        "darkDown" => 7,
        "darkUp" => 8,
        "darkGrid" => 9,
        "darkTrellis" => 10,
        "lightHorizontal" => 11,
        "lightVertical" => 12,
        "lightDown" => 13,
        "lightUp" => 14,
        "lightGrid" => 15,
        "lightTrellis" => 16,
        "gray125" => 17,
        "gray0625" => 18,
        _ => 0,
    }
}

/// The workbook's colours laid out in a palette, with the theme that resolves
/// its theme colours, read once: every colour of every style asks it.
struct Colors {
    builder: palette::Builder,
    theme: Vec<u32>,
}

impl Colors {
    /// Collects every colour the style table uses, in style order, then the
    /// colours of rich text runs.
    fn plan(book: &Spreadsheet) -> Self {
        let theme = book
            .theme
            .as_deref()
            .map(palette::theme_colors)
            .unwrap_or_default();
        let mut used = Vec::new();
        for style in book.styles.all() {
            let borders = &style.borders;
            let mut colors = vec![&style.font.color];
            if style.fill.pattern != Pattern::None {
                colors.extend([&style.fill.foreground, &style.fill.background]);
            }
            for side in [
                &borders.left,
                &borders.right,
                &borders.top,
                &borders.bottom,
                &borders.diagonal,
            ] {
                if side.style != BorderStyle::None {
                    colors.push(&side.color);
                }
            }
            used.extend(
                colors
                    .into_iter()
                    .filter_map(|c| palette::rgb_in(c, &theme)),
            );
        }
        // The runs of rich text draw in colours of their own.
        for sheet in book.sheets() {
            for (_, cell) in sheet.iter() {
                if let CellValue::RichText(runs) = &cell.value {
                    let colors = runs.iter().filter_map(|r| r.font.as_ref()?.color.as_ref());
                    used.extend(colors.filter_map(|c| palette::rgb_in(c, &theme)));
                }
            }
        }
        Self {
            builder: palette::Builder::plan(&used),
            theme,
        }
    }

    /// The palette index for a colour, or `automatic` for one with no value.
    fn index(&self, color: &Color, automatic: u16) -> u16 {
        palette::rgb_in(color, &self.theme).map_or(automatic, |rgb| self.builder.index_of(rgb))
    }
}

/// A string with a one-byte character count, as `BOUNDSHEET` writes it.
fn short_string(text: &str) -> Vec<u8> {
    let units: Vec<u16> = text.encode_utf16().take(255).collect();
    let wide = units.iter().any(|&u| u > 0xFF);
    let mut out = Vec::with_capacity(units.len() * 2 + 2);
    out.push(u8::try_from(units.len()).unwrap_or(0));
    out.push(u8::from(wide));
    push_units(&mut out, &units, wide);
    out
}

/// A string with a two-byte character count, as `FORMAT` writes it.
fn unicode_string(text: &str) -> Vec<u8> {
    let units: Vec<u16> = text.encode_utf16().take(0xFFFF).collect();
    let wide = units.iter().any(|&u| u > 0xFF);
    let mut out = Vec::with_capacity(units.len() * 2 + 3);
    out.extend_from_slice(&u16::try_from(units.len()).unwrap_or(0).to_le_bytes());
    out.push(u8::from(wide));
    push_units(&mut out, &units, wide);
    out
}

/// The characters themselves, one byte each or two.
fn push_units(out: &mut Vec<u8>, units: &[u16], wide: bool) {
    for &unit in units {
        if wide {
            out.extend_from_slice(&unit.to_le_bytes());
        } else {
            out.push(u8::try_from(unit).unwrap_or(b'?'));
        }
    }
}

/// One string of the shared table, continuing into another record when the
/// current one is full.
///
/// A record that runs out mid-string is continued by a `CONTINUE` whose first
/// byte says the width of what follows - the same rule the reader takes apart.
///
/// Returns where the string starts: which chunk, and how far into it.
fn write_sst_string(chunks: &mut Vec<Vec<u8>>, text: &str, runs: &[(u16, u16)]) -> (usize, usize) {
    let units: Vec<u16> = text.encode_utf16().take(0xFFFF).collect();
    let wide = units.iter().any(|&u| u > 0xFF);
    let size = if wide { 2 } else { 1 };
    let runs = &runs[..runs.len().min(0xFFFF)];
    let header = if runs.is_empty() { 3 } else { 5 };

    // The header is never split: a chunk with no room for it starts a new one.
    if chunks
        .last()
        .is_none_or(|chunk| chunk.len() + header + size > MAX_PAYLOAD)
    {
        chunks.push(Vec::new());
    }
    let place = (chunks.len() - 1, chunks.last().map_or(0, Vec::len));
    if let Some(chunk) = chunks.last_mut() {
        chunk.extend_from_slice(&u16::try_from(units.len()).unwrap_or(0).to_le_bytes());
        chunk.push(u8::from(wide) | if runs.is_empty() { 0 } else { 0x08 });
        if !runs.is_empty() {
            chunk.extend_from_slice(&u16::try_from(runs.len()).unwrap_or(0).to_le_bytes());
        }
    }

    let mut written = 0;
    while written < units.len() {
        let room = match chunks.last() {
            Some(chunk) => MAX_PAYLOAD.saturating_sub(chunk.len()) / size,
            None => 0,
        };
        if room == 0 {
            chunks.push(vec![u8::from(wide)]);
            continue;
        }
        let take = room.min(units.len() - written);
        if let Some(chunk) = chunks.last_mut() {
            push_units(chunk, &units[written..written + take], wide);
        }
        written += take;
    }
    // The runs follow the characters. A `CONTINUE` inside them opens with no
    // flag byte, and one run is never cut.
    for &(first, font) in runs {
        if chunks
            .last()
            .is_none_or(|chunk| chunk.len() + 4 > MAX_PAYLOAD)
        {
            chunks.push(Vec::new());
        }
        if let Some(chunk) = chunks.last_mut() {
            chunk.extend_from_slice(&first.to_le_bytes());
            chunk.extend_from_slice(&font.to_le_bytes());
        }
    }
    place
}

/// Appends one record: its number, its length, and its payload.
pub(super) fn record(out: &mut Vec<u8>, id: u16, data: &[u8]) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&u16::try_from(data.len()).unwrap_or(0).to_le_bytes());
    out.extend_from_slice(data);
}

/// The zero-based index a record writes, as two bytes.
trait IndexU16 {
    fn index_u16(self) -> u16;
}

impl IndexU16 for Row {
    fn index_u16(self) -> u16 {
        u16::try_from(self.index()).unwrap_or(u16::MAX)
    }
}

impl IndexU16 for Col {
    fn index_u16(self) -> u16 {
        u16::try_from(self.index()).unwrap_or(u16::MAX)
    }
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

    use super::*;

    /// Every record of a stream: its place, id and data.
    fn records(stream: &[u8]) -> Vec<(usize, u16, &[u8])> {
        let word = |at: usize| u16::from_le_bytes([stream[at], stream[at + 1]]);
        let mut out = Vec::new();
        let mut at = 0;
        while at + 4 <= stream.len() {
            let end = at + 4 + usize::from(word(at + 2));
            out.push((at, word(at), &stream[at + 4..end]));
            at = end;
        }
        out
    }

    /// The records MS-XLS 2.1.7.20.3 and 2.1.7.20.5 make obligatory, in their
    /// order: Excel offers to repair a file that leaves them out.
    #[test]
    fn every_obligatory_record_is_there_and_in_its_place() {
        const GLOBALS: [u16; 32] = [
            0x0809, 0x00E1, 0x00C1, 0x00E2, 0x005C, 0x0042, 0x0161, 0x013D, 0x0019, 0x0012, 0x0013,
            0x01AF, 0x01BC, 0x003D, 0x0040, 0x008D, 0x0022, 0x000E, 0x01B7, 0x00DA, 0x0031, 0x041E,
            0x00E0, 0x0293, 0x0160, 0x0085, 0x0085, 0x008C, 0x00FC, 0x00FF, 0x000A, 0x0809,
        ];
        const SHEET: [u16; 30] = [
            0x0809, 0x000D, 0x000C, 0x000F, 0x0011, 0x0010, 0x005F, 0x002A, 0x002B, 0x0082, 0x0080,
            0x0225, 0x0081, 0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x00A1,
            0x0055, 0x007D, 0x0200, 0x0208, 0x00FD, 0x023E, 0x00E5, 0x000A,
        ];
        let mut book = Spreadsheet::new();
        book.add_sheet(Worksheet::new("Second").unwrap()).unwrap();
        let hidden = book.sheet_mut(1).unwrap();
        hidden.visibility = SheetVisibility::Hidden;
        let sheet = book.sheet_mut(0).unwrap();
        for i in 0..20u32 {
            let at = CellRef::new(
                crate::coordinate::Col::new(2).unwrap(),
                Row::new(i).unwrap(),
            );
            sheet.set(at, format!("text {i}"));
        }
        sheet.rows.entry(Row::new(3).unwrap()).or_default().hidden = true;
        sheet.columns.push(crate::model::ColumnRun {
            width: Some(12.0),
            ..crate::model::ColumnRun::new(
                crate::coordinate::Col::new(2).unwrap(),
                crate::coordinate::Col::new(2).unwrap(),
            )
        });
        sheet
            .merges
            .push(crate::coordinate::Range::parse("A5:B6").unwrap());

        let stream = workbook_stream(&book).unwrap();
        let records = records(&stream);
        let mut ids = records.iter().map(|r| r.1);
        for wanted in GLOBALS {
            assert!(ids.any(|id| id == wanted), "globals: {wanted:04X}");
        }
        let sheet = records.iter().skip(1).position(|r| r.1 == 0x0809).unwrap() + 1;
        let sheet = &records[sheet..];
        let mut ids = sheet.iter().map(|r| r.1);
        for wanted in SHEET {
            assert!(ids.any(|id| id == wanted), "sheet: {wanted:04X}");
        }

        let data = |id: u16| records.iter().filter(move |r| r.1 == id).map(|r| r.2);
        assert!(data(0x0031).all(|font| font[15] == 1), "wide font names");
        let states: Vec<u8> = data(0x0085).map(|sheet| sheet[4]).collect();
        assert_eq!(states, [0, 1]);
        let selected: Vec<bool> = data(0x023E).map(|w| w[1] & 6 != 0).collect();
        assert_eq!(selected, [true, false], "only the sheet on top");
        let row = data(0x0208).next().unwrap();
        assert_eq!(row[..8], [3, 0, 2, 0, 3, 0, 0x2C, 0x01]);
        let column = data(0x007D).next().unwrap();
        assert_eq!(column[6..8], [15, 0], "a cell format");

        // EXTSST: every eighth string, by its place in the stream.
        let table = records.iter().find(|r| r.1 == 0x00FC).unwrap().0;
        let index = data(0x00FF).next().unwrap();
        assert_eq!((index[0], index.len()), (8, 2 + 3 * 8));
        for (i, entry) in index[2..].chunks(8).enumerate() {
            let at = u32::from_le_bytes([entry[0], entry[1], entry[2], entry[3]]) as usize;
            let text = format!("text {}", i * 8);
            assert_eq!(usize::from(stream[at]), text.len());
            assert!(stream[at + 3..].starts_with(text.as_bytes()));
            assert_eq!(usize::from(entry[4]), at - table);
        }
    }
}
