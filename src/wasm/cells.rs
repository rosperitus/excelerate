//! Cells: values in and out, one at a time, a row at a time, or a rectangle
//! at a time.
//!
//! Every call that names a cell comes twice: by address (`get(0, "B4")`) and
//! by the 1-based numbers `ROW()` and `COLUMN()` return (`getAt(0, 4, 2)`),
//! which saves formatting an address only to parse it again. Both go through
//! one private body.

use super::convert::{
    area_at, array, at_index, cell_to_js, js_to_cell, object, offset, row_at, rows_of,
};
use super::{Book, js};
use crate::coordinate::{CellRef, Col, Range};
use crate::model::CellValue;
use crate::style::Style;
use wasm_bindgen::prelude::*;

#[wasm_bindgen]
impl Book {
    /// The value at `address` on sheet `sheet`, as a JS number, string, boolean
    /// or `null`. A formula cell gives its cached result, not its text.
    #[wasm_bindgen(unchecked_return_type = "CellValue")]
    pub fn get(&self, sheet: usize, address: &str) -> Result<JsValue, JsError> {
        self.value_at(sheet, CellRef::parse(address).map_err(js)?)
    }

    /// The same by 1-based row and column.
    #[wasm_bindgen(js_name = getAt, unchecked_return_type = "CellValue")]
    pub fn get_at(&self, sheet: usize, row: u32, column: u32) -> Result<JsValue, JsError> {
        self.value_at(sheet, at_index(row, column)?)
    }

    /// Writes a value: a number, boolean, or string. A string starting with `=`
    /// becomes a formula.
    pub fn set(
        &mut self,
        sheet: usize,
        address: &str,
        #[wasm_bindgen(unchecked_param_type = "CellValue")] value: &JsValue,
    ) -> Result<(), JsError> {
        let at = CellRef::parse(address).map_err(js)?;
        self.store(sheet, vec![(at, js_to_cell(value)?)])
    }

    /// The same by 1-based row and column.
    #[wasm_bindgen(js_name = setAt)]
    pub fn set_at(
        &mut self,
        sheet: usize,
        row: u32,
        column: u32,
        #[wasm_bindgen(unchecked_param_type = "CellValue")] value: &JsValue,
    ) -> Result<(), JsError> {
        let at = at_index(row, column)?;
        self.store(sheet, vec![(at, js_to_cell(value)?)])
    }

    /// Empties a cell, style and all.
    pub fn clear(&mut self, sheet: usize, address: &str) -> Result<(), JsError> {
        self.erase(sheet, CellRef::parse(address).map_err(js)?)
    }

    /// The same by 1-based row and column.
    #[wasm_bindgen(js_name = clearAt)]
    pub fn clear_at(&mut self, sheet: usize, row: u32, column: u32) -> Result<(), JsError> {
        self.erase(sheet, at_index(row, column)?)
    }

    /// The formula text of a cell without its leading `=`, or `undefined` when
    /// the cell holds a plain value.
    #[wasm_bindgen(js_name = getFormula)]
    #[must_use]
    pub fn get_formula(&self, sheet: usize, address: &str) -> Option<String> {
        self.formula_of(sheet, CellRef::parse(address).ok()?)
    }

    /// The same by 1-based row and column.
    #[wasm_bindgen(js_name = getFormulaAt)]
    #[must_use]
    pub fn get_formula_at(&self, sheet: usize, row: u32, column: u32) -> Option<String> {
        self.formula_of(sheet, at_index(row, column).ok()?)
    }

    /// The cell as a spreadsheet would display it: the value run through its
    /// number format, so `0.256` under `0.0%` reads `25.6%`.
    #[wasm_bindgen(js_name = getFormatted)]
    pub fn get_formatted(&self, sheet: usize, address: &str) -> Result<String, JsError> {
        self.formatted(sheet, CellRef::parse(address).map_err(js)?)
    }

    /// The same by 1-based row and column.
    #[wasm_bindgen(js_name = getFormattedAt)]
    pub fn get_formatted_at(&self, sheet: usize, row: u32, column: u32) -> Result<String, JsError> {
        self.formatted(sheet, at_index(row, column)?)
    }

    /// Whether a cell is bold.
    ///
    /// The one flag, without building the rest of the style: a parser that
    /// looks for a header row asks this of every cell, and `cellStyle` would
    /// make it pay for the font, fill and four borders it never reads.
    #[wasm_bindgen(js_name = cellBold)]
    pub fn cell_bold(&self, sheet: usize, address: &str) -> Result<bool, JsError> {
        let at = CellRef::parse(address).map_err(js)?;
        Ok(self.style_at(sheet, at)?.is_some_and(|s| s.font.bold))
    }

    /// The same by 1-based row and column.
    #[wasm_bindgen(js_name = cellBoldAt)]
    pub fn cell_bold_at(&self, sheet: usize, row: u32, column: u32) -> Result<bool, JsError> {
        let at = at_index(row, column)?;
        Ok(self.style_at(sheet, at)?.is_some_and(|s| s.font.bold))
    }

    /// The indent of a cell, in Excel's indent steps (0 when it has none).
    ///
    /// Indent lives on the cell's style, and a spreadsheet only honours it for
    /// left, right and distributed alignment - but the number is returned as
    /// the file states it, whatever the alignment.
    #[wasm_bindgen(js_name = cellIndent)]
    pub fn cell_indent(&self, sheet: usize, address: &str) -> Result<u32, JsError> {
        let at = CellRef::parse(address).map_err(js)?;
        Ok(self.style_at(sheet, at)?.map_or(0, |s| s.alignment.indent))
    }

    /// The same by 1-based row and column.
    #[wasm_bindgen(js_name = cellIndentAt)]
    pub fn cell_indent_at(&self, sheet: usize, row: u32, column: u32) -> Result<u32, JsError> {
        let at = at_index(row, column)?;
        Ok(self.style_at(sheet, at)?.map_or(0, |s| s.alignment.indent))
    }

    /// A whole row in one crossing of the boundary: values, displayed text,
    /// bold and indent, plus whether the row is hidden.
    ///
    /// The arrays run from column 1 to the last column this row has a cell in,
    /// so a row of ten cells costs one call rather than forty.
    ///
    /// `formatted` is what the number format makes of each value, and building
    /// it allocates a string per cell - which a caller reading values does not
    /// want to pay half a sheet over. Pass `false` and the field comes back
    /// `null`; `getFormattedAt` still answers for the cells that need it.
    /// Pass `"numbers"` and only number cells, dates among them, are shown;
    /// every other cell reads `""`, so a text format such as `"No. "@` is not
    /// applied to text.
    #[wasm_bindgen(js_name = getRowAt, unchecked_return_type = "SheetRow")]
    pub fn get_row_at(
        &self,
        sheet: usize,
        row: u32,
        #[wasm_bindgen(unchecked_optional_param_type = "Formatted")] formatted: &JsValue,
    ) -> Result<JsValue, JsError> {
        Ok(row_object(
            self.sheet_of(sheet)?,
            &self.workbook.styles,
            self.workbook.epoch,
            row_at(row)?,
            Shown::from_js(formatted)?,
        ))
    }

    /// Rows `first` to `first + count - 1` of a sheet as one `RowBlock`:
    /// what `getRowAt` answers for each, packed into a few typed arrays and
    /// two strings instead of a JS array per row. Every row of the span is
    /// in the block, empty ones included.
    #[wasm_bindgen(js_name = getRowsAt, unchecked_return_type = "RowBlock")]
    pub fn get_rows_at(
        &self,
        sheet: usize,
        first: u32,
        count: u32,
        #[wasm_bindgen(unchecked_optional_param_type = "Formatted")] formatted: &JsValue,
    ) -> Result<JsValue, JsError> {
        let ws = self.sheet_of(sheet)?;
        let shown = Shown::from_js(formatted)?;
        let mut block = RowBlock::default();
        for row in first..first.saturating_add(count) {
            block.push(
                ws,
                &self.workbook.styles,
                self.workbook.epoch,
                row_at(row)?,
                shown,
            );
        }
        Ok(block.take(sheet, shown))
    }

    /// Reads a workbook and hands sheet `sheet` over row by row, without
    /// building its grid: `callback(row, data)` gets the 1-based row number
    /// and what `getRowAt` would answer for it, and the row is dropped once
    /// the callback returns.
    ///
    /// The workbook comes back whole but for that sheet's cells. Only xlsx
    /// streams; any other format is read whole and then handed over the same
    /// way, so the callback sees the same rows but nothing is saved.
    /// A callback that throws is not called again, and what it threw comes
    /// out of `forEachRow` once the read is over. `maxExpanded` and
    /// `codepage` are what `Book.read` takes under those names.
    ///
    /// With `sheet` left `null`, every sheet goes to the callback one after
    /// another, `callback(row, data, sheet)`, and no grid is kept at all: the
    /// read for a workbook whose sheets together do not fit in memory.
    #[wasm_bindgen(js_name = forEachRow)]
    #[expect(
        clippy::needless_pass_by_value,
        reason = "an optional string crosses the wasm boundary owned"
    )]
    pub fn for_each_row(
        bytes: &[u8],
        name: Option<String>,
        sheet: Option<usize>,
        callback: &js_sys::Function,
        #[wasm_bindgen(unchecked_optional_param_type = "Formatted | null")] formatted: Option<
            JsValue,
        >,
        #[wasm_bindgen(unchecked_optional_param_type = "number | null")] max_expanded: Option<f64>,
        #[wasm_bindgen(unchecked_optional_param_type = "number | null")] codepage: Option<u16>,
    ) -> Result<Self, JsError> {
        let wanted = Shown::from_js(&formatted.unwrap_or(JsValue::UNDEFINED))?;
        let failed: std::cell::RefCell<Option<JsValue>> = std::cell::RefCell::new(None);
        let sink = |batch: &crate::progress::RowBatch<'_>| {
            if failed.borrow().is_some() {
                return;
            }
            let data = row_object(batch.sheet, batch.styles, batch.epoch, batch.row, wanted);
            let row = JsValue::from(batch.row.index() + 1);
            let index = JsValue::from(batch.index);
            if let Err(e) = callback.call3(&JsValue::NULL, &row, &data, &index) {
                *failed.borrow_mut() = Some(e);
            }
        };
        let mut options = match sheet {
            Some(sheet) => crate::progress::Options::new().streaming(sheet, &sink),
            None => crate::progress::Options::new().streaming_every_sheet(&sink),
        };
        if let Some(page) = codepage {
            options = options.codepage(page);
        }
        super::reserve(bytes.len());
        let book = crate::reader::read_bytes_limited_with(
            bytes,
            name.as_deref(),
            super::expansion_limit(max_expanded),
            &options,
        )
        .map_err(js)?;
        callback_failed(failed.into_inner())?;
        Ok(Self::wrap(book))
    }

    /// `forEachRow` with the rows handed over in blocks: `callback(block)`
    /// gets a `RowBlock` of many rows at a time, all from one sheet, which
    /// saves building a JS array per row and calling across the boundary per
    /// row. `options` takes `name`, `sheet` (left out, every sheet),
    /// `formatted`, `maxExpanded` and `codepage`, meaning what they mean to
    /// `forEachRow`.
    #[wasm_bindgen(js_name = readRows)]
    #[expect(
        clippy::needless_pass_by_value,
        reason = "callbacks borrow the block while it fills"
    )]
    pub fn read_rows(
        bytes: &[u8],
        #[wasm_bindgen(unchecked_param_type = "ReadRowsOptions")] options: &JsValue,
        #[wasm_bindgen(unchecked_param_type = "(block: RowBlock) => void")]
        callback: js_sys::Function,
    ) -> Result<Self, JsError> {
        use super::convert::field;
        let name = field(options, "name").and_then(|v| v.as_string());
        let sheet = field(options, "sheet").and_then(|v| v.as_f64());
        let shown = Shown::from_js(&field(options, "formatted").unwrap_or(JsValue::UNDEFINED))?;
        let max_expanded = field(options, "maxExpanded").and_then(|v| v.as_f64());
        #[expect(
            clippy::cast_possible_truncation,
            clippy::cast_sign_loss,
            reason = "a code page"
        )]
        let codepage = field(options, "codepage")
            .and_then(|v| v.as_f64())
            .map(|v| v as u16);

        let block = std::cell::RefCell::new((RowBlock::default(), 0usize));
        let failed: std::cell::RefCell<Option<JsValue>> = std::cell::RefCell::new(None);
        let flush = |block: &mut RowBlock, sheet: usize| {
            if block.rows.is_empty() || failed.borrow().is_some() {
                block.clear();
                return;
            }
            if let Err(e) = callback.call1(&JsValue::NULL, &block.take(sheet, shown)) {
                *failed.borrow_mut() = Some(e);
            }
        };
        let sink = |batch: &crate::progress::RowBatch<'_>| {
            let (block, sheet) = &mut *block.borrow_mut();
            if *sheet != batch.index || block.full() {
                flush(block, *sheet);
                *sheet = batch.index;
            }
            if failed.borrow().is_none() {
                block.push(batch.sheet, batch.styles, batch.epoch, batch.row, shown);
            }
        };
        #[expect(
            clippy::cast_possible_truncation,
            clippy::cast_sign_loss,
            reason = "a sheet index"
        )]
        let mut read = match sheet {
            Some(sheet) => crate::progress::Options::new().streaming(sheet as usize, &sink),
            None => crate::progress::Options::new().streaming_every_sheet(&sink),
        };
        if let Some(page) = codepage {
            read = read.codepage(page);
        }
        super::reserve(bytes.len());
        let book = crate::reader::read_bytes_limited_with(
            bytes,
            name.as_deref(),
            super::expansion_limit(max_expanded),
            &read,
        )
        .map_err(js)?;
        let (mut last, sheet) = block.into_inner();
        flush(&mut last, sheet);
        callback_failed(failed.into_inner())?;
        Ok(Self::wrap(book))
    }

    /// A rectangle of cells, row by row. One call across the boundary instead
    /// of one per cell, which is what makes reading a sheet worth doing.
    #[wasm_bindgen(js_name = getRange, unchecked_return_type = "CellGrid")]
    pub fn get_range(&self, sheet: usize, range: &str) -> Result<JsValue, JsError> {
        self.grid(sheet, Range::parse(range).map_err(js)?)
    }

    /// The same by numbers: the top-left cell, then how many rows and columns
    /// to take. `getRangeAt(0, 1, 1, 3, 2)` is `A1:B3`.
    #[wasm_bindgen(js_name = getRangeAt, unchecked_return_type = "CellGrid")]
    pub fn get_range_at(
        &self,
        sheet: usize,
        row: u32,
        column: u32,
        rows: u32,
        columns: u32,
    ) -> Result<JsValue, JsError> {
        self.grid(sheet, area_at(row, column, rows, columns)?)
    }

    /// Writes a rectangle of values with `at` as its top-left corner. Rows may
    /// differ in length; a `null` leaves its cell empty.
    #[wasm_bindgen(js_name = setRange)]
    pub fn set_range(
        &mut self,
        sheet: usize,
        at: &str,
        #[wasm_bindgen(unchecked_param_type = "CellGrid")] values: &JsValue,
    ) -> Result<(), JsError> {
        self.write_grid(sheet, CellRef::parse(at).map_err(js)?, values)
    }

    /// The same with the corner given as 1-based row and column.
    #[wasm_bindgen(js_name = setRangeAt)]
    pub fn set_range_at(
        &mut self,
        sheet: usize,
        row: u32,
        column: u32,
        #[wasm_bindgen(unchecked_param_type = "CellGrid")] values: &JsValue,
    ) -> Result<(), JsError> {
        self.write_grid(sheet, at_index(row, column)?, values)
    }
}

impl Book {
    fn value_at(&self, sheet: usize, at: CellRef) -> Result<JsValue, JsError> {
        Ok(self
            .sheet_of(sheet)?
            .get(at)
            .map_or(JsValue::NULL, |cell| cell_to_js(&cell.value)))
    }

    fn formula_of(&self, sheet: usize, at: CellRef) -> Option<String> {
        match &self.workbook.sheet(sheet)?.get(at)?.value {
            CellValue::Formula { formula, .. } => Some(formula.clone()),
            _ => None,
        }
    }

    fn formatted(&self, sheet: usize, at: CellRef) -> Result<String, JsError> {
        self.sheet_of(sheet)?;
        Ok(self.workbook.formatted(sheet, at))
    }

    /// The style a cell carries, or `None` for a cell the file says nothing
    /// about.
    pub(super) fn style_at(&self, sheet: usize, at: CellRef) -> Result<Option<&Style>, JsError> {
        Ok(self
            .sheet_of(sheet)?
            .get(at)
            .and_then(|cell| self.workbook.styles.get(cell.style)))
    }

    fn grid(&self, sheet: usize, area: Range) -> Result<JsValue, JsError> {
        let ws = self.sheet_of(sheet)?;
        let rows = js_sys::Array::new();
        for line in rows_of(area) {
            let cells: js_sys::Array = line
                .map(|at| {
                    ws.get(at)
                        .map_or(JsValue::NULL, |cell| cell_to_js(&cell.value))
                })
                .collect();
            rows.push(&cells);
        }
        Ok(rows.into())
    }

    fn write_grid(
        &mut self,
        sheet: usize,
        start: CellRef,
        values: &JsValue,
    ) -> Result<(), JsError> {
        self.sheet_of(sheet)?;
        // Parsed first, written second: a bad value halfway through should not
        // leave the sheet half updated.
        let mut writes = Vec::new();
        for (r, row) in array(values, "values")?.iter().enumerate() {
            for (c, value) in array(&row, "every row")?.iter().enumerate() {
                writes.push((offset(start, r, c)?, js_to_cell(&value)?));
            }
        }
        self.store(sheet, writes)
    }

    /// Writes parsed values, telling the dependency index about every cell
    /// that gained or lost a formula - a value edit leaves it valid.
    fn store(&mut self, sheet: usize, writes: Vec<(CellRef, CellValue)>) -> Result<(), JsError> {
        let ws = self.sheet_mut(sheet)?;
        let is_formula =
            |value: Option<&CellValue>| matches!(value, Some(CellValue::Formula { .. }));
        let mut formulas = Vec::new();
        for (at, value) in writes {
            if is_formula(Some(&value)) || is_formula(ws.get(at).map(|c| &c.value)) {
                formulas.push(at);
            }
            ws.set(at, value);
        }
        self.note(sheet, &formulas);
        Ok(())
    }

    fn erase(&mut self, sheet: usize, at: CellRef) -> Result<(), JsError> {
        self.sheet_mut(sheet)?.remove(at);
        self.note(sheet, &[at]);
        Ok(())
    }
}

/// What a row callback threw, as the error of the read it stopped.
fn callback_failed(failed: Option<JsValue>) -> Result<(), JsError> {
    match failed {
        Some(e) => Err(JsError::new(
            &e.as_string()
                .or_else(|| js_sys::Error::from(e).message().as_string())
                .unwrap_or_else(|| "row callback failed".into()),
        )),
        None => Ok(()),
    }
}

/// Which cells of a row get their displayed text.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Shown {
    None,
    Numbers,
    All,
}

impl Shown {
    /// `true` or left out: every cell; `false`: none; `"numbers"`: number
    /// cells only.
    fn from_js(value: &JsValue) -> Result<Self, JsError> {
        if value.is_undefined() || value.is_null() || value.as_bool() == Some(true) {
            Ok(Self::All)
        } else if value.as_bool() == Some(false) {
            Ok(Self::None)
        } else if value.as_string().as_deref() == Some("numbers") {
            Ok(Self::Numbers)
        } else {
            Err(JsError::new("formatted is true, false or \"numbers\""))
        }
    }

    /// The displayed text of `cell`, or `None` when this mode leaves it out.
    fn text(
        self,
        cell: &crate::model::Cell,
        style: Option<&Style>,
        epoch: crate::shared::date::Epoch,
    ) -> Option<String> {
        let wanted = match self {
            Self::All => true,
            Self::None => false,
            Self::Numbers => matches!(shown_value(&cell.value), CellValue::Number(_)),
        };
        // What `Spreadsheet::formatted` does, without the workbook: a
        // streamed row is shown before there is one.
        wanted.then(|| {
            let code = style.map_or(crate::style::format::GENERAL, |s| s.number_format.code());
            cell.value.display(code, epoch)
        })
    }
}

/// The value a cell shows: a formula's cached result, or the value itself.
fn shown_value(value: &CellValue) -> &CellValue {
    match value {
        CellValue::Formula { cached, .. } => cached.as_deref().unwrap_or(&CellValue::Empty),
        value => value,
    }
}

/// Rows packed for JS: per-cell typed arrays and all text in one string, so a
/// block of thousands of rows crosses the boundary in a dozen calls.
///
/// Cell `i` has kind `kinds[i]` (0 empty, 1 number, 2 text, 3 boolean,
/// 4 error) and value `numbers[i]` (a boolean as 1 or 0) or the text between
/// `textEnds[i - 1]` and `textEnds[i]` (UTF-16 offsets, as `slice` counts).
/// Row `r` holds the cells between `rowEnds[r - 1]` and `rowEnds[r]`.
#[derive(Default)]
struct RowBlock {
    rows: Vec<u32>,
    row_ends: Vec<u32>,
    hidden: Vec<u8>,
    kinds: Vec<u8>,
    numbers: Vec<f64>,
    text: String,
    text_ends: Vec<u32>,
    shown: String,
    shown_ends: Vec<u32>,
    bold: Vec<u8>,
    indent: Vec<u32>,
}

impl RowBlock {
    /// Cells, rows counted as one each, past which a stream hands the block
    /// over: big enough that the per-call cost vanishes, small enough that
    /// the block stays in cache-sized memory.
    const FULL: usize = 1 << 16;

    fn full(&self) -> bool {
        self.kinds.len() + self.rows.len() >= Self::FULL
    }

    #[expect(
        clippy::cast_possible_truncation,
        reason = "a block holds far fewer than 2^32 cells"
    )]
    fn push(
        &mut self,
        ws: &crate::model::Worksheet,
        styles: &crate::style::StyleTable,
        epoch: crate::shared::date::Epoch,
        at: crate::coordinate::Row,
        shown: Shown,
    ) {
        /// Text length as JS counts it.
        fn utf16(s: &str) -> u32 {
            if s.is_ascii() {
                s.len() as u32
            } else {
                s.encode_utf16().count() as u32
            }
        }
        let mut text_end = self.text_ends.last().copied().unwrap_or(0);
        let mut shown_end = self.shown_ends.last().copied().unwrap_or(0);
        let mut next = 0;
        for (col, cell) in ws.row_cells(at) {
            // Columns the row skips are empty cells.
            let gap = (col.index() - next) as usize;
            let len = self.kinds.len() + gap;
            self.kinds.resize(len, 0);
            self.numbers.resize(len, 0.0);
            self.text_ends.resize(len, text_end);
            self.shown_ends.resize(len, shown_end);
            self.bold.resize(len, 0);
            self.indent.resize(len, 0);
            next = col.index() + 1;

            let (kind, number) = match shown_value(&cell.value) {
                CellValue::Number(n) => (1, *n),
                CellValue::Bool(b) => (3, f64::from(u8::from(*b))),
                CellValue::Error(e) => {
                    self.text.push_str(e.as_str());
                    text_end += utf16(e.as_str());
                    (4, 0.0)
                }
                v @ (CellValue::Text(_) | CellValue::RichText(_)) => {
                    let t = v.plain_text().unwrap_or_default();
                    self.text.push_str(&t);
                    text_end += utf16(&t);
                    (2, 0.0)
                }
                _ => (0, 0.0),
            };
            let style = styles.get(cell.style);
            if let Some(t) = shown.text(cell, style, epoch) {
                self.shown.push_str(&t);
                shown_end += utf16(&t);
            }
            self.kinds.push(kind);
            self.numbers.push(number);
            self.text_ends.push(text_end);
            self.shown_ends.push(shown_end);
            self.bold.push(u8::from(style.is_some_and(|s| s.font.bold)));
            self.indent.push(style.map_or(0, |s| s.alignment.indent));
        }
        self.rows.push(at.index() + 1);
        self.row_ends.push(self.kinds.len() as u32);
        self.hidden
            .push(u8::from(ws.rows.get(&at).is_some_and(|props| props.hidden)));
    }

    fn clear(&mut self) {
        self.rows.clear();
        self.row_ends.clear();
        self.hidden.clear();
        self.kinds.clear();
        self.numbers.clear();
        self.text.clear();
        self.text_ends.clear();
        self.shown.clear();
        self.shown_ends.clear();
        self.bold.clear();
        self.indent.clear();
    }

    /// The block as a JS object, leaving this one empty with its room kept.
    fn take(&mut self, sheet: usize, shown: Shown) -> JsValue {
        let (formatted, formatted_ends) = if shown == Shown::None {
            (JsValue::NULL, JsValue::NULL)
        } else {
            (
                JsValue::from_str(&self.shown),
                js_sys::Uint32Array::from(&self.shown_ends[..]).into(),
            )
        };
        let out = object(&[
            ("sheet", JsValue::from(sheet)),
            ("rows", js_sys::Uint32Array::from(&self.rows[..]).into()),
            (
                "rowEnds",
                js_sys::Uint32Array::from(&self.row_ends[..]).into(),
            ),
            ("hidden", js_sys::Uint8Array::from(&self.hidden[..]).into()),
            ("kinds", js_sys::Uint8Array::from(&self.kinds[..]).into()),
            (
                "numbers",
                js_sys::Float64Array::from(&self.numbers[..]).into(),
            ),
            ("text", JsValue::from_str(&self.text)),
            (
                "textEnds",
                js_sys::Uint32Array::from(&self.text_ends[..]).into(),
            ),
            ("formatted", formatted),
            ("formattedEnds", formatted_ends),
            ("bold", js_sys::Uint8Array::from(&self.bold[..]).into()),
            ("indent", js_sys::Uint32Array::from(&self.indent[..]).into()),
        ]);
        self.clear();
        out
    }
}

/// A row as `getRowAt` and `forEachRow` answer it: values, displayed text,
/// bold, indent, and whether the row is hidden. The arrays run from column 1
/// to the last column the row has a cell in.
fn row_object(
    ws: &crate::model::Worksheet,
    styles: &crate::style::StyleTable,
    epoch: crate::shared::date::Epoch,
    at: crate::coordinate::Row,
    wanted: Shown,
) -> JsValue {
    let width = ws
        .row_cells(at)
        .last()
        .map_or(0, |(col, _)| col.index() + 1);
    let values = js_sys::Array::new();
    let shown = js_sys::Array::new();
    let mut bold = Vec::with_capacity(width as usize);
    let mut indent = Vec::with_capacity(width as usize);
    for cell_at in (0..width)
        .filter_map(Col::new)
        .map(|col| CellRef::new(col, at))
    {
        let cell = ws.get(cell_at);
        values.push(&cell.map_or(JsValue::NULL, |cell| cell_to_js(&cell.value)));
        let style = cell.and_then(|cell| styles.get(cell.style));
        if wanted != Shown::None {
            let text = cell.and_then(|cell| wanted.text(cell, style, epoch));
            shown.push(&JsValue::from_str(text.as_deref().unwrap_or_default()));
        }
        bold.push(u8::from(style.is_some_and(|s| s.font.bold)));
        indent.push(style.map_or(0, |s| s.alignment.indent));
    }
    object(&[
        ("values", values.into()),
        (
            "formatted",
            if wanted == Shown::None {
                JsValue::NULL
            } else {
                shown.into()
            },
        ),
        ("bold", js_sys::Uint8Array::from(&bold[..]).into()),
        ("indent", js_sys::Uint32Array::from(&indent[..]).into()),
        (
            "hidden",
            JsValue::from_bool(ws.rows.get(&at).is_some_and(|props| props.hidden)),
        ),
    ])
}
