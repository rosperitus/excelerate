//! The native half of the `excelerate` Python package: one class, `Book`,
//! addressed by sheet index and 1-based row and column numbers. The
//! friendly objects - `Workbook`, `Sheet`, `Cell` - are Python, in
//! `excelerate/__init__.py`, and call down to this.
//!
//! Reading, writing and recalculating let go of the interpreter while they
//! work, so other Python threads run meanwhile.

// PyO3 hands arguments over owned, and `map_err` wants a function of the
// error itself.
#![allow(clippy::needless_pass_by_value)]

use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::shared::date::{DateTime, Epoch, from_serial, to_serial};
use excelerate::style::NumberFormat;
use excelerate::style::format::is_date_format;
use excelerate::{CellRef, Col, Range, Row};
use pyo3::create_exception;
use pyo3::exceptions::{PyException, PyIndexError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{PyBool, PyBytes, PyList};
use std::path::{Path, PathBuf};

create_exception!(
    _native,
    ExcelerateError,
    PyException,
    "A workbook that cannot be read or written."
);

fn failed(error: excelerate::Error) -> PyErr {
    ExcelerateError::new_err(error.to_string())
}

/// An error value in a cell: `#DIV/0!`, `#N/A`. A value, not an exception,
/// the way a cell holds it.
#[pyclass(frozen, eq, hash, module = "excelerate")]
#[derive(PartialEq, Eq, Hash)]
struct CellError {
    /// The error as Excel shows it.
    #[pyo3(get)]
    code: String,
}

#[pymethods]
impl CellError {
    #[new]
    fn new(code: &str) -> PyResult<Self> {
        excelerate::CellError::parse(code)
            .map(|e| Self {
                code: e.as_str().to_owned(),
            })
            .ok_or_else(|| PyValueError::new_err(format!("{code:?} is not a cell error")))
    }

    fn __repr__(&self) -> String {
        format!("CellError({:?})", self.code)
    }

    fn __str__(&self) -> &str {
        &self.code
    }
}

/// A cell reference from the numbers a user sees, 1-based.
fn at(row: u32, column: u32) -> PyResult<CellRef> {
    let row =
        Row::from_one_based(u64::from(row)).map_err(|e| PyIndexError::new_err(e.to_string()))?;
    let col =
        Col::from_one_based(u64::from(column)).map_err(|e| PyIndexError::new_err(e.to_string()))?;
    Ok(CellRef::new(col, row))
}

/// `"B2"` as `(row, column)`, both 1-based.
#[pyfunction]
fn cell_index(text: &str) -> PyResult<(u32, u32)> {
    let at = CellRef::parse(text).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok((at.row.index() + 1, at.col.index() + 1))
}

/// `"A1:C9"` (or one cell) as `(row1, column1, row2, column2)`, 1-based and
/// in order.
#[pyfunction]
fn range_index(text: &str) -> PyResult<(u32, u32, u32, u32)> {
    let range = Range::parse(text).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok(corners(range))
}

fn corners(range: Range) -> (u32, u32, u32, u32) {
    (
        range.start.row.index() + 1,
        range.start.col.index() + 1,
        range.end.row.index() + 1,
        range.end.col.index() + 1,
    )
}

/// A workbook in memory.
#[pyclass(module = "excelerate")]
struct Book {
    book: Spreadsheet,
}

impl Book {
    fn sheet(&self, sheet: usize) -> PyResult<&Worksheet> {
        self.book
            .sheet(sheet)
            .ok_or_else(|| PyIndexError::new_err(format!("there is no sheet {sheet}")))
    }

    fn sheet_mut(&mut self, sheet: usize) -> PyResult<&mut Worksheet> {
        self.book
            .sheet_mut(sheet)
            .ok_or_else(|| PyIndexError::new_err(format!("there is no sheet {sheet}")))
    }

    /// A stored value as Python. A formula gives its cached result, and a
    /// number under a date format a `datetime` (a `time` before the first
    /// day), as the cell shows it.
    fn value_of(&self, py: Python<'_>, sheet: &Worksheet, at: CellRef) -> PyResult<Py<PyAny>> {
        let Some(cell) = sheet.get(at) else {
            return Ok(py.None());
        };
        let value = match &cell.value {
            CellValue::Formula { cached, .. } => match cached.as_deref() {
                Some(value) => value,
                None => return Ok(py.None()),
            },
            value => value,
        };
        Ok(match value {
            CellValue::Number(n) => {
                let dated = self
                    .book
                    .styles
                    .get(cell.style)
                    .is_some_and(|s| is_date_format(s.number_format.code()));
                match dated.then(|| date(py, *n, self.book.epoch)).transpose()? {
                    Some(Some(date)) => date,
                    _ => n.into_pyobject(py)?.into_any().unbind(),
                }
            }
            CellValue::Bool(b) => PyBool::new(py, *b).to_owned().into_any().unbind(),
            CellValue::Error(e) => Py::new(
                py,
                CellError {
                    code: e.as_str().to_owned(),
                },
            )?
            .into_any(),
            CellValue::Text(_) | CellValue::RichText(_) => value
                .plain_text()
                .unwrap_or_default()
                .into_pyobject(py)?
                .into_any()
                .unbind(),
            _ => py.None(),
        })
    }

    /// Stores a Python value. A string starting with `=` is a formula; a
    /// `datetime`, `date` or `time` becomes its serial number, and the cell
    /// gets a date format unless it already has one.
    fn store(&mut self, sheet: usize, at: CellRef, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let epoch = self.book.epoch;
        if let Some((serial, format)) = serial_of(value, epoch)? {
            let style = self
                .sheet(sheet)?
                .get(at)
                .map(|c| c.style)
                .unwrap_or_default();
            let current = self.book.styles.get(style).cloned().unwrap_or_default();
            let id = if is_date_format(current.number_format.code()) {
                style
            } else {
                let mut dated = current;
                dated.number_format = NumberFormat::Builtin(format);
                self.book.styles.intern(dated)
            };
            self.sheet_mut(sheet)?
                .set_styled(at, CellValue::Number(serial), id);
            return Ok(());
        }
        let value = cell_value(value)?;
        self.sheet_mut(sheet)?.set(at, value);
        Ok(())
    }

    fn bytes_as(&self, format: &str) -> PyResult<Vec<u8>> {
        let book = &self.book;
        let mut out = std::io::Cursor::new(Vec::new());
        match format.to_ascii_lowercase().as_str() {
            "xlsx" | "xlsm" => excelerate::writer::write_xlsx_to(book, &mut out),
            "xlsb" => excelerate::writer::write_xlsb_to(book, &mut out),
            "xls" => excelerate::writer::write_xls_to(book, &mut out),
            "ods" => excelerate::writer::write_ods_to(book, &mut out),
            "csv" => excelerate::writer::write_csv_to(book, book.active_index(), &mut out, ','),
            "html" | "htm" => excelerate::writer::write_html_to(
                book,
                &mut out,
                &excelerate::writer::HtmlOptions::default(),
            ),
            other => {
                return Err(PyValueError::new_err(format!(
                    "cannot write {other:?}: xlsx, xlsm, xlsb, xls, ods, csv or html"
                )));
            }
        }
        .map_err(failed)?;
        Ok(out.into_inner())
    }
}

/// A serial number as `datetime.datetime`, or `datetime.time` for a time of
/// day alone; `None` where Python has no such date (Excel's 29 February
/// 1900), and the number stays a number.
fn date(py: Python<'_>, serial: f64, epoch: Epoch) -> PyResult<Option<Py<PyAny>>> {
    let Ok(dt) = from_serial(serial, epoch) else {
        return Ok(None);
    };
    let module = py.import("datetime")?;
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "a second is below 60 and its fraction below a million microseconds"
    )]
    let (second, micro) = {
        let whole = dt.second.floor();
        (
            whole as u32,
            ((dt.second - whole) * 1e6).round().min(999_999.0) as u32,
        )
    };
    if serial < 1.0 {
        let time = module
            .getattr("time")?
            .call1((dt.hour, dt.minute, second, micro))?;
        return Ok(Some(time.unbind()));
    }
    if dt.day == 0 || (dt.month == 2 && dt.day == 29 && dt.year == 1900) {
        return Ok(None);
    }
    let datetime = module
        .getattr("datetime")?
        .call1((dt.year, dt.month, dt.day, dt.hour, dt.minute, second, micro))?;
    Ok(Some(datetime.unbind()))
}

/// A `datetime`, `date` or `time` as a serial number with the built-in
/// format it is shown in: 22 (date and time), 14 (date), 21 (time).
fn serial_of(value: &Bound<'_, PyAny>, epoch: Epoch) -> PyResult<Option<(f64, u16)>> {
    let module = value.py().import("datetime")?;
    let part = |name: &str| -> PyResult<u32> { value.getattr(name)?.extract() };
    let is = |name: &str| -> PyResult<bool> { value.is_instance(&module.getattr(name)?) };
    let clock = || -> PyResult<f64> {
        Ok((f64::from(part("hour")?) * 3600.0
            + f64::from(part("minute")?) * 60.0
            + f64::from(part("second")?)
            + f64::from(part("microsecond")?) / 1e6)
            / 86_400.0)
    };
    if is("time")? {
        return Ok(Some((clock()?, 21)));
    }
    // `datetime` is a `date`, so it is asked first.
    let with_time = is("datetime")?;
    if !with_time && !is("date")? {
        return Ok(None);
    }
    let day = DateTime {
        year: value.getattr("year")?.extract()?,
        month: part("month")?,
        day: part("day")?,
        hour: 0,
        minute: 0,
        second: 0.0,
    };
    let serial = to_serial(day, epoch).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok(Some(if with_time {
        (serial + clock()?, 22)
    } else {
        (serial, 14)
    }))
}

/// A plain Python value as a cell value.
fn cell_value(value: &Bound<'_, PyAny>) -> PyResult<CellValue> {
    if value.is_none() {
        return Ok(CellValue::Empty);
    }
    // `bool` is an `int` in Python, so it is asked first.
    if let Ok(b) = value.cast::<PyBool>() {
        return Ok(CellValue::Bool(b.is_true()));
    }
    if let Ok(n) = value.extract::<f64>() {
        return Ok(CellValue::Number(n));
    }
    if let Ok(error) = value.cast::<CellError>() {
        let code = &error.get().code;
        return excelerate::CellError::parse(code)
            .map(CellValue::Error)
            .ok_or_else(|| PyValueError::new_err(format!("{code:?} is not a cell error")));
    }
    if let Ok(text) = value.extract::<String>() {
        return Ok(match text.strip_prefix('=') {
            Some(formula) => CellValue::Formula {
                formula: formula.to_owned(),
                cached: None,
            },
            None => CellValue::text(text),
        });
    }
    Err(PyValueError::new_err(format!(
        "a cell holds None, a bool, a number, a string, a date or a CellError, not {}",
        value.get_type().name()?
    )))
}

/// What the extension of `path` says to write.
fn extension(path: &Path) -> String {
    path.extension()
        .and_then(|e| e.to_str())
        .unwrap_or("xlsx")
        .to_owned()
}

#[pymethods]
impl Book {
    /// A new workbook with one empty sheet, `Sheet1`.
    #[new]
    fn new() -> Self {
        Self {
            book: Spreadsheet::new(),
        }
    }

    /// Reads a file of any format this crate reads; the bytes decide the
    /// format, the extension only where they are silent.
    #[staticmethod]
    #[pyo3(signature = (path, password = None, codepage = None, max_expanded = None))]
    fn open(
        py: Python<'_>,
        path: PathBuf,
        password: Option<String>,
        codepage: Option<u16>,
        max_expanded: Option<u64>,
    ) -> PyResult<Self> {
        let bytes = py
            .detach(|| std::fs::read(&path))
            .map_err(|e| ExcelerateError::new_err(format!("{}: {e}", path.display())))?;
        let name = path.file_name().and_then(|n| n.to_str()).map(str::to_owned);
        Self::from_bytes(py, &bytes, name, password, codepage, max_expanded)
    }

    /// Reads a workbook from bytes in memory. `name` is needed only where
    /// the bytes do not say the format, as with CSV. `codepage` is the
    /// Windows code page, 1251 for Cyrillic, of an Excel 5 or 95 workbook that
    /// does not name its own; one that does is read in its own.
    /// `max_expanded` raises the 512 MB a zipped package may expand to, the
    /// guard against a zip bomb, for a large file you trust.
    #[staticmethod]
    #[pyo3(signature = (data, name = None, password = None, codepage = None, max_expanded = None))]
    fn from_bytes(
        py: Python<'_>,
        data: &[u8],
        name: Option<String>,
        password: Option<String>,
        codepage: Option<u16>,
        max_expanded: Option<u64>,
    ) -> PyResult<Self> {
        py.detach(|| {
            let mut options = excelerate::progress::Options::new();
            if let Some(password) = &password {
                options = options.password(password);
            }
            if let Some(page) = codepage {
                options = options.codepage(page);
            }
            excelerate::reader::read_bytes_limited_with(
                data,
                name.as_deref(),
                max_expanded.unwrap_or(excelerate::reader::xlsx::MAX_UNCOMPRESSED_SIZE),
                &options,
            )
        })
        .map(|book| Self { book })
        .map_err(failed)
    }

    /// The sheet names, hidden ones included, in tab order.
    fn sheet_names(&self) -> Vec<String> {
        self.book
            .sheets()
            .iter()
            .map(|s| s.title().to_owned())
            .collect()
    }

    /// The index of the sheet called `name`, ignoring case.
    fn sheet_index(&self, name: &str) -> Option<usize> {
        self.book.sheet_index_by_name(name)
    }

    /// Adds an empty sheet at the end and returns its index.
    fn add_sheet(&mut self, name: &str) -> PyResult<usize> {
        let sheet = Worksheet::new(name).map_err(failed)?;
        self.book.add_sheet(sheet).map_err(failed)
    }

    /// Renames a sheet. Formulas that name it are not rewritten.
    fn rename_sheet(&mut self, sheet: usize, name: &str) -> PyResult<()> {
        self.sheet_mut(sheet)?.set_title(name).map_err(failed)
    }

    /// The index of the sheet the workbook opens on.
    #[getter]
    fn active(&self) -> usize {
        self.book.active_index()
    }

    #[setter]
    fn set_active(&mut self, sheet: usize) -> PyResult<()> {
        self.book.set_active(sheet).map_err(failed)
    }

    /// The value of a cell: `None`, `bool`, `float`, `str`, `datetime` or
    /// `CellError`. A formula gives its last computed result.
    fn get(&self, py: Python<'_>, sheet: usize, row: u32, column: u32) -> PyResult<Py<PyAny>> {
        self.value_of(py, self.sheet(sheet)?, at(row, column)?)
    }

    /// Sets a cell. A string starting with `=` is a formula, `None` clears
    /// the value and keeps the style.
    fn set(
        &mut self,
        sheet: usize,
        row: u32,
        column: u32,
        value: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        self.store(sheet, at(row, column)?, value)
    }

    /// The formula of a cell with its `=`, or `None` for a value.
    fn formula(&self, sheet: usize, row: u32, column: u32) -> PyResult<Option<String>> {
        Ok(
            match &self.sheet(sheet)?.get(at(row, column)?).map(|c| &c.value) {
                Some(CellValue::Formula { formula, .. }) => Some(format!("={formula}")),
                _ => None,
            },
        )
    }

    /// The text the cell shows: the value through its number format.
    fn text(&self, sheet: usize, row: u32, column: u32) -> PyResult<String> {
        self.sheet(sheet)?;
        Ok(self.book.formatted(sheet, at(row, column)?))
    }

    /// The values of a rectangle, a list per row, in one call.
    fn get_range(
        &self,
        py: Python<'_>,
        sheet: usize,
        row1: u32,
        column1: u32,
        row2: u32,
        column2: u32,
    ) -> PyResult<Py<PyList>> {
        let ws = self.sheet(sheet)?;
        let grid = PyList::empty(py);
        for row in row1..=row2 {
            let line = PyList::empty(py);
            for column in column1..=column2 {
                line.append(self.value_of(py, ws, at(row, column)?)?)?;
            }
            grid.append(line)?;
        }
        Ok(grid.unbind())
    }

    /// Writes rows of values from a top-left cell.
    fn set_range(
        &mut self,
        sheet: usize,
        row: u32,
        column: u32,
        rows: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        for (i, line) in rows.try_iter()?.enumerate() {
            let line = line?;
            for (j, value) in line.try_iter()?.enumerate() {
                let r = row + u32::try_from(i).map_err(|e| PyIndexError::new_err(e.to_string()))?;
                let c =
                    column + u32::try_from(j).map_err(|e| PyIndexError::new_err(e.to_string()))?;
                self.store(sheet, at(r, c)?, &value?)?;
            }
        }
        Ok(())
    }

    /// The rectangle from A1's side to the last cell with anything in it, as
    /// `(row1, column1, row2, column2)`, or `None` for an empty sheet.
    fn dimension(&self, sheet: usize) -> PyResult<Option<(u32, u32, u32, u32)>> {
        Ok(self.sheet(sheet)?.dimension().map(corners))
    }

    /// Recomputes every formula, or one sheet's, and stores the results.
    /// Returns how many formulas were computed.
    #[pyo3(signature = (sheet = None))]
    fn recalculate(&mut self, py: Python<'_>, sheet: Option<usize>) -> usize {
        let book = &mut self.book;
        py.detach(|| {
            excelerate::formula::eval::recalculate(
                book,
                sheet,
                &excelerate::progress::Options::default(),
            )
        })
    }

    /// Writes the workbook to a file; the extension picks the format. CSV
    /// is the active sheet.
    fn save(&self, py: Python<'_>, path: PathBuf) -> PyResult<()> {
        let format = extension(&path);
        let bytes = py.detach(|| self.bytes_as(&format))?;
        py.detach(|| std::fs::write(&path, bytes))
            .map_err(|e| ExcelerateError::new_err(format!("{}: {e}", path.display())))
    }

    /// The workbook as the bytes of a file in `format`: `xlsx`, `xlsb`,
    /// `xls`, `ods`, `csv` or `html`.
    #[pyo3(signature = (format = "xlsx"))]
    fn to_bytes<'py>(&self, py: Python<'py>, format: &str) -> PyResult<Bound<'py, PyBytes>> {
        let bytes = py.detach(|| self.bytes_as(format))?;
        Ok(PyBytes::new(py, &bytes))
    }
}

#[pymodule]
#[pyo3(name = "_native")]
fn native(module: &Bound<'_, PyModule>) -> PyResult<()> {
    module.add_class::<Book>()?;
    module.add_class::<CellError>()?;
    module.add_function(wrap_pyfunction!(cell_index, module)?)?;
    module.add_function(wrap_pyfunction!(range_index, module)?)?;
    module.add("ExcelerateError", module.py().get_type::<ExcelerateError>())?;
    Ok(())
}
