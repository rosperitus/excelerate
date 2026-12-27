//! Writers for spreadsheet file formats.

mod chart;
mod chart_ex;
mod comment;
mod control;
pub mod csv;
pub mod encryption;
mod external;
mod group;
pub mod html;
mod image;
mod metadata;
pub mod ods;
pub(crate) mod ole;
mod order;
mod package;
mod pivot;
mod properties;
mod shape;
mod slicer;
pub mod xls;
mod xls_background;
mod xls_drawing;
mod xls_formula;
pub mod xlsb;
pub mod xlsx;
pub(crate) mod xmlesc;

use crate::coordinate::CellRef;
use crate::formula::eval::{Engine, Origin, recalculate, stored};
use crate::model::{CellValue, Spreadsheet};

pub use csv::{write_csv, write_csv_to};
pub use html::{HtmlOptions, write_html, write_html_to};
pub use ods::{write_ods, write_ods_to};
pub use xls::{write_xls, write_xls_to};
pub use xlsb::{write_xlsb, write_xlsb_to};
pub use xlsx::{write_xlsx, write_xlsx_to};

/// The results of formulas that have none stored, for the formats Excel opens
/// without computing them.
///
/// A circular reference must not come out as `#REF!`: with iteration on Excel
/// starts from the stored value, and an error goes round the cycle for good.
struct Results<'a> {
    engine: Engine<'a>,
    /// The workbook after its cycles were iterated, if it asks for that.
    iterated: Option<Spreadsheet>,
}

impl<'a> Results<'a> {
    fn new(book: &'a Spreadsheet) -> Self {
        let pending = || {
            book.sheets().iter().any(|sheet| {
                sheet
                    .iter()
                    .any(|(_, cell)| matches!(cell.value, CellValue::Formula { cached: None, .. }))
            })
        };
        // ponytail: a copy of the whole workbook and a full pass over it, for
        // one that iterates and was not recalculated before it was written.
        let iterated = (iteration(book).is_some() && pending()).then(|| {
            let mut copy = book.clone();
            recalculate(&mut copy, None, &crate::progress::Options::default());
            copy
        });
        Self {
            engine: Engine::new(book).keeping_circular_values(),
            iterated,
        }
    }

    /// What the formula in cell `at` of sheet `sheet` comes to.
    fn of(&mut self, sheet: usize, at: CellRef, formula: &str) -> CellValue {
        let iterated = self.iterated.as_ref().and_then(|book| book.sheet(sheet));
        if let Some(CellValue::Formula {
            cached: Some(value),
            ..
        }) = iterated.and_then(|s| s.get(at)).map(|cell| &cell.value)
        {
            return (**value).clone();
        }
        stored(&self.engine.eval(Origin::new(sheet, at), formula))
    }
}

/// Whether the workbook iterates circular references (`iterate` of
/// `<calcPr>`), with Maximum Iterations - no more than Excel's ceiling, which
/// also fits the two bytes xls has for it - and Maximum Change; Excel's 100
/// and 0.001 where the workbook names none. For the formats that spell the
/// setting their own way.
pub(crate) fn iteration(book: &crate::model::Spreadsheet) -> Option<(u16, f64)> {
    let get = |key: &str| {
        book.calculation_properties
            .iter()
            .find(|(k, _)| k == key)
            .map(|(_, v)| v.as_str())
    };
    if !matches!(get("iterate"), Some("1" | "true")) {
        return None;
    }
    let count = get("iterateCount")
        .and_then(|v| v.parse::<u32>().ok())
        .filter(|&n| n > 0)
        .map_or(100, |n| u16::try_from(n.min(32_767)).unwrap_or(32_767));
    let delta = get("iterateDelta")
        .and_then(|v| v.parse::<f64>().ok())
        .filter(|d| d.is_finite() && *d > 0.0)
        .unwrap_or(0.001);
    Some((count, delta))
}

/// Options for every part of a zip package we write. The timestamp is the
/// zip epoch, 1980-01-01, as Excel writes it, not the clock: the same book
/// then writes the same bytes, and the file does not tell when it was made.
fn zip_options(method: zip::CompressionMethod) -> zip::write::SimpleFileOptions {
    zip::write::SimpleFileOptions::default()
        .compression_method(method)
        .last_modified_time(zip::DateTime::default())
}
