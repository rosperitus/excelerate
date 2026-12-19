//! Paste Special: a block of cells pasted as only some of what it is, or
//! combined with what it lands on.

use super::range::place_merges;
use crate::coordinate::{CellRef, Col, MAX_COL, MAX_ROW, Range, Row, shift_references};
use crate::error::{CellError, Error, Result};
use crate::model::{Cell, CellValue, Spreadsheet};
use crate::style::StyleId;

/// What of the copied cells is pasted: the Paste group of Excel's Paste
/// Special dialog.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
#[non_exhaustive]
pub enum Paste {
    /// Everything: values, formulas, formatting and merged areas.
    #[default]
    All,
    /// Formulas and constants; the cells pasted on keep their formatting.
    Formulas,
    /// What the cells show: a formula is pasted as its result, and the cells
    /// pasted on keep their formatting.
    Values,
    /// Formatting and merged areas; the cells pasted on keep their content.
    Formats,
    /// [`Paste::Formulas`] with the number format of each copied cell.
    FormulasAndNumberFormats,
    /// [`Paste::Values`] with the number format of each copied cell.
    ValuesAndNumberFormats,
}

/// How a pasted number combines with the one it lands on: the Operation
/// group of the dialog.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PasteOperation {
    /// The pasted cell replaces the one under it.
    #[default]
    None,
    /// Under + pasted.
    Add,
    /// Under - pasted.
    Subtract,
    /// Under * pasted.
    Multiply,
    /// Under / pasted.
    Divide,
}

impl PasteOperation {
    fn symbol(self) -> &'static str {
        match self {
            Self::None => "",
            Self::Add => "+",
            Self::Subtract => "-",
            Self::Multiply => "*",
            Self::Divide => "/",
        }
    }
}

/// Everything the Paste Special dialog asks.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct PasteSpecial {
    /// What is pasted.
    pub paste: Paste,
    /// How a pasted number meets the one under it.
    pub operation: PasteOperation,
    /// An empty copied cell leaves the cell under it alone, rather than
    /// emptying it.
    pub skip_blanks: bool,
    /// Rows become columns: the copied cell `n` columns right and `m` rows
    /// down lands `n` rows down and `m` columns right.
    pub transpose: bool,
}

/// Pastes a rectangle of cells onto `to`, taking only what `how` asks for.
///
/// `to` is one cell, where the block's top left corner lands, or an area a
/// whole number of blocks wide and high, which the block is repeated over -
/// one copied cell pasted with [`PasteOperation::Multiply`] over a column
/// multiplies the column by it.
///
/// A pasted formula is rewritten as [`copy_range`](super::copy_range)
/// rewrites it, for the cell it lands on, transposed or not. [`Paste::Values`]
/// pastes a formula's cached result; with the `formulas` feature a formula
/// with no result yet is computed first, without it the cell pastes empty.
/// Pasting values over the block itself turns its formulas into their
/// results.
///
/// An operation works on numbers, an empty cell counting as 0. A formula on
/// either side makes a formula: `=A1` with 5 added is `=(A1)+5`. Text,
/// truth values and errors copied are pasted as they are; text under the
/// paste stays. Dividing by an empty or zero cell gives `#DIV/0!`.
///
/// # Errors
/// [`Error::SheetIndexOutOfRange`] if either sheet is missing, and
/// [`Error::Xlsx`] if the block would land off the sheet or `to` is an area
/// the block does not fit a whole number of times.
pub fn paste_special(
    book: &mut Spreadsheet,
    from_sheet: usize,
    from: Range,
    to_sheet: usize,
    to: Range,
    how: &PasteSpecial,
) -> Result<()> {
    for sheet in [from_sheet, to_sheet] {
        if book.sheet(sheet).is_none() {
            return Err(Error::SheetIndexOutOfRange(sheet));
        }
    }
    let origins = tiles(from, to, how.transpose)?;
    // Where a copied cell sits in the block it lands as, transposed or not.
    let offset = |at: CellRef| {
        let (d_col, d_row) = (
            at.col.index() - from.start.col.index(),
            at.row.index() - from.start.row.index(),
        );
        if how.transpose {
            (d_row, d_col)
        } else {
            (d_col, d_row)
        }
    };
    // In range: `tiles` checked every block against the sheet's edge.
    let landing = |origin: CellRef, at: CellRef| {
        let (d_col, d_row) = offset(at);
        CellRef::new(
            Col::new(origin.col.index() + d_col).unwrap_or(origin.col),
            Row::new(origin.row.index() + d_row).unwrap_or(origin.row),
        )
    };
    let values = matches!(how.paste, Paste::Values | Paste::ValuesAndNumberFormats);
    #[cfg(feature = "formulas")]
    if values {
        compute_missing(book, from_sheet, from);
    }

    // The whole block is read before anything is written: the two may
    // overlap.
    let source = book
        .sheet(from_sheet)
        .ok_or(Error::SheetIndexOutOfRange(from_sheet))?;
    let copied: Vec<(CellRef, Option<Cell>)> = from
        .cells()
        .map(|at| (at, source.get(at).cloned()))
        .collect();
    let merges: Vec<Range> = source
        .merges
        .iter()
        .filter(|m| from.contains_range(m))
        .copied()
        .collect();

    for origin in origins {
        for (at, cell) in &copied {
            let lands = landing(origin, *at);
            let empty = cell.as_ref().is_none_or(|c| c.value == CellValue::Empty);
            if empty && how.skip_blanks {
                continue;
            }
            let cell = cell.clone().unwrap_or_default();
            let under = book
                .sheet(to_sheet)
                .and_then(|ws| ws.get(lands))
                .cloned()
                .unwrap_or_default();
            let value = match how.paste {
                Paste::Formats => under.value.clone(),
                _ if values => combine(&under.value, value_of(cell.value), how.operation),
                _ => combine(&under.value, shifted(cell.value, *at, lands), how.operation),
            };
            let style = match how.paste {
                Paste::All | Paste::Formats => cell.style,
                Paste::Formulas | Paste::Values => under.style,
                Paste::FormulasAndNumberFormats | Paste::ValuesAndNumberFormats => {
                    with_number_format(book, under.style, cell.style)
                }
            };
            let ws = book
                .sheet_mut(to_sheet)
                .ok_or(Error::SheetIndexOutOfRange(to_sheet))?;
            if value == CellValue::Empty && style == StyleId::default() {
                ws.remove(lands);
            } else {
                *ws.entry(lands) = Cell { value, style };
            }
        }
        if matches!(how.paste, Paste::All | Paste::Formats) {
            let area = Range::new(landing(origin, from.start), landing(origin, from.end));
            let moved = merges
                .iter()
                .map(|m| Range::new(landing(origin, m.start), landing(origin, m.end)))
                .collect();
            place_merges(book, to_sheet, area, moved);
        }
    }
    Ok(())
}

/// The top left corner of every copy of the block `to` asks for: one when it
/// is a cell, one per block when it is an area the block fits a whole number
/// of times.
fn tiles(from: Range, to: Range, transpose: bool) -> Result<Vec<CellRef>> {
    let (wide, high) = if transpose {
        (from.height(), from.width())
    } else {
        (from.width(), from.height())
    };
    let (across, down) = if to.start == to.end {
        (1, 1)
    } else if to.width().is_multiple_of(wide) && to.height().is_multiple_of(high) {
        (to.width() / wide, to.height() / high)
    } else {
        return Err(Error::Xlsx(format!(
            "a block {wide} wide and {high} high does not fit {to} a whole number of times"
        )));
    };
    // MAX_COL and MAX_ROW count from one; these are indexes.
    let last_col = u64::from(to.start.col.index()) + u64::from(across) * u64::from(wide);
    let last_row = u64::from(to.start.row.index()) + u64::from(down) * u64::from(high);
    if last_col > u64::from(MAX_COL) || last_row > u64::from(MAX_ROW) {
        return Err(Error::Xlsx("the block would land off the sheet".into()));
    }
    let mut out = Vec::new();
    for j in 0..down {
        for i in 0..across {
            // In range: checked against the sheet's edge just above.
            let (Some(col), Some(row)) = (
                Col::new(to.start.col.index() + i * wide),
                Row::new(to.start.row.index() + j * high),
            ) else {
                continue;
            };
            out.push(CellRef::new(col, row));
        }
    }
    Ok(out)
}

/// Computes the formulas of the block that have no result yet, so their
/// values can be pasted.
#[cfg(feature = "formulas")]
fn compute_missing(book: &mut Spreadsheet, sheet: usize, area: Range) {
    let Some(ws) = book.sheet(sheet) else {
        return;
    };
    let missing: Vec<CellRef> = area
        .cells()
        .filter(|at| {
            ws.get(*at)
                .is_some_and(|c| matches!(c.value, CellValue::Formula { cached: None, .. }))
        })
        .collect();
    for at in missing {
        crate::formula::eval::recalculate_cell(book, sheet, at);
    }
}

/// What a cell shows: a formula's result, anything else as it is.
fn value_of(value: CellValue) -> CellValue {
    match value {
        CellValue::Formula { cached, .. } => cached.map_or(CellValue::Empty, |v| *v),
        other => other,
    }
}

/// A formula rewritten for the cell it lands on; anything else as it is.
fn shifted(value: CellValue, from: CellRef, to: CellRef) -> CellValue {
    match value {
        CellValue::Formula { formula, .. } => CellValue::Formula {
            formula: shift_references(
                &formula,
                i64::from(to.col.index()) - i64::from(from.col.index()),
                i64::from(to.row.index()) - i64::from(from.row.index()),
            ),
            // The cached value answered the formula as it was written.
            cached: None,
        },
        other => other,
    }
}

/// The pasted value met with the one under it.
fn combine(under: &CellValue, pasted: CellValue, operation: PasteOperation) -> CellValue {
    if operation == PasteOperation::None {
        return pasted;
    }
    let numeric = |v: &CellValue| matches!(v, CellValue::Number(_) | CellValue::Empty);
    let formula = |v: &CellValue| matches!(v, CellValue::Formula { .. });
    if !numeric(&pasted) && !formula(&pasted) {
        return pasted;
    }
    if !numeric(under) && !formula(under) {
        return under.clone();
    }
    if formula(under) || formula(&pasted) {
        return CellValue::Formula {
            formula: format!(
                "{}{}{}",
                operand(under),
                operation.symbol(),
                operand(&pasted)
            ),
            cached: None,
        };
    }
    if *under == CellValue::Empty && pasted == CellValue::Empty {
        return CellValue::Empty;
    }
    let number = |v: &CellValue| match v {
        CellValue::Number(n) => *n,
        _ => 0.0,
    };
    let (a, b) = (number(under), number(&pasted));
    let result = match operation {
        PasteOperation::None => b,
        PasteOperation::Add => a + b,
        PasteOperation::Subtract => a - b,
        PasteOperation::Multiply => a * b,
        PasteOperation::Divide if b == 0.0 => return CellValue::Error(CellError::Div0),
        PasteOperation::Divide => a / b,
    };
    CellValue::Number(result)
}

/// One side of a formula an operation builds: a formula in brackets, a number
/// as written, an empty cell as 0.
fn operand(value: &CellValue) -> String {
    match value {
        CellValue::Formula { formula, .. } => format!("({formula})"),
        CellValue::Number(n) if *n < 0.0 => format!("({n})"),
        CellValue::Number(n) => n.to_string(),
        _ => "0".to_owned(),
    }
}

/// The style `under` with the number format of `copied`.
fn with_number_format(book: &mut Spreadsheet, under: StyleId, copied: StyleId) -> StyleId {
    let (Some(base), Some(format)) = (
        book.styles.get(under).cloned(),
        book.styles.get(copied).map(|s| s.number_format.clone()),
    ) else {
        return under;
    };
    if base.number_format == format {
        return under;
    }
    book.styles.intern(crate::style::Style {
        number_format: format,
        ..base
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn f(text: &str) -> CellValue {
        CellValue::Formula {
            formula: text.to_owned(),
            cached: None,
        }
    }

    #[test]
    fn an_area_takes_as_many_blocks_as_fit() {
        let r = |s: &str| {
            Range::parse(s).unwrap_or_else(|_| Range::new(CellRef::default(), CellRef::default()))
        };
        let corners = tiles(r("A1:A2"), r("C1:D4"), false).unwrap_or_default();
        let names: Vec<String> = corners.iter().map(ToString::to_string).collect();
        assert_eq!(names, ["C1", "D1", "C3", "D3"]);
        assert!(tiles(r("A1:A2"), r("C1:C3"), false).is_err());
        assert_eq!(
            tiles(r("A1:B1"), r("C1:C4"), true).map(|t| t.len()).ok(),
            Some(2)
        );
        assert!(tiles(r("A1:A3"), r("A1048575"), false).is_err());
    }

    #[test]
    fn numbers_combine_and_an_empty_cell_counts_as_zero() {
        let n = CellValue::Number;
        assert_eq!(combine(&n(6.0), n(2.0), PasteOperation::Divide), n(3.0));
        assert_eq!(
            combine(&CellValue::Empty, n(2.0), PasteOperation::Subtract),
            n(-2.0)
        );
        assert_eq!(
            combine(&n(6.0), CellValue::Empty, PasteOperation::Divide),
            CellValue::Error(CellError::Div0)
        );
    }

    #[test]
    fn a_formula_on_either_side_makes_a_formula() {
        let n = CellValue::Number;
        assert_eq!(combine(&f("A1"), n(5.0), PasteOperation::Add), f("(A1)+5"));
        assert_eq!(
            combine(&n(2.0), f("B1"), PasteOperation::Multiply),
            f("2*(B1)")
        );
        assert_eq!(
            combine(&f("A1"), n(-1.0), PasteOperation::Subtract),
            f("(A1)-(-1)")
        );
    }

    #[test]
    fn text_is_pasted_and_kept_as_it_is() {
        let text = CellValue::Text("x".into());
        let n = CellValue::Number;
        assert_eq!(combine(&n(1.0), text.clone(), PasteOperation::Add), text);
        assert_eq!(combine(&text, n(1.0), PasteOperation::Add), text);
    }
}
