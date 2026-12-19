//! Paste Special: pasting part of what a block is, transposed, or combined
//! with the cells it lands on.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::coordinate::{CellRef, Range};
use excelerate::edit::{Paste, PasteOperation, PasteSpecial, paste_special};
use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::style::{NumberFormat, Style};

fn at(address: &str) -> CellRef {
    CellRef::parse(address).unwrap()
}

fn area(range: &str) -> Range {
    Range::parse(range).unwrap()
}

fn value(book: &Spreadsheet, address: &str) -> CellValue {
    book.sheet(0)
        .unwrap()
        .get(at(address))
        .map_or(CellValue::Empty, |c| c.value.clone())
}

fn formula(text: &str) -> CellValue {
    CellValue::Formula {
        formula: text.to_owned(),
        cached: None,
    }
}

/// A1:A3 = 1, 2, 3 and B1 = SUM(A1:A3) with no result yet.
fn book() -> Spreadsheet {
    let mut wb = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Data").unwrap();
    for (cell, n) in [("A1", 1.0), ("A2", 2.0), ("A3", 3.0)] {
        sheet.set(at(cell), CellValue::Number(n));
    }
    sheet.set(at("B1"), formula("SUM(A1:A3)"));
    wb.add_sheet(sheet).unwrap();
    wb
}

#[test]
fn values_pasted_over_themselves_turn_formulas_into_results() {
    let mut wb = book();
    let how = PasteSpecial {
        paste: Paste::Values,
        ..PasteSpecial::default()
    };
    paste_special(&mut wb, 0, area("A1:B3"), 0, area("A1"), &how).unwrap();
    assert_eq!(value(&wb, "B1"), CellValue::Number(6.0));
    assert_eq!(value(&wb, "A2"), CellValue::Number(2.0));
}

#[test]
fn a_transposed_formula_is_rewritten_for_where_it_lands() {
    let mut wb = book();
    wb.sheet_mut(0).unwrap().merges.push(area("A2:A3"));
    let how = PasteSpecial {
        transpose: true,
        ..PasteSpecial::default()
    };
    paste_special(&mut wb, 0, area("A1:B3"), 0, area("D1"), &how).unwrap();
    assert_eq!(value(&wb, "D1"), CellValue::Number(1.0));
    assert_eq!(value(&wb, "E1"), CellValue::Number(2.0));
    assert_eq!(value(&wb, "F1"), CellValue::Number(3.0));
    // B1 lands one column left and three rows down of where a plain copy
    // to D1 would put it: D2, and its range moves with it.
    assert_eq!(value(&wb, "D2"), formula("SUM(C2:C4)"));
    assert!(wb.sheet(0).unwrap().merges.contains(&area("E1:F1")));
}

#[test]
fn skip_blanks_leaves_the_cells_under_empty_ones_alone() {
    let mut wb = book();
    let sheet = wb.sheet_mut(0).unwrap();
    for cell in ["D1", "D2", "D3"] {
        sheet.set(at(cell), CellValue::Text("keep".into()));
    }
    sheet.remove(at("A2"));
    let how = PasteSpecial {
        skip_blanks: true,
        ..PasteSpecial::default()
    };
    paste_special(&mut wb, 0, area("A1:A3"), 0, area("D1"), &how).unwrap();
    assert_eq!(value(&wb, "D1"), CellValue::Number(1.0));
    assert_eq!(value(&wb, "D2"), CellValue::Text("keep".into()));
    assert_eq!(value(&wb, "D3"), CellValue::Number(3.0));
}

#[test]
fn a_column_multiplies_a_column() {
    let mut wb = book();
    let sheet = wb.sheet_mut(0).unwrap();
    for cell in ["C1", "C2", "C3"] {
        sheet.set(at(cell), CellValue::Number(10.0));
    }
    let how = PasteSpecial {
        paste: Paste::Values,
        operation: PasteOperation::Multiply,
        ..PasteSpecial::default()
    };
    paste_special(&mut wb, 0, area("A1:A3"), 0, area("C1"), &how).unwrap();
    assert_eq!(value(&wb, "C1"), CellValue::Number(10.0));
    assert_eq!(value(&wb, "C3"), CellValue::Number(30.0));
}

#[test]
fn one_cell_pasted_over_an_area_reaches_every_cell() {
    let mut wb = book();
    wb.sheet_mut(0)
        .unwrap()
        .set(at("E1"), CellValue::Number(1.1));
    let how = PasteSpecial {
        paste: Paste::Values,
        operation: PasteOperation::Multiply,
        ..PasteSpecial::default()
    };
    paste_special(&mut wb, 0, area("E1"), 0, area("A1:A3"), &how).unwrap();
    assert_eq!(value(&wb, "A3"), CellValue::Number(3.0 * 1.1));
    // A formula under the paste is multiplied in its text.
    paste_special(&mut wb, 0, area("E1"), 0, area("B1"), &how).unwrap();
    assert_eq!(value(&wb, "B1"), formula("(SUM(A1:A3))*1.1"));
}

#[test]
fn values_and_number_formats_keep_the_rest_of_the_style_under() {
    let mut wb = book();
    let percent = wb.styles.intern(Style {
        number_format: NumberFormat::Builtin(9),
        ..Style::default()
    });
    let mut bold = Style::default();
    bold.font.bold = true;
    let bold = wb.styles.intern(bold);
    let sheet = wb.sheet_mut(0).unwrap();
    sheet.entry(at("A1")).style = percent;
    sheet.set(at("D1"), CellValue::Text("old".into()));
    sheet.entry(at("D1")).style = bold;
    let how = PasteSpecial {
        paste: Paste::ValuesAndNumberFormats,
        ..PasteSpecial::default()
    };
    paste_special(&mut wb, 0, area("A1:A1"), 0, area("D1"), &how).unwrap();
    let cell = wb.sheet(0).unwrap().get(at("D1")).unwrap();
    assert_eq!(cell.value, CellValue::Number(1.0));
    let style = wb.styles.get(cell.style).unwrap();
    assert!(style.font.bold);
    assert_eq!(style.number_format, NumberFormat::Builtin(9));
}

#[test]
fn formats_leave_the_content_under() {
    let mut wb = book();
    let mut bold = Style::default();
    bold.font.bold = true;
    let bold = wb.styles.intern(bold);
    wb.sheet_mut(0).unwrap().entry(at("A1")).style = bold;
    wb.sheet_mut(0)
        .unwrap()
        .set(at("D1"), CellValue::Text("old".into()));
    let how = PasteSpecial {
        paste: Paste::Formats,
        ..PasteSpecial::default()
    };
    paste_special(&mut wb, 0, area("A1:A1"), 0, area("D1"), &how).unwrap();
    let cell = wb.sheet(0).unwrap().get(at("D1")).unwrap();
    assert_eq!(cell.value, CellValue::Text("old".into()));
    assert_eq!(cell.style, bold);
}
