//! Dynamic arrays (Excel 365): a formula whose answer spills over as many
//! cells as it has. The fixture was saved by Excel for the web; its formulas
//! were typed in Excel, so the marks and the cached spills are Excel's own.

// Tests assert on known-good values; a panic there is the failure report.
#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use std::collections::BTreeSet;
use std::io::{Cursor, Read};

use excelerate::edit;
use excelerate::formula::eval::{Engine, Origin};
use excelerate::formula::value::Value;
use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::writer::write_xlsx_to;
use excelerate::{CellRef, Range, Row, at, reader};

const FIXTURE: &str = "tests/fixtures/dynarrays_1.xlsx";

fn anchors(book: &Spreadsheet, sheet: usize) -> BTreeSet<CellRef> {
    book.sheets()[sheet].dynamic_arrays.clone()
}

fn set(cells: &[&str]) -> BTreeSet<CellRef> {
    cells.iter().map(|c| CellRef::parse(c).unwrap()).collect()
}

fn written(book: &Spreadsheet) -> Vec<u8> {
    let mut out = Vec::new();
    write_xlsx_to(book, Cursor::new(&mut out)).unwrap();
    out
}

fn part(package: &[u8], name: &str) -> Option<String> {
    let mut zip = zip::ZipArchive::new(Cursor::new(package)).unwrap();
    let mut file = zip.by_name(name).ok()?;
    let mut text = String::new();
    file.read_to_string(&mut text).unwrap();
    Some(text)
}

#[test]
fn excel_marks_are_read_as_dynamic_arrays() {
    let book = reader::read(FIXTURE).unwrap();
    assert_eq!(anchors(&book, 0), set(&["E2", "G2", "I2"]));
    assert_eq!(anchors(&book, 1), set(&["A2", "C2"]));
    // The areas are the spills Excel stored, as for any array formula.
    let areas: Vec<String> = book.sheets()[1]
        .array_formulas
        .iter()
        .map(ToString::to_string)
        .collect();
    assert_eq!(areas, ["A2:A11", "C2:F6"]);
}

#[test]
fn a_rewritten_book_keeps_its_formulas_dynamic() {
    let book = reader::read(FIXTURE).unwrap();
    let bytes = written(&book);
    let sheet = part(&bytes, "xl/worksheets/sheet2.xml").unwrap();
    assert!(
        sheet.contains(r#"<c r="C2" cm="1"><f t="array" ref="C2:F6">"#),
        "{sheet}"
    );
    let again = reader::read_bytes(&bytes, None).unwrap();
    assert_eq!(anchors(&again, 0), anchors(&book, 0));
    assert_eq!(anchors(&again, 1), anchors(&book, 1));
}

#[test]
fn a_new_dynamic_array_brings_the_metadata_part() {
    let mut sheet = Worksheet::new("S").unwrap();
    sheet.set(at!("A1"), CellValue::formula("_xlfn.SEQUENCE(3)"));
    sheet.array_formulas.push(Range::parse("A1:A3").unwrap());
    sheet.dynamic_arrays.insert(at!("A1"));
    let mut book = Spreadsheet::empty();
    book.add_sheet(sheet).unwrap();

    let bytes = written(&book);
    assert!(part(&bytes, "xl/metadata.xml").is_some());
    let types = part(&bytes, "[Content_Types].xml").unwrap();
    assert!(types.contains("sheetMetadata+xml"), "{types}");
    let rels = part(&bytes, "xl/_rels/workbook.xml.rels").unwrap();
    assert!(rels.contains("/sheetMetadata"), "{rels}");
    let again = reader::read_bytes(&bytes, None).unwrap();
    assert_eq!(anchors(&again, 0), set(&["A1"]));
}

#[test]
fn a_book_without_dynamic_arrays_gets_no_metadata_part() {
    let mut book = Spreadsheet::empty();
    book.add_sheet(Worksheet::new("S").unwrap()).unwrap();
    assert!(part(&written(&book), "xl/metadata.xml").is_none());
}

#[test]
fn the_mark_moves_with_its_area() {
    let mut book = reader::read(FIXTURE).unwrap();
    // One row above everything on the second sheet.
    edit::insert_rows(&mut book, 1, Row::new(0).unwrap(), 1).unwrap();
    assert_eq!(anchors(&book, 1), set(&["A3", "C3"]));
    // Removing the row a spill starts on takes the array, and the mark, away.
    edit::remove_rows(&mut book, 1, Row::new(2).unwrap(), 1).unwrap();
    assert!(anchors(&book, 1).is_empty());
}

#[test]
fn the_formulas_excel_spilled_give_the_same_arrays() {
    let book = reader::read(FIXTURE).unwrap();
    let mut engine = Engine::new(&book);
    let column = |value: Value| -> Vec<String> {
        let Value::Array(rows) = value else {
            panic!("not an array: {value:?}")
        };
        rows.iter()
            .map(|row| match &row[0] {
                Value::Text(t) => t.clone(),
                Value::Number(n) => n.to_string(),
                other => format!("{other:?}"),
            })
            .collect()
    };
    // What Excel stored over each spill, top to bottom.
    let stored = |sheet: usize, area: &str| -> Vec<String> {
        Range::parse(area)
            .unwrap()
            .cells()
            .map(|at| book.formatted(sheet, at))
            .collect()
    };
    for (anchor, area) in [("E2", "E2:E3"), ("G2", "G2:G8"), ("I2", "I2:I8")] {
        let at = CellRef::parse(anchor).unwrap();
        let Some(CellValue::Formula { formula, .. }) = book.sheets()[0].get(at).map(|c| &c.value)
        else {
            panic!("no formula in {anchor}")
        };
        let ours = column(engine.eval(Origin::new(0, at), formula));
        assert_eq!(ours, stored(0, area), "{anchor}: {formula}");
    }
    // `@` in I2 is the cell of the range on row 2, and Excel shows it so.
    let at = Origin::new(0, at!("I2"));
    assert!(matches!(engine.eval(at, "@C2:C8"), Value::Text(t) if &*t == "Москва"));
}
