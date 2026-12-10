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

/// A one-sheet book with a dynamic array formula at `anchor`, its area as
/// `area` says it was last time.
fn spilling(formula: &str, anchor: &str, area: &str) -> Spreadsheet {
    let mut sheet = Worksheet::new("S").unwrap();
    let at = CellRef::parse(anchor).unwrap();
    sheet.set(at, CellValue::formula(formula));
    sheet.array_formulas.push(Range::parse(area).unwrap());
    sheet.dynamic_arrays.insert(at);
    let mut book = Spreadsheet::empty();
    book.add_sheet(sheet).unwrap();
    book
}

fn recalc(book: &mut Spreadsheet) {
    excelerate::formula::eval::recalculate(book, None, &excelerate::progress::Options::default());
}

fn shown(book: &Spreadsheet, cell: &str) -> String {
    book.formatted(0, CellRef::parse(cell).unwrap())
}

fn area(book: &Spreadsheet) -> String {
    book.sheets()[0].array_formulas[0].to_string()
}

#[test]
fn a_spill_grows_to_the_size_of_the_answer() {
    let mut book = spilling("SEQUENCE(3,2)", "A1", "A1");
    recalc(&mut book);
    assert_eq!(area(&book), "A1:B3");
    assert_eq!(shown(&book, "A1"), "1");
    assert_eq!(shown(&book, "B3"), "6");
}

#[test]
fn a_spill_that_shrinks_leaves_its_old_cells_empty() {
    let mut book = spilling("SEQUENCE(2)", "A1", "A1:A5");
    // What the spill left in its cells last time.
    for row in 2..=5 {
        let cell = CellRef::from_row_col(row, 1).unwrap();
        book.sheet_mut(0).unwrap().entry(cell).value = CellValue::Number(99.0);
    }
    recalc(&mut book);
    assert_eq!(area(&book), "A1:A2");
    assert_eq!(shown(&book, "A2"), "2");
    assert_eq!(shown(&book, "A3"), "");
    assert_eq!(shown(&book, "A5"), "");
}

#[test]
fn a_cell_in_the_way_is_a_spill_error() {
    let mut book = spilling("SEQUENCE(3)", "A1", "A1");
    book.sheet_mut(0).unwrap().set(at!("A3"), "in the way");
    recalc(&mut book);
    assert_eq!(shown(&book, "A1"), "#SPILL!");
    assert_eq!(area(&book), "A1:A1");
    assert_eq!(shown(&book, "A2"), "");
    assert_eq!(shown(&book, "A3"), "in the way");

    // Clear the way and it spills.
    book.sheet_mut(0).unwrap().set(at!("A3"), CellValue::Empty);
    recalc(&mut book);
    assert_eq!(area(&book), "A1:A3");
    assert_eq!(shown(&book, "A3"), "3");
}

#[test]
fn a_merge_or_the_sheet_edge_is_a_spill_error() {
    let mut book = spilling("SEQUENCE(1,3)", "A1", "A1");
    book.sheet_mut(0)
        .unwrap()
        .merges
        .push(Range::parse("C1:D1").unwrap());
    recalc(&mut book);
    assert_eq!(shown(&book, "A1"), "#SPILL!");

    let mut book = spilling("SEQUENCE(3)", "A1048575", "A1048575");
    recalc(&mut book);
    assert_eq!(shown(&book, "A1048575"), "#SPILL!");
}

#[test]
fn what_reads_a_newly_covered_cell_is_computed_again() {
    // C1 reads a cell that holds nothing until the spill reaches it.
    let mut book = spilling("SEQUENCE(3)", "A1", "A1");
    let sheet = book.sheet_mut(0).unwrap();
    sheet.set(at!("C1"), CellValue::formula("A3*10"));
    sheet.set(at!("C2"), CellValue::formula("SUM(A1#)"));
    recalc(&mut book);
    assert_eq!(shown(&book, "C1"), "30");
    assert_eq!(shown(&book, "C2"), "6");
}

#[test]
fn an_edit_resizes_the_spill_of_what_reads_it() {
    let mut book = spilling("SEQUENCE(B1)", "A1", "A1");
    let sheet = book.sheet_mut(0).unwrap();
    sheet.set(at!("B1"), 2.0);
    sheet.set(at!("C1"), CellValue::formula("COUNT(A1:A10)"));
    recalc(&mut book);
    assert_eq!(area(&book), "A1:A2");
    assert_eq!(shown(&book, "C1"), "2");

    let deps = excelerate::formula::eval::Dependencies::of(&book);
    book.sheet_mut(0).unwrap().set(at!("B1"), 4.0);
    deps.recalculate_from(&mut book, &[(0, at!("B1"))]);
    assert_eq!(area(&book), "A1:A4");
    assert_eq!(shown(&book, "A4"), "4");
    assert_eq!(shown(&book, "C1"), "4");
}

#[test]
fn recalculating_the_excel_file_changes_nothing() {
    let mut book = reader::read(FIXTURE).unwrap();
    let before: Vec<(String, Vec<String>)> = (0..2)
        .map(|s| {
            let sheet = &book.sheets()[s];
            let areas = sheet
                .array_formulas
                .iter()
                .map(ToString::to_string)
                .collect();
            let cells = sheet.iter().map(|(at, _)| book.formatted(s, at)).collect();
            (areas, cells)
        })
        .map(|(a, c): (Vec<String>, Vec<String>)| (a.join(" "), c))
        .collect();
    recalc(&mut book);
    for (s, (areas, cells)) in before.iter().enumerate() {
        let sheet = &book.sheets()[s];
        let now: Vec<String> = sheet
            .array_formulas
            .iter()
            .map(ToString::to_string)
            .collect();
        assert_eq!(&now.join(" "), areas);
        let now: Vec<String> = sheet.iter().map(|(at, _)| book.formatted(s, at)).collect();
        assert_eq!(&now, cells, "sheet {s}");
    }
}

#[test]
fn formulas_typed_bare_are_written_the_way_excel_stores_them() {
    let excel = reader::read(FIXTURE).unwrap();
    let mut book = excel.clone();
    let mut typed = 0;
    for sheet in 0..book.sheets().len() {
        let cells: Vec<(CellRef, String)> = book.sheets()[sheet]
            .iter()
            .filter_map(|(at, c)| match &c.value {
                CellValue::Formula { formula, .. } => Some((at, formula.clone())),
                _ => None,
            })
            .collect();
        for (at, formula) in cells {
            // What a person types: no prefixes, `@` for SINGLE.
            let bare = formula
                .replace("_xlfn.SINGLE(C2:C8)", "@C2:C8")
                .replace("_xlfn.", "")
                .replace("_xlws.", "");
            typed += usize::from(bare != formula);
            book.sheet_mut(sheet)
                .unwrap()
                .set(at, CellValue::formula(&bare));
        }
    }
    assert_eq!(typed, 5);
    let back = reader::read_bytes(&written(&book), Some("x.xlsx")).unwrap();
    for sheet in 0..excel.sheets().len() {
        for (at, cell) in excel.sheets()[sheet].iter() {
            if let CellValue::Formula { formula, .. } = &cell.value {
                let ours = back.sheets()[sheet].get(at).map(|c| c.value.clone());
                assert!(
                    matches!(&ours, Some(CellValue::Formula { formula: f, .. }) if f == formula),
                    "{at}: {ours:?}, Excel wrote {formula}"
                );
            }
        }
    }
}

/// The workbook `examples/probe_dynamic.rs` writes, opened and saved by
/// Excel 365: every formula typed bare there came back understood.
const EXCEL_SAVED: &str = "tests/fixtures/dynarrays_spill.xlsx";

#[test]
fn excel_kept_every_formula_and_spill_we_wrote() {
    let book = reader::read(EXCEL_SAVED).unwrap();
    let spill = &book.sheets()[2];
    let areas: Vec<String> = spill
        .array_formulas
        .iter()
        .map(ToString::to_string)
        .collect();
    assert_eq!(
        areas,
        [
            "A2:A5", "C2:C4", "E2:E8", "G2:G4", "I2:J4", "L2:L4", "N2:N2", "P2:P2"
        ]
    );
    // Excel computed what this engine computed, NETWORKDAYS.INTL and
    // WORKDAY.INTL written bare included; column C holds our answers.
    for row in 2..=15 {
        let ours = book.formatted(1, CellRef::parse(&format!("C{row}")).unwrap());
        let excel = book.formatted(1, CellRef::parse(&format!("B{row}")).unwrap());
        assert_eq!(excel, ours, "row {row}");
    }
}

#[test]
fn a_blocked_spill_goes_out_without_a_value_and_comes_back_as_spill() {
    let mut book = reader::read(EXCEL_SAVED).unwrap();
    let n2 = at!("N2");
    // The cell says #VALUE!; its `vm` leads to the error in xl/richData,
    // where the two errors have structures with their keys in other orders.
    assert_eq!(book.formatted(2, n2), "#SPILL!");
    assert_eq!(book.formatted(2, at!("P2")), "#CALC!");
    recalc(&mut book);
    assert_eq!(book.formatted(2, n2), "#SPILL!");
    // Excel repairs a sheet whose cell says `#SPILL!`; it keeps that error in
    // xl/richData. Without a value Excel computes the cell itself.
    let xml = part(&written(&book), "xl/worksheets/sheet3.xml").unwrap();
    let cell = &xml[xml.find(r#"<c r="N2""#).unwrap()..];
    let cell = &cell[..cell.find("</c>").unwrap()];
    assert!(!cell.contains("<v>") && !cell.contains("t=\"e\""), "{cell}");
    assert!(cell.contains(r#"ref="N2""#), "{cell}");
}

#[test]
fn a_value_typed_into_a_spill_blocks_it() {
    let mut book = spilling("SEQUENCE(4)", "A1", "A1");
    recalc(&mut book);
    assert_eq!(area(&book), "A1:A4");

    // As in Excel: the spill goes, the typed value stays, #SPILL! on F9.
    book.sheet_mut(0).unwrap().set(at!("A3"), "моё");
    assert_eq!(area(&book), "A1:A1");
    assert_eq!(shown(&book, "A2"), "");
    assert_eq!(shown(&book, "A4"), "");
    recalc(&mut book);
    assert_eq!(shown(&book, "A1"), "#SPILL!");
    assert_eq!(shown(&book, "A3"), "моё");

    // Taken away again, it spills again.
    book.sheet_mut(0).unwrap().set(at!("A3"), CellValue::Empty);
    recalc(&mut book);
    assert_eq!(area(&book), "A1:A4");
    assert_eq!(shown(&book, "A3"), "3");
}

#[test]
fn clearing_a_spill_cell_or_writing_over_the_formula() {
    let mut book = spilling("SEQUENCE(3)", "A1", "A1");
    recalc(&mut book);
    // A spill cell cleared is still the spill.
    book.sheet_mut(0).unwrap().set(at!("A2"), CellValue::Empty);
    assert_eq!(area(&book), "A1:A3");
    // A new formula over the old one stays a dynamic array.
    book.sheet_mut(0)
        .unwrap()
        .set(at!("A1"), CellValue::formula("SEQUENCE(2)"));
    recalc(&mut book);
    assert_eq!(area(&book), "A1:A2");
    assert_eq!(shown(&book, "A3"), "");
    // A value over the formula takes the array and its spill away.
    book.sheet_mut(0).unwrap().set(at!("A1"), 7.0);
    let sheet = &book.sheets()[0];
    assert!(sheet.array_formulas.is_empty() && sheet.dynamic_arrays.is_empty());
    assert_eq!(shown(&book, "A2"), "");
}
