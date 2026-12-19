//! Copying a sheet: the copy reads itself, the rest of the workbook keeps
//! reading the original, and the objects on it get parts of their own.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::coordinate::CellRef;
use excelerate::edit::copy_sheet;
use excelerate::model::{CellValue, DefinedName, Spreadsheet, Worksheet};
use excelerate::reader::xlsx::{read_xlsx, read_xlsx_from};
use excelerate::writer::xlsx::write_xlsx_to;
use std::io::Cursor;

fn at(address: &str) -> CellRef {
    CellRef::parse(address).unwrap()
}

fn formula(book: &Spreadsheet, sheet: usize, address: &str) -> String {
    match book
        .sheet(sheet)
        .unwrap()
        .get(at(address))
        .map(|c| &c.value)
    {
        Some(CellValue::Formula { formula, .. }) => formula.clone(),
        other => panic!("{address}: {other:?}"),
    }
}

fn cycle(book: &Spreadsheet) -> Spreadsheet {
    let mut buf = Vec::new();
    write_xlsx_to(book, Cursor::new(&mut buf)).unwrap();
    read_xlsx_from(Cursor::new(buf)).unwrap()
}

fn formula_cell(text: &str, cached: f64) -> CellValue {
    CellValue::Formula {
        formula: text.to_owned(),
        cached: Some(Box::new(CellValue::Number(cached))),
    }
}

/// `Data` with numbers and formulas over itself, and `Report` reading it.
fn book() -> Spreadsheet {
    let mut wb = Spreadsheet::empty();
    let mut data = Worksheet::new("Data").unwrap();
    data.set(at("A1"), CellValue::Number(2.0));
    data.set(at("B1"), formula_cell("A1*2", 4.0));
    data.set(at("C1"), formula_cell("Data!A1+Report!A1", 3.0));
    data.view.tab_selected = true;
    let mut report = Worksheet::new("Report").unwrap();
    report.set(at("A1"), formula_cell("Data!A1", 2.0));
    wb.add_sheet(data).unwrap();
    wb.add_sheet(report).unwrap();
    wb
}

#[test]
fn the_copy_reads_itself_and_the_rest_reads_the_original() {
    let mut wb = book();
    let index = copy_sheet(&mut wb, 0, "Data (2)").unwrap();
    assert_eq!(index, 2);
    assert_eq!(wb.sheet(2).unwrap().title(), "Data (2)");
    assert_eq!(formula(&wb, 2, "B1"), "A1*2");
    assert_eq!(formula(&wb, 2, "C1"), "'Data (2)'!A1+Report!A1");
    assert_eq!(formula(&wb, 0, "C1"), "Data!A1+Report!A1");
    assert_eq!(formula(&wb, 1, "A1"), "Data!A1");
    // The copy holds the same values, so the results it carries still stand.
    assert!(matches!(
        wb.sheet(2).unwrap().get(at("C1")).map(|c| &c.value),
        Some(CellValue::Formula {
            cached: Some(_),
            ..
        })
    ));
    assert!(!wb.sheet(2).unwrap().view.tab_selected);
}

#[test]
fn a_taken_title_or_missing_sheet_changes_nothing() {
    let mut wb = book();
    assert!(copy_sheet(&mut wb, 0, "report").is_err());
    assert!(copy_sheet(&mut wb, 9, "New").is_err());
    assert!(copy_sheet(&mut wb, 0, "bad/name").is_err());
    assert_eq!(wb.sheets().len(), 2);
}

#[test]
fn names_of_the_sheet_and_names_into_it_get_twins_on_the_copy() {
    let mut wb = book();
    wb.defined_names = vec![
        DefinedName {
            name: "Rate".into(),
            sheet: Some(0),
            formula: "Data!$A$1".into(),
            hidden: false,
            comment: None,
        },
        DefinedName {
            name: "Total".into(),
            sheet: None,
            formula: "Data!$B$1".into(),
            hidden: false,
            comment: None,
        },
        DefinedName {
            name: "Elsewhere".into(),
            sheet: None,
            formula: "Report!$A$1".into(),
            hidden: false,
            comment: None,
        },
    ];
    copy_sheet(&mut wb, 0, "Copy").unwrap();
    let on_copy: Vec<(&str, &str)> = wb
        .defined_names
        .iter()
        .filter(|n| n.sheet == Some(2))
        .map(|n| (n.name.as_str(), n.formula.as_str()))
        .collect();
    assert_eq!(on_copy, [("Rate", "Copy!$A$1"), ("Total", "Copy!$B$1")]);
    assert_eq!(wb.defined_names.len(), 5);
}

#[test]
fn a_copied_table_takes_a_free_name_and_the_formulas_follow() {
    let mut wb = read_xlsx("tests/fixtures/table.xlsx").unwrap();
    let old = wb.sheet(0).unwrap().tables[0].display_name.clone();
    let range = wb.sheet(0).unwrap().tables[0].range;
    let column = wb.sheet(0).unwrap().tables[0].columns[0].name.clone();
    let below = CellRef::new(
        range.start.col,
        excelerate::Row::new(range.end.row.index() + 2).unwrap(),
    );
    wb.sheet_mut(0).unwrap().set(
        below,
        CellValue::Formula {
            formula: format!("COUNTA({old}[{column}])"),
            cached: None,
        },
    );
    copy_sheet(&mut wb, 0, "Copy").unwrap();
    let copied = &wb.sheet(1).unwrap().tables[0];
    assert_ne!(copied.display_name, old);
    assert_ne!(copied.id, wb.sheet(0).unwrap().tables[0].id);
    let new = copied.display_name.clone();
    assert_eq!(
        formula(&wb, 1, &below.to_string()),
        format!("COUNTA({new}[{column}])")
    );
    assert_eq!(
        formula(&wb, 0, &below.to_string()),
        format!("COUNTA({old}[{column}])")
    );
    let back = cycle(&wb);
    assert_eq!(back.sheet(1).unwrap().tables[0].display_name, new);
}

/// Every object of the sheet survives a copy and a write, on parts of its
/// own.
#[test]
fn objects_on_the_sheet_get_parts_of_their_own() {
    for fixture in ["chart", "pictures", "shapes", "pivot"] {
        let mut wb = read_xlsx(format!("tests/fixtures/{fixture}.xlsx")).unwrap();
        let title = wb.sheet(0).unwrap().title().to_owned();
        copy_sheet(&mut wb, 0, "Copy").unwrap();
        let (original, copy) = (wb.sheet(0).unwrap(), wb.sheet(1).unwrap());
        for attached in &copy.attachments {
            if attached.role() != "image" && attached.role() != "pivotCacheDefinition" {
                assert!(
                    !original.attachments.contains(attached),
                    "{fixture}: {attached:?} is shared"
                );
            }
        }
        let back = cycle(&wb);
        let (a, b) = (back.sheet(0).unwrap(), back.sheet(1).unwrap());
        assert_eq!(a.charts.len(), b.charts.len(), "{fixture}");
        assert_eq!(a.images.len(), b.images.len(), "{fixture}");
        assert_eq!(a.shapes.len(), b.shapes.len(), "{fixture}");
        assert_eq!(a.pivot_tables.len(), b.pivot_tables.len(), "{fixture}");
        // A chart on the copy draws the copy's cells.
        for (x, y) in a.charts.iter().zip(&b.charts) {
            for (fx, fy) in values(x).iter().zip(values(y)) {
                assert_eq!(fy.replace("Copy!", &format!("{title}!")), *fx, "{fixture}");
            }
        }
    }
}

/// The formula each series of a chart reads its values from.
fn values(chart: &excelerate::model::chart::Chart) -> Vec<String> {
    use excelerate::model::chart::DataSource;
    chart
        .plots
        .iter()
        .flat_map(|p| &p.series)
        .filter_map(|s| match &s.values {
            Some(DataSource::Numbers { formula, .. } | DataSource::Strings { formula, .. }) => {
                formula.clone()
            }
            _ => None,
        })
        .collect()
}
