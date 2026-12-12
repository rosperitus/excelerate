//! Writing xlsb, checked by reading the file back. The reader was checked
//! against Excel's own xlsb (`tests/xlsb.rs`), so what it reads back is what
//! Excel would.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::model::{
    CellValue, DefinedName, Pane, PanePosition, PaneState, SheetVisibility, Spreadsheet, TextRun,
    Worksheet,
};
use excelerate::reader::xlsb::read_xlsb_from;
use excelerate::style::{Color, DiffFont, NumberFormat, Pattern, Style};
use excelerate::writer::xlsb::write_xlsb_to;
use excelerate::{CellRef, Range};
use std::io::Cursor;

fn rewrite(book: &Spreadsheet) -> Spreadsheet {
    let mut bytes = Cursor::new(Vec::new());
    write_xlsb_to(book, &mut bytes).unwrap();
    read_xlsb_from(Cursor::new(bytes.into_inner())).unwrap()
}

fn at(text: &str) -> CellRef {
    CellRef::parse(text).unwrap()
}

#[test]
fn values_formulas_and_names_survive_a_round_trip() {
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Данные 2").unwrap()).unwrap();
    book.defined_names.push(DefinedName {
        name: "Rate".to_owned(),
        sheet: None,
        formula: "'Данные 2'!$B$2".to_owned(),
        hidden: false,
        comment: None,
    });
    let sheet = book.sheet_mut(0).unwrap();
    sheet.set(at("A1"), CellValue::Number(2.5));
    sheet.set(at("A2"), CellValue::Bool(true));
    sheet.set(at("A3"), CellValue::Text("привет".into()));
    sheet.set(
        at("A4"),
        CellValue::Error(excelerate::error::CellError::Div0),
    );
    let formulas = [
        ("B1", "A1*2+Rate"),
        ("B2", "SUM('Данные 2'!A1:B3,$A$1)"),
        ("B3", "IF(A2,\"да\",\"нет\")"),
        ("B4", "IFERROR(A4,0)"),
        ("B5", "XLOOKUP(A1,A1:A3,A1:A3)"),
        ("B6", "SUM({1,2;3,4})"),
        ("B7", "COUNTIFS(A1:A3,\">1\")"),
    ];
    for (cell, formula) in formulas {
        sheet.set(
            at(cell),
            CellValue::Formula {
                formula: formula.into(),
                cached: None,
            },
        );
    }
    book.sheet_mut(1)
        .unwrap()
        .set(at("B2"), CellValue::Number(10.0));

    let back = rewrite(&book);
    let sheet = &back.sheets()[0];
    assert_eq!(back.sheets()[1].title(), "Данные 2");
    assert_eq!(back.defined_names[0].formula, "'Данные 2'!$B$2");
    assert_eq!(sheet.get(at("A1")).unwrap().value, CellValue::Number(2.5));
    assert_eq!(sheet.get(at("A2")).unwrap().value, CellValue::Bool(true));
    assert_eq!(
        sheet.get(at("A3")).unwrap().value,
        CellValue::Text("привет".into())
    );
    assert_eq!(
        sheet.get(at("A4")).unwrap().value,
        CellValue::Error(excelerate::error::CellError::Div0)
    );
    for (cell, formula) in formulas {
        let CellValue::Formula {
            formula: read,
            cached,
        } = &sheet.get(at(cell)).unwrap().value
        else {
            panic!("{cell} is no longer a formula");
        };
        assert_eq!(read.replace("_xlfn.", ""), formula, "{cell}");
        assert!(cached.is_some(), "{cell} lost its cached result");
    }
    let CellValue::Formula { cached, .. } = &sheet.get(at("B1")).unwrap().value else {
        unreachable!()
    };
    assert_eq!(cached.as_deref(), Some(&CellValue::Number(15.0)));
}

#[test]
fn an_array_formula_keeps_its_area() {
    let mut book = Spreadsheet::new();
    let sheet = book.sheet_mut(0).unwrap();
    for row in 1..=3 {
        sheet
            .set_at(row, 1, CellValue::Number(f64::from(row)))
            .unwrap();
    }
    sheet.set(
        at("B1"),
        CellValue::Formula {
            formula: "A1:A3*2".into(),
            cached: Some(Box::new(CellValue::Number(2.0))),
        },
    );
    sheet.set(at("B2"), CellValue::Number(4.0));
    sheet.set(at("B3"), CellValue::Number(6.0));
    sheet.array_formulas.push(Range::parse("B1:B3").unwrap());

    let back = rewrite(&book);
    let sheet = &back.sheets()[0];
    assert_eq!(sheet.array_formulas, vec![Range::parse("B1:B3").unwrap()]);
    assert_eq!(sheet.get(at("B3")).unwrap().value, CellValue::Number(6.0));
}

#[test]
fn styles_and_rich_text_survive_a_round_trip() {
    let mut book = Spreadsheet::new();
    let mut style = Style::default();
    style.font.bold = true;
    style.font.color = Color::Theme {
        id: 4,
        tint: -249_977,
    };
    style.fill.pattern = Pattern::Named("solid");
    style.fill.foreground = Color::Argb(0xFFFF_C000);
    style.number_format = NumberFormat::Custom("0.000%".into());
    style.alignment.indent = 2;
    let id = book.styles.intern(style.clone());
    let sheet = book.sheet_mut(0).unwrap();
    sheet.set_styled(at("C3"), CellValue::Number(0.5), id);
    sheet.set(
        at("C4"),
        CellValue::RichText(vec![
            TextRun {
                text: "обычный ".into(),
                font: None,
            },
            TextRun {
                text: "жирный".into(),
                font: Some(DiffFont {
                    bold: Some(true),
                    ..DiffFont::default()
                }),
            },
        ]),
    );

    let back = rewrite(&book);
    let cell = back.sheets()[0].get(at("C3")).unwrap();
    let read = back.styles.get(cell.style).unwrap();
    assert!(read.font.bold);
    assert_eq!(read.font.color, style.font.color);
    assert_eq!(read.fill.foreground, style.fill.foreground);
    assert_eq!(read.number_format, style.number_format);
    assert_eq!(read.alignment.indent, 2);
    let CellValue::RichText(runs) = &back.sheets()[0].get(at("C4")).unwrap().value else {
        panic!("the rich text came back plain");
    };
    assert_eq!(runs.len(), 2);
    assert_eq!(runs[1].text, "жирный");
    assert_eq!(runs[1].font.as_ref().unwrap().bold, Some(true));
}

#[test]
fn the_sheet_furniture_survives_a_round_trip() {
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Скрытый").unwrap()).unwrap();
    book.sheet_mut(1).unwrap().visibility = SheetVisibility::Hidden;
    let sheet = book.sheet_mut(0).unwrap();
    sheet.set(at("A1"), CellValue::Number(1.0));
    sheet.merges.push(Range::parse("B2:D3").unwrap());
    sheet.view.zoom_scale = Some(80);
    sheet.view.show_grid_lines = false;
    sheet.view.pane = Some(Pane {
        x_split: 1,
        y_split: 2,
        top_left_cell: Some(at("B3")),
        active_pane: PanePosition::BottomRight,
        state: PaneState::Frozen,
    });
    sheet.set_column_width(excelerate::Col::new(2).unwrap(), Some(20.0));
    sheet.set_row_height(excelerate::Row::new(4).unwrap(), Some(30.0));

    let back = rewrite(&book);
    let (sheet, theirs) = (&back.sheets()[0], &book.sheets()[0]);
    assert_eq!(back.sheets()[1].visibility, SheetVisibility::Hidden);
    assert_eq!(sheet.merges, theirs.merges);
    assert_eq!(sheet.view.zoom_scale, Some(80));
    assert!(!sheet.view.show_grid_lines);
    assert_eq!(sheet.view.pane, theirs.view.pane);
    assert_eq!(
        sheet.column_width(excelerate::Col::new(2).unwrap()),
        Some(20.0)
    );
    assert_eq!(
        sheet
            .rows
            .get(&excelerate::Row::new(4).unwrap())
            .unwrap()
            .height,
        Some(30.0)
    );
}
