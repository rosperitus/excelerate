//! xls beyond values: cell formats, formulas and the round trip through our
//! own writer.
//!
//! `fixtures/styles.xls` is written by the Python `xlwt` package, not by us;
//! every expectation beside it is what `xlrd` (a reader written independently
//! of both) printed for the same file.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::CellRef;
use excelerate::model::Spreadsheet;
use excelerate::reader::xls::read_xls_from;
use excelerate::style::{
    BorderStyle, Color, DiagonalDirection, HorizontalAlign, Pattern, ProtectionState, Script,
    Style, Underline, VerticalAlign,
};
use excelerate::writer::xls::write_xls_to;

fn open(name: &str) -> Spreadsheet {
    let path = format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"));
    read_xls_from(&std::fs::read(path).unwrap()).unwrap()
}

fn rewrite(book: &Spreadsheet) -> Spreadsheet {
    let mut bytes = Vec::new();
    write_xls_to(book, &mut bytes).unwrap();
    read_xls_from(&bytes).unwrap()
}

fn style<'a>(book: &'a Spreadsheet, at: &str) -> &'a Style {
    let cell = book.sheets()[0].get(CellRef::parse(at).unwrap()).unwrap();
    book.styles.get(cell.style).unwrap()
}

fn rgb(value: u32) -> Color {
    Color::Argb(0xFF00_0000 | value)
}

/// Checks every style of the fixture, so a writer can be held to the same.
fn assert_fixture_styles(book: &Spreadsheet) {
    let bold = style(book, "A1");
    assert_eq!(bold.font.name, "Arial");
    assert!(bold.font.bold);
    assert_eq!(bold.font.size, 1400, "280 twips is 14pt");
    assert_eq!(bold.font.color, rgb(0xFF_0000));

    let italic = style(book, "A2");
    assert_eq!(italic.font.name, "Times New Roman");
    assert!(italic.font.italic && italic.font.strike && !italic.font.bold);
    assert_eq!(italic.font.underline, Underline::Double);
    assert_eq!(italic.font.color, Color::Auto, "the system text colour");

    assert_eq!(style(book, "A3").font.script, Script::Superscript);

    let fill = &style(book, "A4").fill;
    assert_eq!(fill.pattern, Pattern::Solid);
    assert_eq!(fill.foreground, rgb(0xFF_FF00));

    let hatch = &style(book, "A5").fill;
    assert_eq!(hatch.pattern, Pattern::parse("lightHorizontal"));
    assert_eq!(hatch.foreground, rgb(0x00_00FF));
    assert_eq!(hatch.background, rgb(0xFF_FFFF));

    let borders = &style(book, "A6").borders;
    assert_eq!(borders.left.style, BorderStyle::parse("thin"));
    assert_eq!(borders.right.style, BorderStyle::parse("medium"));
    assert_eq!(borders.top.style, BorderStyle::parse("dashed"));
    assert_eq!(borders.bottom.style, BorderStyle::parse("double"));
    assert_eq!(borders.left.color, rgb(0xFF_0000));
    assert_eq!(borders.bottom.color, rgb(0x00_00FF));

    let align = &style(book, "A7").alignment;
    assert_eq!(align.horizontal, HorizontalAlign::Center);
    assert_eq!(align.vertical, VerticalAlign::Top);
    assert!(align.wrap_text);
    assert_eq!(align.text_rotation, 45);

    // The file redefines palette entry 0x21; the colour is the one it wrote.
    assert_eq!(style(book, "A8").fill.foreground, rgb(0x12_3456));

    let protection = style(book, "A9").protection;
    assert_eq!(protection.locked, ProtectionState::Off);
    assert_eq!(protection.hidden, ProtectionState::On);
    assert_eq!(
        style(book, "A1").protection.locked,
        ProtectionState::Inherit
    );

    let diagonal = &style(book, "A10").borders;
    assert_eq!(diagonal.diagonal_direction, DiagonalDirection::Down);
    assert_eq!(diagonal.diagonal.style, BorderStyle::parse("thin"));
    assert_eq!(diagonal.diagonal.color, rgb(0x00_8000));
}

#[test]
fn cell_formats_read_as_another_reader_sees_them() {
    assert_fixture_styles(&open("styles.xls"));
}

#[test]
fn cell_formats_survive_our_writer() {
    assert_fixture_styles(&rewrite(&open("styles.xls")));
}

/// A workbook from xlsx names colours the default palette lacks, and more of
/// them than one palette holds. The first ones get exact entries; the rest
/// get the nearest.
#[test]
fn colours_outside_the_palette_take_free_entries() {
    let mut book = Spreadsheet::new();
    let mut ids = Vec::new();
    for i in 0..60u32 {
        let mut grey = Style::default();
        grey.fill.pattern = Pattern::Solid;
        // Sixty greys a step apart, none of them in the default palette
        // except by accident.
        grey.fill.foreground = rgb(0x01_0101 * (i * 4 + 1));
        ids.push(book.styles.intern(grey));
    }
    let sheet = book.sheet_mut(0).unwrap();
    for (row, id) in ids.iter().enumerate() {
        let cell = sheet.entry(CellRef::parse(&format!("A{}", row + 1)).unwrap());
        cell.value = excelerate::model::CellValue::Number(1.0);
        cell.style = *id;
    }
    let back = rewrite(&book);
    let exact = (1..=60)
        .filter(|row| {
            let wanted = rgb(0x01_0101 * ((row - 1) * 4 + 1));
            style(&back, &format!("A{row}")).fill.foreground == wanted
        })
        .count();
    assert!(exact >= 56, "only {exact} of 60 colours came back exactly");
    let last = &style(&back, "A60").fill.foreground;
    let Color::Argb(argb) = last else {
        panic!("{last:?}")
    };
    let grey = argb & 0xFF;
    assert!(grey.abs_diff(237) <= 16, "the nearest grey, got {grey}");
}

#[test]
fn a_theme_colour_is_written_as_the_colour_it_shows() {
    let mut book = Spreadsheet::new();
    let mut accent = Style::default();
    // Accent 1 of the default Office theme.
    accent.font.color = Color::Theme { id: 4, tint: 0 };
    let id = book.styles.intern(accent);
    let cell = book
        .sheet_mut(0)
        .unwrap()
        .entry(CellRef::parse("A1").unwrap());
    cell.value = excelerate::model::CellValue::text("x");
    cell.style = id;
    assert_eq!(style(&rewrite(&book), "A1").font.color, rgb(0x44_72C4));
}

/// `fixtures/formulas.xls` is written by `xlwt`, whose formula compiler is
/// independent of ours: column A holds the text it was given and column B
/// the tokens it compiled from that text. Every one has to come back as the
/// text it started from.
#[test]
fn formulas_decompile_to_the_text_they_were_compiled_from() {
    let book = open("formulas.xls");
    let sheet = &book.sheets()[0];
    let mut checked = 0;
    for row in 4..=31 {
        let at = |col: &str| CellRef::parse(&format!("{col}{row}")).unwrap();
        let source = match sheet.get(at("A")).map(|c| &c.value) {
            Some(excelerate::model::CellValue::Text(text)) => text.to_string(),
            other => panic!("A{row} holds {other:?}"),
        };
        match sheet.get(at("B")).map(|c| &c.value) {
            Some(excelerate::model::CellValue::Formula { formula, .. }) => {
                assert_eq!(formula, &source, "B{row}");
            }
            other => panic!("B{row} holds {other:?}"),
        }
        checked += 1;
    }
    assert_eq!(checked, 28);
}

fn formula_of(book: &Spreadsheet, sheet: usize, at: &str) -> Option<String> {
    match &book.sheets()[sheet].get(CellRef::parse(at).unwrap())?.value {
        excelerate::model::CellValue::Formula { formula, .. } => Some(formula.clone()),
        _ => None,
    }
}

#[test]
fn formulas_from_the_xlwt_fixture_survive_our_writer() {
    let original = open("formulas.xls");
    let back = rewrite(&original);
    for row in 4..=31 {
        let at = format!("B{row}");
        assert_eq!(
            formula_of(&back, 0, &at),
            formula_of(&original, 0, &at),
            "{at}"
        );
    }
}

/// What xlwt cannot write: every kind of token our compiler emits, read back
/// by our decompiler to the text it started from.
#[test]
fn every_kind_of_formula_survives_a_round_trip() {
    use excelerate::model::{CellValue, DefinedName, Worksheet};
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Данные 2").unwrap()).unwrap();
    book.add_sheet(Worksheet::new("R1C1").unwrap()).unwrap();
    book.defined_names.push(DefinedName {
        name: "Rate".to_owned(),
        sheet: None,
        formula: "'Данные 2'!$B$2".to_owned(),
        hidden: false,
        comment: None,
    });
    book.defined_names.push(DefinedName {
        name: "_xlnm.Print_Area".to_owned(),
        sheet: Some(0),
        formula: "Worksheet!$A$1:$C$10".to_owned(),
        hidden: false,
        comment: None,
    });
    let formulas = [
        "(A1+B1)*2",
        "A1-(B1-C1)",
        "A1-B1-C1",
        "-(A1^2)",
        "-A1^2",
        "2^3^2",
        "A1&(B1=\"x\")",
        "$A1+A$1+$A$1",
        "SUM($B4:D$9)",
        "SUM(A:A,$2:$3)",
        "SUM('Данные 2'!A1:B3)",
        "SUM('Worksheet:R1C1'!A1)",
        "'R1C1'!A1",
        "Rate*2",
        "IF(A1>0,\"yes\",\"no\")",
        "IF(A1,1)",
        "CHOOSE(2,\"a\",B1,3)",
        "SUM((A1,B1))",
        "SUM(A1:B2 B1:C3)",
        "INDEX({1,2;3,4},2,1)",
        "{-1.5,\"q\";TRUE,#N/A}",
        "EOMONTH(A1,0)",
        "IFERROR(1/0,\"none\")",
        "VLOOKUP(A1,'Данные 2'!A:B,2,FALSE)",
        "ROUND(PI(),2)",
        "A1%",
        "NOW()",
        "COUNTIF(A1:A9,\">3\")",
    ];
    let sheet = book.sheet_mut(0).unwrap();
    for (i, formula) in formulas.iter().enumerate() {
        let cell = sheet.entry(CellRef::parse(&format!("D{}", i + 1)).unwrap());
        cell.value = CellValue::Formula {
            formula: (*formula).to_owned(),
            cached: Some(Box::new(CellValue::Number(0.0))),
        };
    }
    // A text result goes out in a STRING record and has to come back.
    sheet.entry(CellRef::parse("E1").unwrap()).value = CellValue::Formula {
        formula: "\"a\"&\"b\"".to_owned(),
        cached: Some(Box::new(CellValue::text("ab"))),
    };

    let back = rewrite(&book);
    for (i, formula) in formulas.iter().enumerate() {
        let at = format!("D{}", i + 1);
        assert_eq!(formula_of(&back, 0, &at).as_deref(), Some(*formula), "{at}");
    }
    assert_eq!(
        back.sheets()[0]
            .get(CellRef::parse("E1").unwrap())
            .map(|c| c.value.clone()),
        Some(CellValue::Formula {
            formula: "\"a\"&\"b\"".to_owned(),
            cached: Some(Box::new(CellValue::text("ab"))),
        })
    );
    assert_eq!(back.defined_names, book.defined_names);
}

/// What BIFF8 cannot hold is written as the value it shows, not dropped.
#[test]
fn a_formula_the_format_cannot_hold_is_written_as_its_value() {
    use excelerate::model::CellValue;
    let mut book = Spreadsheet::new();
    let sheet = book.sheet_mut(0).unwrap();
    sheet.entry(CellRef::parse("A1").unwrap()).value = CellValue::Formula {
        formula: "SUM(A70000:A70001)".to_owned(),
        cached: Some(Box::new(CellValue::Number(5.0))),
    };
    let back = rewrite(&book);
    assert_eq!(
        back.sheets()[0]
            .get(CellRef::parse("A1").unwrap())
            .map(|c| c.value.clone()),
        Some(CellValue::Number(5.0))
    );
}

#[test]
fn the_normal_font_survives_a_round_trip() {
    // Column widths are counted in digits of this font, so losing it to the
    // Calibri 11 default made every column of an Arial 8 book wider.
    let mut normal = Style::default();
    normal.font.name = "Arial".to_owned();
    normal.font.set_size_points(8.0);
    let mut book = Spreadsheet::empty();
    book.styles = excelerate::style::StyleTable::from_styles(vec![normal.clone()]);
    let mut sheet = excelerate::model::Worksheet::new("S").unwrap();
    sheet.set(CellRef::parse("A1").unwrap(), 1.0);
    book.add_sheet(sheet).unwrap();
    let back = rewrite(&book);
    let font = &back
        .styles
        .get(excelerate::style::StyleId::default())
        .unwrap()
        .font;
    assert_eq!((font.name.as_str(), font.size_points()), ("Arial", 8.0));
    assert_eq!(style(&back, "A1").font, normal.font);
}

#[test]
fn outline_levels_and_summary_placement_survive_a_round_trip() {
    use excelerate::{Col, Row};
    let mut book = Spreadsheet::new();
    let sheet = book.sheet_mut(0).unwrap();
    sheet.properties.summary_below = false;
    sheet.properties.summary_right = false;
    for r in 1..=3 {
        let row = sheet.rows.entry(Row::new(r).unwrap()).or_default();
        row.outline_level = 2;
        row.hidden = true;
    }
    sheet
        .rows
        .entry(Row::new(0).unwrap())
        .or_default()
        .collapsed = true;
    let run = sheet.column_entry(Col::new(2).unwrap());
    run.outline_level = 1;
    run.collapsed = true;

    let back = rewrite(&book);
    let sheet = &back.sheets()[0];
    assert!(!sheet.properties.summary_below);
    assert!(!sheet.properties.summary_right);
    assert_eq!(sheet.row_outline_level(Row::new(2).unwrap()), 2);
    assert!(sheet.rows[&Row::new(0).unwrap()].collapsed);
    let run = sheet.column_run(Col::new(2).unwrap()).unwrap();
    assert_eq!((run.outline_level, run.collapsed), (1, true));
}

#[test]
fn frozen_panes_selections_and_window_switches_survive_a_round_trip() {
    use excelerate::Range;
    use excelerate::model::{Pane, PanePosition, PaneState, Selection};
    let mut book = Spreadsheet::new();
    let view = &mut book.sheet_mut(0).unwrap().view;
    view.pane = Some(Pane {
        x_split: 4,
        y_split: 11,
        top_left_cell: Some(CellRef::parse("E1459").unwrap()),
        active_pane: PanePosition::BottomRight,
        state: PaneState::Frozen,
    });
    // Gridlines are bit 1 of `WINDOW2`; the writer used to clear bit 5, the
    // default gridline colour, and leave the grid on.
    view.show_grid_lines = false;
    view.show_zeros = false;
    view.top_left_cell = Some(CellRef::parse("B3").unwrap());
    // A selection per pane; ONLYOFFICE reads the one in the active pane off
    // the source workbook as E12:G12 with the cursor on E12.
    view.selections = vec![
        Selection {
            pane: Some(PanePosition::BottomLeft),
            active_cell: Some(CellRef::parse("A12").unwrap()),
            sqref: vec![Range::parse("A12").unwrap()],
        },
        Selection {
            pane: Some(PanePosition::BottomRight),
            active_cell: Some(CellRef::parse("F12").unwrap()),
            sqref: vec![
                Range::parse("B20").unwrap(),
                Range::parse("E12:G12").unwrap(),
            ],
        },
    ];

    let expected = book.sheets()[0].view.clone();
    assert_eq!(rewrite(&book).sheets()[0].view, expected);
}

#[test]
fn the_zoom_survives_a_round_trip() {
    let mut book = Spreadsheet::new();
    book.sheet_mut(0).unwrap().view.zoom_scale = Some(80);
    assert_eq!(rewrite(&book).sheets()[0].view.zoom_scale, Some(80));
}

#[test]
fn iteration_of_circular_references_survives_a_round_trip() {
    use excelerate::formula::eval::{iteration, set_iteration};
    use excelerate::formula::what_if::SeekLimits;
    let mut book = Spreadsheet::empty();
    let mut sheet = excelerate::model::Worksheet::new("One").unwrap();
    sheet.set(CellRef::parse("A1").unwrap(), 1.0);
    book.add_sheet(sheet).unwrap();
    book.add_sheet(excelerate::model::Worksheet::new("Two").unwrap())
        .unwrap();
    assert_eq!(iteration(&rewrite(&book)), None);

    let limits = SeekLimits {
        max_iterations: 250,
        tolerance: 0.000_5,
    };
    set_iteration(&mut book, Some(limits));
    let back = rewrite(&book);
    assert_eq!(iteration(&back), Some(limits));
    // Read from the first sheet only, not once per sheet.
    assert_eq!(back.calculation_properties.len(), 3);
}

/// Pictures go into the workbook's store once and onto each sheet as a
/// shape; `fixtures/pictures.xlsx` was written by excelize, so what comes
/// back is checked against another program's file, not ours.
#[test]
fn pictures_survive_our_writer() {
    use excelerate::model::chart::Anchor;
    let path = format!(
        "{}/tests/fixtures/pictures.xlsx",
        env!("CARGO_MANIFEST_DIR")
    );
    let mut book = excelerate::reader::read(path).unwrap();
    // The same picture on a second sheet shares the store entry.
    let mut copy = book.sheets()[0].images[0].clone();
    // Hidden there, as the selection pane's eye hides it.
    copy.hidden = true;
    let mut second = excelerate::model::Worksheet::new("Second").unwrap();
    second.images.push(copy);
    book.add_sheet(second).unwrap();

    let back = rewrite(&book);
    for (before, after) in book.sheets().iter().zip(back.sheets()) {
        assert_eq!(before.images.len(), after.images.len());
        for (a, b) in before.images.iter().zip(&after.images) {
            assert_eq!(
                (a.format, &a.data, &a.name, a.hidden),
                (b.format, &b.data, &b.name, b.hidden)
            );
            let (
                Anchor::TwoCell {
                    from: f1, to: t1, ..
                },
                Anchor::TwoCell {
                    from: f2, to: t2, ..
                },
            ) = (a.anchor, b.anchor)
            else {
                panic!("both anchors are two-cell ones");
            };
            assert_eq!(
                (f1.col, f1.row, t1.col, t1.row),
                (f2.col, f2.row, t2.col, t2.row)
            );
            // A row is cut in 256ths: a pixel either way at most.
            assert!((t1.row_offset - t2.row_offset).abs() <= 9525);
        }
    }
}

/// A sheet with more objects than one cluster of shape ids holds keeps them
/// all, and the next sheet's drawing starts past its clusters.
#[test]
fn a_sheet_with_more_than_a_cluster_of_pictures_keeps_them_all() {
    let path = format!(
        "{}/tests/fixtures/pictures.xlsx",
        env!("CARGO_MANIFEST_DIR")
    );
    let mut book = excelerate::reader::read(path).unwrap();
    let picture = book.sheets()[0].images[0].clone();
    book.sheet_mut(0).unwrap().images = vec![picture.clone(); 1500];
    let mut second = excelerate::model::Worksheet::new("Second").unwrap();
    second.images.push(picture);
    book.add_sheet(second).unwrap();

    let back = rewrite(&book);
    assert_eq!(back.sheets()[0].images.len(), 1500);
    assert_eq!(back.sheets()[1].images.len(), 1);
}

/// Every kind of form control comes back with its caption, links and state.
#[test]
fn form_controls_survive_our_writer() {
    use excelerate::model::chart::Anchor;
    use excelerate::model::control::{CheckState, ControlKind, FormControl, ScrollValues};
    let mut book = Spreadsheet::new();
    book.sheet_mut(0).unwrap().set_title("Data").unwrap();
    let control = |kind, text: Option<&str>, link: Option<&str>| {
        let mut c = FormControl::new(kind, Anchor::default());
        c.text = text.map(str::to_owned);
        c.linked_cell = link.map(str::to_owned);
        c
    };
    let mut check = control(ControlKind::CheckBox, Some("Флажок"), Some("$B$2"));
    check.checked = Some(CheckState::Checked);
    let mut combo = control(ControlKind::ComboBox, None, Some("$C$1"));
    combo.input_range = Some("$D$1:$D$5".to_owned());
    let mut scroll = control(ControlKind::ScrollBar, None, Some("Data!$E$1"));
    scroll.scroll = Some(ScrollValues {
        value: 3,
        min: 0,
        max: 10,
        step: 1,
        page: 2,
    });
    let mut list = control(ControlKind::ListBox, None, Some("$G$1"));
    list.input_range = Some("$D$1:$D$5".to_owned());
    let controls = vec![
        check,
        combo,
        control(ControlKind::Button, Some("Go"), None),
        scroll,
        control(ControlKind::OptionButton, Some("A"), Some("$F$1")),
        control(ControlKind::OptionButton, Some("B"), Some("$F$1")),
        list,
        control(ControlKind::GroupBox, Some("Group"), None),
        control(ControlKind::Label, Some("Label"), None),
    ];
    book.sheet_mut(0).unwrap().controls = controls.clone();

    let back = rewrite(&book);
    let read = &back.sheets()[0].controls;
    assert_eq!(read.len(), controls.len());
    for (a, b) in controls.iter().zip(read) {
        assert_eq!(a.kind, b.kind);
        assert_eq!(a.text, b.text, "{:?}", a.kind);
        assert_eq!(a.linked_cell, b.linked_cell, "{:?}", a.kind);
        assert_eq!(a.input_range, b.input_range, "{:?}", a.kind);
        assert_eq!(a.scroll, b.scroll, "{:?}", a.kind);
    }
    assert_eq!(read[0].checked, Some(CheckState::Checked));
    assert_eq!(read[4].checked, Some(CheckState::Unchecked));
}

/// Excel's own pictures: a JPEG and a PNG from `picture.xls` of calamine's
/// test set, read and written again. Passes without checking anything when
/// the corpus is not on the machine.
#[test]
fn pictures_of_an_excel_workbook_are_read_and_written_again() {
    use excelerate::model::image::ImageFormat;
    let path = format!(
        "{}/tests/corpus/foreign/picture.xls",
        env!("CARGO_MANIFEST_DIR")
    );
    let Ok(bytes) = std::fs::read(path) else {
        return;
    };
    let book = read_xls_from(&bytes).unwrap();
    let images: Vec<_> = book.sheets().iter().flat_map(|s| &s.images).collect();
    let formats: Vec<_> = images.iter().map(|i| i.format).collect();
    assert_eq!(formats, [ImageFormat::Jpeg, ImageFormat::Png]);
    assert_eq!(images[0].name, "图片 2");
    let back = rewrite(&book);
    let again: Vec<_> = back.sheets().iter().flat_map(|s| &s.images).collect();
    assert_eq!(
        images.iter().map(|i| &i.data).collect::<Vec<_>>(),
        again.iter().map(|i| &i.data).collect::<Vec<_>>()
    );
}

/// Links to other workbooks in a file Excel wrote (`OOM_alloc.xls` of
/// calamine's test set): the `SUPBOOK` paths and the values the `CRN`
/// records cached are read, every one of the 79 formulas that read them
/// recalculates to what Excel stored, and the links survive as xlsx parts.
/// Passes without checking anything when the corpus is not on the machine.
#[test]
fn links_to_other_workbooks_recalculate_from_their_cache() {
    use excelerate::formula::eval::recalculate;
    use excelerate::model::CellValue;
    use excelerate::progress::Options;
    let path = format!(
        "{}/tests/corpus/foreign/OOM_alloc.xls",
        env!("CARGO_MANIFEST_DIR")
    );
    let Ok(bytes) = std::fs::read(path) else {
        return;
    };
    let book = read_xls_from(&bytes).unwrap();
    assert_eq!(book.external.len(), 2);
    assert_eq!(
        book.external[1].path.as_deref(),
        Some(
            "\\TCM\\Business Mgmt\\Reports\\WeeklyReports\\Week Ending 02-15-01\\Shari Mao Template 02-15-01.xls"
        )
    );
    let linked = |book: &Spreadsheet| -> Vec<(usize, CellRef, Option<CellValue>)> {
        let mut out = Vec::new();
        for (s, sheet) in book.sheets().iter().enumerate() {
            for (at, cell) in sheet.iter() {
                if let CellValue::Formula { formula, cached } = &cell.value
                    && formula.starts_with("'[")
                {
                    out.push((s, at, cached.as_deref().cloned()));
                }
            }
        }
        out
    };
    let stored = linked(&book);
    assert_eq!(stored.len(), 79);

    let mut xlsx = Vec::new();
    excelerate::writer::xlsx::write_xlsx_to(&book, std::io::Cursor::new(&mut xlsx)).unwrap();
    let mut again = excelerate::reader::xlsx::read_xlsx_from(std::io::Cursor::new(&xlsx)).unwrap();
    assert_eq!(again.external, book.external);
    recalculate(&mut again, None, &Options::default());
    assert_eq!(linked(&again), stored);
}

/// A Windows bitmap of `width` by `height` pixels, 24 bits, bottom-up, every
/// pixel a colour of its own.
fn bitmap(width: u16, height: u16) -> Vec<u8> {
    let stride = (usize::from(width) * 3).div_ceil(4) * 4;
    let pixels = stride * usize::from(height);
    let mut bmp = Vec::new();
    bmp.extend_from_slice(b"BM");
    bmp.extend_from_slice(&u32::try_from(54 + pixels).unwrap().to_le_bytes());
    bmp.extend_from_slice(&[0; 4]);
    bmp.extend_from_slice(&54u32.to_le_bytes());
    bmp.extend_from_slice(&40u32.to_le_bytes());
    bmp.extend_from_slice(&i32::from(width).to_le_bytes());
    bmp.extend_from_slice(&i32::from(height).to_le_bytes());
    bmp.extend_from_slice(&1u16.to_le_bytes());
    bmp.extend_from_slice(&24u16.to_le_bytes());
    bmp.extend_from_slice(&[0; 24]);
    for y in 0..height {
        let mut row: Vec<u8> = (0..width)
            .flat_map(|x| [x.to_le_bytes()[0], y.to_le_bytes()[0], 0x80])
            .collect();
        row.resize(stride, 0);
        bmp.extend_from_slice(&row);
    }
    bmp
}

/// The background goes out as a `BITMAP` record, continued where it does
/// not fit in one, and comes back as the same picture.
#[test]
fn a_sheet_background_survives_our_writer() {
    use excelerate::model::image::{Background, ImageFormat};
    let mut book = Spreadsheet::new();
    // 30 000 bytes of pixels: the record and three `CONTINUE`s.
    let bmp = bitmap(100, 100);
    book.sheet_mut(0).unwrap().background = Background::new(bmp.clone());
    let back = rewrite(&book);
    let got = back.sheet(0).unwrap().background.clone().unwrap();
    assert_eq!(got.format, ImageFormat::Bmp);
    assert_eq!(got.data, bmp);
    assert_eq!(rewrite(&back).sheet(0).unwrap().background, Some(got));

    // A PNG is turned into a bitmap of the same pixels.
    let path = format!(
        "{}/tests/fixtures/pictures.xlsx",
        env!("CARGO_MANIFEST_DIR")
    );
    let pictures = excelerate::reader::read(path).unwrap();
    let png = pictures
        .sheets()
        .iter()
        .flat_map(|s| &s.images)
        .find(|i| i.format == ImageFormat::Png)
        .map(|i| i.data.clone());
    if let Some(png) = png {
        book.sheet_mut(0).unwrap().background = Background::new(png);
        let back = rewrite(&book);
        let got = back.sheet(0).unwrap().background.as_ref().unwrap();
        assert_eq!(got.format, ImageFormat::Bmp);
    } else {
        panic!("pictures.xlsx holds a PNG");
    }
}

/// Pictures are written back to front as the model stacks them, and read
/// in that order.
#[test]
fn pictures_keep_their_stacking_order() {
    use excelerate::model::DrawingRef;
    use excelerate::model::chart::{Anchor, Marker};
    let mut book = Spreadsheet::new();
    let sheet = book.sheet_mut(0).unwrap();
    for name in ["front", "back"] {
        let anchor = Anchor::OneCell {
            from: Marker::default(),
            width: 95250,
            height: 95250,
        };
        let mut image = excelerate::model::image::Image::new(bitmap(2, 2), anchor).unwrap();
        name.clone_into(&mut image.name);
        sheet.images.push(image);
    }
    sheet.drawing_order = vec![DrawingRef::Image(1), DrawingRef::Image(0)];

    let back = rewrite(&book);
    let sheet = back.sheet(0).unwrap();
    let names: Vec<&str> = sheet
        .drawings_in_order()
        .into_iter()
        .map(|r| match r {
            DrawingRef::Image(i) => sheet.images[i].name.as_str(),
            _ => "?",
        })
        .collect();
    assert_eq!(names, ["back", "front"]);
    assert_eq!(sheet.drawing_order.len(), 2, "the reader fills the order");
}

/// A file opened by Excel is not computed: a circular reference written as
/// `#REF!` would carry the error round its cycle for good.
#[test]
fn a_circular_formula_without_a_result_is_written_with_a_number() {
    for iterate in [true, false] {
        let mut book = Spreadsheet::new();
        let cell = CellRef::parse("A1").unwrap();
        let sheet = book.sheet_mut(0).unwrap();
        sheet.set(cell, excelerate::model::CellValue::formula("(A1+10)/2"));
        if iterate {
            book.calculation_properties = vec![("iterate".to_owned(), "1".to_owned())];
        }
        let mut xlsb = std::io::Cursor::new(Vec::new());
        excelerate::writer::write_xlsb_to(&book, &mut xlsb).unwrap();
        let mut ods = std::io::Cursor::new(Vec::new());
        excelerate::writer::write_ods_to(&book, &mut ods).unwrap();
        for read in [
            rewrite(&book),
            excelerate::reader::xlsb::read_xlsb_from(xlsb).unwrap(),
            excelerate::reader::ods::read_ods_from(ods).unwrap(),
        ] {
            let value = &read.sheet(0).unwrap().get(cell).unwrap().value;
            let excelerate::model::CellValue::Formula {
                cached: Some(cached),
                ..
            } = value
            else {
                panic!("{value:?}");
            };
            let excelerate::model::CellValue::Number(n) = **cached else {
                panic!("{cached:?}");
            };
            assert!(!iterate || (n - 10.0).abs() < 0.01, "{n}");
        }
    }
}
