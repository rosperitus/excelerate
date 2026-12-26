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

#[test]
fn links_protection_header_footer_and_breaks_survive_a_round_trip() {
    use excelerate::model::{
        HeaderFooter, Hyperlink, LinkTarget, PageBreak, PasswordHash, ProtectedRange,
        SheetProtection,
    };
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Второй").unwrap()).unwrap();
    let sheet = book.sheet_mut(0).unwrap();
    sheet.set(at("A1"), CellValue::text("site"));
    sheet.hyperlinks = vec![
        Hyperlink {
            range: Range::parse("A1").unwrap(),
            target: LinkTarget::Outside("https://example.com/a?b=1&c=2".into()),
            display: Some("Example".into()),
            tooltip: Some("Open it".into()),
        },
        Hyperlink {
            range: Range::parse("B2:C3").unwrap(),
            target: LinkTarget::Inside("'Второй'!A1".into()),
            display: None,
            tooltip: None,
        },
    ];
    sheet.protection = SheetProtection {
        sheet: Some(true),
        objects: Some(true),
        format_cells: Some(false),
        sort: Some(false),
        select_locked_cells: Some(true),
        password: Some(PasswordHash::Legacy("CC1A".into())),
        ..SheetProtection::default()
    };
    sheet.header_footer = HeaderFooter {
        different_first: true,
        align_with_margins: false,
        odd_header: "&CReport".into(),
        first_footer: "&RPage &P of &N".into(),
        ..HeaderFooter::default()
    };
    sheet.row_breaks = vec![PageBreak {
        at: 20,
        max: Some(16383),
        manual: true,
    }];
    sheet.col_breaks = vec![PageBreak {
        at: 5,
        max: Some(1_048_575),
        manual: true,
    }];
    sheet.properties.tab_color = Some(Color::Argb(0xFF00_B050));
    sheet.properties.fit_to_page = true;
    sheet.properties.summary_below = false;
    let second = book.sheet_mut(1).unwrap();
    second.protection = SheetProtection {
        sheet: Some(true),
        password: Some(PasswordHash::Iso {
            algorithm: "SHA-512".into(),
            hash: "q83vEjRWeJA=".into(),
            salt: "AAECAwQFBgc=".into(),
            spin_count: 100_000,
        }),
        ..SheetProtection::default()
    };
    second.protected_ranges = vec![
        ProtectedRange {
            name: "Inputs".into(),
            sqref: vec![Range::parse("A1:B5").unwrap(), Range::parse("D1").unwrap()],
            password: Some(PasswordHash::Legacy("CC1A".into())),
            security_descriptor: String::new(),
        },
        ProtectedRange {
            name: "Open".into(),
            sqref: vec![Range::parse("F1:F9").unwrap()],
            password: None,
            security_descriptor: String::new(),
        },
        ProtectedRange {
            name: "Strong".into(),
            sqref: vec![Range::parse("H2").unwrap()],
            password: Some(PasswordHash::Iso {
                algorithm: "SHA-512".into(),
                hash: "q83vEjRWeJA=".into(),
                salt: "AAECAwQFBgc=".into(),
                spin_count: 100_000,
            }),
            security_descriptor: String::new(),
        },
    ];

    let back = rewrite(&book);
    let (sheet, theirs) = (&back.sheets()[0], &book.sheets()[0]);
    assert_eq!(sheet.hyperlinks, theirs.hyperlinks);
    assert_eq!(sheet.protection, theirs.protection);
    assert_eq!(sheet.header_footer, theirs.header_footer);
    assert_eq!(sheet.row_breaks, theirs.row_breaks);
    assert_eq!(sheet.col_breaks, theirs.col_breaks);
    assert_eq!(sheet.properties, theirs.properties);
    assert_eq!(back.sheets()[1].protection, book.sheets()[1].protection);
    assert_eq!(
        back.sheets()[1].protected_ranges,
        book.sheets()[1].protected_ranges
    );
}

#[test]
fn data_validations_survive_a_round_trip() {
    use excelerate::model::{
        DataValidation, ValidationErrorStyle, ValidationOperator, ValidationType,
    };
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Lists").unwrap()).unwrap();
    let sheet = book.sheet_mut(0).unwrap();
    sheet.data_validations = vec![
        DataValidation {
            sqref: vec![Range::parse("B2:B10").unwrap(), Range::parse("D2").unwrap()],
            kind: ValidationType::Whole,
            operator: ValidationOperator::Between,
            formula1: "1".into(),
            formula2: "$A$1*2".into(),
            allow_blank: true,
            show_error_message: true,
            error_title: "Range".into(),
            error: "From 1 to twice A1".into(),
            error_style: ValidationErrorStyle::Warning,
            ..DataValidation::default()
        },
        DataValidation {
            sqref: vec![Range::parse("C2:C5").unwrap()],
            kind: ValidationType::List,
            formula1: "\"yes,no,maybe\"".into(),
            show_input_message: true,
            prompt_title: "Pick".into(),
            prompt: "One of three".into(),
            ..DataValidation::default()
        },
        DataValidation {
            sqref: vec![Range::parse("E2:E5").unwrap()],
            kind: ValidationType::List,
            formula1: "Lists!$A$1:$A$3".into(),
            hide_drop_down: true,
            ..DataValidation::default()
        },
        DataValidation {
            sqref: vec![Range::parse("F2:F9").unwrap()],
            kind: ValidationType::Custom,
            formula1: "LEN(F2)<=MAX(3,$A$1)".into(),
            ..DataValidation::default()
        },
        // Another sheet's single cell, another sheet in a formula and a
        // function newer than the format need the 2010 record.
        DataValidation {
            sqref: vec![Range::parse("G2").unwrap()],
            kind: ValidationType::Decimal,
            operator: ValidationOperator::Between,
            formula1: "Lists!$B$1".into(),
            formula2: "Lists!$B$2*2".into(),
            prompt_title: "Диапазон".into(),
            show_input_message: true,
            ..DataValidation::default()
        },
        DataValidation {
            sqref: vec![Range::parse("H2:H9").unwrap(), Range::parse("J2").unwrap()],
            kind: ValidationType::Custom,
            formula1: "COUNTIF(Lists!$A$1:$A$3,H2)>0".into(),
            error: "Нет в списке".into(),
            ..DataValidation::default()
        },
        DataValidation {
            sqref: vec![Range::parse("K2").unwrap()],
            kind: ValidationType::Custom,
            formula1: "LEN(TEXTJOIN(\",\",TRUE,K3:K5))<20".into(),
            ..DataValidation::default()
        },
        // LAMBDA is out of bounds even there.
        DataValidation {
            sqref: vec![Range::parse("L2").unwrap()],
            kind: ValidationType::Custom,
            formula1: "LAMBDA(x,x>0)(L2)".into(),
            ..DataValidation::default()
        },
    ];

    let back = rewrite(&book);
    let ours = &back.sheets()[0].data_validations;
    assert_eq!(ours[..], book.sheets()[0].data_validations[..7]);
}

#[test]
fn conditional_formats_and_their_styles_survive_a_round_trip() {
    use excelerate::style::{DiffFill, DifferentialStyle};
    let mut book = Spreadsheet::new();
    book.styles.differential = vec![
        DifferentialStyle {
            font: Some(DiffFont {
                bold: Some(true),
                color: Some(Color::from_argb_str("FF9C0006").unwrap()),
                ..DiffFont::default()
            }),
            fill: Some(DiffFill {
                pattern: Some(Pattern::Solid),
                background: Some(Color::from_argb_str("FFFFC7CE").unwrap()),
                ..DiffFill::default()
            }),
            ..DifferentialStyle::default()
        },
        DifferentialStyle {
            number_format: Some(NumberFormat::Custom("0.0%".into())),
            ..DifferentialStyle::default()
        },
    ];
    book.sheet_mut(0).unwrap().conditional_formats = sample_conditional_formats();
    let back = rewrite(&book);
    assert_eq!(back.styles.differential, book.styles.differential);
    let (ours, theirs) = (
        &back.sheet(0).unwrap().conditional_formats,
        &book.sheet(0).unwrap().conditional_formats,
    );
    assert_eq!(ours.len(), theirs.len());
    for (ours, theirs) in ours.iter().zip(theirs) {
        assert_eq!(ours.sqref, theirs.sqref);
        assert_eq!(ours.rules.len(), theirs.rules.len());
        for (ours, theirs) in ours.rules.iter().zip(&theirs.rules) {
            assert_eq!(ours, theirs);
        }
    }
}

/// A rule of each kind the format of 2007 holds, in three blocks.
#[allow(clippy::too_many_lines, reason = "one literal of sample data")]
fn sample_conditional_formats() -> Vec<excelerate::model::ConditionalFormat> {
    use excelerate::model::{
        CfOperator, CfRule, CfRuleType, CfScale, CfValue, CfValueType, ConditionalFormat,
    };
    let rule = |kind, priority| CfRule {
        kind,
        priority,
        above_average: true,
        ..CfRule::default()
    };
    let stop = |kind, value: &str| CfValue {
        kind,
        value: value.into(),
        ..CfValue::default()
    };
    vec![
        ConditionalFormat {
            sqref: vec![Range::parse("A1:A10").unwrap(), Range::parse("C1:C3").unwrap()],
            rules: vec![
                CfRule {
                    dxf: Some(0),
                    operator: Some(CfOperator::Between),
                    formulas: vec!["1".into(), "$B$1*2".into()],
                    stop_if_true: true,
                    ..rule(CfRuleType::CellIs, 1)
                },
                CfRule {
                    dxf: Some(1),
                    formulas: vec!["MOD(A1,2)=0".into()],
                    ..rule(CfRuleType::Expression, 2)
                },
                CfRule {
                    dxf: Some(0),
                    operator: Some(CfOperator::BeginsWith),
                    text: Some("ab".into()),
                    formulas: vec!["LEFT(A1,LEN(\"ab\"))=\"ab\"".into()],
                    ..rule(CfRuleType::BeginsWith, 3)
                },
            ],
        },
        ConditionalFormat {
            sqref: vec![Range::parse("B1:B20").unwrap()],
            rules: vec![
                CfRule {
                    dxf: Some(0),
                    rank: Some(5),
                    percent: true,
                    bottom: true,
                    ..rule(CfRuleType::Top10, 4)
                },
                CfRule {
                    dxf: Some(1),
                    above_average: false,
                    std_dev: Some(1),
                    ..rule(CfRuleType::AboveAverage, 5)
                },
                CfRule {
                    dxf: Some(0),
                    time_period: Some("lastWeek".into()),
                    formulas: vec!["AND(TODAY()-ROUNDDOWN(B1,0)>=WEEKDAY(TODAY()),TODAY()-ROUNDDOWN(B1,0)<WEEKDAY(TODAY())+7)".into()],
                    ..rule(CfRuleType::TimePeriod, 6)
                },
            ],
        },
        ConditionalFormat {
            sqref: vec![Range::parse("D1:D20").unwrap()],
            rules: vec![
                CfRule {
                    scale: Some(CfScale::Color {
                        values: vec![
                            stop(CfValueType::Min, ""),
                            stop(CfValueType::Percentile, "50"),
                            stop(CfValueType::Max, ""),
                        ],
                        colors: vec![
                            Color::from_argb_str("FFF8696B").unwrap(),
                            Color::from_argb_str("FFFFEB84").unwrap(),
                            Color::from_argb_str("FF63BE7B").unwrap(),
                        ],
                    }),
                    ..rule(CfRuleType::ColorScale, 7)
                },
                CfRule {
                    scale: Some(CfScale::DataBar {
                        values: vec![stop(CfValueType::Number, "0"), stop(CfValueType::Formula, "$A$1")],
                        color: Color::from_argb_str("FF638EC6").unwrap(),
                        min_length: None,
                        max_length: Some(80),
                        show_value: false,
                        gradient: true,
                        border_color: None,
                        negative_fill_color: None,
                        negative_border_color: None,
                        axis_position: excelerate::model::DataBarAxis::Automatic,
                        axis_color: None,
                    }),
                    ..rule(CfRuleType::DataBar, 8)
                },
                CfRule {
                    scale: Some(CfScale::IconSet {
                        values: vec![
                            stop(CfValueType::Percent, "0"),
                            stop(CfValueType::Percent, "33"),
                            CfValue {
                                greater_or_equal: false,
                                ..stop(CfValueType::Percent, "67")
                            },
                        ],
                        set: Some("3Arrows".into()),
                        show_value: true,
                        percent: true,
                        reverse: true,
                    }),
                    ..rule(CfRuleType::IconSet, 9)
                },
            ],
        },
    ]
}

#[test]
fn tables_survive_a_round_trip() {
    use excelerate::model::table::{Table, TableStyle};
    use excelerate::model::{AutoFilter, Hyperlink, LinkTarget};
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Second").unwrap()).unwrap();
    // A hyperlink takes the first relationship id; the tables follow it.
    book.sheet_mut(0).unwrap().hyperlinks = vec![Hyperlink {
        range: Range::parse("H1").unwrap(),
        target: LinkTarget::Outside("https://example.com".into()),
        display: None,
        tooltip: None,
    }];
    let mut sales = Table::new(
        1,
        "Sales",
        Range::parse("A1:C5").unwrap(),
        ["Item", "Score", "Amount"],
    );
    sales.totals_row_count = Some(1);
    sales.auto_filter = Some(AutoFilter::new(Range::parse("A1:C4").unwrap()));
    sales.columns[0].totals_row_label = Some("Total".into());
    sales.columns[1].calculated_formula = Some("RAND()*100".into());
    sales.columns[2].totals_row_function = Some("sum".into());
    sales.style = Some(TableStyle {
        name: Some("TableStyleMedium2".into()),
        show_row_stripes: true,
        ..TableStyle::default()
    });
    let mut bare = Table::new(2, "Bare", Range::parse("E1:E3").unwrap(), ["Column1"]);
    bare.header_row_count = Some(0);
    book.sheet_mut(0).unwrap().tables = vec![sales, bare];
    let mut other = Table::new(
        3,
        "Other",
        Range::parse("B2:C9").unwrap(),
        ["Name", "Value"],
    );
    other.auto_filter = Some(AutoFilter::new(other.range));
    book.sheet_mut(1).unwrap().tables = vec![other];

    let back = rewrite(&book);
    for (ours, theirs) in back.sheets().iter().zip(book.sheets()) {
        assert_eq!(ours.tables, theirs.tables);
    }
    assert_eq!(back.sheets()[0].hyperlinks, book.sheets()[0].hyperlinks);
}

#[test]
fn structured_references_survive_a_round_trip() {
    use excelerate::model::table::Table;
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Report").unwrap()).unwrap();
    let mut sales = Table::new(
        7,
        "Sales",
        Range::parse("A1:C4").unwrap(),
        ["Item", "Unit Price", "Tax"],
    );
    sales.totals_row_count = Some(1);
    // The column is written as its table names it, unnamed or not.
    sales.columns[2].calculated_formula = Some("[@[Unit Price]]*0.08".into());
    let sheet = book.sheet_mut(0).unwrap();
    for (row, (item, price)) in [("a", 10.0), ("b", 20.0)].into_iter().enumerate() {
        let row = row + 2;
        sheet.set(at(&format!("A{row}")), CellValue::Text(item.into()));
        sheet.set(at(&format!("B{row}")), CellValue::Number(price));
        sheet.set(
            at(&format!("C{row}")),
            CellValue::formula("Sales[[#This Row],[Unit Price]]*0.08"),
        );
    }
    sheet.tables = vec![sales];
    let formulas = [
        "SUM(Sales[Unit Price])",
        "ROWS(Sales[#All])",
        "COUNTA(Sales[#Headers])",
        "SUM(Sales[[Unit Price]:[Tax]])",
        "SUM(Sales[[#Totals],[Tax]])",
        "ROWS(Sales[])",
        "ROWS(Sales[[#Headers],[#Data],[Item]])",
    ];
    let report = book.sheet_mut(1).unwrap();
    for (i, formula) in formulas.iter().enumerate() {
        report.set(at(&format!("A{}", i + 1)), CellValue::formula(*formula));
    }

    let back = rewrite(&book);
    let formula =
        |sheet: usize, cell: &str| match back.sheets()[sheet].get(at(cell)).map(|c| &c.value) {
            Some(CellValue::Formula { formula, .. }) => formula.clone(),
            other => panic!("{cell}: {other:?}"),
        };
    assert_eq!(formula(0, "C3"), "Sales[[#This Row],[Unit Price]]*0.08");
    for (i, expected) in [
        "SUM(Sales[Unit Price])",
        "ROWS(Sales[#All])",
        "COUNTA(Sales[#Headers])",
        "SUM(Sales[[Unit Price]:[Tax]])",
        "SUM(Sales[[#Totals],[Tax]])",
        "ROWS(Sales[])",
        "ROWS(Sales[[#Headers],[#Data],[Item]])",
    ]
    .iter()
    .enumerate()
    {
        assert_eq!(formula(1, &format!("A{}", i + 1)), *expected);
    }
    // The calculated column comes back named, as Excel writes it to xlsx.
    assert_eq!(
        back.sheets()[0].tables[0].columns[2]
            .calculated_formula
            .as_deref(),
        Some("Sales[[#This Row],[Unit Price]]*0.08")
    );
}

#[test]
fn notes_survive_a_round_trip_with_the_boxes_behind_them() {
    use excelerate::model::Comment;
    let mut book = Spreadsheet::new();
    let sheet = book.sheet_mut(0).unwrap();
    sheet.comments.insert(
        at("B2"),
        Comment {
            author: "Ann".into(),
            text: vec![TextRun {
                text: "Check this".into(),
                font: None,
            }],
            visible: true,
            size: Some((150.0, 80.0)),
        },
    );
    sheet.comments.insert(
        at("D9"),
        Comment {
            author: "Bob".into(),
            text: vec![
                TextRun {
                    text: "Bob:".into(),
                    font: Some(DiffFont {
                        bold: Some(true),
                        ..DiffFont::default()
                    }),
                },
                TextRun {
                    text: "\nsecond line".into(),
                    font: None,
                },
            ],
            ..Comment::default()
        },
    );
    let back = rewrite(&book);
    let (ours, theirs) = (&back.sheets()[0].comments, &book.sheets()[0].comments);
    assert_eq!(ours.len(), 2);
    for (at, note) in theirs {
        let read = &ours[at];
        assert_eq!(read.author, note.author);
        assert_eq!(read.plain_text(), note.plain_text());
        assert_eq!(read.visible, note.visible);
        assert_eq!(read.size, note.size);
    }
    // A run's font is a whole font record in the binary, so the bold run
    // comes back bold with the rest of the font spelled out.
    let bold = ours[&at("D9")].text[0].font.as_ref().unwrap();
    assert_eq!(bold.bold, Some(true));
}

#[test]
fn charts_and_pictures_travel_as_the_drawing_xml_they_are() {
    for name in ["chart", "pictures"] {
        let book = excelerate::reader::read(format!("tests/fixtures/{name}.xlsx")).unwrap();
        let back = rewrite(&book);
        for (ours, theirs) in back.sheets().iter().zip(book.sheets()) {
            let strip = |charts: &[excelerate::model::chart::Chart]| {
                let mut charts = charts.to_vec();
                for chart in &mut charts {
                    chart.origin = None;
                }
                charts
            };
            assert_eq!(strip(&ours.charts), strip(&theirs.charts), "{name}");
            assert_eq!(ours.images.len(), theirs.images.len(), "{name}");
            for (a, b) in ours.images.iter().zip(&theirs.images) {
                assert_eq!(a.data, b.data, "{name}");
                assert_eq!(a.anchor, b.anchor, "{name}");
            }
            assert_eq!(ours.shapes, theirs.shapes, "{name}");
        }
    }
}

#[test]
fn pivot_tables_survive_a_round_trip() {
    use excelerate::model::pivot::{PivotAxis, PivotForm, PivotSort, Subtotal};
    let mut book = excelerate::reader::read("tests/fixtures/pivot.xlsx").unwrap();
    // The fixture's cache holds no items; give two fields some, so that a
    // hidden item and a page filter's choice have something to name.
    book.pivot_caches[0].fields[0].shared_items = vec!["North".into(), "South".into()];
    book.pivot_caches[0].fields[2].shared_items = vec!["2023".into(), "2024".into()];
    let sheet = book.sheet_mut(0).unwrap();
    let table = &mut sheet.pivot_tables[0];
    table.fields[0].hidden_items = vec!["South".into()];
    // A read gives back the order the file lists the items in.
    table.fields[0].items = vec!["North".into(), "South".into()];
    table.fields[2].items = vec!["2023".into(), "2024".into()];
    table.fields[0].form = PivotForm::Outline;
    // `fAutoSort` and `fAscendSort` of `BrtBeginSXVD`.
    table.fields[0].sort = PivotSort::Descending;
    table.fields[2].sort = PivotSort::Ascending;
    table.fields[2].axis = PivotAxis::Page;
    table.fields[2].page_item = Some("2024".into());
    table.column_fields.clear();
    table.page_fields = vec![2];
    table.data_fields[0].subtotal = Subtotal::Average;
    table.data_fields[0].number_format = Some(3);
    table.column_grand_totals = false;

    let back = rewrite(&book);
    let mut want = book.sheets()[0].pivot_tables[0].clone();
    want.origin = None;
    assert_eq!(back.sheets()[0].pivot_tables, vec![want]);
    let mut cache = book.pivot_caches[0].clone();
    cache.origin = None;
    cache.definition_part.clear();
    assert_eq!(back.pivot_caches, vec![cache]);
}

#[test]
fn dynamic_arrays_stay_dynamic() {
    let mut book = excelerate::reader::read("tests/fixtures/dynarrays_1.xlsx").unwrap();
    // A Ctrl+Shift+Enter array beside them must not take the mark.
    let sheet = book.sheet_mut(1).unwrap();
    sheet.set(at("H1"), CellValue::formula("{1,2}*2"));
    sheet.array_formulas.push(Range::new(at("H1"), at("I1")));
    let back = rewrite(&book);
    for (before, after) in book.sheets().iter().zip(back.sheets()) {
        assert_eq!(after.dynamic_arrays, before.dynamic_arrays);
        assert!(!before.dynamic_arrays.is_empty());
        let areas = |s: &Worksheet| {
            let mut areas: Vec<String> = s.array_formulas.iter().map(ToString::to_string).collect();
            areas.sort();
            areas
        };
        assert_eq!(areas(after), areas(before));
    }
}

#[test]
fn every_kind_of_column_filter_survives_a_round_trip() {
    use excelerate::model::AutoFilter;
    use excelerate::model::autofilter::{ColumnFilter, DateGroup, FilterColumn};
    let text = |s: &str| Some(s.to_owned());
    let kinds = [
        ColumnFilter::Values {
            blank: true,
            values: vec!["Чай".into(), "2.5".into()],
            date_groups: vec![
                DateGroup {
                    year: Some(2026),
                    month: Some(3),
                    day: None,
                    hour: None,
                    minute: None,
                    second: None,
                    grouping: "month".into(),
                },
                DateGroup {
                    year: Some(2025),
                    month: Some(12),
                    day: Some(31),
                    hour: Some(23),
                    minute: Some(59),
                    second: Some(58),
                    grouping: "second".into(),
                },
            ],
        },
        ColumnFilter::Top10 {
            value: text("5"),
            percent: true,
            top: false,
            filter_value: text("12.5"),
        },
        ColumnFilter::Dynamic {
            kind: "aboveAverage".into(),
            value: text("42.25"),
            max_value: None,
        },
        ColumnFilter::Dynamic {
            kind: "thisMonth".into(),
            value: text("46357"),
            max_value: text("46387"),
        },
        ColumnFilter::Dynamic {
            kind: "M7".into(),
            value: None,
            max_value: None,
        },
        ColumnFilter::Color {
            dxf: Some(0),
            cell_color: false,
        },
        ColumnFilter::Icon {
            icon_set: "5Rating".into(),
            icon_id: Some(4),
        },
        ColumnFilter::Icon {
            icon_set: "3Arrows".into(),
            icon_id: None,
        },
    ];
    let mut filter = AutoFilter::new(Range::parse("A1:J9").unwrap());
    for (i, kind) in (0..).zip(kinds) {
        let mut column = FilterColumn::new(i);
        column.filter = Some(kind);
        filter.columns.push(column);
    }
    let mut hidden = FilterColumn::new(9);
    hidden.hidden_button = true;
    filter.columns.push(hidden);

    let mut book = Spreadsheet::new();
    book.styles
        .differential
        .push(excelerate::style::DifferentialStyle {
            font: Some(DiffFont {
                color: Some(Color::Argb(0xFFFF_0000)),
                ..DiffFont::default()
            }),
            ..Default::default()
        });
    book.sheet_mut(0).unwrap().auto_filter = Some(filter.clone());
    let back = rewrite(&book);
    assert_eq!(back.sheets()[0].auto_filter, Some(filter));
}

#[test]
fn rules_that_need_the_record_of_2010_survive_a_round_trip() {
    use excelerate::model::{CfOperator, CfRule, CfRuleType, ConditionalFormat};
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Списки").unwrap()).unwrap();
    book.styles
        .differential
        .push(excelerate::style::DifferentialStyle {
            number_format: Some(NumberFormat::Custom("0.0%".into())),
            ..Default::default()
        });
    let rule = |kind, priority| CfRule {
        kind,
        priority,
        dxf: Some(0),
        above_average: true,
        ..CfRule::default()
    };
    let formats = vec![
        // A 2007 block first, so the 2010 ones come after it either way.
        ConditionalFormat {
            sqref: vec![Range::parse("A1:A9").unwrap()],
            rules: vec![CfRule {
                formulas: vec!["A1>0".into()],
                ..rule(CfRuleType::Expression, 1)
            }],
        },
        ConditionalFormat {
            sqref: vec![Range::parse("B2:B9").unwrap(), Range::parse("D2").unwrap()],
            rules: vec![
                CfRule {
                    operator: Some(CfOperator::Between),
                    formulas: vec!["Списки!$A$1".into(), "Списки!$A$2*2".into()],
                    stop_if_true: true,
                    ..rule(CfRuleType::CellIs, 2)
                },
                CfRule {
                    formulas: vec!["COUNTIF(Списки!$B$1:$B$9,B2)>0".into()],
                    ..rule(CfRuleType::Expression, 3)
                },
            ],
        },
        ConditionalFormat {
            sqref: vec![Range::parse("E2:E5").unwrap()],
            rules: vec![CfRule {
                formulas: vec!["LEN(TEXTJOIN(\",\",TRUE,E2:F2))>3".into()],
                ..rule(CfRuleType::Expression, 4)
            }],
        },
    ];
    book.sheet_mut(0).unwrap().conditional_formats = formats.clone();
    let back = rewrite(&book);
    assert_eq!(back.sheets()[0].conditional_formats, formats);
}

#[test]
fn sort_states_survive_a_round_trip() {
    use excelerate::model::AutoFilter;
    use excelerate::model::autofilter::{SortCondition, SortState};
    use excelerate::model::table::Table;
    let key = |range: &str| SortCondition::new(Range::parse(range).unwrap());
    let mut by_value = SortState::new(Range::parse("A2:C9").unwrap());
    by_value.case_sensitive = true;
    by_value.conditions = vec![
        SortCondition {
            descending: true,
            ..key("B2:B9")
        },
        SortCondition {
            custom_list: Some("Пн,Вт,Ср".into()),
            ..key("A2:A9")
        },
    ];
    let mut by_look = SortState::new(Range::parse("E2:G9").unwrap());
    by_look.conditions = vec![
        SortCondition {
            sort_by: Some("cellColor".into()),
            dxf: Some(0),
            ..key("E2:E9")
        },
        SortCondition {
            sort_by: Some("fontColor".into()),
            dxf: Some(0),
            descending: true,
            ..key("F2:F9")
        },
        SortCondition {
            sort_by: Some("icon".into()),
            icon_set: Some("3TrafficLights1".into()),
            icon_id: Some(2),
            ..key("G2:G9")
        },
    ];
    let mut across = SortState::new(Range::parse("J1:M3").unwrap());
    across.column_sort = true;
    across.sort_method = Some("stroke".into());
    across.conditions = vec![key("J2:M2")];

    let mut book = Spreadsheet::new();
    book.styles
        .differential
        .push(excelerate::style::DifferentialStyle::default());
    let sheet = book.sheet_mut(0).unwrap();
    let mut filter = AutoFilter::new(Range::parse("A1:C9").unwrap());
    filter.sort_state = Some(by_value.clone());
    sheet.auto_filter = Some(filter);
    sheet.sort_state = Some(across.clone());
    for (i, name) in ["E", "F", "G"].iter().enumerate() {
        let at = CellRef::parse(&format!("{name}1")).unwrap();
        sheet.set(at, format!("H{i}"));
    }
    let mut table = Table::new(
        1,
        "Отсортировано",
        Range::parse("E1:G9").unwrap(),
        ["H0", "H1", "H2"],
    );
    table.sort_state = Some(by_look.clone());
    sheet.tables.push(table);

    let back = rewrite(&book);
    let sheet = &back.sheets()[0];
    assert_eq!(sheet.sort_state, Some(across));
    assert_eq!(
        sheet.auto_filter.as_ref().unwrap().sort_state,
        Some(by_value)
    );
    assert_eq!(sheet.tables[0].sort_state, Some(by_look));
}

#[test]
fn scales_that_need_the_records_of_2010_survive_a_round_trip() {
    use excelerate::model::{
        CfRule, CfRuleType, CfScale, CfValue, CfValueType, ConditionalFormat, DataBarAxis,
    };
    let mut book = Spreadsheet::new();
    book.add_sheet(Worksheet::new("Пороги").unwrap()).unwrap();
    let argb = |s: &str| Color::from_argb_str(s).unwrap();
    let stop = |kind, value: &str| CfValue {
        kind,
        value: value.into(),
        ..CfValue::default()
    };
    let rule = |kind, priority, scale| CfRule {
        kind,
        priority,
        above_average: true,
        scale: Some(scale),
        ..CfRule::default()
    };
    let formats = vec![
        ConditionalFormat {
            sqref: vec![Range::parse("A1:A9").unwrap()],
            rules: vec![rule(
                CfRuleType::ColorScale,
                1,
                CfScale::Color {
                    values: vec![
                        stop(CfValueType::Formula, "Пороги!$A$1"),
                        stop(CfValueType::Percentile, "50"),
                        stop(CfValueType::Max, ""),
                    ],
                    colors: vec![argb("FFF8696B"), argb("FFFFEB84"), argb("FF63BE7B")],
                },
            )],
        },
        ConditionalFormat {
            sqref: vec![Range::parse("B1:B9").unwrap()],
            rules: vec![rule(
                CfRuleType::DataBar,
                2,
                CfScale::DataBar {
                    values: vec![stop(CfValueType::Min, ""), stop(CfValueType::Number, "100")],
                    color: argb("FF638EC6"),
                    min_length: Some(0),
                    max_length: Some(100),
                    show_value: false,
                    gradient: false,
                    border_color: Some(argb("FF2F5597")),
                    negative_fill_color: Some(argb("FFFF0000")),
                    negative_border_color: Some(argb("FFC00000")),
                    axis_position: DataBarAxis::Middle,
                    axis_color: Some(argb("FF000000")),
                },
            )],
        },
        ConditionalFormat {
            sqref: vec![Range::parse("C1:C9").unwrap()],
            rules: vec![rule(
                CfRuleType::DataBar,
                3,
                CfScale::DataBar {
                    values: vec![stop(CfValueType::Min, ""), stop(CfValueType::Max, "")],
                    color: argb("FF63BE7B"),
                    min_length: None,
                    max_length: None,
                    show_value: true,
                    gradient: true,
                    border_color: None,
                    negative_fill_color: None,
                    negative_border_color: None,
                    axis_position: DataBarAxis::None,
                    axis_color: None,
                },
            )],
        },
        ConditionalFormat {
            sqref: vec![Range::parse("D1:D9").unwrap()],
            rules: vec![rule(
                CfRuleType::IconSet,
                4,
                CfScale::IconSet {
                    values: vec![
                        stop(CfValueType::Percent, "0"),
                        stop(CfValueType::Percent, "33"),
                        CfValue {
                            greater_or_equal: false,
                            ..stop(CfValueType::Formula, "SUM(Пороги!$B$1:$B$3)")
                        },
                    ],
                    set: Some("3Stars".into()),
                    show_value: true,
                    percent: true,
                    reverse: true,
                },
            )],
        },
    ];
    book.sheet_mut(0).unwrap().conditional_formats = formats.clone();
    let back = rewrite(&book);
    assert_eq!(back.sheets()[0].conditional_formats, formats);
}

/// Margins, the page setup, the print options and the printer's own
/// settings part come back as they went out; an unset number stays unset.
#[test]
fn printing_survives_a_round_trip() {
    use excelerate::model::{
        Attachment, OpaquePart, Orientation, PageMargins, PageSetup, PrintOptions,
    };

    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Print").unwrap();
    sheet.set(at("A1"), 1.0);
    sheet.margins = PageMargins {
        left: 0.25,
        right: 0.5,
        top: 1.0,
        ..PageMargins::default()
    };
    let settings = "xl/printerSettings/printerSettings1.bin";
    sheet.page_setup = PageSetup {
        paper_size: Some(9),
        orientation: Orientation::Landscape,
        scale: Some(21),
        fit_to_height: Some(0),
        first_page_number: Some(3),
        use_first_page_number: true,
        black_and_white: true,
        printer_settings: Some(settings.into()),
        ..PageSetup::default()
    };
    sheet.print_options = PrintOptions {
        horizontal_centered: true,
        grid_lines: true,
        ..PrintOptions::default()
    };
    sheet.attachments.push(Attachment {
        kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings"
            .into(),
        target: settings.into(),
    });
    book.add_sheet(sheet).unwrap();
    book.parts.push(OpaquePart {
        path: settings.into(),
        content_type: Some(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings".into(),
        ),
        data: b"DEVMODE bytes".to_vec(),
    });

    let back = rewrite(&book);
    let (a, b) = (&book.sheets()[0], &back.sheets()[0]);
    assert_eq!(a.margins, b.margins);
    assert_eq!(a.page_setup, b.page_setup);
    assert_eq!(a.print_options, b.print_options);
    let part = back.parts.iter().find(|p| p.path == settings).unwrap();
    assert_eq!(part.data, b"DEVMODE bytes");

    // A sheet that sets nothing reads back with nothing set.
    let mut plain = Spreadsheet::empty();
    plain.add_sheet(Worksheet::new("Plain").unwrap()).unwrap();
    let back = rewrite(&plain);
    assert_eq!(back.sheets()[0].page_setup, PageSetup::default());
    assert_eq!(back.sheets()[0].margins, PageMargins::default());
}

/// Threaded comments and their authors are XML parts in xlsb as in xlsx:
/// they travel through an xlsb, and on into an xlsx, as they came.
#[test]
fn threaded_comments_travel_through_xlsb() {
    use excelerate::model::{Attachment, Comment, OpaquePart};
    const THREADS: &str = "xl/threadedComments/threadedComment1.xml";
    const PERSONS: &str = "xl/persons/person.xml";
    const NS: &str = "http://schemas.microsoft.com/office/2017/10/relationships/";
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Notes").unwrap();
    // The legacy note Excel keeps beside a thread, authored by its id.
    sheet.comments.insert(
        at("A1"),
        Comment {
            author: "tc={00000000-0001-0000-0000-000000000000}".into(),
            text: vec![TextRun {
                text: "Looks wrong".into(),
                font: None,
            }],
            visible: false,
            size: None,
        },
    );
    sheet.attachments.push(Attachment {
        kind: format!("{NS}threadedComment"),
        target: THREADS.into(),
    });
    book.add_sheet(sheet).unwrap();
    book.attachments.push(Attachment {
        kind: format!("{NS}person"),
        target: PERSONS.into(),
    });
    book.parts.push(OpaquePart {
        path: THREADS.into(),
        content_type: Some("application/vnd.ms-excel.threadedcomments+xml".into()),
        data: b"<ThreadedComments/>".to_vec(),
    });
    book.parts.push(OpaquePart {
        path: PERSONS.into(),
        content_type: Some("application/vnd.ms-excel.person+xml".into()),
        data: b"<personList/>".to_vec(),
    });

    let check = |back: &Spreadsheet| {
        let sheet = &back.sheets()[0];
        assert!(sheet.attachments.iter().any(|a| a.target == THREADS));
        assert!(back.attachments.iter().any(|a| a.target == PERSONS));
        for (path, data) in [(THREADS, "<ThreadedComments/>"), (PERSONS, "<personList/>")] {
            let part = back.parts.iter().find(|p| p.path == path).unwrap();
            assert_eq!(part.data, data.as_bytes());
            assert!(part.content_type.is_some(), "{path}");
        }
        assert_eq!(sheet.comments.len(), 1);
    };
    let back = rewrite(&book);
    check(&back);
    let mut bytes = Cursor::new(Vec::new());
    excelerate::writer::xlsx::write_xlsx_to(&back, &mut bytes).unwrap();
    check(&excelerate::reader::xlsx::read_xlsx_from(Cursor::new(bytes.into_inner())).unwrap());
}

/// The calculation settings: iteration, the mode and the flags of
/// `BrtCalcProp` read back as the `<calcPr>` attributes they were; a book
/// that sets none reads back with none.
#[test]
fn calculation_settings_survive_a_round_trip() {
    let mut book = Spreadsheet::new();
    book.calculation_properties = [
        ("calcMode", "manual"),
        ("fullCalcOnLoad", "1"),
        ("refMode", "R1C1"),
        ("iterate", "1"),
        ("iterateCount", "50"),
        ("iterateDelta", "0.01"),
        ("fullPrecision", "0"),
        ("concurrentCalc", "0"),
        ("concurrentManualCount", "4"),
    ]
    .into_iter()
    .map(|(k, v)| (k.to_owned(), v.to_owned()))
    .collect();
    let back = rewrite(&book);
    assert_eq!(back.calculation_properties, book.calculation_properties);
    assert_eq!(rewrite(&Spreadsheet::new()).calculation_properties, []);
}
