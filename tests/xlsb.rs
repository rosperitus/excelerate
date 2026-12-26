//! Reading xlsb, checked against the same workbook saved as xlsx.
//!
//! The pair lives in `tests/corpus/`, which git ignores, so with no corpus on
//! the machine this test passes having checked nothing - the same bargain
//! `tests/corpus.rs` makes.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::model::autofilter::{ColumnFilter, CustomFilter, FilterOperator};
use excelerate::model::{CellValue, PanePosition, PaneState, Spreadsheet};
use excelerate::reader::Format;
use excelerate::style::{NumberFormat, Pattern, StyleId};
use excelerate::{Range, Row};
use std::path::Path;

/// The workbook in both formats, or `None` when the corpus is not there.
fn pair() -> Option<(Spreadsheet, Spreadsheet)> {
    let stem = "tests/corpus/Finance_Ledger_100_Unique_Functions";
    let (binary, xml) = (format!("{stem}.xlsb"), format!("{stem}.xlsx"));
    if !Path::new(&binary).exists() || !Path::new(&xml).exists() {
        return None;
    }
    Some((
        excelerate::reader::read(&binary).expect("the xlsb reads"),
        excelerate::reader::read(&xml).expect("the xlsx reads"),
    ))
}

/// Whether a formula's result is one no two saves agree on.
fn volatile(formula: &str) -> bool {
    ["RAND(", "RANDBETWEEN(", "NOW(", "TODAY("]
        .iter()
        .any(|name| formula.contains(name))
}

/// Excel marks a name it does not know as a function of its own; the same
/// formula in the binary carries the name bare, and bare is what this crate
/// hands back - our engine knows `MAXIFS` by that name.
fn strip_marker(formula: &str) -> String {
    formula.replace("_xludf.", "")
}

#[test]
fn a_binary_workbook_reads_as_the_same_workbook_saved_as_xml() {
    let Some((binary, xml)) = pair() else {
        return;
    };
    assert_eq!(
        binary
            .sheets()
            .iter()
            .map(|s| s.title().to_owned())
            .collect::<Vec<_>>(),
        xml.sheets()
            .iter()
            .map(|s| s.title().to_owned())
            .collect::<Vec<_>>()
    );
    assert_eq!(
        binary
            .defined_names
            .iter()
            .map(|n| (n.name.as_str(), n.formula.as_str(), n.sheet, n.hidden))
            .collect::<Vec<_>>(),
        [
            ("_xlnm._FilterDatabase", "Ledger!$A$1:$M$241", Some(0), true),
            ("Transactions", "Ledger!$A$1:$M$241", None, false),
        ]
    );

    let (mut cells, mut unread) = (0, 0);
    // The last sheet holds what three pivot tables laid out, and the two
    // files were saved from separate refreshes: theirs has five departments
    // where ours has seven. That is a difference between the workbooks, not
    // between the readers, so the comparison stops at the sheets people typed.
    for (mine, theirs) in binary.sheets().iter().zip(xml.sheets()).take(3) {
        // Row heights and hidden rows, the saved view, and the auto filter
        // with the one comparison it keeps.
        assert_eq!(mine.rows, theirs.rows, "{}: rows", theirs.title());
        assert_eq!(mine.view, theirs.view, "{}: view", theirs.title());
        assert_eq!(
            mine.auto_filter,
            theirs.auto_filter,
            "{}: auto filter",
            theirs.title()
        );
        for (at, cell) in theirs.iter() {
            cells += 1;
            let ours = mine.get(at).map(|c| c.value.clone()).unwrap_or_default();
            let expected = &cell.value;
            if let CellValue::Formula { formula, cached } = expected {
                let formula = strip_marker(formula);
                match &ours {
                    CellValue::Formula {
                        formula: ours,
                        cached: theirs,
                    } => {
                        assert_eq!(*ours, formula, "{} {at}", theirs_title(mine));
                        if !volatile(&formula) {
                            assert_eq!(theirs, cached, "{} {at}", theirs_title(mine));
                        }
                    }
                    // A formula whose tokens this crate cannot read leaves
                    // the cached value standing. None of this workbook's do;
                    // the arm stays so that one starting to says so here
                    // rather than quietly.
                    other => {
                        assert_eq!(
                            Some(other),
                            cached.as_deref(),
                            "{} {at}",
                            theirs_title(mine)
                        );
                        unread += 1;
                    }
                }
                continue;
            }
            assert_eq!(&ours, expected, "{} {at}", theirs_title(mine));
        }
    }
    assert!(cells > 3000, "the workbook has cells: {cells}");
    assert_eq!(unread, 0, "every formula of the workbook reads");
}

#[test]
fn the_sheet_furniture_and_the_styles_read_as_they_do_from_the_xml() {
    let Some((binary, xml)) = pair() else {
        return;
    };
    // Every cell style, piece for piece: the number format that makes a
    // number a date, the font, the fill, the borders, the alignment and the
    // protection bits.
    assert_eq!(binary.styles.len(), xml.styles.len());
    for index in 0..binary.styles.len() {
        let id = StyleId::from_index(u32::try_from(index).unwrap());
        assert_eq!(
            binary.styles.get(id),
            xml.styles.get(id),
            "cell style {index}"
        );
    }
    let ledger = binary.sheet(0).unwrap();
    let dated = ledger
        .get(excelerate::CellRef::parse("B3").unwrap())
        .unwrap();
    assert_eq!(
        binary.styles.get(dated.style).unwrap().number_format,
        NumberFormat::Custom("yyyy\\-mm\\-dd".to_owned())
    );
    // The pieces of the sheet the assertions above compare in bulk, named
    // once so a change in them is read as a change and not as a diff.
    let pane = ledger.view.pane.clone().expect("the header row is frozen");
    assert_eq!(pane.y_split, 1);
    assert_eq!(pane.state, PaneState::Frozen);
    assert_eq!(pane.active_pane, PanePosition::BottomLeft);
    let filter = ledger.auto_filter.clone().expect("the ledger filters");
    assert_eq!(filter.range, Range::parse("A1:M241").unwrap());
    assert_eq!(
        filter.columns.first().map(|c| (c.col_id, c.filter.clone())),
        Some((
            12,
            Some(ColumnFilter::Custom {
                and: false,
                rules: vec![CustomFilter {
                    operator: FilterOperator::GreaterThan,
                    value: "1".to_owned(),
                }],
            })
        ))
    );
    assert!(
        ledger.rows[&Row::from_one_based(2).unwrap()].hidden,
        "row 2 is hidden"
    );

    let heading = ledger
        .get(excelerate::CellRef::parse("A1").unwrap())
        .unwrap();
    let heading = binary.styles.get(heading.style).unwrap();
    assert!(heading.font.bold, "the header row is bold");
    assert_eq!(heading.fill.pattern, Pattern::Solid);
}

/// The sheet's name, for the message of a failed assertion.
fn theirs_title(sheet: &excelerate::model::Worksheet) -> &str {
    sheet.title()
}

#[test]
fn the_package_says_which_of_the_two_it_is_itself() {
    let stem = "tests/corpus/Finance_Ledger_100_Unique_Functions";
    if !Path::new(&format!("{stem}.xlsb")).exists() {
        return;
    }
    // Both are zips whose first bytes say nothing beyond that; the parts
    // inside are what tell them apart, so a renamed file still reads.
    assert_eq!(
        excelerate::reader::format_of(format!("{stem}.xlsb")).unwrap(),
        Format::Xlsb
    );
    assert_eq!(
        excelerate::reader::format_of(format!("{stem}.xlsx")).unwrap(),
        Format::Xlsx
    );
    let bytes = std::fs::read(format!("{stem}.xlsb")).unwrap();
    let book = excelerate::reader::read_bytes(&bytes, None).unwrap();
    assert_eq!(book.sheets().len(), 4, "read from bytes, with no name");
}

/// `writer::xlsb::losses` lists what writing leaves out, by the code that
/// writes it, and the written file is indeed without each of them.
#[test]
#[expect(clippy::too_many_lines, reason = "one book with every loss")]
fn the_losses_of_a_write_are_listed_and_are_what_the_file_lacks() {
    use excelerate::model::chart::Anchor;
    use excelerate::model::control::{ControlKind, FormControl};
    use excelerate::model::scenario::Scenario;
    use excelerate::model::sparkline::{Sparkline, SparklineGroup, SparklineKind};
    use excelerate::model::{
        CfRule, CfRuleType, ConditionalFormat, DataValidation, DefinedName, ValidationType,
        Worksheet,
    };
    use excelerate::writer::xlsb::{XlsbLoss, losses, write_xlsb_to};
    use excelerate::{CellRef, at};

    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Sheet1").unwrap();
    sheet.set(at!("A1"), 1.0);
    sheet.set(at!("A2"), CellValue::formula("A1+1"));
    let rule = |formula: &str| DataValidation {
        sqref: vec![Range::parse("B1").unwrap()],
        kind: ValidationType::Custom,
        formula1: formula.into(),
        ..DataValidation::default()
    };
    sheet.data_validations = vec![rule("A1>0")];
    let cf = |formula: &str| CfRule {
        kind: CfRuleType::Expression,
        formulas: vec![formula.into()],
        ..CfRule::default()
    };
    sheet.conditional_formats.push(ConditionalFormat {
        sqref: vec![Range::parse("C1").unwrap()],
        rules: vec![cf("A1>0")],
    });
    book.add_sheet(sheet).unwrap();
    book.defined_names.push(DefinedName {
        name: "Kept".into(),
        sheet: None,
        formula: "Sheet1!$A$1".into(),
        hidden: false,
        comment: None,
    });
    let clean = book.clone();
    assert_eq!(losses(&clean), [], "nothing is lost from a plain book");

    let sheet = book.sheet_mut(0).unwrap();
    sheet.data_validations.push(rule("LAMBDA(x,x>0)(A1)"));
    sheet.conditional_formats[0]
        .rules
        .push(cf("LAMBDA(x,x>0)(A1)"));
    sheet.set(at!("A3"), CellValue::formula("LAMBDA(x,x+1)(A1)"));
    sheet
        .controls
        .push(FormControl::new(ControlKind::CheckBox, Anchor::default()));
    let mut group = SparklineGroup::new(SparklineKind::Line);
    group.sparklines.push(Sparkline {
        data: Some("Sheet1!A1:A2".into()),
        location: at!("D1"),
    });
    sheet.sparklines.push(group);
    sheet.scenarios.list.push(Scenario {
        name: "Best".into(),
        ..Scenario::default()
    });
    sheet
        .ignored_errors
        .push(excelerate::model::IgnoredError::default());
    sheet
        .custom_views
        .push(excelerate::model::custom_view::CustomSheetView::default());
    book.defined_names.push(DefinedName {
        name: "Inc".into(),
        sheet: None,
        formula: "LAMBDA(x,x+1)".into(),
        hidden: false,
        comment: None,
    });
    let lost = losses(&book);
    assert_eq!(
        lost,
        [
            XlsbLoss::Controls { sheet: 0 },
            XlsbLoss::Sparklines { sheet: 0 },
            XlsbLoss::Scenarios { sheet: 0 },
            XlsbLoss::IgnoredErrors { sheet: 0 },
            XlsbLoss::Formula {
                sheet: 0,
                cell: CellRef::parse("A3").unwrap()
            },
            XlsbLoss::Validation { sheet: 0, index: 1 },
            XlsbLoss::ConditionalRule {
                sheet: 0,
                format: 0,
                rule: 1
            },
            XlsbLoss::Name { index: 1 },
            XlsbLoss::CustomViews,
        ]
    );

    let mut bytes = Vec::new();
    write_xlsb_to(&book, std::io::Cursor::new(&mut bytes)).unwrap();
    let back = excelerate::reader::xlsb::read_xlsb_from(std::io::Cursor::new(bytes)).unwrap();
    let ws = back.sheet(0).unwrap();
    assert!(ws.controls.is_empty() && ws.sparklines.is_empty());
    assert_eq!(ws.scenarios.list, []);
    assert!(
        !matches!(
            ws.get(at!("A3")).map(|c| &c.value),
            Some(CellValue::Formula { .. })
        ),
        "the formula is written as its value"
    );
    assert_eq!(ws.data_validations.len(), 1);
    assert_eq!(ws.data_validations[0].formula1, "A1>0");
    assert_eq!(ws.conditional_formats[0].rules.len(), 1);
    assert_eq!(ws.conditional_formats[0].rules[0].formulas, ["A1>0"]);
    assert_eq!(back.defined_names[0].formula, "Sheet1!$A$1");
    assert_eq!(
        back.defined_names[1].formula, "#REF!",
        "the name lost its formula"
    );
}
