//! Recalculation: the whole workbook, one sheet, or only what an edit reached.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::coordinate::CellRef;
use excelerate::formula::eval::{
    Dependencies, iteration, missing_files, precedents, recalculate, recalculate_cell,
    recalculate_from, set_iteration,
};
use excelerate::formula::what_if::SeekLimits;
use excelerate::model::{
    Attachment, CellValue, ExternalBook, ExternalSheet, OpaquePart, Spreadsheet, Worksheet,
};
use excelerate::progress::Options;
use excelerate::reader::xlsx::read_xlsx_from;
use excelerate::writer::xlsx::write_xlsx_to;
use std::io::Cursor;

/// `A1=2`, `A2=3`, `A3=A1+A2`, `A4=A3*10`, and `B1` reading nothing of theirs.
fn book() -> Spreadsheet {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("First").unwrap();
    sheet.set(at("A1"), 2.0);
    sheet.set(at("A2"), 3.0);
    sheet.set(at("A3"), formula("A1+A2"));
    sheet.set(at("A4"), formula("A3*10"));
    sheet.set(at("B1"), formula("7*6"));
    book.add_sheet(sheet).unwrap();

    let mut other = Worksheet::new("Second").unwrap();
    other.set(at("A1"), formula("First!A3+1"));
    book.add_sheet(other).unwrap();
    book
}

fn at(address: &str) -> CellRef {
    CellRef::parse(address).unwrap()
}

fn formula(text: &str) -> CellValue {
    CellValue::Formula {
        formula: text.to_owned(),
        cached: None,
    }
}

/// A formula whose stored result is not what it computes.
fn stale(text: &str, cached: f64) -> CellValue {
    CellValue::Formula {
        formula: text.to_owned(),
        cached: Some(Box::new(CellValue::Number(cached))),
    }
}

/// The cached value of a cell, as a number.
fn cached(book: &Spreadsheet, sheet: usize, address: &str) -> Option<f64> {
    match &book.sheet(sheet)?.get(at(address))?.value {
        CellValue::Formula { cached, .. } => match cached.as_deref()? {
            CellValue::Number(n) => Some(*n),
            other => panic!("{address} is {other:?}"),
        },
        CellValue::Number(n) => Some(*n),
        other => panic!("{address} is {other:?}"),
    }
}

#[test]
fn the_whole_workbook_or_one_sheet() {
    let mut book = book();
    assert_eq!(cached(&book, 0, "A3"), None);

    assert_eq!(recalculate(&mut book, Some(0), &Options::default()), 3);
    assert_eq!(cached(&book, 0, "A3"), Some(5.0));
    assert_eq!(cached(&book, 0, "A4"), Some(50.0));
    assert_eq!(cached(&book, 1, "A1"), None, "the other sheet is untouched");

    assert_eq!(recalculate(&mut book, None, &Options::default()), 4);
    assert_eq!(cached(&book, 1, "A1"), Some(6.0));
}

#[test]
fn an_edit_reaches_only_what_reads_it() {
    let mut book = book();
    recalculate(&mut book, None, &Options::default());

    book.sheet_mut(0).unwrap().set(at("A1"), 10.0);
    // A3 reads A1, A4 reads A3, and Second!A1 reads A3 across sheets. B1 reads
    // none of them and is not recomputed.
    assert_eq!(recalculate_from(&mut book, &[(0, at("A1"))]), 3);
    assert_eq!(cached(&book, 0, "A3"), Some(13.0));
    assert_eq!(cached(&book, 0, "A4"), Some(130.0));
    assert_eq!(cached(&book, 1, "A1"), Some(14.0));
    assert_eq!(cached(&book, 0, "B1"), Some(42.0));

    // An edit nothing reads costs nothing.
    book.sheet_mut(0).unwrap().set(at("Z99"), 1.0);
    assert_eq!(recalculate_from(&mut book, &[(0, at("Z99"))]), 0);
}

#[test]
fn a_range_counts_as_reading_every_cell_in_it() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("First").unwrap();
    for row in 1..=5 {
        sheet.set(at(&format!("A{row}")), f64::from(row));
    }
    sheet.set(at("C1"), formula("SUM(A1:A5)"));
    sheet.set(at("C2"), formula("SUM(B1:B5)"));
    book.add_sheet(sheet).unwrap();
    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "C1"), Some(15.0));

    book.sheet_mut(0).unwrap().set(at("A3"), 30.0);
    assert_eq!(recalculate_from(&mut book, &[(0, at("A3"))]), 1);
    assert_eq!(cached(&book, 0, "C1"), Some(42.0));
    assert_eq!(cached(&book, 0, "C2"), Some(0.0), "reads another column");
}

#[test]
fn a_wide_sheet_recomputes_only_the_column_that_moved() {
    // A thousand independent formulas; an edit reaches the one that reads it.
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("First").unwrap();
    for row in 1..=1000 {
        sheet.set(at(&format!("A{row}")), f64::from(row));
        sheet.set(at(&format!("B{row}")), formula(&format!("A{row}*2")));
    }
    book.add_sheet(sheet).unwrap();

    assert_eq!(recalculate(&mut book, None, &Options::default()), 1000);
    assert_eq!(cached(&book, 0, "B7"), Some(14.0));

    book.sheet_mut(0).unwrap().set(at("A7"), 100.0);
    assert_eq!(recalculate_from(&mut book, &[(0, at("A7"))]), 1);
    assert_eq!(cached(&book, 0, "B7"), Some(200.0));
    assert_eq!(cached(&book, 0, "B8"), Some(16.0));
}

#[test]
fn one_index_serves_a_run_of_edits() {
    use excelerate::formula::eval::Dependencies;

    let mut book = book();
    let mut deps = Dependencies::of(&book);
    assert_eq!(deps.len(), 4);
    recalculate(&mut book, None, &Options::default());

    // A batch of edits is one pass, not one per cell.
    book.sheet_mut(0).unwrap().set(at("A1"), 10.0);
    book.sheet_mut(0).unwrap().set(at("A2"), 20.0);
    let touched = deps.recalculate_from(&mut book, &[(0, at("A1")), (0, at("A2"))]);
    assert_eq!(touched, 3);
    assert_eq!(cached(&book, 0, "A3"), Some(30.0));
    assert_eq!(cached(&book, 0, "A4"), Some(300.0));

    // A value edit leaves the index valid, so it is reused as it is.
    book.sheet_mut(0).unwrap().set(at("A1"), 1.0);
    assert_eq!(deps.recalculate_from(&mut book, &[(0, at("A1"))]), 3);
    assert_eq!(cached(&book, 0, "A3"), Some(21.0));

    // A formula edit does not: the index has to be told.
    book.sheet_mut(0).unwrap().set(at("B1"), formula("A1*100"));
    deps.note(&book, 0, at("B1"));
    assert_eq!(deps.len(), 4);
    assert_eq!(deps.recalculate_from(&mut book, &[(0, at("A1"))]), 4);
    assert_eq!(cached(&book, 0, "B1"), Some(100.0));

    // And a formula deleted leaves the index one shorter.
    book.sheet_mut(0).unwrap().set(at("B1"), 0.0);
    deps.note(&book, 0, at("B1"));
    assert_eq!(deps.len(), 3);

    // Without the kept graph an edit answers the same, only builds it anew.
    deps.keep_graph(false);
    book.sheet_mut(0).unwrap().set(at("A1"), 2.0);
    assert_eq!(deps.recalculate_from(&mut book, &[(0, at("A1"))]), 3);
    assert_eq!(cached(&book, 0, "A3"), Some(22.0));
}

/// A workbook that links to a closed one recalculates from the cached values
/// its `externalLink` part holds, and those survive a round trip through the
/// package.
#[test]
fn a_link_to_another_workbook_recalculates_from_its_cache() {
    let link = br#"<?xml version="1.0"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
 <externalBook r:id="rId1">
  <sheetNames><sheetName val="Prices"/></sheetNames>
  <sheetDataSet><sheetData sheetId="0">
   <row r="1"><cell r="A1"><v>41</v></cell><cell r="B1" t="str"><v>tea</v></cell></row>
   <row r="2"><cell r="A2"><v>1</v></cell></row>
  </sheetData></sheetDataSet>
 </externalBook>
</externalLink>"#;
    let rels = br#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
 <Relationship Id="rId1" Target="file:///C:/work/prices.xlsx" TargetMode="External"
   Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"/>
</Relationships>"#;

    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Report").unwrap();
    sheet.set(at("A1"), formula("[1]Prices!A1+1"));
    sheet.set(at("A2"), formula("SUM([1]Prices!A1:A2)"));
    sheet.set(at("A3"), formula("[1]Prices!B1"));
    sheet.set(at("A4"), formula("[1]Prices!Z9"));
    sheet.set(at("A5"), formula("[2]Prices!A1"));
    // A link spelled by its file is answered by reading that file, which
    // Excel asks for; without it, as after Cancel, it is a broken reference,
    // even when a link to a file of that name is cached.
    sheet.set(at("A6"), formula("[prices.xlsx]Prices!A1+1"));
    sheet.set(at("A7"), formula(r"'C:\work\[PRICES.XLSX]Prices'!A2"));
    sheet.set(at("A8"), formula("[other.xlsx]Prices!A1"));
    book.add_sheet(sheet).unwrap();
    book.attachments.push(Attachment {
        kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
            .into(),
        target: "xl/externalLinks/externalLink1.xml".into(),
    });
    for (path, data) in [
        ("xl/externalLinks/externalLink1.xml", &link[..]),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", &rels[..]),
    ] {
        book.parts.push(OpaquePart {
            path: path.into(),
            content_type: None,
            data: data.to_vec(),
        });
    }

    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut book = read_xlsx_from(Cursor::new(&bytes)).unwrap();

    assert_eq!(book.external.len(), 1);
    assert_eq!(
        book.external[0].path.as_deref(),
        Some("file:///C:/work/prices.xlsx")
    );

    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "A1"), Some(42.0));
    assert_eq!(cached(&book, 0, "A2"), Some(42.0));
    let text = |address: &str| match &book.sheet(0).unwrap().get(at(address)).unwrap().value {
        CellValue::Formula { cached, .. } => format!("{:?}", cached.as_deref()),
        other => panic!("{address} is {other:?}"),
    };
    assert!(text("A3").contains("tea"));
    // Nothing cached for that cell reads as empty, as Excel shows it.
    assert_eq!(cached(&book, 0, "A4"), Some(0.0));
    // A link that is not there at all is a broken reference, not a blank.
    assert!(text("A5").contains("Ref"));
    for address in ["A6", "A7", "A8"] {
        assert!(text(address).contains("Ref"), "{address}");
    }

    // The book says which files those are, and a link with that path answers
    // them - what picking the file in Excel's dialog does.
    assert_eq!(
        missing_files(&book),
        ["prices.xlsx", r"C:\work\PRICES.XLSX", "other.xlsx"]
    );
    let mut prices = book.external[0].clone();
    prices.path = Some(r"c:\work\prices.xlsx".into());
    book.external.push(prices);
    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "A7"), Some(1.0));
    assert!(format!("{:?}", book.sheet(0).unwrap().get(at("A6")).unwrap().value).contains("Ref"));
    assert_eq!(missing_files(&book), ["prices.xlsx", "other.xlsx"]);
}

/// A link the model holds with no part behind it - a workbook read from xls,
/// or built by hand - is written as the part Excel writes, so the cache is
/// still there for `[1]` when the file is read again.
#[test]
fn a_link_held_only_by_the_model_is_written_as_its_part() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Report").unwrap();
    sheet.set(at("A1"), formula("'[1]Price list'!B2*2"));
    sheet.set(at("A2"), formula("[1]Notes!A1"));
    book.add_sheet(sheet).unwrap();
    let cells = |pairs: &[(&str, CellValue)]| {
        pairs
            .iter()
            .map(|(a, v)| {
                let a = at(a);
                ((a.row, a.col), v.clone())
            })
            .collect()
    };
    book.external.push(ExternalBook {
        path: Some("file:///C:/work/prices.xls".into()),
        sheets: vec![
            ExternalSheet {
                name: "Price list".into(),
                cells: cells(&[("B2", CellValue::Number(21.0))]),
            },
            ExternalSheet {
                name: "Notes".into(),
                cells: cells(&[("A1", CellValue::text("a & b"))]),
            },
        ],
    });

    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut again = read_xlsx_from(Cursor::new(&bytes)).unwrap();
    assert_eq!(again.external, book.external);
    recalculate(&mut again, None, &Options::default());
    assert_eq!(cached(&again, 0, "A1"), Some(42.0));
    match &again.sheet(0).unwrap().get(at("A2")).unwrap().value {
        CellValue::Formula { cached, .. } => {
            assert_eq!(cached.as_deref(), Some(&CellValue::text("a & b")));
        }
        other => panic!("A2 is {other:?}"),
    }
}

/// A volatile function is not described by what it reads: `RAND` has no
/// inputs at all, and `INDIRECT` builds its reference while evaluating. Both
/// are recomputed by an edit that reaches neither.
#[test]
fn volatile_formulas_recompute_on_any_edit() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("First").unwrap();
    sheet.set(at("A1"), 2.0);
    sheet.set(at("B1"), 5.0);
    sheet.set(at("C1"), formula("INDIRECT(\"B1\")"));
    sheet.set(at("D1"), formula("C1*2"));
    sheet.set(at("E1"), formula("1+1"));
    book.add_sheet(sheet).unwrap();

    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "C1"), Some(5.0));
    assert_eq!(cached(&book, 0, "D1"), Some(10.0));

    // The edit touches neither C1 nor B1, yet the volatile call and what
    // reads it are brought up to date all the same.
    book.sheet_mut(0).unwrap().set(at("B1"), 7.0);
    let computed = recalculate_from(&mut book, &[(0, at("A1"))]);
    assert_eq!(cached(&book, 0, "C1"), Some(7.0));
    assert_eq!(cached(&book, 0, "D1"), Some(14.0));
    // `E1` reads nothing and calls nothing volatile: it stays out of the pass.
    assert_eq!(computed, 2);
}

fn chain(deep: u32, last: CellValue) -> Spreadsheet {
    use excelerate::coordinate::{Col, Row};

    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    let cell = |row: u32| CellRef::new(Col::new(0).unwrap(), Row::new(row - 1).unwrap());
    sheet.set(cell(deep + 1), last);
    for row in 1..=deep {
        sheet.set(cell(row), formula(&format!("A{}+1", row + 1)));
    }
    book.add_sheet(sheet).unwrap();
    book
}

/// A chain of formulas is computed by recursion, so an untrusted workbook must
/// not be able to drive it off the stack - and a long one must still add up.
#[test]
fn a_long_chain_of_formulas_adds_up() {
    let deep: u32 = 5_000;
    let mut book = chain(deep, CellValue::Number(1.0));
    // Computed in dependency order, so the chain costs no recursion at all.
    assert_eq!(
        recalculate(&mut book, None, &Options::default()),
        deep as usize
    );
    assert_eq!(cached(&book, 0, "A1"), Some(f64::from(deep) + 1.0));

    // Asked for one cell, the engine follows the chain itself, a stretch at
    // a time.
    let mut book = chain(50_000, CellValue::Number(1.0));
    assert!(recalculate_cell(&mut book, 0, at("A1")));
    assert_eq!(cached(&book, 0, "A1"), Some(50_001.0));
}

/// A cycle longer than the stretch followed in one go ends as a cycle does.
#[test]
fn a_long_cycle_ends() {
    let mut book = chain(3_000, formula("A1+1"));
    assert!(recalculate_cell(&mut book, 0, at("A1")));
    let CellValue::Formula { cached, .. } = &book.sheet(0).unwrap().get(at("A1")).unwrap().value
    else {
        panic!("not a formula")
    };
    assert!(
        matches!(cached.as_deref(), Some(CellValue::Error(_))),
        "{cached:?}"
    );
}

/// The same for one formula nested into itself: the parser refuses it rather
/// than recursing to the bottom of the stack.
#[test]
fn a_formula_nested_too_deeply_is_refused() {
    let deep = 100_000;
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    sheet.set(
        at("A1"),
        formula(&format!("{}1{}", "(".repeat(deep), ")".repeat(deep))),
    );
    book.add_sheet(sheet).unwrap();

    recalculate(&mut book, None, &Options::default());
    let CellValue::Formula { cached, .. } = &book.sheet(0).unwrap().get(at("A1")).unwrap().value
    else {
        panic!("not a formula")
    };
    // A formula that does not parse is `#NAME?`, as any other unparseable one.
    assert!(format!("{:?}", cached.as_deref()).contains("Name"));
}

/// One cell, and only that one: `recalculate_cell` computes the formula it is
/// pointed at, not the formulas reading it.
#[test]
fn one_cell_recalculates_by_itself() {
    let mut book = book();

    assert!(recalculate_cell(&mut book, 0, at("A3")));
    assert_eq!(cached(&book, 0, "A3"), Some(5.0));
    // `A4` reads `A3` and was left alone, which is what tells this apart from
    // `recalculate_from`.
    assert_eq!(cached(&book, 0, "A4"), None);
    // What the formula reads is computed on the way, but only in the engine's
    // own cache: `A1` is a number, not a formula, and nothing else was stored.
    assert_eq!(cached(&book, 1, "A1"), None);

    // A cell holding no formula is nothing to recompute, and neither is a
    // sheet that is not there.
    assert!(!recalculate_cell(&mut book, 0, at("A1")));
    assert!(!recalculate_cell(&mut book, 0, at("Z99")));
    assert!(!recalculate_cell(&mut book, 9, at("A3")));
}

/// An array formula entered over a column keeps the whole array in its first
/// cell and the rest of it as stored values below. Read through a range, each
/// cell is one value: the first cell must not bring the whole array along.
#[test]
fn an_array_formula_is_one_value_when_its_cell_is_read() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("First").unwrap();
    sheet.set(at("A1"), formula("TRANSPOSE({1,2,3})"));
    sheet.set(at("A2"), 2.0);
    sheet.set(at("A3"), 3.0);
    sheet.set(at("B1"), formula("COUNTA(A1:A3)"));
    sheet.set(at("B2"), formula("SUM(A1:A3)"));
    sheet.set(at("B3"), formula("A1*10"));
    book.add_sheet(sheet).unwrap();
    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "B1"), Some(3.0));
    assert_eq!(cached(&book, 0, "B2"), Some(6.0));
    assert_eq!(cached(&book, 0, "B3"), Some(10.0));
}

/// A formula answering with a range shows the cell of that range in its own
/// row or column; an array formula keeps the range and shows its top left.
#[test]
fn implicit_intersection_picks_the_formula_row() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    for (i, n) in [10.0, 20.0, 30.0].into_iter().enumerate() {
        sheet.set(at(&format!("A{}", i + 1)), n);
        sheet.set(at(&format!("B{}", i + 1)), n + 1.0);
    }
    sheet.set(at("C2"), formula("A1:A3"));
    sheet.set(at("C9"), formula("A1:A3"));
    // Excel's own example: the second row of a 2D range, taken in column B.
    sheet.set(at("B7"), formula("INDEX(A1:B3,2,0)"));
    sheet.set(at("D3"), formula("A1:A3"));
    sheet
        .array_formulas
        .push(excelerate::coordinate::Range::parse("D3:D5").unwrap());
    book.add_sheet(sheet).unwrap();
    recalculate(&mut book, None, &Options::default());

    // Round trip keeps the array flag.
    let mut bytes = Cursor::new(Vec::new());
    write_xlsx_to(&book, &mut bytes).unwrap();
    let mut book = read_xlsx_from(Cursor::new(bytes.into_inner())).unwrap();
    recalculate(&mut book, None, &Options::default());

    assert_eq!(cached(&book, 0, "C2"), Some(20.0));
    assert!(matches!(
        book.sheet(0).unwrap().get(at("C9")).map(|c| &c.value),
        Some(CellValue::Formula { cached: Some(v), .. })
            if **v == CellValue::Error(excelerate::error::CellError::Value)
    ));
    assert_eq!(cached(&book, 0, "B7"), Some(21.0));
    assert_eq!(cached(&book, 0, "D3"), Some(10.0));
}

/// Inside a formula that is not an array formula a range met by an operator or
/// a value parameter is one cell too; an array parameter and an array formula
/// keep it whole.
#[test]
fn implicit_intersection_reaches_operators_and_parameters() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    for (i, n) in [-1.0, -2.0, -3.0].into_iter().enumerate() {
        sheet.set(at(&format!("A{}", i + 1)), n);
    }
    sheet.set(at("B2"), formula("A1:A3*10"));
    sheet.set(at("C2"), formula("ABS(A1:A3)"));
    sheet.set(at("D2"), formula("SUM(A1:A3*2)"));
    sheet.set(at("E2"), formula("SUMPRODUCT(A1:A3*2)"));
    sheet.set(at("F2"), formula("IF(A1:A3<-1,7,0)"));
    sheet.set(at("G2"), formula("Vals+1"));
    sheet.set(at("H9"), formula("A1:A3*10"));
    sheet.set(at("I1"), formula("SUM(A1:A3*2)"));
    sheet
        .array_formulas
        .push(excelerate::coordinate::Range::parse("I1").unwrap());
    book.add_sheet(sheet).unwrap();
    book.defined_names.push(excelerate::model::DefinedName {
        name: "Vals".to_owned(),
        sheet: None,
        formula: "S!$A$1:$A$3".to_owned(),
        hidden: false,
        comment: None,
    });
    recalculate(&mut book, None, &Options::default());

    assert_eq!(cached(&book, 0, "B2"), Some(-20.0));
    assert_eq!(cached(&book, 0, "C2"), Some(2.0));
    assert_eq!(cached(&book, 0, "D2"), Some(-4.0));
    assert_eq!(cached(&book, 0, "E2"), Some(-12.0));
    assert_eq!(cached(&book, 0, "F2"), Some(7.0));
    assert_eq!(cached(&book, 0, "G2"), Some(-1.0));
    assert!(matches!(
        book.sheet(0).unwrap().get(at("H9")).map(|c| &c.value),
        Some(CellValue::Formula { cached: Some(v), .. })
            if **v == CellValue::Error(excelerate::error::CellError::Value)
    ));
    assert_eq!(cached(&book, 0, "I1"), Some(-12.0));
}

/// Past twenty thousand formulas a pass runs on several threads, each with an
/// engine of its own. What it works out has to be what one thread does.
#[test]
fn a_book_large_enough_for_threads_adds_up_the_same() {
    use excelerate::coordinate::{Col, Row};

    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    let cell = |col: u32, row: u32| CellRef::new(Col::new(col).unwrap(), Row::new(row).unwrap());
    // Four columns over eight thousand rows: a constant, a chain of three
    // across it, and a column read by a total at the bottom of each run.
    let rows = 8_000;
    for row in 0..rows {
        sheet.set(cell(0, row), CellValue::Number(f64::from(row) + 1.0));
        let r = row + 1;
        sheet.set(cell(1, row), formula(&format!("A{r}*2")));
        sheet.set(cell(2, row), formula(&format!("B{r}+A{r}")));
        sheet.set(cell(3, row), formula(&format!("SUM(A{r}:C{r})")));
    }
    sheet.set(cell(4, 0), formula(&format!("SUM(D1:D{rows})")));
    book.add_sheet(sheet).unwrap();

    // The default, one thread, and a limit of three.
    for options in [
        Options::default(),
        Options::new().threads(1),
        Options::new().threads(3),
    ] {
        let mut book = book.clone();
        let computed = recalculate(&mut book, None, &options);
        assert_eq!(computed, (rows * 3 + 1) as usize);
        for row in [0, 1, 4_999, rows - 1] {
            let r = row + 1;
            let a = f64::from(row) + 1.0;
            assert_eq!(cached(&book, 0, &format!("B{r}")), Some(a * 2.0));
            assert_eq!(cached(&book, 0, &format!("C{r}")), Some(a * 3.0));
            assert_eq!(cached(&book, 0, &format!("D{r}")), Some(a * 6.0));
        }
        let total = f64::from(rows) * (f64::from(rows) + 1.0) / 2.0 * 6.0;
        assert_eq!(cached(&book, 0, "E1"), Some(total), "{options:?}");
    }
}

/// A formula reading a defined name follows it: the edit that changes what the
/// name points at reaches the formula, and an edit elsewhere does not.
#[test]
fn a_name_is_followed_to_the_cells_it_stands_for() {
    use excelerate::model::DefinedName;

    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    sheet.set(at("B1"), 10.0);
    sheet.set(at("C1"), 100.0);
    sheet.set(at("A1"), formula("Rate*2"));
    sheet.set(at("A2"), formula("A1+1"));
    book.add_sheet(sheet).unwrap();
    book.defined_names.push(DefinedName {
        name: "Rate".into(),
        sheet: None,
        formula: "S!$B$1".into(),
        hidden: false,
        comment: None,
    });
    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "A1"), Some(20.0));

    book.sheet_mut(0).unwrap().set(at("B1"), 11.0);
    assert_eq!(recalculate_from(&mut book, &[(0, at("B1"))]), 2);
    assert_eq!(cached(&book, 0, "A1"), Some(22.0));
    assert_eq!(cached(&book, 0, "A2"), Some(23.0));

    // `C1` is nothing to either of them.
    book.sheet_mut(0).unwrap().set(at("C1"), 101.0);
    assert_eq!(recalculate_from(&mut book, &[(0, at("C1"))]), 0);
}

/// An edit computes the formulas it reached and trusts what the rest of the
/// book already says - which is the promise of `recalculate_from`: the cached
/// values around the edit are the ones from before it.
#[test]
fn an_edit_stands_on_the_values_already_stored() {
    let mut book = book();
    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "A3"), Some(5.0));

    // A cache nobody asked to refresh: `A3` says 500 though `A1+A2` is 5.
    if let CellValue::Formula { cached, .. } = &mut book.sheet_mut(0).unwrap().entry(at("A3")).value
    {
        *cached = Some(Box::new(CellValue::Number(500.0)));
    }
    // The edit below reaches `A4`, which reads `A3` - and takes `A3` as it
    // stands rather than computing it again.
    book.sheet_mut(1).unwrap().set(at("B1"), 1.0);
    let computed = recalculate_from(&mut book, &[(1, at("B1"))]);
    assert_eq!(computed, 0, "nothing reads Second!B1");
    book.sheet_mut(0).unwrap().set(at("A2"), 3.0);
    recalculate_from(&mut book, &[(0, at("A2"))]);
    assert_eq!(cached(&book, 0, "A3"), Some(5.0), "A3 was recomputed");
    assert_eq!(cached(&book, 0, "A4"), Some(50.0));
}

#[test]
fn an_array_formula_lays_its_answer_over_its_area() {
    // `{=A1:A3*2}` entered over B1:B4, as Ctrl+Shift+Enter leaves it: the
    // formula in B1, the rest of the area holding values, and one cell more
    // than the array has rows.
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("First").unwrap();
    for (row, n) in [(1, 1.0), (2, 2.0), (3, 3.0)] {
        sheet.set(at(&format!("A{row}")), n);
    }
    sheet.set(at("B1"), formula("A1:A3*2"));
    sheet
        .array_formulas
        .push(excelerate::Range::parse("B1:B4").unwrap());
    sheet.set(at("C1"), formula("SUM(B1:B3)"));
    book.add_sheet(sheet).unwrap();

    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "B1"), Some(2.0));
    assert_eq!(cached(&book, 0, "B3"), Some(6.0));
    assert_eq!(
        book.sheet(0).unwrap().get(at("B4")).unwrap().value,
        CellValue::Error(excelerate::CellError::Na),
        "past the array's last row"
    );
    assert_eq!(cached(&book, 0, "C1"), Some(12.0));

    // An edit of what the array reads reaches the whole area, and what reads
    // the area sees the new values in the same pass.
    book.sheet_mut(0).unwrap().set(at("A2"), 10.0);
    recalculate_from(&mut book, &[(0, at("A2"))]);
    assert_eq!(cached(&book, 0, "B2"), Some(20.0));
    assert_eq!(cached(&book, 0, "C1"), Some(28.0));
}

/// A reference a function hands back at run time narrows like one written
/// out: `IF`, `CHOOSE`, `OFFSET` and `INDIRECT` in row 2 over A1:A3 give A2.
#[test]
fn implicit_intersection_reaches_references_built_at_run_time() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    for (i, n) in [10.0, 20.0, 30.0].into_iter().enumerate() {
        sheet.set(at(&format!("A{}", i + 1)), n);
    }
    sheet.set(at("B2"), formula("IF(TRUE,A1:A3,0)"));
    sheet.set(at("C2"), formula("CHOOSE(2,0,A1:A3)"));
    sheet.set(at("D2"), formula("OFFSET(A1,0,0,3,1)"));
    sheet.set(at("E2"), formula("INDIRECT(\"A1:A3\")+1"));
    sheet.set(at("F2"), formula("IF(FALSE,A1:A3,5)"));
    sheet.set(at("G2"), formula("OFFSET(A1,2,0)*2"));
    // An array parameter keeps the reference whole.
    sheet.set(at("H2"), formula("SUM(IF(TRUE,A1:A3,0))"));
    sheet.set(at("I9"), formula("OFFSET(A1,0,0,3,1)"));
    book.add_sheet(sheet).unwrap();
    recalculate(&mut book, None, &Options::default());

    assert_eq!(cached(&book, 0, "B2"), Some(20.0));
    assert_eq!(cached(&book, 0, "C2"), Some(20.0));
    assert_eq!(cached(&book, 0, "D2"), Some(20.0));
    assert_eq!(cached(&book, 0, "E2"), Some(21.0));
    assert_eq!(cached(&book, 0, "F2"), Some(5.0));
    assert_eq!(cached(&book, 0, "G2"), Some(60.0));
    assert_eq!(cached(&book, 0, "H2"), Some(60.0));
    assert!(matches!(
        book.sheet(0).unwrap().get(at("I9")).map(|c| &c.value),
        Some(CellValue::Formula { cached: Some(v), .. })
            if **v == CellValue::Error(excelerate::error::CellError::Value)
    ));
}

#[test]
fn readers_are_the_formulas_naming_a_cell_or_a_range_holding_it() {
    use excelerate::formula::eval::Dependencies;

    let mut book = book();
    book.sheet_mut(0)
        .unwrap()
        .set(at("C1"), formula("SUM(A1:A3)"));
    let mut deps = Dependencies::of(&book);
    assert_eq!(deps.readers(0, at("A1")), [(0, at("A3")), (0, at("C1"))]);
    assert_eq!(
        deps.readers(0, at("A3")),
        [(0, at("A4")), (0, at("C1")), (1, at("A1"))]
    );
    assert_eq!(deps.readers(0, at("B1")), []);
    // The second sheet's A3 is not the first one's.
    assert_eq!(deps.readers(1, at("A3")), []);

    book.sheet_mut(0).unwrap().set(at("C1"), 5.0);
    deps.note(&book, 0, at("C1"));
    assert_eq!(deps.readers(0, at("A1")), [(0, at("A3"))]);
}

/// A table reference reads the cells the table has: its readers are known,
/// and resolving it gives the sheet and rectangle.
#[test]
fn table_references_are_resolved_and_have_readers() {
    use excelerate::coordinate::Range;
    use excelerate::formula::eval::{Dependencies, Engine, Origin, resolve_table};
    use excelerate::formula::parser::{Expr, parse};
    use excelerate::model::table::Table;

    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Data").unwrap();
    // Header in row 1, body A2:B4, totals in row 5.
    let mut table = Table::new(1, "Sales", Range::parse("A1:B5").unwrap(), ["Item", "Qty"]);
    table.totals_row_count = Some(1);
    sheet.tables.push(table);
    for row in 2..=4 {
        sheet.set(at(&format!("B{row}")), f64::from(row));
    }
    sheet.set(at("D1"), formula("SUM(Sales[Qty])"));
    sheet.set(at("D2"), formula("Sales[[#Headers],[Item]:[Qty]]"));
    sheet.set(at("D3"), formula("Sales[[#Totals],[Qty]]"));
    book.add_sheet(sheet).unwrap();

    let origin = Origin::new(0, at("D1"));
    let area = |text: &str| {
        let Ok(Expr::Structured(reference)) = parse(text) else {
            panic!("{text} is a structured reference");
        };
        resolve_table(&book, origin, &reference)
    };
    assert_eq!(area("Sales[Qty]"), Ok((0, Range::parse("B2:B4").unwrap())));
    assert_eq!(
        area("Sales[#Headers]"),
        Ok((0, Range::parse("A1:B1").unwrap()))
    );
    assert_eq!(
        area("Sales[[#Totals],[Qty]]"),
        Ok((0, Range::parse("B5").unwrap()))
    );
    assert_eq!(
        area("Sales[[#Headers],[#Data],[Item]]"),
        Ok((0, Range::parse("A1:A4").unwrap()))
    );
    let mut engine = Engine::new(&book);
    assert_eq!(
        engine.area_of(origin, &parse("Sales[Qty]").unwrap()),
        Some((Some("Data".to_owned()), Range::parse("B2:B4").unwrap()))
    );

    let deps = Dependencies::of(&book);
    assert_eq!(deps.readers(0, at("B3")), [(0, at("D1"))]);
    assert_eq!(deps.readers(0, at("A1")), [(0, at("D2"))]);
    assert_eq!(deps.readers(0, at("B5")), [(0, at("D3"))]);
    assert_eq!(
        deps.readers(0, at("A3")),
        [],
        "the Item body is read by none"
    );
}

/// What a reference expression points at, single cells and `OFFSET` with
/// negative sizes included.
#[test]
fn reference_expressions_resolve_to_a_sheet_and_range() {
    use excelerate::coordinate::Range;
    use excelerate::formula::eval::{Engine, Origin};
    use excelerate::formula::parser::{Expr, parse};

    let book = book();
    let mut engine = Engine::new(&book);
    let origin = Origin::new(0, at("A1"));
    let mut of = |text: &str| engine.reference_of(origin, &parse(text).unwrap());
    let range = |r: &str| Range::parse(r).unwrap();
    assert_eq!(of("$C$15"), Some((None, range("C15"))));
    assert_eq!(of("Second!A1"), Some((Some("Second".into()), range("A1"))));
    // Two rows up and three columns left of E10, after a move of one down.
    assert_eq!(of("OFFSET(E10,1,0,-2,-3)"), Some((None, range("C10:E11"))));
    assert_eq!(of("OFFSET(A1,0,0,0,1)"), None, "a zero height is #REF!");
    assert_eq!(of("1+2"), None);
    let Ok(Expr::Call { args, .. }) = parse("OFFSET(B2,0,0,-1,-1)") else {
        panic!("a call");
    };
    assert_eq!(engine.offset_area(origin, &args), Ok((None, range("B2"))));
}

/// A reference that lands on one cell through a defined name or `INDEX`,
/// positions computed, is a reference all the same.
#[test]
fn reference_of_resolves_single_cells_through_names_and_index() {
    use excelerate::coordinate::Range;
    use excelerate::formula::eval::{Engine, Origin};
    use excelerate::formula::parser::parse;
    use excelerate::model::DefinedName;

    let mut book = book();
    for (name, formula) in [("Section", "Second!$C$19"), ("List", "First!$D$1:$D$9")] {
        book.defined_names.push(DefinedName {
            name: name.to_owned(),
            sheet: None,
            formula: formula.to_owned(),
            hidden: false,
            comment: None,
        });
    }
    let mut engine = Engine::new(&book);
    let origin = Origin::new(0, at("A1"));
    let mut of = |text: &str| engine.reference_of(origin, &parse(text).unwrap());
    let range = |r: &str| Range::parse(r).unwrap();
    assert_eq!(of("Section"), Some((Some("Second".into()), range("C19"))));
    assert_eq!(
        of("INDEX(List,2)"),
        Some((Some("First".into()), range("D2")))
    );
    // A1:A4 holds four values.
    assert_eq!(
        of("INDEX(List,COUNTA(A:A))"),
        Some((Some("First".into()), range("D4")))
    );
    assert_eq!(of("CHOOSE(2,A1,$B$7)"), Some((None, range("B7"))));
    assert_eq!(engine.area_of(origin, &parse("Section").unwrap()), None);
}

/// A book with two cycles: `A1`/`A2` settle at 2, `B1` counts itself up, and
/// `C1` reads the first cycle from outside it.
fn circular(iterate: Option<(u32, f64)>) -> Spreadsheet {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Loop").unwrap();
    sheet.set(at("A1"), formula("A2/2+1"));
    sheet.set(at("A2"), formula("A1/2+1"));
    sheet.set(at("B1"), formula("B1+1"));
    sheet.set(at("C1"), formula("A1*10"));
    book.add_sheet(sheet).unwrap();
    if let Some((count, delta)) = iterate {
        set_iteration(
            &mut book,
            Some(SeekLimits {
                max_iterations: count,
                tolerance: delta,
            }),
        );
    }
    book
}

#[test]
fn a_cycle_is_an_error_unless_the_book_asks_for_iteration() {
    let mut book = circular(None);
    recalculate(&mut book, None, &Options::default());
    let cell = |a: &str| book.sheet(0).unwrap().get(at(a)).unwrap().value.clone();
    assert!(
        matches!(cell("A1"), CellValue::Formula { cached: Some(v), .. } if matches!(*v, CellValue::Error(_)))
    );
}

#[test]
fn iteration_steps_a_cycle_until_it_settles_or_the_rounds_run_out() {
    let mut book = circular(Some((100, 0.000_001)));
    recalculate(&mut book, None, &Options::default());
    assert!((cached(&book, 0, "A1").unwrap() - 2.0).abs() < 1e-5);
    assert!((cached(&book, 0, "A2").unwrap() - 2.0).abs() < 1e-5);
    assert!((cached(&book, 0, "C1").unwrap() - 20.0).abs() < 1e-4);
    // A cycle that never settles uses every round, one step each, as in Excel.
    assert_eq!(cached(&book, 0, "B1"), Some(100.0));
    // The next pass starts from what this one stored.
    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "B1"), Some(200.0));

    // Turned on after a pass without it left `#REF!` on the cycle, iteration
    // starts from 0 rather than from that error.
    let mut book = circular(None);
    recalculate(&mut book, None, &Options::default());
    set_iteration(&mut book, Some(SeekLimits::default()));
    recalculate(&mut book, None, &Options::default());
    assert!((cached(&book, 0, "A1").unwrap() - 2.0).abs() < 1e-2);

    // An edit steps only what it reached, from the stored values.
    let mut book = circular(Some((10, 0.001)));
    recalculate(&mut book, None, &Options::default());
    book.sheet_mut(0).unwrap().set(at("D1"), 1.0);
    book.sheet_mut(0)
        .unwrap()
        .set(at("A2"), formula("A1/2+D1+1"));
    recalculate_from(&mut book, &[(0, at("A2"))]);
    assert!((cached(&book, 0, "A1").unwrap() - 8.0 / 3.0).abs() < 1e-3);
    assert_eq!(cached(&book, 0, "B1"), Some(10.0));
}

#[test]
fn iteration_steps_a_cycle_longer_than_a_chain_fits_on_the_stack() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Ring").unwrap();
    sheet.set(at("A1"), formula("A300/2+1"));
    for row in 2..=300 {
        sheet.set(at(&format!("A{row}")), formula(&format!("A{}", row - 1)));
    }
    book.add_sheet(sheet).unwrap();
    book.calculation_properties = vec![("iterate".to_owned(), "1".to_owned())];
    recalculate(&mut book, None, &Options::default());
    for row in [1, 150, 300] {
        assert!((cached(&book, 0, &format!("A{row}")).unwrap() - 2.0).abs() < 0.01);
    }
}

#[test]
fn the_cells_on_a_cycle_are_listed_and_not_the_ones_reading_it() {
    assert_eq!(Dependencies::of(&book()).circular(), []);
    let mut book = circular(None);
    // D1 reads the cycle and E1 reads D1: both outside it.
    book.sheet_mut(0).unwrap().set(at("D1"), formula("C1+1"));
    book.sheet_mut(0).unwrap().set(at("E1"), formula("D1+B1"));
    let cells = Dependencies::of(&book).circular();
    assert_eq!(cells, [(0, at("A1")), (0, at("B1")), (0, at("A2"))]);

    assert_eq!(iteration(&book), None);
    set_iteration(
        &mut book,
        Some(SeekLimits {
            max_iterations: 7,
            tolerance: 0.5,
        }),
    );
    let limits = iteration(&book).unwrap();
    assert_eq!((limits.max_iterations, limits.tolerance), (7, 0.5));
    set_iteration(&mut book, None);
    assert_eq!(iteration(&book), None);
    assert_eq!(book.calculation_properties, []);
}

#[test]
fn iteration_reaches_a_cycle_the_index_cannot_see() {
    // `A1` reads `A2` through a text put together at evaluation time, from
    // a cell whose stored result is stale: the index follows `A5`.
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Hidden").unwrap();
    sheet.set(at("A1"), formula("INDIRECT(\"A\"&C1)/2+1"));
    sheet.set(at("C1"), stale("1+1", 5.0));
    sheet.set(at("A2"), formula("A1/2+1"));
    sheet.set(at("B1"), formula("A2*10"));
    book.add_sheet(sheet).unwrap();
    assert_eq!(Dependencies::of(&book).circular(), []);
    set_iteration(&mut book, Some(SeekLimits::default()));
    recalculate(&mut book, None, &Options::default());
    assert!((cached(&book, 0, "A1").unwrap() - 2.0).abs() < 1e-2);
    assert!((cached(&book, 0, "A2").unwrap() - 2.0).abs() < 1e-2);
    assert!((cached(&book, 0, "B1").unwrap() - 20.0).abs() < 1e-1);
}

#[test]
fn a_hidden_cycle_is_stepped_in_a_pass_large_enough_for_threads() {
    // The same hidden cycle as above beside twenty-four thousand formulas,
    // enough for a pass on several threads, and one formula far down reading
    // it.
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Wide").unwrap();
    sheet.set(at("A1"), formula("INDIRECT(\"A\"&B1)/2+1"));
    sheet.set(at("B1"), stale("1+1", 5.0));
    sheet.set(at("A2"), formula("A1/2+1"));
    for row in 1..=24_000 {
        sheet.set(at(&format!("C{row}")), formula(&format!("{row}*2")));
    }
    sheet.set(at("D1"), formula("A2*10+C24000"));
    book.add_sheet(sheet).unwrap();
    set_iteration(&mut book, Some(SeekLimits::default()));
    recalculate(&mut book, None, &Options::default());
    assert!((cached(&book, 0, "A1").unwrap() - 2.0).abs() < 1e-2);
    assert!((cached(&book, 0, "D1").unwrap() - 48_020.0).abs() < 1e-1);
    assert_eq!(cached(&book, 0, "C24000"), Some(48_000.0));
}

#[test]
fn a_cycle_can_keep_its_values_as_excel_leaves_them() {
    let options = Options::new().keeping_circular_values();
    let mut book = circular(None);
    recalculate(&mut book, None, &options);
    // Never computed: 0, as Excel shows a new circular formula. What reads
    // the cycle is computed from that.
    assert_eq!(cached(&book, 0, "A1"), Some(0.0));
    assert_eq!(cached(&book, 0, "B1"), Some(0.0));
    assert_eq!(cached(&book, 0, "C1"), Some(0.0));

    // A value held from before stays: F9 does not move a cycle.
    let mut book = circular(Some((100, 0.000_001)));
    recalculate(&mut book, None, &options);
    set_iteration(&mut book, None);
    recalculate(&mut book, None, &options);
    assert!((cached(&book, 0, "A1").unwrap() - 2.0).abs() < 1e-5);
    assert_eq!(cached(&book, 0, "B1"), Some(100.0));
    assert!((cached(&book, 0, "C1").unwrap() - 20.0).abs() < 1e-4);

    // And by default the cycle still shows.
    recalculate(&mut book, None, &Options::default());
    assert!(matches!(
        book.sheet(0).unwrap().get(at("A1")).unwrap().value,
        CellValue::Formula { cached: Some(ref v), .. } if matches!(**v, CellValue::Error(_))
    ));
}

/// What `INDEX` with computed positions and `LET` naming a range hand back
/// is a reference, so it narrows and `ROWS` sees its size.
#[test]
fn computed_references_narrow_and_keep_their_size() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("S").unwrap();
    for (i, n) in [10.0, 20.0, 30.0].into_iter().enumerate() {
        sheet.set(at(&format!("A{}", i + 1)), n);
        sheet.set(at(&format!("B{}", i + 1)), n * 10.0);
    }
    sheet.set(at("Z1"), 2.0);
    sheet.set(at("C2"), formula("INDEX(A1:B3,0,Z1)"));
    sheet.set(at("D2"), formula("INDEX(A1:B3,0,1+0)*2"));
    sheet.set(at("E2"), formula("LET(r,A1:A3,r)"));
    sheet.set(at("F2"), formula("LET(r,A1:A3,r+1)"));
    sheet.set(at("G2"), formula("LET(r,A1:B3,ROWS(r)*10+COLUMNS(r))"));
    sheet.set(at("H2"), formula("ROWS(INDEX(A1:B3,0,Z1))"));
    sheet.set(at("I2"), formula("LET(r,A1:A3,SUM(r))"));
    sheet.set(at("J2"), formula("LET(n,Z1,INDEX(A1:B3,0,n))"));
    sheet.set(at("K2"), formula("LET(r,A1:A3,s,r,s)"));
    sheet.set(at("L2"), formula("SUM(LET(r,A1:A3,r))"));
    sheet.set(at("M2"), formula("LET(r,A1:A3,INDEX(r,3))"));
    sheet.set(at("N2"), formula("LET(r,A1:A3,ROWS(r:B3))"));
    sheet.set(at("O2"), formula("LET(r,A1:A3,OFFSET(r,2,1,1,1))"));
    book.add_sheet(sheet).unwrap();
    recalculate(&mut book, None, &Options::default());

    let wrong = [
        ("C2", 200.0),
        ("D2", 40.0),
        ("E2", 20.0),
        ("F2", 21.0),
        ("G2", 32.0),
        ("H2", 3.0),
        ("I2", 60.0),
        ("J2", 200.0),
        ("K2", 20.0),
        ("L2", 60.0),
        ("M2", 30.0),
        ("N2", 3.0),
        ("O2", 300.0),
    ]
    .into_iter()
    .filter_map(|(cell, want)| {
        let got = match &book.sheet(0).unwrap().get(at(cell)).unwrap().value {
            CellValue::Formula { cached, .. } => cached.as_deref().cloned(),
            _ => None,
        };
        (got != Some(CellValue::Number(want))).then(|| format!("{cell}: {got:?}, want {want}"))
    })
    .collect::<Vec<_>>();
    assert!(wrong.is_empty(), "{wrong:#?}");
}

/// Trace Precedents: every reference a formula spells, a name followed to
/// its range, `INDIRECT` of literal text to its target, each rectangle once,
/// in sheet and address order; and Trace Dependents is its mirror.
#[test]
fn precedents_are_what_a_formula_spells_out() {
    use excelerate::coordinate::Range;
    use excelerate::model::DefinedName;
    let mut book = book();
    book.defined_names.push(DefinedName {
        name: "Rate".to_owned(),
        sheet: None,
        formula: "Second!$B$2".to_owned(),
        hidden: false,
        comment: None,
    });
    book.sheet_mut(0).unwrap().set(
        at("C1"),
        formula("SUM(A1:A2)+A1:A2+Rate+INDIRECT(\"B9\")+OFFSET(A1,1,0)+Second!A1"),
    );
    let range = |text: &str| Range::parse(text).unwrap();
    assert_eq!(
        precedents(&book, 0, at("C1")),
        vec![
            (0, range("A1")),
            (0, range("A1:A2")),
            (0, range("B9")),
            (1, range("A1")),
            (1, range("B2")),
        ],
    );
    assert!(
        precedents(&book, 0, at("A1")).is_empty(),
        "a value reads nothing"
    );
    assert!(precedents(&book, 5, at("A1")).is_empty(), "no such sheet");

    let deps = Dependencies::of(&book);
    for (sheet, range) in precedents(&book, 0, at("C1")) {
        assert!(
            deps.readers(sheet, range.start).contains(&(0, at("C1"))),
            "{range}"
        );
    }
}

/// The index follows `INDIRECT` of a text put together from pieces, worked
/// out on stored values, and a name scoped to one sheet does not hide the
/// workbook's name of that spelling on another. Missing either, every engine
/// of a parallel pass computed the target cells again for itself.
#[test]
fn precedents_follow_a_built_indirect_and_the_name_in_scope() {
    use excelerate::coordinate::Range;
    use excelerate::model::DefinedName;
    let mut book = book();
    for (sheet, target) in [(Some(0), "First!$A$9"), (None, "First!$A$2")] {
        book.defined_names.push(DefinedName {
            name: "Data".to_owned(),
            sheet,
            formula: target.to_owned(),
            hidden: false,
            comment: None,
        });
    }
    let second = book.sheet_mut(1).unwrap();
    second.set(at("B1"), 2.0);
    second.set(at("C1"), formula("INDIRECT(\"First!A\"&B1+1)"));
    second.set(at("D1"), formula("SUM(Data)"));
    let range = |text: &str| Range::parse(text).unwrap();
    assert_eq!(
        precedents(&book, 1, at("C1")),
        vec![(0, range("A3")), (1, range("B1"))],
    );
    assert_eq!(precedents(&book, 1, at("D1")), vec![(0, range("A2"))]);
}

/// A reference `INDIRECT` builds is known only once it is computed, so the
/// files it asks for are found by computing it, the text from another cell
/// included; a link with that path then answers it.
#[test]
fn files_an_indirect_reference_asks_for_are_listed_too() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Report").unwrap();
    sheet.set(at("B1"), CellValue::Text("rates.xlsx".into()));
    sheet.set(at("A1"), formula(r#"INDIRECT("[prices.xlsx]P!A1")"#));
    sheet.set(at("A2"), formula(r#"INDIRECT("["&B1&"]P!A1")"#));
    book.add_sheet(sheet).unwrap();
    assert_eq!(missing_files(&book), ["prices.xlsx", "rates.xlsx"]);

    let cells = [((at("A1").row, at("A1").col), CellValue::Number(7.0))]
        .into_iter()
        .collect();
    book.external.push(ExternalBook {
        path: Some("RATES.xlsx".into()),
        sheets: vec![ExternalSheet {
            name: "P".into(),
            cells,
        }],
    });
    assert_eq!(missing_files(&book), ["prices.xlsx"]);
    recalculate(&mut book, None, &Options::default());
    assert_eq!(cached(&book, 0, "A2"), Some(7.0));
}
