//! Builds the xlsb workbooks that ask Excel whether it takes what this
//! crate writes into BIFF12 without a sample saved by Excel to check
//! against: pivot field grouping, the page setup, threaded comments, and
//! the iteration settings (in xls and ODS too). One question per file, so a
//! refusal names its cause.
//!
//! `cargo run --release --example probe_xlsb -- /tmp/probe-xlsb`
//!
//! Open each file in Excel. Note whether it opens without a repair prompt and
//! what it shows, then save it as xlsb under a new name, which this crate
//! reads back to see what Excel kept. The threaded comments also go out as
//! xlsx: if that one fails too, the XML is at fault and not the xlsb.

use excelerate::edit::{PivotCaptions, refresh_pivot};
use excelerate::model::pivot::{
    CacheField, CacheSource, DataField, DatePart, Grouping, PivotAxis, PivotCache, PivotField,
    PivotForm, PivotTable, RangeGroup,
};
use excelerate::model::{
    Attachment, CellValue, Comment, OpaquePart, Orientation, PageMargins, PageSetup, PrintOptions,
    Spreadsheet, TextRun, Worksheet,
};
use excelerate::shared::date::{DateTime, Epoch, to_serial};
use excelerate::writer::{write_ods, write_xls, write_xlsb, write_xlsx};
use excelerate::{CellRef, Col, Range, Row};

type Fallible = Result<(), Box<dyn std::error::Error>>;

fn main() -> Fallible {
    let dir = std::env::args()
        .nth(1)
        .unwrap_or_else(|| "probe-xlsb".to_owned());
    std::fs::create_dir_all(&dir)?;
    let dates = Grouping {
        parts: vec![DatePart::Years, DatePart::Quarters, DatePart::Months],
        ..Grouping::default()
    };
    grouped(&dir, "xlsb-group-dates.xlsb", 1, dates)?;
    let days = Grouping {
        parts: vec![DatePart::Days],
        ..Grouping::default()
    };
    grouped(&dir, "xlsb-group-days.xlsb", 1, days)?;
    let span = Grouping {
        range: Some(RangeGroup {
            start: 0.0,
            end: 60.0,
            interval: 20.0,
        }),
        ..Grouping::default()
    };
    grouped(&dir, "xlsb-group-numbers.xlsb", 2, span)?;
    let items = Grouping {
        parent: Some(0),
        discrete: vec![
            ("Север".into(), "Группа1".into()),
            ("Запад".into(), "Группа1".into()),
        ],
        ..Grouping::default()
    };
    grouped(&dir, "xlsb-group-items.xlsb", 3, items)?;
    printing(&dir)?;
    threaded(&dir)?;
    iteration(&dir)?;
    println!("Файлы лежат в {dir}");
    Ok(())
}

fn at(cell: &str) -> CellRef {
    CellRef::parse(cell).unwrap_or_default()
}

/// Column `col`, row `row`, counted from 0.
fn cell(col: u32, row: u32) -> CellRef {
    CellRef::new(
        Col::new(col).unwrap_or_default(),
        Row::new(row).unwrap_or_default(),
    )
}

fn serial(year: i32, month: u32, day: u32) -> f64 {
    to_serial(DateTime::date(year, month, day), Epoch::default()).unwrap_or_default()
}

/// A source of regions, dates and sums on `Data`, and on `Report` a pivot
/// with `field` on rows grouped by `grouping`. Field 3 is the copy of the
/// regions a grouping of chosen items makes. The report cells are laid out,
/// so a reader that ignores the cache still shows the right totals.
fn grouped(dir: &str, file: &str, field: usize, grouping: Grouping) -> Fallible {
    let mut book = Spreadsheet::empty();
    let mut data = Worksheet::new("Data")?;
    let rows = [
        ("Север", serial(2024, 1, 15), 10.0),
        ("Юг", serial(2024, 4, 2), 25.0),
        ("Запад", serial(2024, 5, 7), 30.0),
        ("Север", serial(2025, 2, 11), 45.0),
        ("Юг", serial(2025, 2, 20), 50.0),
    ];
    for (col, name) in (0u32..).zip(["Регион", "Дата", "Сумма"]) {
        data.set(cell(col, 0), CellValue::Text(name.into()));
    }
    for (i, (region, date, sum)) in (0u32..).zip(rows) {
        let row = i + 1;
        data.set(cell(0, row), CellValue::Text(region.into()));
        data.set(cell(1, row), CellValue::Number(date));
        data.set(cell(2, row), CellValue::Number(sum));
    }
    book.add_sheet(data)?;

    let mut fields: Vec<CacheField> = ["Регион", "Дата", "Сумма"]
        .into_iter()
        .map(|name| CacheField {
            name: name.into(),
            ..CacheField::default()
        })
        .collect();
    if field == 3 {
        fields.push(CacheField {
            name: "Регион2".into(),
            grouping: Some(grouping),
            ..CacheField::default()
        });
    } else {
        fields[field].grouping = Some(grouping);
    }
    let tabular = PivotField {
        form: PivotForm::Tabular,
        ..PivotField::default()
    };
    let mut pivot_fields = vec![tabular.clone(); fields.len()];
    pivot_fields[field] = PivotField {
        axis: PivotAxis::Row,
        default_subtotal: true,
        ..tabular
    };
    book.pivot_caches.push(PivotCache {
        id: 1,
        source: CacheSource {
            sheet: Some("Data".into()),
            range: Some(Range::parse("A1:C6")?),
            ..CacheSource::default()
        },
        fields,
        ..PivotCache::default()
    });
    let mut report = Worksheet::new("Report")?;
    report.pivot_tables.push(PivotTable {
        name: "Pivot".into(),
        cache_id: 1,
        location: Some(Range::parse("B3")?),
        fields: pivot_fields,
        row_fields: vec![i32::try_from(field)?],
        data_fields: vec![DataField {
            field: 2,
            ..DataField::default()
        }],
        column_grand_totals: true,
        field_headers: true,
        ..PivotTable::default()
    });
    book.add_sheet(report)?;
    refresh_pivot(&mut book, 1, 0, &PivotCaptions::default())?;
    write_xlsb(&book, format!("{dir}/{file}"))?;
    Ok(())
}

/// A4 landscape at 75 %, first page numbered 3, black and white, wide
/// margins, centred on the page with grid lines and headings printed.
fn printing(dir: &str) -> Fallible {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Print")?;
    for r in 0..40 {
        for c in 0..12 {
            sheet.set(cell(c, r), CellValue::Number(f64::from(r * 12 + c)));
        }
    }
    sheet.margins = PageMargins {
        left: 1.0,
        right: 1.0,
        top: 1.5,
        bottom: 1.5,
        header: 0.5,
        footer: 0.5,
    };
    sheet.page_setup = PageSetup {
        paper_size: Some(9),
        orientation: Orientation::Landscape,
        scale: Some(75),
        first_page_number: Some(3),
        use_first_page_number: true,
        black_and_white: true,
        ..PageSetup::default()
    };
    sheet.print_options = PrintOptions {
        horizontal_centered: true,
        vertical_centered: true,
        headings: true,
        grid_lines: true,
    };
    book.add_sheet(sheet)?;
    write_xlsb(&book, format!("{dir}/xlsb-print.xlsb"))?;
    Ok(())
}

const PERSON: &str = "{6A7C2E3B-0D4F-4B8A-9C11-2F3E4D5A6B7C}";
const THREAD: &str = "{1B2C3D4E-5F60-4718-8293-A4B5C6D7E8F9}";
const REPLY: &str = "{2C3D4E5F-6071-4829-93A4-B5C6D7E8F9A0}";

/// A thread of a comment and a reply on `B2`, by one author, beside the
/// legacy note Excel keeps for older readers: as xlsb and as xlsx.
fn threaded(dir: &str) -> Fallible {
    const NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    const RELS: &str = "http://schemas.microsoft.com/office/2017/10/relationships/";
    let threads = format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            "\n",
            r#"<ThreadedComments xmlns="{ns}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<threadedComment ref="B2" dT="2026-12-24T10:00:00.00" personId="{person}" id="{thread}">"#,
            "<text>Проверьте сумму</text></threadedComment>",
            r#"<threadedComment ref="B2" dT="2026-12-24T10:05:00.00" personId="{person}" id="{reply}" parentId="{thread}">"#,
            "<text>Проверил, верно</text></threadedComment>",
            "</ThreadedComments>"
        ),
        ns = NS,
        person = PERSON,
        thread = THREAD,
        reply = REPLY
    );
    let persons = format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            "\n",
            r#"<personList xmlns="{ns}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<person displayName="Probe" id="{person}" userId="Probe" providerId="None"/>"#,
            "</personList>"
        ),
        ns = NS,
        person = PERSON
    );
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Notes")?;
    sheet.set(at("B2"), CellValue::Number(42.0));
    let legacy = "[Threaded comment]\n\nYour version of Excel allows you to read this \
                  threaded comment; however, any edits to it will get removed if the file \
                  is opened in a newer version of Excel. Learn more: \
                  https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    \
                  Проверьте сумму\nReply:\n    Проверил, верно";
    sheet.comments.insert(
        at("B2"),
        Comment {
            author: format!("tc={THREAD}"),
            text: vec![TextRun {
                text: legacy.into(),
                font: None,
            }],
            visible: false,
            size: None,
        },
    );
    let path = "xl/threadedComments/threadedComment1.xml";
    sheet.attachments.push(Attachment {
        kind: format!("{RELS}threadedComment"),
        target: path.into(),
    });
    book.add_sheet(sheet)?;
    book.parts.push(OpaquePart {
        path: path.into(),
        content_type: Some("application/vnd.ms-excel.threadedcomments+xml".into()),
        data: threads.into_bytes(),
    });
    let path = "xl/persons/person.xml";
    book.attachments.push(Attachment {
        kind: format!("{RELS}person"),
        target: path.into(),
    });
    book.parts.push(OpaquePart {
        path: path.into(),
        content_type: Some("application/vnd.ms-excel.person+xml".into()),
        data: persons.into_bytes(),
    });
    write_xlsb(&book, format!("{dir}/xlsb-threaded.xlsb"))?;
    write_xlsx(&book, format!("{dir}/xlsx-threaded.xlsx"))?;
    Ok(())
}

/// Iterative calculation on, at most 50 steps or a change under 0.01, with
/// a loop that converges: `A1 = (A1 + 10) / 2` reaches 10. As xls, xlsb and
/// ODS.
fn iteration(dir: &str) -> Fallible {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Loop")?;
    sheet.set(at("A1"), CellValue::formula("(A1+10)/2"));
    book.add_sheet(sheet)?;
    book.calculation_properties = vec![
        ("iterate".into(), "1".into()),
        ("iterateCount".into(), "50".into()),
        ("iterateDelta".into(), "0.01".into()),
    ];
    write_xls(&book, format!("{dir}/xls-iteration.xls"))?;
    write_xlsb(&book, format!("{dir}/xlsb-iteration.xlsb"))?;
    write_ods(&book, format!("{dir}/ods-iteration.ods"))?;
    Ok(())
}
