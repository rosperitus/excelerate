//! Date and number grouping and calculated fields of a pivot cache: the
//! model, the reader/writer and the report they lay out.

#![allow(
    clippy::unwrap_used,
    clippy::expect_used,
    clippy::cast_possible_truncation
)]

use std::io::Cursor;

use excelerate::edit::{PivotCaptions, eval_pivot_formula, refresh_pivot};
use excelerate::model::pivot::{
    CacheField, CacheSource, DataField, DatePart, Grouping, PivotAxis, PivotCache, PivotField,
    PivotForm, PivotTable, RangeGroup, Subtotal,
};
use excelerate::model::{CellValue, Spreadsheet, Worksheet};

/// A field laid out in tabular form, which these reports are checked in.
fn tabular() -> PivotField {
    PivotField {
        form: PivotForm::Tabular,
        ..PivotField::default()
    }
}
use excelerate::shared::date::{DateTime, Epoch, to_serial};
use excelerate::writer::xlsx::write_xlsx_to;
use excelerate::{CellRef, Col, Range, Row};

fn serial(year: i32, month: u32, day: u32) -> f64 {
    to_serial(DateTime::date(year, month, day), Epoch::default()).unwrap()
}

/// A book with a source of dated rows and a pivot over it, both empty of
/// report cells: `refresh_pivot` lays the report out.
fn dated_book(grouping: Grouping) -> Spreadsheet {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Data").unwrap_or_default();
    for (col, name) in ["Имя", "Дата", "Сумма"].into_iter().enumerate() {
        sheet.set(
            CellRef::new(Col::new(col as u32).unwrap(), Row::new(0).unwrap()),
            CellValue::Text(name.into()),
        );
    }
    let rows = [
        ("2024", serial(2024, 1, 15), 10.0),
        ("2024", serial(2024, 4, 2), 20.0),
        ("2024", serial(2024, 5, 7), 30.0),
        ("2025", serial(2025, 2, 11), 40.0),
        ("2025", serial(2025, 2, 20), 50.0),
    ];
    for (i, (name, date, value)) in rows.into_iter().enumerate() {
        let row = Row::new(i as u32 + 1).unwrap();
        sheet.set(
            CellRef::new(Col::new(0).unwrap(), row),
            CellValue::Text(name.into()),
        );
        sheet.set(
            CellRef::new(Col::new(1).unwrap(), row),
            CellValue::Number(date),
        );
        sheet.set(
            CellRef::new(Col::new(2).unwrap(), row),
            CellValue::Number(value),
        );
    }
    book.add_sheet(sheet).unwrap_or_default();
    let mut cache = PivotCache {
        id: 1,
        source: CacheSource {
            sheet: Some("Data".into()),
            range: Some(Range::parse("A1:C6").unwrap()),
            ..CacheSource::default()
        },
        ..PivotCache::default()
    };
    cache.fields = vec![
        CacheField {
            name: "Имя".into(),
            ..CacheField::default()
        },
        CacheField {
            name: "Дата".into(),
            grouping: Some(grouping),
            ..CacheField::default()
        },
        CacheField {
            name: "Сумма".into(),
            ..CacheField::default()
        },
    ];
    book.pivot_caches.push(cache);
    let mut sheet = Worksheet::new("Report").unwrap_or_default();
    sheet.pivot_tables.push(PivotTable {
        name: "Pivot".into(),
        cache_id: 1,
        location: Some(Range::parse("B3").unwrap()),
        fields: vec![
            tabular(),
            PivotField {
                axis: PivotAxis::Row,
                default_subtotal: true,
                ..tabular()
            },
            tabular(),
        ],
        row_fields: vec![1],
        data_fields: vec![DataField {
            field: 2,
            ..DataField::default()
        }],
        column_grand_totals: true,
        field_headers: true,
        ..PivotTable::default()
    });
    book.add_sheet(sheet).unwrap_or_default();
    book
}

fn grid(book: &Spreadsheet, sheet: usize, range: Range) -> Vec<Vec<String>> {
    (range.start.row.one_based()..=range.end.row.one_based())
        .map(|r| {
            (range.start.col.one_based()..=range.end.col.one_based())
                .map(|c| book.formatted_at(sheet, r, c))
                .collect()
        })
        .collect()
}

#[test]
fn a_date_group_lays_years_quarters_and_months_out() {
    let mut book = dated_book(Grouping {
        parts: vec![DatePart::Years, DatePart::Quarters, DatePart::Months],
        range: None,
        parent: None,
        ..Grouping::default()
    });
    let range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    assert_eq!(
        grid(&book, 1, range),
        [
            ["Years", "Quarters", "Months", "Sum of Сумма"],
            ["2024", "Qtr1", "Jan", "10"],
            ["", "Qtr1 Total", "", "10"],
            ["", "Qtr2", "Apr", "20"],
            ["", "", "May", "30"],
            ["", "Qtr2 Total", "", "50"],
            ["2024 Total", "", "", "60"],
            ["2025", "Qtr1", "Feb", "90"],
            ["", "Qtr1 Total", "", "90"],
            ["2025 Total", "", "", "90"],
            ["Grand Total", "", "", "150"],
        ],
        "years fold quarters, quarters fold months, each level totals in its own column"
    );
}

#[test]
fn a_number_group_folds_spans_and_the_rest() {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Data").unwrap_or_default();
    sheet.set(
        CellRef::new(Col::new(0).unwrap(), Row::new(0).unwrap()),
        CellValue::Text("n".into()),
    );
    sheet.set(
        CellRef::new(Col::new(1).unwrap(), Row::new(0).unwrap()),
        CellValue::Text("v".into()),
    );
    for (i, value) in [3.0, 7.0, 12.0, 18.0, 44.0].into_iter().enumerate() {
        let row = Row::new(i as u32 + 1).unwrap();
        sheet.set(
            CellRef::new(Col::new(0).unwrap(), row),
            CellValue::Number(value),
        );
        sheet.set(
            CellRef::new(Col::new(1).unwrap(), row),
            CellValue::Number(value),
        );
    }
    book.add_sheet(sheet).unwrap_or_default();
    let mut cache = PivotCache {
        id: 1,
        source: CacheSource {
            sheet: Some("Data".into()),
            range: Some(Range::parse("A1:B6").unwrap()),
            ..CacheSource::default()
        },
        ..PivotCache::default()
    };
    cache.fields = vec![
        CacheField {
            name: "n".into(),
            grouping: Some(Grouping {
                parts: Vec::new(),
                range: Some(RangeGroup {
                    start: 0.0,
                    end: 20.0,
                    interval: 10.0,
                }),
                parent: None,
                ..Grouping::default()
            }),
            ..CacheField::default()
        },
        CacheField {
            name: "v".into(),
            ..CacheField::default()
        },
    ];
    book.pivot_caches.push(cache);
    let mut sheet = Worksheet::new("Report").unwrap_or_default();
    sheet.pivot_tables.push(PivotTable {
        name: "Pivot".into(),
        cache_id: 1,
        location: Some(Range::parse("B2").unwrap()),
        fields: vec![tabular(), tabular()],
        row_fields: vec![0],
        data_fields: vec![DataField {
            field: 1,
            subtotal: Subtotal::Sum,
            ..DataField::default()
        }],
        column_grand_totals: true,
        field_headers: true,
        ..PivotTable::default()
    });
    book.add_sheet(sheet).unwrap_or_default();
    let range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    assert_eq!(
        grid(&book, 1, range),
        [
            ["n", "Sum of v"],
            ["0-9", "10"],
            ["10-20", "30"],
            ["(other)", "44"],
            ["Grand Total", "84"],
        ],
        "spans of ten, the value past the range falls into the rest group"
    );
}

/// A book whose cache carries a calculated field over two source columns.
fn calculated_book(formula: &str) -> Spreadsheet {
    let mut book = Spreadsheet::empty();
    let mut sheet = Worksheet::new("Data").unwrap_or_default();
    let rows: [(f64, f64); 3] = [(10.0, 2.0), (20.0, 3.0), (5.0, 4.0)];
    sheet.set(
        CellRef::new(Col::new(0).unwrap(), Row::new(0).unwrap()),
        CellValue::Text("A".into()),
    );
    sheet.set(
        CellRef::new(Col::new(1).unwrap(), Row::new(0).unwrap()),
        CellValue::Text("B".into()),
    );
    for (i, (a, b)) in rows.into_iter().enumerate() {
        let row = Row::new(i as u32 + 1).unwrap();
        sheet.set(
            CellRef::new(Col::new(0).unwrap(), row),
            CellValue::Number(a),
        );
        sheet.set(
            CellRef::new(Col::new(1).unwrap(), row),
            CellValue::Number(b),
        );
    }
    book.add_sheet(sheet).unwrap_or_default();
    let mut cache = PivotCache {
        id: 1,
        source: CacheSource {
            sheet: Some("Data".into()),
            range: Some(Range::parse("A1:B4").unwrap()),
            ..CacheSource::default()
        },
        ..PivotCache::default()
    };
    cache.fields = vec![
        CacheField {
            name: "A".into(),
            ..CacheField::default()
        },
        CacheField {
            name: "B".into(),
            ..CacheField::default()
        },
        CacheField {
            name: "C".into(),
            formula: Some(formula.to_owned()),
            ..CacheField::default()
        },
    ];
    book.pivot_caches.push(cache);
    let mut sheet = Worksheet::new("Report").unwrap_or_default();
    sheet.pivot_tables.push(PivotTable {
        name: "Pivot".into(),
        cache_id: 1,
        location: Some(Range::parse("B2").unwrap()),
        fields: vec![
            tabular(),
            tabular(),
            PivotField {
                data_field: true,
                ..tabular()
            },
        ],
        row_fields: vec![0],
        data_fields: vec![DataField {
            field: 2,
            ..DataField::default()
        }],
        column_grand_totals: true,
        field_headers: true,
        ..PivotTable::default()
    });
    book.add_sheet(sheet).unwrap_or_default();
    book
}

#[test]
fn a_calculated_field_applies_its_formula_to_the_sums() {
    let mut book = calculated_book("'A' * 'B' + 1");
    let range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    // One record per row: A*B+1 each. The total is the formula over the
    // sums, (5+10+20)*(4+2+3)+1, as Excel computes it, not 21+21+61.
    assert_eq!(
        grid(&book, 1, range),
        [
            ["A", "Sum of C"],
            ["5", "21"],
            ["10", "21"],
            ["20", "61"],
            ["Grand Total", "316"],
        ],
        "the formula is applied to the sums of A and B"
    );
    assert_eq!(
        eval_pivot_formula("'A' * 'B' + 1", &[("A".into(), 6.0), ("B".into(), 7.0)]),
        Some(43.0)
    );
    assert_eq!(
        eval_pivot_formula("SUM('A')", &[("A".into(), 6.0)]),
        Some(6.0)
    );
}

#[test]
fn a_formula_that_does_not_parse_refuses_the_refresh() {
    let mut book = calculated_book("SUM(A B");
    let error = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap_err();
    assert!(error.to_string().contains("does not compute"), "{error}");
}

#[test]
fn grouping_and_formulas_round_trip_xlsx() {
    // One date part: the base field carries it whole, so the file needs no
    // extra level fields and the report reads back unchanged.
    let mut book = dated_book(Grouping {
        parts: vec![DatePart::Years],
        range: None,
        parent: None,
        ..Grouping::default()
    });
    // The calculated field rides in the same cache: the third field computes.
    book.pivot_caches[0].fields[2].formula = Some("'Имя'*0".into());
    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut back = excelerate::reader::xlsx::read_xlsx_from(Cursor::new(bytes)).unwrap();
    let fields = &back.pivot_caches[0].fields;
    assert_eq!(
        fields[1].grouping.as_ref().map(|g| g.parts.as_slice()),
        Some(&[DatePart::Years][..]),
        "the reader spells a fieldGroup back into Grouping"
    );
    assert_eq!(fields[2].formula.as_deref(), Some("'Имя'*0"));
    let back_range = refresh_pivot(&mut back, 1, 0, &PivotCaptions::default()).unwrap();
    let before_range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    assert_eq!(
        grid(&back, 1, back_range),
        grid(&book, 1, before_range),
        "the report reads the same from the file as from the model"
    );
}
#[test]
fn a_multi_part_group_round_trips_and_lays_out_again() {
    let mut book = dated_book(Grouping {
        parts: vec![DatePart::Years, DatePart::Months],
        range: None,
        parent: None,
        ..Grouping::default()
    });
    let before_range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    let before = grid(&book, 1, before_range);
    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut back = excelerate::reader::xlsx::read_xlsx_from(Cursor::new(bytes)).unwrap();
    let cache = &back.pivot_caches[0];
    let base = cache
        .fields
        .iter()
        .find(|f| f.name == "Дата")
        .and_then(|f| f.grouping.clone())
        .expect("the base keeps its grouping");
    let levels = cache
        .fields
        .iter()
        .filter_map(|f| f.grouping.clone())
        .filter(|g| g.parent.is_some())
        .count();
    let after_range = refresh_pivot(&mut back, 1, 0, &PivotCaptions::default()).unwrap();
    let after = grid(&back, 1, after_range);
    assert_eq!(
        after, before,
        "the report lays out the same after a round trip ({levels} level fields, base parts {base:?})"
    );
}

/// The book written and read back.
fn round_trip(book: &Spreadsheet) -> Spreadsheet {
    let mut bytes = Vec::new();
    write_xlsx_to(book, Cursor::new(&mut bytes)).unwrap();
    excelerate::reader::xlsx::read_xlsx_from(Cursor::new(bytes)).unwrap()
}

#[test]
fn a_read_group_keeps_its_level_fields_on_the_axis_through_another_refresh() {
    let mut book = dated_book(Grouping {
        parts: vec![DatePart::Years, DatePart::Months],
        range: None,
        parent: None,
        ..Grouping::default()
    });
    let range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    let before = grid(&book, 1, range);
    // The file spells the years as a level field beside the base: the
    // refresh of what was read must keep it on the rows, or the next file
    // lists the months alone.
    let mut back = round_trip(&book);
    let rows = back.sheet(1).unwrap().pivot_tables[0].row_fields.clone();
    assert_eq!(rows.len(), 2, "the level field and the base: {rows:?}");
    refresh_pivot(&mut back, 1, 0, &PivotCaptions::default()).unwrap();
    assert_eq!(back.sheet(1).unwrap().pivot_tables[0].row_fields, rows);
    let mut again = round_trip(&back);
    assert_eq!(again.sheet(1).unwrap().pivot_tables[0].row_fields, rows);
    let range = refresh_pivot(&mut again, 1, 0, &PivotCaptions::default()).unwrap();
    assert_eq!(grid(&again, 1, range), before);
}

/// Excel allows worksheet functions in a calculated field: they apply to
/// each record and, in a total, to the sums, as the arithmetic does.
#[test]
fn a_formula_with_functions_lays_out() {
    let mut book = calculated_book("IF('A'*B>30, A, -1)");
    let range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    assert_eq!(
        grid(&book, 1, range),
        [
            ["A", "Sum of C"],
            ["5", "-1"],
            ["10", "-1"],
            ["20", "20"],
            ["Grand Total", "35"],
        ],
        "a total is the formula over the sums: 35*9 > 30"
    );
    let row = [("Сумма".to_owned(), 25.0), ("Ставка %".to_owned(), 0.1)];
    assert_eq!(
        eval_pivot_formula("ROUND(Сумма*'Ставка %',1)", &row),
        Some(2.5)
    );
    // A field's name inside quotes is text, and text is no number.
    assert_eq!(eval_pivot_formula(r#"IF(Сумма>20,"Сумма",1)"#, &row), None);
    assert_eq!(eval_pivot_formula("'Нет такого'+1", &row), None);
}

#[test]
fn group_items_are_not_read_as_shared_items() {
    use std::io::{Read, Write};

    let book = dated_book(Grouping {
        parts: vec![DatePart::Years, DatePart::Months],
        range: None,
        parent: None,
        ..Grouping::default()
    });
    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    // As Excel writes them: an empty `<sharedItems/>` before a level field
    // whose `<fieldGroup>` lists its items.
    let mut source = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..source.len() {
        let mut part = source.by_index(i).unwrap();
        let name = part.name().to_owned();
        let mut data = Vec::new();
        part.read_to_end(&mut data).unwrap();
        if name.starts_with("xl/pivotCache/pivotCacheDefinition") {
            let text = String::from_utf8(data).unwrap();
            let patched = text
                .replace(
                    r#"<cacheField name="Сумма"><sharedItems containsBlank="1"><m/></sharedItems>"#,
                    r#"<cacheField name="Сумма"><sharedItems/>"#,
                )
                .replace(
                    r#"groupBy="years"/></fieldGroup>"#,
                    r#"groupBy="years"/><groupItems count="2"><s v="2024"/><s v="2025"/></groupItems></fieldGroup>"#,
                );
            assert_ne!(patched, text);
            data = patched.into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(&data).unwrap();
    }
    let bytes = out.finish().unwrap().into_inner();
    let back = excelerate::reader::xlsx::read_xlsx_from(Cursor::new(bytes)).unwrap();
    for field in &back.pivot_caches[0].fields {
        if field.name != "Дата" {
            assert!(field.shared_items.is_empty(), "{field:?}");
        }
    }
}

/// The book written as xlsb and read back.
fn xlsb_round_trip(book: &Spreadsheet) -> Spreadsheet {
    let mut bytes = Vec::new();
    excelerate::writer::write_xlsb_to(book, Cursor::new(&mut bytes)).unwrap();
    excelerate::reader::xlsb::read_xlsb_from(Cursor::new(bytes)).unwrap()
}

/// A date grouping of several parts, one of a single part and spans of
/// numbers read back from xlsb as from xlsx, and the report lays out again
/// as it did before the write.
#[test]
fn groupings_round_trip_xlsb_as_xlsx() {
    let groupings = [
        Grouping {
            parts: vec![DatePart::Years, DatePart::Quarters, DatePart::Months],
            ..Grouping::default()
        },
        Grouping {
            parts: vec![DatePart::Days],
            ..Grouping::default()
        },
        Grouping {
            range: Some(RangeGroup {
                start: serial(2024, 1, 1),
                end: serial(2025, 12, 31),
                interval: 100.0,
            }),
            ..Grouping::default()
        },
    ];
    for grouping in groupings {
        let mut book = dated_book(grouping.clone());
        let range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
        let before = grid(&book, 1, range);
        let mut binary = xlsb_round_trip(&book);
        let xml = round_trip(&book);
        // The record has no way to say "no format": absent reads as 0.
        let fields = |book: &Spreadsheet| -> Vec<CacheField> {
            book.pivot_caches[0]
                .fields
                .iter()
                .map(|f| CacheField {
                    number_format: f.number_format.filter(|&n| n != 0),
                    ..f.clone()
                })
                .collect()
        };
        assert_eq!(fields(&binary), fields(&xml), "{grouping:?}");
        assert_eq!(
            binary.sheet(1).unwrap().pivot_tables[0].row_fields,
            xml.sheet(1).unwrap().pivot_tables[0].row_fields,
            "{grouping:?}"
        );
        let range = refresh_pivot(&mut binary, 1, 0, &PivotCaptions::default()).unwrap();
        assert_eq!(grid(&binary, 1, range), before, "{grouping:?}");
    }
}

/// Excel repairs a file where a grouping stands over text items, without the
/// bounds or without the list of groups. A report nobody refreshed gets them
/// from its source all the same.
#[test]
fn a_grouped_field_is_written_with_typed_items_bounds_and_groups() {
    let book = dated_book(Grouping {
        parts: vec![DatePart::Years, DatePart::Months],
        ..Grouping::default()
    });
    let mut out = Cursor::new(Vec::new());
    write_xlsx_to(&book, &mut out).unwrap();
    let read = excelerate::reader::xlsx::read_xlsx_from(out).unwrap();
    let part = |name: &str| {
        let part = read.parts.iter().find(|p| p.path.contains(name)).unwrap();
        String::from_utf8(part.data.clone()).unwrap()
    };
    let cache = part("pivotCacheDefinition");
    for wanted in [
        concat!(
            r#"containsDate="1" containsString="0" minDate="2024-01-15T00:00:00" "#,
            r#"maxDate="2025-02-21T00:00:00" count="5"><d v="2024-01-15T00:00:00"/>"#
        ),
        concat!(
            r#"<rangePr groupBy="months" startDate="2024-01-15T00:00:00" "#,
            r#"endDate="2025-02-21T00:00:00"/><groupItems count="14">"#,
            r#"<s v="&lt;1/15/2024"/><s v="Jan"/>"#
        ),
        concat!(
            r#"<groupItems count="4"><s v="&lt;1/15/2024"/><s v="2024"/>"#,
            r#"<s v="2025"/><s v="&gt;2/21/2025"/></groupItems>"#
        ),
    ] {
        assert!(cache.contains(wanted), "{wanted}\n{cache}");
    }
    let table = part("pivotTables/pivotTable");
    for count in [r#"<items count="15">"#, r#"<items count="5">"#] {
        assert!(table.contains(count), "{count}\n{table}");
    }

    // In xlsb the same items, read back as dates.
    let read = xlsb_round_trip(&book);
    let field = &read.pivot_caches[0].fields[1];
    assert_eq!(field.shared_items.len(), 5);
    assert_eq!(field.shared_items[0], "2024-01-15T00:00:00");
}
