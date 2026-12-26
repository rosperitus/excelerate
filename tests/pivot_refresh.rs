//! Refreshing a pivot table: the report laid out in the cells.

#![allow(clippy::unwrap_used, clippy::panic)]

use std::io::{Cursor, Read};

use excelerate::Range;
use excelerate::edit::{PivotCaptions, refresh_all_pivots, refresh_pivot};
use excelerate::model::pivot::{
    CacheField, CacheSource, DataField, PivotAxis, PivotCache, PivotField, PivotForm, PivotTable,
    Subtotal,
};
use excelerate::model::table::Table;
use excelerate::model::{Spreadsheet, Worksheet};
use excelerate::reader::xlsx::read_xlsx_from;
use excelerate::writer::xlsx::write_xlsx_to;

fn fixture() -> Spreadsheet {
    let bytes = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/tests/fixtures/pivot.xlsx"
    ))
    .unwrap();
    read_xlsx_from(Cursor::new(bytes)).unwrap()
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
fn a_pivot_written_without_its_cells_gets_them() {
    let mut book = fixture();
    // As written by a program without a pivot engine: no report in the cells.
    let before = book.sheet(0).unwrap().pivot_tables[0].location.unwrap();
    assert!(
        grid(&book, 0, before)
            .iter()
            .flatten()
            .all(String::is_empty)
    );

    let range = refresh_pivot(&mut book, 0, 0, &PivotCaptions::default()).unwrap();
    assert_eq!(range.to_string(), "F1:J9");
    assert_eq!(
        grid(&book, 0, range),
        [
            ["Сумма продаж", "", "Год", "", ""],
            ["Row Labels", "Товар", "2024", "2025", "Grand Total"],
            ["Север", "Болт", "150", "", "150"],
            ["", "Гайка", "100", "300", "400"],
            ["Север Total", "", "250", "300", "550"],
            ["Юг", "Болт", "120", "250", "370"],
            ["", "Гайка", "200", "", "200"],
            ["Юг Total", "", "320", "250", "570"],
            ["Grand Total", "", "570", "550", "1120"],
        ]
    );
    let table = &book.sheet(0).unwrap().pivot_tables[0];
    assert_eq!((table.first_data_row, table.first_data_col), (2, 2));

    // The file keeps the cells and still asks Excel to lay the report out.
    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let cache_part = book.pivot_caches[0].definition_part.clone();
    let mut cache = String::new();
    zip.by_name(&cache_part)
        .unwrap()
        .read_to_string(&mut cache)
        .unwrap();
    assert!(cache.contains(r#"refreshOnLoad="1""#), "{cache}");
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(back.formatted_at(0, 9, 10), "1120");
    assert_eq!(
        back.sheet(0).unwrap().pivot_tables[0]
            .location
            .map(|r| r.to_string()),
        Some("F1:J9".into())
    );
}

/// Region, Rep, Units, Price on a sheet, as a table named Sales.
fn sales() -> Spreadsheet {
    let mut book = Spreadsheet::empty();
    let mut ws = Worksheet::new("Data").unwrap();
    let rows: [(&str, &str, f64, f64); 5] = [
        ("West", "Ann", 3.0, 10.0),
        ("East", "Bob", 1.0, 20.0),
        ("West", "Cid", 5.0, 30.0),
        ("east", "Dee", 2.0, 40.0),
        ("", "Eve", 4.0, 50.0),
    ];
    for (c, name) in (1..).zip(["Region", "Rep", "Units", "Price"]) {
        ws.set_at(1, c, name).unwrap();
    }
    for (r, (region, rep, units, price)) in (2..).zip(rows) {
        if !region.is_empty() {
            ws.set_at(r, 1, region).unwrap();
        }
        ws.set_at(r, 2, rep).unwrap();
        ws.set_at(r, 3, units).unwrap();
        ws.set_at(r, 4, price).unwrap();
    }
    ws.tables.push(Table::new(
        1,
        "Sales",
        Range::parse("A1:D6").unwrap(),
        ["Region", "Rep", "Units", "Price"],
    ));
    book.add_sheet(ws).unwrap();
    book.add_sheet(Worksheet::new("Report").unwrap()).unwrap();
    book.pivot_caches.push(PivotCache {
        id: 1,
        source: CacheSource {
            name: Some("Sales".into()),
            ..CacheSource::default()
        },
        fields: ["Region", "Rep", "Units", "Price"]
            .iter()
            .map(|n| CacheField {
                name: (*n).into(),
                ..CacheField::default()
            })
            .collect(),
        ..PivotCache::default()
    });
    let field = |axis| PivotField {
        axis,
        default_subtotal: true,
        ..PivotField::default()
    };
    book.sheet_mut(1).unwrap().pivot_tables.push(PivotTable {
        name: "ByRegion".into(),
        cache_id: 1,
        location: Some(Range::parse("B2:D4").unwrap()),
        fields: vec![
            field(PivotAxis::Row),
            field(PivotAxis::Unused),
            field(PivotAxis::Values),
            field(PivotAxis::Values),
        ],
        row_fields: vec![0],
        column_fields: vec![-2],
        data_fields: vec![
            DataField {
                field: 2,
                subtotal: Subtotal::Sum,
                ..DataField::default()
            },
            DataField {
                name: Some("Mean price".into()),
                field: 3,
                subtotal: Subtotal::Average,
                ..DataField::default()
            },
        ],
        row_grand_totals: true,
        column_grand_totals: true,
        field_headers: true,
        ..PivotTable::default()
    });
    book
}

#[test]
fn a_pivot_over_a_table_with_two_value_fields() {
    let mut book = sales();
    // Something in the way of the larger report is cleared.
    book.sheet_mut(1).unwrap().set_at(6, 3, "stale").unwrap();
    assert_eq!(
        refresh_all_pivots(&mut book, &PivotCaptions::default()).unwrap(),
        1
    );
    let range = book.sheet(1).unwrap().pivot_tables[0].location.unwrap();
    // Two value fields on the columns: Excel's tabular form puts a "Values"
    // row over their captions.
    assert_eq!(range.to_string(), "B2:D7");
    assert_eq!(
        grid(&book, 1, range),
        [
            ["", "Values", ""],
            ["Row Labels", "Sum of Units", "Mean price"],
            ["East", "3", "30"],
            ["West", "8", "20"],
            ["(blank)", "4", "50"],
            ["Grand Total", "15", "30"],
        ]
    );
}

#[test]
fn what_cannot_be_refreshed() {
    let mut book = sales();
    assert!(refresh_pivot(&mut book, 1, 3, &PivotCaptions::default()).is_err());
    assert!(refresh_pivot(&mut book, 7, 0, &PivotCaptions::default()).is_err());
    // A report with no value fields is only its row labels, as in Excel.
    book.sheet_mut(1).unwrap().pivot_tables[0]
        .data_fields
        .clear();
    assert!(refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).is_ok());
    let mut book = sales();
    book.pivot_caches[0].source.name = Some("Nowhere".into());
    assert!(refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).is_err());
}

#[test]
fn a_field_shows_its_own_name() {
    let mut book = sales();
    {
        let table = &mut book.sheet_mut(1).unwrap().pivot_tables[0];
        table.fields[0].form = PivotForm::Tabular;
        table.fields[0].name = Some("Area & zone".into());
        table.fields[1].axis = PivotAxis::Page;
        table.fields[1].name = Some("Person".into());
        table.page_fields = vec![1];
        table.location = Some(Range::parse("B4:D6").unwrap());
    }
    let captions = PivotCaptions::default();
    let range = refresh_pivot(&mut book, 1, 0, &captions).unwrap();
    let report = grid(&book, 1, range);
    assert_eq!(report[1][0], "Area & zone", "{report:?}");
    // The value fields keep their captions.
    assert_eq!(report[1][1], "Sum of Units", "{report:?}");
    let page = Range::parse("B2:C2").unwrap();
    assert_eq!(grid(&book, 1, page), [["Person", "(All)"]]);

    let names = |book: &Spreadsheet| -> Vec<Option<String>> {
        book.sheet(1).unwrap().pivot_tables[0]
            .fields
            .iter()
            .map(|f| f.name.clone())
            .collect()
    };
    let want = names(&book);
    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut text_back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(names(&text_back), want);
    let mut bytes = Vec::new();
    excelerate::writer::write_xlsb_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut binary_back = excelerate::reader::xlsb::read_xlsb_from(Cursor::new(bytes)).unwrap();
    assert_eq!(names(&binary_back), want);
    // Laid out again, the report and its filter are where they were.
    for back in [&mut text_back, &mut binary_back] {
        let again = refresh_pivot(back, 1, 0, &captions).unwrap();
        assert_eq!(grid(back, 1, again), report);
        assert_eq!(grid(back, 1, page), [["Person", "(All)"]]);
    }
}

#[test]
fn a_pivot_chart_follows_its_report() {
    use excelerate::model::chart::{
        Chart, ChartAxis, ChartText, DataSource, Grouping, PivotSource, Plot, PlotKind, Series,
    };
    let mut book = fixture();
    let title = book.sheet(0).unwrap().title().to_owned();
    let pivot = book.sheet(0).unwrap().pivot_tables[0].name.clone();
    let mut plot = Plot::new(PlotKind::Line {
        grouping: Grouping::Standard,
        three_d: false,
    });
    // A stale series, laid out before the report changed: its look stays,
    // its data does not.
    plot.series.push(Series {
        values: Some(DataSource::numbers("Old!$A$1:$A$9")),
        ..Series::default()
    });
    plot.axis_ids = vec![1, 2];
    let mut chart = Chart::default();
    chart.plots = vec![plot];
    chart.axes = vec![ChartAxis::category(1, 2), ChartAxis::value(2, 1)];
    chart.pivot_source = Some(PivotSource {
        name: format!("[Book1.xlsx]{title}!{pivot}"),
        fmt_id: 0,
    });
    book.sheet_mut(0).unwrap().charts.push(chart);

    // F1:J9: two row fields in outline form, a year across, subtotals
    // and grand totals (see `a_pivot_written_without_its_cells_gets_them`).
    refresh_pivot(&mut book, 0, 0, &PivotCaptions::default()).unwrap();
    let chart = book.sheet(0).unwrap().charts.last().unwrap();
    let series = &chart.plots[0].series;
    // A series per year; the grand total column is not one.
    assert_eq!(series.len(), 2);
    let sheet = if title.chars().all(char::is_alphanumeric) {
        title
    } else {
        format!("'{title}'")
    };
    assert_eq!(
        series[0].name,
        Some(ChartText::Reference {
            formula: format!("{sheet}!$H$1:$H$2"),
            cache: Some("2024".into()),
        })
    );
    // The references span the report's body, totals included, as Excel's
    // do; the caches hold the leaves only, and an empty cell is a gap.
    assert_eq!(
        series[1].values,
        Some(DataSource::Numbers {
            formula: Some(format!("{sheet}!$I$3:$I$9")),
            format_code: None,
            count: Some(4),
            points: vec![(1, 300.0), (2, 250.0)],
        })
    );
    assert_eq!(
        series[0].values.as_ref().unwrap().formula(),
        Some(format!("{sheet}!$H$3:$H$9").as_str())
    );
    let Some(DataSource::Levels { formula, markup }) = &series[0].categories else {
        panic!("two row fields make categories of two levels");
    };
    assert_eq!(
        formula.as_deref(),
        Some(format!("{sheet}!$F$3:$G$9").as_str())
    );
    assert!(
        markup.contains(concat!(
            r#"<c:ptCount val="4"/><c:lvl><c:pt idx="0"><c:v>Болт</c:v></c:pt>"#,
            r#"<c:pt idx="1"><c:v>Гайка</c:v></c:pt><c:pt idx="2"><c:v>Болт</c:v></c:pt>"#,
            r#"<c:pt idx="3"><c:v>Гайка</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>Север</c:v></c:pt>"#,
            r#"<c:pt idx="2"><c:v>Юг</c:v></c:pt></c:lvl>"#
        )),
        "{markup}"
    );
    // The same cache, parsed: the leaves first, a label where a group starts.
    let s = |i: u32, t: &str| (i, t.to_owned());
    assert_eq!(
        series[0].categories.as_ref().unwrap().levels(),
        Some(vec![
            vec![s(0, "Болт"), s(1, "Гайка"), s(2, "Болт"), s(3, "Гайка")],
            vec![s(0, "Север"), s(2, "Юг")],
        ])
    );
    assert_eq!(series[1].index, 1);

    // Written and read back, the chart reads what it was given.
    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    let again = back.sheet(0).unwrap().charts.last().unwrap();
    assert_eq!(again.plots[0].series[1].values, series[1].values);
    assert_eq!(again.plots[0].series[0].categories, series[0].categories);
}

#[test]
fn a_refresh_keeps_the_items_where_they_were() {
    use excelerate::model::pivot::PivotSort;
    let mut book = sales();
    let captions = PivotCaptions::default();
    // The row labels, between the two header rows and the grand total.
    let labels = |book: &mut Spreadsheet| {
        let range = refresh_pivot(book, 1, 0, &captions).unwrap();
        let rows = grid(book, 1, range);
        rows[2..rows.len() - 1]
            .iter()
            .map(|r| r[0].clone())
            .collect::<Vec<_>>()
    };
    // A new field is sorted.
    assert_eq!(labels(&mut book), ["East", "West", "(blank)"]);
    assert_eq!(
        book.sheet(1).unwrap().pivot_tables[0].fields[0].items,
        ["East", "West"]
    );
    // A new item goes last, in the report and in the cache.
    book.sheet_mut(0).unwrap().set_at(6, 1, "Central").unwrap();
    assert_eq!(labels(&mut book), ["East", "West", "Central"]);
    assert_eq!(
        book.pivot_caches[0].fields[0].shared_items,
        ["East", "West", "Central"]
    );
    // Items moved by hand stay where they were put; one that is gone is
    // dropped.
    book.sheet_mut(1).unwrap().pivot_tables[0].fields[0].items = vec![
        "West".into(),
        "North".into(),
        "Central".into(),
        "East".into(),
    ];
    assert_eq!(labels(&mut book), ["West", "Central", "East"]);
    // A sorted field is sorted again.
    book.sheet_mut(1).unwrap().pivot_tables[0].fields[0].sort = PivotSort::Ascending;
    assert_eq!(labels(&mut book), ["Central", "East", "West"]);
    book.sheet_mut(1).unwrap().pivot_tables[0].fields[0].sort = PivotSort::Descending;
    assert_eq!(labels(&mut book), ["West", "East", "Central"]);
    let written = {
        let mut bytes = Vec::new();
        write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
        read_xlsx_from(Cursor::new(bytes)).unwrap()
    };
    let field = &written.sheet(1).unwrap().pivot_tables[0].fields[0];
    assert_eq!(field.sort, PivotSort::Descending);
    assert_eq!(field.items, ["West", "East", "Central"]);
}

#[test]
fn a_new_field_lists_months_and_days_as_the_calendar_does() {
    let mut book = sales();
    for (r, name) in (2..).zip(["Mar", "tue", "January", "Sun", "Feb"]) {
        book.sheet_mut(0).unwrap().set_at(r, 1, name).unwrap();
    }
    let range = refresh_pivot(&mut book, 1, 0, &PivotCaptions::default()).unwrap();
    let rows = grid(&book, 1, range);
    let labels: Vec<&str> = rows[2..rows.len() - 1]
        .iter()
        .map(|r| r[0].as_str())
        .collect();
    assert_eq!(labels, ["January", "Feb", "Mar", "Sun", "tue"]);
}
