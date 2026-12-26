//! Slicers: the frames on a sheet, the caches behind them, and that a
//! rewrite keeps both pointing at the right parts.
//!
//! `chart1.xlsx` is a dashboard saved by Excel with fourteen slicers over two
//! caches, `Slicer_Month` and `Slicer_Year`, both filtering pivot tables on
//! the sheet `Control`.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::coordinate::{Col, Row};
use excelerate::model::Spreadsheet;
use excelerate::reader::xlsx::read_xlsx_from;
use excelerate::writer::xlsx::write_xlsx_to;
use std::collections::HashMap;
use std::io::{Cursor, Read};

fn open(name: &str) -> Spreadsheet {
    let path = format!("{}/tests/{name}", env!("CARGO_MANIFEST_DIR"));
    read_xlsx_from(Cursor::new(std::fs::read(path).unwrap())).unwrap()
}

fn write(book: &Spreadsheet) -> Vec<u8> {
    let mut bytes = Vec::new();
    write_xlsx_to(book, Cursor::new(&mut bytes)).unwrap();
    bytes
}

/// Every part of a package, as text.
fn parts(bytes: &[u8]) -> HashMap<String, String> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut file = zip.by_index(i).unwrap();
            let mut text = String::new();
            let _ = file.read_to_string(&mut text);
            (file.name().to_owned(), text)
        })
        .collect()
}

/// The target of relationship `id` in a `.rels` part.
fn target<'a>(rels: &'a str, id: &str) -> Option<&'a str> {
    let at = rels.find(&format!(r#"Id="{id}""#))?;
    let tag = &rels[at..at + rels[at..].find("/>")?];
    let from = tag.find(r#"Target=""#)? + 8;
    Some(&tag[from..from + tag[from..].find('"')?])
}

/// The `r:id` values in the `<extLst>` of a part.
fn extension_ids(xml: &str) -> Vec<String> {
    let ext = &xml[xml.find("<extLst").unwrap_or(xml.len())..];
    ext.match_indices(r#" r:id=""#)
        .map(|(at, k)| {
            let rest = &ext[at + k.len()..];
            rest[..rest.find('"').unwrap()].to_owned()
        })
        .collect()
}

#[test]
fn a_rewrite_keeps_the_extension_ids_on_their_parts() {
    let files = parts(&write(&open("chart1.xlsx")));
    let book_rels = &files["xl/_rels/workbook.xml.rels"];
    let caches = extension_ids(&files["xl/workbook.xml"]);
    assert_eq!(caches.len(), 2);
    for id in caches {
        let to = target(book_rels, &id).unwrap_or_default();
        assert!(to.starts_with("slicerCaches/"), "{id} points at {to}");
    }
    let mut slicers = 0;
    for (name, xml) in &files {
        let Some(file) = name.strip_prefix("xl/worksheets/") else {
            continue;
        };
        if file.contains('/') {
            continue;
        }
        let rels = &files[&format!("xl/worksheets/_rels/{file}.rels")];
        for id in extension_ids(xml) {
            let to = target(rels, &id).unwrap_or_default();
            assert!(to.starts_with("../slicers/"), "{name}: {id} points at {to}");
            slicers += 1;
        }
    }
    assert_eq!(slicers, 14);
}

#[test]
fn slicers_and_their_caches_read_as_excel_saved_them() {
    use excelerate::model::chart::{Anchor, Marker};
    use excelerate::model::slicer::{SlicerItem, SlicerPivot, SlicerSource};
    let book = open("chart1.xlsx");
    let names: Vec<&str> = book.slicer_caches.iter().map(|c| c.name.as_str()).collect();
    assert_eq!(names, ["Slicer_Month", "Slicer_Year"]);
    let year = &book.slicer_caches[1];
    assert_eq!(year.source_name, "Year");
    let pivot = |name: &str| SlicerPivot {
        sheet: "Control".into(),
        name: name.into(),
    };
    let item = |index, selected| SlicerItem {
        index,
        selected,
        no_data: false,
    };
    assert_eq!(
        year.source,
        SlicerSource::Pivot {
            tables: vec![
                pivot("PivotTable1"),
                pivot("PivotTable2"),
                pivot("PivotTable3")
            ],
            items: vec![item(0, false), item(1, true), item(2, false)],
        }
    );

    let dashboard = book.sheet(0).unwrap();
    let names: Vec<&str> = dashboard.slicers.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, ["Month", "Month 1", "Year"]);
    let month = &dashboard.slicers[0];
    assert_eq!(month.cache, "Slicer_Month");
    assert_eq!(month.caption.as_deref(), Some("Month"));
    assert_eq!(month.show_caption, Some(false));
    assert_eq!(month.column_count, Some(12));
    assert_eq!(month.row_height, Some(182_880));
    assert_eq!(month.style.as_deref(), Some("SlicerStyleLight1 3 2 2"));
    let marker = |col, col_offset, row, row_offset| Marker {
        col: Col::new(col).unwrap(),
        col_offset,
        row: Row::new(row).unwrap(),
        row_offset,
    };
    assert!(matches!(
        month.anchor,
        Some(Anchor::TwoCell { from, to, .. })
            if from == marker(3, 487_680, 17, 53_341) && to == marker(11, 91_440, 19, 16_765)
    ));
    let total: usize = book.sheets().iter().map(|s| s.slicers.len()).sum();
    assert_eq!(total, 32);
    assert!(
        book.sheets()
            .iter()
            .flat_map(|s| &s.slicers)
            .all(|s| s.anchor.is_some())
    );
}

/// Every part of a package, as bytes.
fn raw(bytes: &[u8]) -> HashMap<String, Vec<u8>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut file = zip.by_index(i).unwrap();
            let mut data = Vec::new();
            file.read_to_end(&mut data).unwrap();
            (file.name().to_owned(), data)
        })
        .collect()
}

#[test]
fn an_untouched_slicer_goes_back_as_it_came() {
    let path = format!("{}/tests/chart1.xlsx", env!("CARGO_MANIFEST_DIR"));
    let original = raw(&std::fs::read(path).unwrap());
    let book = open("chart1.xlsx");
    let written = write(&book);
    let out = raw(&written);
    for (name, data) in &original {
        if name.starts_with("xl/slicers/") {
            assert_eq!(&out[name], data, "{name}");
        }
        if name.starts_with("xl/slicerCaches/") {
            // `Control` was the sheet with id 3; written, it is the 16th.
            let text = String::from_utf8(data.clone()).unwrap();
            let want = text.replace(r#"tabId="3""#, r#"tabId="16""#);
            assert_eq!(
                String::from_utf8(out[name].clone()).unwrap(),
                want,
                "{name}"
            );
        }
    }
    let back = read_xlsx_from(Cursor::new(written)).unwrap();
    let strip = |b: &Spreadsheet| {
        let caches: Vec<_> = b
            .slicer_caches
            .iter()
            .map(|c| (c.name.clone(), c.source.clone()))
            .collect();
        let slicers: Vec<_> = b
            .sheets()
            .iter()
            .flat_map(|s| &s.slicers)
            .map(|s| (s.name.clone(), s.cache.clone(), s.caption.clone(), s.anchor))
            .collect();
        (caches, slicers)
    };
    assert_eq!(strip(&back), strip(&book));
    // Written again, nothing moves.
    let again = raw(&write(&back));
    for name in out.keys().filter(|n| n.contains("slicer")) {
        assert_eq!(again[name], out[name], "{name}");
    }
}

#[test]
fn a_changed_slicer_and_selection_are_written_where_excel_reads_them() {
    use excelerate::model::slicer::SlicerSource;
    let mut book = open("chart1.xlsx");
    let SlicerSource::Pivot { items, .. } = &mut book.slicer_caches[1].source else {
        panic!("a pivot slicer");
    };
    items[0].selected = true;
    items[1].selected = false;
    let month = &mut book.sheet_mut(0).unwrap().slicers[0];
    month.caption = Some("Месяц & год".into());
    month.column_count = Some(6);
    month.show_caption = None;
    let files = parts(&write(&book));
    let cache = &files["xl/slicerCaches/slicerCache2.xml"];
    assert!(
        cache.contains(r#"<items count="3"><i x="0" s="1"/><i x="1"/><i x="2"/></items>"#),
        "{cache}"
    );
    let slicer = &files["xl/slicers/slicer1.xml"];
    assert!(
        slicer.contains(concat!(
            r#"<slicer name="Month" xr10:uid="{93F7E2FA-68CF-43E1-B250-6ADC84DD595E}" "#,
            r#"cache="Slicer_Month" caption="Месяц &amp; год" columnCount="6" "#,
            r#"style="SlicerStyleLight1 3 2 2" rowHeight="182880"/>"#
        )),
        "{slicer}"
    );
    // The other slicers of the part are left alone.
    assert!(slicer.contains(r#"<slicer name="Month 1" xr10:uid="{388C531C"#));

    let back = read_xlsx_from(Cursor::new(write(&book))).unwrap();
    assert_eq!(back.slicer_caches[1].source, book.slicer_caches[1].source);
    let month = &back.sheet(0).unwrap().slicers[0];
    assert_eq!(month.caption.as_deref(), Some("Месяц & год"));
    assert_eq!((month.column_count, month.show_caption), (Some(6), None));
}

#[test]
fn pressing_a_pivot_slicer_filters_its_reports() {
    use excelerate::edit::{PivotCaptions, select_slicer_items, slicer_items};
    use excelerate::model::slicer::SlicerSource;
    let mut book = open("chart1.xlsx");
    let year = |b: &Spreadsheet| slicer_items(b, 1).unwrap();
    let pair = |l: &str, s| (l.to_owned(), s);
    assert_eq!(
        year(&book),
        [pair("2028", false), pair("2029", true), pair("2030", false)]
    );
    // The first report has Year off its axes: the slicer filters it all
    // the same, as in Excel.
    let control = book
        .sheets()
        .iter()
        .position(|s| s.title() == "Control")
        .unwrap();
    let report = |b: &Spreadsheet| {
        let ws = b.sheet(control).unwrap();
        let area = ws.pivot_tables[0].location.unwrap();
        ws.iter()
            .filter(|(at, _)| area.contains(*at))
            .map(|(_, c)| format!("{:?}", c.value))
            .collect::<Vec<_>>()
    };
    let captions = PivotCaptions::default();
    select_slicer_items(&mut book, 1, &[], &captions).unwrap();
    let every_year = report(&book);
    select_slicer_items(&mut book, 1, &["2028", "2030"], &captions).unwrap();
    assert_ne!(report(&book), every_year);
    assert_eq!(
        year(&book),
        [pair("2028", true), pair("2029", false), pair("2030", true)]
    );
    for table in &book.sheet(control).unwrap().pivot_tables {
        assert_eq!(table.fields[0].hidden_items, ["2029"], "{}", table.name);
    }
    let SlicerSource::Pivot { items, .. } = &book.slicer_caches[1].source else {
        panic!("a pivot slicer");
    };
    assert_eq!(
        items.iter().map(|i| i.selected).collect::<Vec<_>>(),
        [true, false, true]
    );

    // Written, the cache and the reports say the same thing.
    let bytes = write(&book);
    let files = parts(&bytes);
    assert!(
        files["xl/slicerCaches/slicerCache2.xml"]
            .contains(r#"<items count="3"><i x="0" s="1"/><i x="1"/><i x="2" s="1"/></items>"#)
    );
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(year(&back), year(&book));

    // A filter set on the report is what the slicer shows.
    let mut book = back;
    book.sheet_mut(control).unwrap().pivot_tables[0].fields[0].hidden_items = vec!["2028".into()];
    assert_eq!(slicer_items(&book, 1).unwrap()[0], pair("2028", false));
    // Nothing pressed clears the filter.
    select_slicer_items(&mut book, 1, &[], &PivotCaptions::default()).unwrap();
    assert!(year(&book).iter().all(|(_, s)| *s));
    assert!(slicer_items(&book, 9).is_err());
}

#[test]
fn pressing_a_table_slicer_filters_its_column() {
    use excelerate::edit::{PivotCaptions, select_slicer_items, slicer_items};
    use excelerate::model::slicer::{SlicerCache, SlicerSource};
    // Sales over A1:C5: Region, Quarter, Sales; North twice, South twice.
    let mut book = open("fixtures/table.xlsx");
    let table = &book.sheet(0).unwrap().tables[0];
    let (id, column) = (table.id, table.columns[0].id);
    book.slicer_caches.push(SlicerCache {
        name: "Slicer_Region".into(),
        source_name: "Region".into(),
        source: SlicerSource::Table { table: id, column },
        ..SlicerCache::default()
    });
    let pair = |l: &str, s| (l.to_owned(), s);
    assert_eq!(
        slicer_items(&book, 0).unwrap(),
        [pair("North", true), pair("South", true)]
    );
    select_slicer_items(&mut book, 0, &["South"], &PivotCaptions::default()).unwrap();
    assert_eq!(
        slicer_items(&book, 0).unwrap(),
        [pair("North", false), pair("South", true)]
    );
    let hidden = |b: &Spreadsheet, r: u32| {
        b.sheet(0)
            .unwrap()
            .rows
            .get(&excelerate::Row::new(r).unwrap())
            .is_some_and(|p| p.hidden)
    };
    assert_eq!(
        (1..=4).map(|r| hidden(&book, r)).collect::<Vec<_>>(),
        [true, true, false, false]
    );
    select_slicer_items(&mut book, 0, &[], &PivotCaptions::default()).unwrap();
    assert!(
        book.sheet(0).unwrap().tables[0]
            .auto_filter
            .as_ref()
            .is_none_or(|a| a.columns.is_empty())
    );
}

#[test]
fn removing_the_last_slicer_of_a_cache_takes_the_cache() {
    use excelerate::edit::remove_slicer;
    let mut book = open("chart1.xlsx");
    // Every slicer showing `Slicer_Month`, on every sheet.
    for sheet in 0..book.sheets().len() {
        while let Some(at) = book
            .sheet(sheet)
            .unwrap()
            .slicers
            .iter()
            .position(|s| s.cache == "Slicer_Month")
        {
            remove_slicer(&mut book, sheet, at).unwrap();
        }
    }
    assert_eq!(book.slicer_caches.len(), 1);
    assert!(!book.defined_names.iter().any(|n| n.name == "Slicer_Month"));
    assert!(remove_slicer(&mut book, 0, 99).is_err());

    let bytes = write(&book);
    let files = parts(&bytes);
    assert!(!files.contains_key("xl/slicerCaches/slicerCache1.xml"));
    assert!(!files["xl/_rels/workbook.xml.rels"].contains("slicerCache1.xml"));
    assert_eq!(extension_ids(&files["xl/workbook.xml"]).len(), 1);
    for (name, xml) in &files {
        if name.starts_with("xl/drawings/drawing") {
            assert!(!xml.contains(r#"<sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Month"#), "{name}");
        }
        if name.starts_with("xl/slicers/") {
            assert!(!xml.contains(r#"cache="Slicer_Month""#), "{name}");
        }
    }
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    let total: usize = back.sheets().iter().map(|s| s.slicers.len()).sum();
    let left: usize = book.sheets().iter().map(|s| s.slicers.len()).sum();
    assert_eq!(total, left);
    assert!(
        back.sheets()
            .iter()
            .flat_map(|s| &s.slicers)
            .all(|s| s.cache == "Slicer_Year" && s.anchor.is_some())
    );
    assert_eq!(back.slicer_caches.len(), 1);
}

#[test]
fn a_renamed_sheet_keeps_its_reports_on_the_slicer() {
    use excelerate::model::slicer::SlicerSource;
    let mut book = open("chart1.xlsx");
    let control = book
        .sheets()
        .iter()
        .position(|s| s.title() == "Control")
        .unwrap();
    excelerate::edit::rename_sheet(&mut book, control, "Pivots").unwrap();
    let SlicerSource::Pivot { tables, .. } = &book.slicer_caches[1].source else {
        panic!("a pivot slicer");
    };
    assert!(tables.iter().all(|t| t.sheet == "Pivots"));
    let files = parts(&write(&book));
    let cache = &files["xl/slicerCaches/slicerCache2.xml"];
    assert_eq!(
        cache.matches(r#"<pivotTable tabId="16" "#).count(),
        3,
        "{cache}"
    );
}

#[test]
fn a_refresh_keeps_the_order_of_the_items() {
    use excelerate::edit::{PivotCaptions, refresh_pivot, select_slicer_items, slicer_items};
    let mut book = open("chart1.xlsx");
    let control = book
        .sheets()
        .iter()
        .position(|s| s.title() == "Control")
        .unwrap();
    let table = book
        .sheet(control)
        .unwrap()
        .pivot_tables
        .iter()
        .position(|t| t.name == "PivotTable1")
        .unwrap();
    let months = [
        "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
    ];
    let labels = |b: &Spreadsheet| -> Vec<String> {
        slicer_items(b, 0)
            .unwrap()
            .into_iter()
            .map(|(l, _)| l)
            .collect()
    };
    assert_eq!(labels(&book), months);
    // The row labels the report shows, top down.
    let rows = |b: &Spreadsheet| -> Vec<String> {
        let ws = b.sheet(control).unwrap();
        let area = ws.pivot_tables[table].location.unwrap();
        (area.start.row.one_based() + 1..area.end.row.one_based())
            .map(|r| b.formatted_at(control, r, area.start.col.one_based()))
            .collect()
    };

    let captions = PivotCaptions::default();
    refresh_pivot(&mut book, control, table, &captions).unwrap();
    // Excel's file lists the months in the calendar's order, its report
    // shows APR, MAY and JUN: a refresh keeps both.
    let cache = book.sheet(control).unwrap().pivot_tables[table].cache_id;
    let cache = book.pivot_caches.iter().find(|c| c.id == cache).unwrap();
    assert_eq!(cache.fields[1].shared_items, months);
    assert_eq!(rows(&book), ["APR", "MAY", "JUN"]);
    assert_eq!(labels(&book), months);

    select_slicer_items(&mut book, 0, &["MAR", "JUL", "FEB"], &captions).unwrap();
    let pressed = slicer_items(&book, 0).unwrap();
    let pressed: Vec<(&str, bool)> = pressed.iter().map(|(l, s)| (l.as_str(), *s)).collect();
    let wanted: Vec<(&str, bool)> = months
        .iter()
        .map(|&m| (m, ["FEB", "MAR", "JUL"].contains(&m)))
        .collect();
    assert_eq!(pressed, wanted);
    assert_eq!(rows(&book), ["FEB", "MAR", "JUL"]);
}

#[test]
fn an_item_gone_from_the_source_keeps_its_place_in_the_cache() {
    use excelerate::edit::{PivotCaptions, refresh_all_pivots, slicer_items};
    use excelerate::model::CellValue;
    let mut book = open("chart1.xlsx");
    // The source is the table `mydata`; its first column is the year.
    let (sheet, body) = book
        .sheets()
        .iter()
        .enumerate()
        .find_map(|(i, s)| {
            let t = s.tables.iter().find(|t| t.name == "mydata")?;
            Some((i, t.body()?))
        })
        .unwrap();
    let ws = book.sheet_mut(sheet).unwrap();
    for row in body.start.row.index()..=body.end.row.index() {
        let at = excelerate::CellRef::new(body.start.col, Row::new(row).unwrap());
        if ws.get(at).map(|c| c.value.clone()) == Some(CellValue::Number(2028.0)) {
            ws.set(at, 2029.0);
        }
    }
    let pair = |l: &str, s| (l.to_owned(), s);
    let year = |b: &Spreadsheet| slicer_items(b, 1).unwrap();
    let before = year(&book);
    assert_eq!(
        before,
        [pair("2028", false), pair("2029", true), pair("2030", false)]
    );
    refresh_all_pivots(&mut book, &PivotCaptions::default()).unwrap();
    // 2028 is still the first button and still unpressed; 2029 is still
    // the one pressed.
    assert_eq!(year(&book), before);
    let cache = &book.pivot_caches[0];
    assert_eq!(cache.fields[0].shared_items, ["2028", "2029", "2030"]);
    assert_eq!(cache.fields[0].missing_items, ["2028"]);
    // The months every report but one leaves off its axes keep theirs.
    assert_eq!(cache.fields[1].shared_items.len(), 12);

    let bytes = write(&book);
    let files = parts(&bytes);
    let definition = &files["xl/pivotCache/pivotCacheDefinition1.xml"];
    assert!(
        definition.contains(r#"<s v="2028" u="1"/>"#),
        "{definition}"
    );
    // The slicer still finds the cache it names.
    assert!(definition.contains(r#"<x14:pivotCacheDefinition pivotCacheId="731325375"/>"#));
    let report = files
        .iter()
        .find(|(n, x)| n.starts_with("xl/pivotTables/") && x.contains(r#"name="PivotTable3""#))
        .unwrap()
        .1;
    assert!(report.contains(r#"<item h="1" m="1" x="0"/>"#), "{report}");
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(year(&back), before);
    assert_eq!(back.pivot_caches[0].fields, book.pivot_caches[0].fields);
    assert_eq!(back.slicer_caches, {
        let mut c = book.slicer_caches.clone();
        for (a, b) in c.iter_mut().zip(&back.slicer_caches) {
            a.origin.clone_from(&b.origin);
        }
        c
    });
    // Written again, the pivot parts do not move.
    let again = parts(&write(&back));
    for (name, xml) in &files {
        if name.starts_with("xl/pivot") || name.starts_with("xl/slicer") {
            assert_eq!(&again[name], xml, "{name}");
        }
    }
}

#[test]
fn a_moved_slicer_takes_its_frame_with_it() {
    use excelerate::model::chart::{Anchor, Marker};
    let path = format!("{}/tests/chart1.xlsx", env!("CARGO_MANIFEST_DIR"));
    let original = raw(&std::fs::read(path).unwrap());
    let drawing = "xl/drawings/drawing1.xml";
    // Untouched, the drawing holding the frames goes back as it came.
    let mut book = open("chart1.xlsx");
    assert_eq!(raw(&write(&book))[drawing], original[drawing]);

    let marker = |col, row| Marker {
        col: Col::new(col).unwrap(),
        col_offset: 0,
        row: Row::new(row).unwrap(),
        row_offset: 0,
    };
    let moved = Anchor::TwoCell {
        from: marker(20, 40),
        to: marker(26, 52),
        edit_as: None,
    };
    let sizes = Anchor::OneCell {
        from: marker(2, 3),
        width: 1_828_800,
        height: 2_743_200,
    };
    let ws = book.sheet_mut(0).unwrap();
    ws.slicers[0].anchor = Some(moved);
    ws.slicers[2].anchor = Some(sizes);
    let written = write(&book);
    let files = parts(&written);
    let xml = &files[drawing];
    // The frame keeps its slicer, its fallback and its id.
    let month = xml.find(r#"<sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Month"/>"#).unwrap();
    let object = &xml[xml[..month].rfind("<xdr:twoCellAnchor").unwrap()..month];
    assert!(object.contains("<xdr:col>20</xdr:col>"), "{object}");
    assert!(object.contains(r#"<xdr:cNvPr id="181" name="Month">"#));
    assert!(!object.contains("editAs="), "{object}");
    let back = read_xlsx_from(Cursor::new(written)).unwrap();
    let ws = back.sheet(0).unwrap();
    assert_eq!(ws.slicers[0].anchor, Some(moved));
    assert_eq!(
        ws.slicers[1].anchor,
        book.sheet(0).unwrap().slicers[1].anchor
    );
    assert_eq!(ws.slicers[2].anchor, Some(sizes));
    // Written again, nothing moves.
    assert_eq!(parts(&write(&back))[drawing], *xml);
}

/// The content type `[Content_Types].xml` gives a part.
fn content_type<'a>(files: &'a HashMap<String, String>, part: &str) -> Option<&'a str> {
    let types = &files["[Content_Types].xml"];
    let at = types.find(&format!(r#"PartName="/{part}""#))?;
    let tag = &types[at..at + types[at..].find("/>")?];
    let from = tag.find(r#"ContentType=""#)? + 13;
    Some(&tag[from..from + tag[from..].find('"')?])
}

#[test]
#[expect(
    clippy::too_many_lines,
    reason = "one slicer followed through every part it needs"
)]
fn a_pivot_slicer_made_in_code_is_written_as_excel_writes_one() {
    use excelerate::edit::{PivotCaptions, add_pivot_slicer, select_slicer_items, slicer_items};
    use excelerate::model::chart::{Anchor, Marker};
    use excelerate::model::slicer::SlicerPivot;
    let mut book = open("chart1.xlsx");
    let control = book
        .sheets()
        .iter()
        .position(|s| s.title() == "Control")
        .unwrap();
    let marker = |col, row| Marker {
        col: Col::new(col).unwrap(),
        col_offset: 0,
        row: Row::new(row).unwrap(),
        row_offset: 0,
    };
    let anchor = Anchor::TwoCell {
        from: marker(8, 2),
        to: marker(11, 16),
        edit_as: None,
    };
    let pivot = SlicerPivot {
        sheet: "Control".into(),
        name: "PivotTable2".into(),
    };
    // A field Excel's cache lists no items for: the slicer lists them.
    let at = add_pivot_slicer(&mut book, control, &pivot, "num month", anchor).unwrap();
    assert_eq!(at, 0);
    // The dashboard has slicers: a second one there joins its part.
    let year = add_pivot_slicer(&mut book, 0, &pivot, "Year", Anchor::default()).unwrap();
    assert_eq!(year, 3);
    assert_eq!(book.slicer_caches.len(), 4);
    let names: Vec<&str> = book.slicer_caches.iter().map(|c| c.name.as_str()).collect();
    assert_eq!(
        names,
        [
            "Slicer_Month",
            "Slicer_Year",
            "Slicer_Num_Month",
            "Slicer_Year1"
        ]
    );
    let slicer = &book.sheet(control).unwrap().slicers[0];
    assert_eq!(
        (slicer.name.as_str(), slicer.cache.as_str()),
        ("Num Month", "Slicer_Num_Month")
    );
    assert_eq!(book.sheet(0).unwrap().slicers[3].name, "Year 14");
    let months: Vec<(String, bool)> = (1..=12).map(|m| (m.to_string(), true)).collect();
    assert_eq!(slicer_items(&book, 2).unwrap(), months);
    // The report hides 2028 and 2030: so does the new slicer.
    let pair = |l: &str, s| (l.to_owned(), s);
    assert_eq!(
        slicer_items(&book, 3).unwrap(),
        [pair("2028", false), pair("2029", true), pair("2030", false)]
    );
    assert!(add_pivot_slicer(&mut book, 0, &pivot, "Nothing", Anchor::default()).is_err());

    let bytes = write(&book);
    let files = parts(&bytes);
    let workbook = &files["xl/workbook.xml"];
    assert!(workbook.contains(r#"<definedName name="Slicer_Num_Month">#N/A</definedName>"#));
    let rels = &files["xl/_rels/workbook.xml.rels"];
    let caches: Vec<String> = extension_ids(workbook)
        .iter()
        .map(|id| target(rels, id).unwrap().to_owned())
        .collect();
    assert_eq!(
        caches,
        [
            "slicerCaches/slicerCache1.xml",
            "slicerCaches/slicerCache2.xml",
            "slicerCaches/slicerCache3.xml",
            "slicerCaches/slicerCache4.xml"
        ]
    );
    let cache = &files["xl/slicerCaches/slicerCache3.xml"];
    assert!(cache.contains(concat!(
        r#"name="Slicer_Num_Month" sourceName="Num Month"><pivotTables>"#,
        r#"<pivotTable tabId="16" name="PivotTable2"/></pivotTables><data>"#,
        r#"<tabular pivotCacheId="731325375"><items count="12"><i x="0" s="1"/>"#
    )));
    assert_eq!(
        content_type(&files, "xl/slicerCaches/slicerCache3.xml"),
        Some("application/vnd.ms-excel.slicerCache+xml")
    );
    // The pivot cache now lists the months' numbers, still under its id.
    let definition = &files["xl/pivotCache/pivotCacheDefinition1.xml"];
    assert!(definition.contains(r#"<s v="12"/>"#));
    assert!(definition.contains(r#"pivotCacheId="731325375""#));

    // The sheet without slicers got a part and the list naming it.
    let sheet = &files["xl/worksheets/sheet16.xml"];
    let sheet_rels = &files["xl/worksheets/_rels/sheet16.xml.rels"];
    let ids = extension_ids(sheet);
    assert_eq!(ids.len(), 1);
    let part = target(sheet_rels, &ids[0]).unwrap();
    let part = format!("xl/slicers/{}", part.rsplit('/').next().unwrap());
    assert!(files[&part].contains(
        r#"<slicer name="Num Month" cache="Slicer_Num_Month" caption="Num Month" rowHeight="241300"/>"#
    ));
    assert_eq!(
        content_type(&files, &part),
        Some("application/vnd.ms-excel.slicer+xml")
    );
    assert!(
        files["xl/slicers/slicer1.xml"].contains(r#"<slicer name="Year 14" cache="Slicer_Year1""#)
    );
    let drawing = sheet_rels
        .split("<Relationship ")
        .find(|r| r.contains("/drawing\""))
        .and_then(|r| r.split("Target=\"../drawings/").nth(1))
        .and_then(|r| r.split('"').next())
        .unwrap();
    let xml = &files[&format!("xl/drawings/{drawing}")];
    assert!(xml.contains(r#"<sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Num Month"/>"#), "{xml}");
    assert!(xml.contains("<mc:Fallback"));

    let mut back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(back.slicer_caches.len(), 4);
    assert_eq!(slicer_items(&back, 2).unwrap(), months);
    let slicer = &back.sheet(control).unwrap().slicers[0];
    assert_eq!(slicer.anchor, Some(anchor));
    assert_eq!(slicer.row_height, Some(241_300));
    assert_eq!(back.sheet(0).unwrap().slicers.len(), 4);
    // Written again, the slicer parts do not move.
    let again = parts(&write(&back));
    for (name, xml) in &files {
        if name.contains("slicer") {
            assert_eq!(&again[name], xml, "{name}");
        }
    }
    // And the new slicer filters its report.
    select_slicer_items(&mut back, 2, &["3", "4"], &PivotCaptions::default()).unwrap();
    let ws = back.sheet(control).unwrap();
    let report = ws
        .pivot_tables
        .iter()
        .find(|t| t.name == "PivotTable2")
        .unwrap();
    assert_eq!(report.fields[2].hidden_items.len(), 10);
}

#[test]
fn a_table_slicer_made_in_code_is_written_as_excel_writes_one() {
    use excelerate::edit::{PivotCaptions, add_table_slicer, select_slicer_items, slicer_items};
    use excelerate::model::chart::Anchor;
    use excelerate::model::slicer::SlicerSource;
    // Sales over A1:C5: Region, Quarter, Sales; no drawing yet.
    let mut book = open("fixtures/table.xlsx");
    let at = add_table_slicer(&mut book, 0, "Sales", "Region", Anchor::default()).unwrap();
    assert_eq!(at, 0);
    assert!(add_table_slicer(&mut book, 0, "Sales", "Nothing", Anchor::default()).is_err());
    assert!(add_table_slicer(&mut book, 0, "Nothing", "Region", Anchor::default()).is_err());
    let bytes = write(&book);
    let files = parts(&bytes);
    let workbook = &files["xl/workbook.xml"];
    assert!(workbook.contains(r#"<ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}""#));
    assert!(workbook.contains(r#"<definedName name="Slicer_Region">#N/A</definedName>"#));
    let sheet = &files["xl/worksheets/sheet1.xml"];
    assert!(sheet.contains(r#"<ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}""#));
    assert!(sheet.contains("<drawing r:id="));
    let cache = files
        .iter()
        .find(|(n, _)| n.starts_with("xl/slicerCaches/"))
        .unwrap()
        .1;
    assert!(
        cache.contains(r#"<x15:tableSlicerCache tableId="1" column="1"/>"#),
        "{cache}"
    );

    let mut back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(
        back.slicer_caches[0].source,
        SlicerSource::Table {
            table: 1,
            column: 1
        }
    );
    assert_eq!(
        back.sheet(0).unwrap().slicers[0].anchor,
        Some(Anchor::default())
    );
    select_slicer_items(&mut back, 0, &["South"], &PivotCaptions::default()).unwrap();
    let pair = |l: &str, s| (l.to_owned(), s);
    assert_eq!(
        slicer_items(&back, 0).unwrap(),
        [pair("North", false), pair("South", true)]
    );
}

/// `chart1.xlsx` with a blank first among the years, as Excel lists a blank
/// cell of the source: `<m/>` among the shared items, counted by the `x` of
/// the reports' items and of the slicer's.
fn with_blank_year() -> Vec<u8> {
    use std::io::Write;
    let path = format!("{}/tests/chart1.xlsx", env!("CARGO_MANIFEST_DIR"));
    let edits: [(&str, &str, &str); 3] = [
        (
            "xl/pivotCache/pivotCacheDefinition1.xml",
            r#"count="3"><n v="2028"/>"#,
            r#"containsBlank="1" count="4"><m/><n v="2028"/>"#,
        ),
        (
            "xl/pivotTables/pivotTable",
            r#"<items count="4"><item h="1" x="0"/><item x="1"/><item h="1" x="2"/>"#,
            r#"<items count="5"><item h="1" x="1"/><item x="2"/><item h="1" x="3"/><item h="1" x="0"/>"#,
        ),
        (
            "xl/slicerCaches/slicerCache2.xml",
            r#"<items count="3"><i x="0"/><i x="1" s="1"/><i x="2"/></items>"#,
            r#"<items count="4"><i x="1"/><i x="2" s="1"/><i x="3"/><i x="0"/></items>"#,
        ),
    ];
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    let mut files: Vec<_> = raw(&std::fs::read(path).unwrap()).into_iter().collect();
    files.sort();
    for (name, mut data) in files {
        for (part, from, to) in edits {
            if name.starts_with(part) {
                let text = String::from_utf8(data).unwrap();
                assert!(text.contains(from), "{name}");
                data = text.replace(from, to).into_bytes();
            }
        }
        out.start_file(name, options).unwrap();
        out.write_all(&data).unwrap();
    }
    out.finish().unwrap().into_inner()
}

#[test]
fn a_blank_shared_item_keeps_the_indexes_of_the_others() {
    use excelerate::edit::{PivotCaptions, select_slicer_items, slicer_items};
    let book = read_xlsx_from(Cursor::new(with_blank_year())).unwrap();
    let pair = |l: &str, s| (l.to_owned(), s);
    let year = |b: &Spreadsheet| slicer_items(b, 1).unwrap();
    assert_eq!(
        year(&book),
        [
            pair("2028", false),
            pair("2029", true),
            pair("2030", false),
            pair("", false)
        ]
    );
    assert_eq!(
        book.pivot_caches[0].fields[0].shared_items,
        ["", "2028", "2029", "2030"]
    );
    let control = book
        .sheets()
        .iter()
        .position(|s| s.title() == "Control")
        .unwrap();
    // The report with the year on its rows.
    let report = |b: &Spreadsheet| {
        let tables = &b.sheet(control).unwrap().pivot_tables;
        let table = tables.iter().find(|t| t.name == "PivotTable3").unwrap();
        table.fields[0].clone()
    };
    assert_eq!(report(&book).hidden_items, ["2028", "2030", ""]);

    // Read back unchanged, and again with the reports laid out anew.
    let back = read_xlsx_from(Cursor::new(write(&book))).unwrap();
    assert_eq!(year(&back), year(&book));
    assert_eq!(back.pivot_caches[0].fields, book.pivot_caches[0].fields);
    assert_eq!(report(&back).hidden_items, report(&book).hidden_items);

    let mut book = back;
    select_slicer_items(&mut book, 1, &["2030", ""], &PivotCaptions::default()).unwrap();
    let pressed = [
        pair("2028", false),
        pair("2029", false),
        pair("2030", true),
        pair("", true),
    ];
    assert_eq!(year(&book), pressed);
    let bytes = write(&book);
    let files = parts(&bytes);
    let definition = &files["xl/pivotCache/pivotCacheDefinition1.xml"];
    // The source has no blank: the blank stays in its place, gone from it.
    assert!(
        definition.contains(r#"containsBlank="1" count="4"><m u="1"/>"#),
        "{definition}"
    );
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(year(&back), pressed);
    assert_eq!(back.pivot_caches[0].fields, book.pivot_caches[0].fields);
    assert_eq!(report(&back).hidden_items, ["2028", "2029"]);

    // xlsb spells the blank `PCDIMissing`, and counts it the same way.
    let mut bytes = Vec::new();
    excelerate::writer::xlsb::write_xlsb_to(&book, Cursor::new(&mut bytes)).unwrap();
    let back = excelerate::reader::xlsb::read_xlsb_from(Cursor::new(bytes)).unwrap();
    // (xlsb does not keep which shared items the source lost.)
    let items = |b: &Spreadsheet| b.pivot_caches[0].fields[0].shared_items.clone();
    assert_eq!(items(&back), items(&book));
    assert_eq!(report(&back).hidden_items, ["2028", "2029"]);
}

#[test]
fn a_renamed_slicer_and_cache_are_written_everywhere_they_are_named() {
    use excelerate::edit::slicer_items;
    let mut book = open("chart1.xlsx");
    let year = book.slicer_caches[1].name.clone();
    let shown_by = |b: &Spreadsheet, cache: &str| -> usize {
        b.sheets()
            .iter()
            .flat_map(|s| &s.slicers)
            .filter(|s| s.cache == cache)
            .count()
    };
    let showing = shown_by(&book, &year);
    assert!(showing > 1);
    book.slicer_caches[1].name = "Slicer_Годы".into();
    let slicer = &mut book.sheet_mut(0).unwrap().slicers[2];
    assert_eq!(slicer.name, "Year");
    slicer.name = "Годы & co".into();

    let written = write(&book);
    let files = parts(&written);
    let cache = &files["xl/slicerCaches/slicerCache2.xml"];
    assert!(cache.contains(r#" name="Slicer_Годы""#), "{cache}");
    let workbook = &files["xl/workbook.xml"];
    assert!(workbook.contains(r#"<definedName name="Slicer_Годы">#N/A</definedName>"#));
    assert!(!workbook.contains("Slicer_Year"), "{workbook}");
    let slicers: String = files
        .iter()
        .filter(|(n, _)| n.starts_with("xl/slicers/"))
        .map(|(_, x)| x.as_str())
        .collect();
    assert!(!slicers.contains(r#"cache="Slicer_Year""#), "{slicers}");
    assert_eq!(slicers.matches(r#"cache="Slicer_Годы""#).count(), showing);
    assert!(
        slicers.contains(r#"<slicer name="Годы &amp; co" "#),
        "{slicers}"
    );
    let drawing = &files["xl/drawings/drawing1.xml"];
    let frame = drawing
        .find(r#"/slicer" name="Годы &amp; co"/>"#)
        .expect("the frame names the slicer");
    let object = &drawing[drawing[..frame].rfind("<xdr:cNvPr").unwrap()..frame];
    assert!(object.contains(r#"name="Годы &amp; co">"#), "{object}");
    assert!(!drawing.contains(r#"name="Year""#), "{drawing}");

    let back = read_xlsx_from(Cursor::new(written)).unwrap();
    assert_eq!(back.slicer_caches[1].name, "Slicer_Годы");
    assert_eq!(shown_by(&back, "Slicer_Годы"), showing);
    let slicer = &back.sheet(0).unwrap().slicers[2];
    assert_eq!(slicer.name, "Годы & co");
    assert!(
        slicer.anchor.is_some(),
        "the frame is found by its new name"
    );
    assert_eq!(
        slicer_items(&back, 1).unwrap(),
        slicer_items(&book, 1).unwrap()
    );
    // Written again, nothing moves.
    let again = parts(&write(&back));
    for (name, xml) in &files {
        if name.contains("slicer") || name == "xl/drawings/drawing1.xml" {
            assert_eq!(&again[name], xml, "{name}");
        }
    }
}

#[test]
fn xlsb_says_it_loses_the_slicers() {
    use excelerate::writer::xlsb::{XlsbLoss, losses};
    let book = open("chart1.xlsx");
    let lost: Vec<usize> = losses(&book)
        .into_iter()
        .filter_map(|l| match l {
            XlsbLoss::Slicers { sheet } => Some(sheet),
            _ => None,
        })
        .collect();
    let with: Vec<usize> = (0..book.sheets().len())
        .filter(|&i| !book.sheet(i).unwrap().slicers.is_empty())
        .collect();
    assert_ne!(with, [] as [usize; 0]);
    assert_eq!(lost, with);
}
