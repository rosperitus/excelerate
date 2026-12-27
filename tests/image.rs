//! Pictures: read from the drawing, written back untouched as bytes, and
//! moved, renamed, replaced, removed and added through the model.
//!
//! `chart1.xlsx` is a dashboard saved by Excel with 156 pictures on 90 media
//! parts: icons stored as SVG with a PNG fallback, some of them inside groups
//! of shapes.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::CellRef;
use excelerate::model::Spreadsheet;
use excelerate::model::chart::{Anchor, Marker};
use excelerate::model::image::{Image, ImageFormat};
use excelerate::reader::xlsx::read_xlsx_from;
use excelerate::writer::xlsx::write_xlsx_to;
use std::io::Cursor;

/// A valid 1x1 PNG.
const PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
    0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0xF8, 0xCF, 0xC0, 0xF0,
    0x1F, 0x00, 0x05, 0x00, 0x01, 0xFF, 0x89, 0x99, 0x3D, 0x1D, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45,
    0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
];

fn open(name: &str) -> Spreadsheet {
    let path = format!("{}/tests/{name}", env!("CARGO_MANIFEST_DIR"));
    read_xlsx_from(Cursor::new(std::fs::read(path).unwrap())).unwrap()
}

fn rewrite(book: &Spreadsheet) -> Spreadsheet {
    let mut bytes = Vec::new();
    write_xlsx_to(book, Cursor::new(&mut bytes)).unwrap();
    read_xlsx_from(Cursor::new(bytes)).unwrap()
}

fn all_images(book: &Spreadsheet) -> Vec<(usize, Image)> {
    book.sheets()
        .iter()
        .enumerate()
        .flat_map(|(i, s)| s.images.iter().map(move |image| (i, image.clone())))
        .collect()
}

/// What a picture says, without where it was read from.
fn said(image: &Image) -> (String, String, Anchor, ImageFormat, Vec<u8>) {
    (
        image.name.clone(),
        image.description.clone(),
        image.anchor,
        image.format,
        image.data.clone(),
    )
}

fn part<'a>(book: &'a Spreadsheet, path: &str) -> &'a [u8] {
    &book.parts.iter().find(|p| p.path == path).unwrap().data
}

fn at(col: u32, row: u32) -> Marker {
    Marker {
        col: excelerate::Col::new(col).unwrap(),
        row: excelerate::Row::new(row).unwrap(),
        ..Marker::default()
    }
}

#[test]
fn every_picture_of_an_excel_dashboard_is_read() {
    let book = open("chart1.xlsx");
    let images = all_images(&book);
    assert_eq!(images.len(), 156);
    assert!(images.iter().all(|(_, i)| i.is_unchanged()));
    let first = &book.sheets()[0].images[0];
    assert_eq!(first.name, "Graphic 45");
    assert_eq!(first.description, "Signal with solid fill");
    assert_eq!(first.format, ImageFormat::Png);
    assert!(first.data.starts_with(b"\x89PNG"));
}

/// `fixtures/pictures.xlsx` is written by excelize, whose drawing markup
/// differs from Excel's; the pictures and their alt text are what it was told
/// to put there.
#[test]
fn pictures_written_by_another_library_are_read() {
    let book = open("fixtures/pictures.xlsx");
    let images = &book.sheets()[0].images;
    assert_eq!(images.len(), 2);
    assert_eq!(images[0].description, "made by excelize");
    assert_eq!(images[1].description, "second");
    assert!(images.iter().all(|i| i.data == PNG));
    let Anchor::TwoCell { from, .. } = images[1].anchor else {
        panic!("{:?}", images[1].anchor)
    };
    assert_eq!((from.col.index(), from.row.index()), (4, 6), "E7");
}

#[test]
fn untouched_pictures_go_back_as_the_bytes_they_came_in() {
    let book = open("chart1.xlsx");
    let back = rewrite(&book);
    let (before, after) = (all_images(&book), all_images(&back));
    assert_eq!(before.len(), after.len());
    for ((_, a), (_, b)) in before.iter().zip(&after) {
        assert_eq!(said(a), said(b));
    }
    for drawing in book
        .parts
        .iter()
        .filter(|p| p.path.starts_with("xl/drawings/"))
    {
        assert_eq!(
            part(&back, &drawing.path),
            drawing.data.as_slice(),
            "{}",
            drawing.path
        );
    }
}

#[test]
fn a_moved_renamed_picture_keeps_what_the_model_does_not_name() {
    let mut book = open("chart1.xlsx");
    let sheet = book.sheet_mut(0).unwrap();
    let image = &mut sheet.images[0];
    image.anchor = Anchor::OneCell {
        from: at(10, 20),
        width: 457_200,
        height: 457_200,
    };
    image.name = "Signal".to_owned();
    image.description = "Signal <strength> & more".to_owned();
    let drawing = image.origin.as_ref().unwrap().drawing().to_owned();

    let back = rewrite(&book);
    let moved = &back.sheets()[0].images[0];
    assert_eq!(moved.anchor, book.sheets()[0].images[0].anchor);
    assert_eq!(moved.name, "Signal");
    assert_eq!(moved.description, "Signal <strength> & more");
    assert_eq!(moved.data, book.sheets()[0].images[0].data);
    // The SVG beside the PNG fallback lives in the element and stays.
    let xml = String::from_utf8(part(&back, &drawing).to_vec()).unwrap();
    let element = &xml[xml.find("name=\"Signal\"").unwrap()..];
    let element = &element[..element.find("</xdr:pic>").unwrap()];
    assert!(element.contains("svgBlip"), "{element}");
    // The other pictures did not move.
    for (a, b) in book.sheets()[0].images[1..]
        .iter()
        .zip(&back.sheets()[0].images[1..])
    {
        assert_eq!(said(a), said(b));
    }
}

#[test]
fn new_bytes_go_into_a_media_part_of_their_own() {
    let mut book = open("chart1.xlsx");
    let shared_before = book.sheets()[0].images[1].data.clone();
    book.sheet_mut(0).unwrap().images[0].data = PNG.to_vec();

    let back = rewrite(&book);
    let replaced = &back.sheets()[0].images[0];
    assert_eq!(replaced.data, PNG);
    assert_eq!(back.sheets()[0].images[1].data, shared_before);
    // The replaced blip carries no SVG that would be drawn over the new bytes.
    let drawing = replaced.origin.as_ref().unwrap().drawing();
    let xml = String::from_utf8(part(&back, drawing).to_vec()).unwrap();
    let element = &xml[xml.find("name=\"Graphic 45\"").unwrap()..];
    let element = &element[..element.find("</xdr:pic>").unwrap()];
    assert!(!element.contains("svgBlip"), "{element}");
}

#[test]
fn a_removed_picture_is_gone_and_the_rest_stay() {
    let mut book = open("chart1.xlsx");
    let before = all_images(&book).len();
    let is_grouped = |image: &Image| {
        image
            .origin
            .as_ref()
            .is_some_and(excelerate::model::image::ImageOrigin::grouped)
    };
    let (index, grouped, alone) = book
        .sheets()
        .iter()
        .enumerate()
        .find_map(|(index, sheet)| {
            let images = &sheet.images;
            let grouped = images.iter().position(is_grouped)?;
            let alone = images.iter().position(|i| !is_grouped(i))?;
            Some((index, grouped, alone))
        })
        .expect("a sheet with a grouped picture and a picture on its own");
    let sheet = book.sheet_mut(index).unwrap();
    let removed = [
        sheet.images[alone].name.clone(),
        sheet.images[grouped].name.clone(),
    ];
    // The shapes grouped with the picture.
    let group = sheet
        .group_of(excelerate::model::DrawingRef::Image(grouped))
        .unwrap();
    let mates: Vec<String> = sheet
        .group_objects(group)
        .into_iter()
        .filter_map(|r| match r {
            excelerate::model::DrawingRef::Shape(i) => Some(sheet.shapes[i].name.clone()),
            _ => None,
        })
        .collect();
    assert_ne!(mates.len(), 0);
    let (first, second) = (alone.max(grouped), alone.min(grouped));
    assert!(sheet.remove_drawing(excelerate::model::DrawingRef::Image(first)));
    assert!(sheet.remove_drawing(excelerate::model::DrawingRef::Image(second)));

    let back = rewrite(&book);
    assert_eq!(all_images(&back).len(), before - 2);
    let names: Vec<&str> = back.sheets()[index]
        .images
        .iter()
        .map(|i| i.name.as_str())
        .collect();
    for name in &removed {
        assert!(!names.contains(&name.as_str()), "{name} is still there");
    }
    // The shapes it was grouped with stay.
    let shapes: Vec<&str> = back.sheets()[index]
        .shapes
        .iter()
        .map(|s| s.name.as_str())
        .collect();
    for name in &mates {
        assert!(shapes.contains(&name.as_str()), "{name} is gone");
    }
    for (a, b) in book.sheets()[index]
        .images
        .iter()
        .zip(&back.sheets()[index].images)
    {
        assert_eq!(said(a), said(b));
    }
}

#[test]
fn a_picture_made_in_code_is_written_on_a_sheet_with_no_drawing() {
    let mut book = Spreadsheet::new();
    let mut image = Image::new(
        PNG.to_vec(),
        Anchor::TwoCell {
            from: at(1, 1),
            to: at(3, 5),
            edit_as: None,
        },
    )
    .unwrap();
    image.description = "a dot".to_owned();
    book.sheet_mut(0).unwrap().images.push(image.clone());
    book.sheet_mut(0)
        .unwrap()
        .set(CellRef::parse("A1").unwrap(), 1.0);

    let back = rewrite(&book);
    let read = &back.sheets()[0].images;
    assert_eq!(read.len(), 1);
    assert_eq!(read[0].data, PNG);
    assert_eq!(read[0].anchor, image.anchor);
    assert_eq!(read[0].description, "a dot");
    assert_eq!(read[0].name, "Picture 1");
    // Writing what was read changes nothing further.
    let again = rewrite(&back);
    assert_eq!(said(&again.sheets()[0].images[0]), said(&read[0]));
}

#[test]
fn a_picture_made_in_code_joins_an_existing_drawing() {
    let mut book = open("chart1.xlsx");
    let before = book.sheets()[0].images.len();
    let image = Image::new(
        PNG.to_vec(),
        Anchor::OneCell {
            from: at(0, 0),
            width: 9525,
            height: 9525,
        },
    )
    .unwrap();
    book.sheet_mut(0).unwrap().images.push(image);
    let back = rewrite(&book);
    assert_eq!(back.sheets()[0].images.len(), before + 1);
    assert!(back.sheets()[0].images.iter().any(|i| i.data == PNG));
    assert_eq!(back.sheets()[0].charts.len(), book.sheets()[0].charts.len());
}

#[test]
fn inserted_rows_move_a_picture_without_touching_it() {
    let mut book = open("chart1.xlsx");
    let row_before = match book.sheets()[0].images[0].anchor {
        Anchor::TwoCell { from, .. } | Anchor::OneCell { from, .. } => from.row.index(),
        Anchor::Absolute { .. } => panic!("absolute"),
    };
    excelerate::edit::insert_rows(&mut book, 0, excelerate::Row::new(0).unwrap(), 3).unwrap();
    let image = &book.sheets()[0].images[0];
    assert!(image.is_unchanged(), "the bytes moved with the model");
    let row_after = match image.anchor {
        Anchor::TwoCell { from, .. } | Anchor::OneCell { from, .. } => from.row.index(),
        Anchor::Absolute { .. } => unreachable!(),
    };
    assert_eq!(row_after, row_before + 3);
    let back = rewrite(&book);
    assert_eq!(back.sheets()[0].images[0].anchor, image.anchor);
}

#[test]
fn a_sheet_background_round_trips_xlsx_and_xlsb() {
    use excelerate::model::image::Background;
    use std::io::Read as _;
    let mut book = Spreadsheet::new();
    book.sheet_mut(0).unwrap().set_at(1, 1, "under").unwrap();
    book.sheet_mut(0).unwrap().background = Background::new(PNG.to_vec());
    let want = book.sheet(0).unwrap().background.clone();
    assert_eq!(want.as_ref().map(|b| b.format), Some(ImageFormat::Png));

    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let mut xml = String::new();
    zip.by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    assert!(xml.contains(r#"<picture r:id="rId1"/>"#), "{xml}");
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    assert_eq!(back.sheet(0).unwrap().background, want);
    // Written again, the background is one media part, not two.
    let again = rewrite(&back);
    assert_eq!(again.sheet(0).unwrap().background, want);
    let media = |b: &Spreadsheet| {
        b.parts
            .iter()
            .filter(|p| p.path.starts_with("xl/media/"))
            .count()
    };
    assert_eq!(media(&again), 0, "the background is modelled, not carried");

    let mut bytes = Vec::new();
    excelerate::writer::write_xlsb_to(&book, Cursor::new(&mut bytes)).unwrap();
    let binary = excelerate::reader::xlsb::read_xlsb_from(Cursor::new(bytes)).unwrap();
    assert_eq!(binary.sheet(0).unwrap().background, want);

    // Taken away, it leaves nothing behind.
    let mut gone = back;
    gone.sheet_mut(0).unwrap().background = None;
    let mut bytes = Vec::new();
    write_xlsx_to(&gone, Cursor::new(&mut bytes)).unwrap();
    let zip = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    assert!(zip.file_names().all(|n| !n.starts_with("xl/media/")));
}

/// The anchors of a sheet's objects, back to front, as the model stacks them.
fn stacked(book: &Spreadsheet) -> Vec<(char, Anchor)> {
    use excelerate::model::DrawingRef;
    let sheet = book.sheet(0).unwrap();
    sheet
        .drawings_in_order()
        .into_iter()
        .map(|r| match r {
            DrawingRef::Chart(i) => ('c', sheet.charts[i].anchor),
            DrawingRef::Image(i) => ('p', sheet.images[i].anchor),
            DrawingRef::Shape(i) => ('s', sheet.shapes[i].anchor),
            _ => ('x', sheet.extended_charts[0].anchor),
        })
        .collect()
}

#[test]
fn objects_keep_their_stacking_order() {
    use excelerate::model::DrawingRef::{Chart, Image as Picture};
    // Excel's file: every object of the dashboard has its place.
    let dashboard = open("chart1.xlsx");
    let sheet = dashboard.sheet(0).unwrap();
    let count =
        sheet.charts.len() + sheet.extended_charts.len() + sheet.images.len() + sheet.shapes.len();
    assert!(sheet.images.len() > 1 && !sheet.charts.is_empty());
    assert_eq!(sheet.drawing_order.len(), count);

    // A picture drawn over a chart, both made in code.
    let mut chart = open("chart2.xlsx").sheet(0).unwrap().charts[0].clone();
    chart.origin = None;
    let picture = |col| {
        Image::new(
            PNG.to_vec(),
            Anchor::OneCell {
                from: at(1, col),
                width: 95250,
                height: 95250,
            },
        )
        .unwrap()
    };
    let mut book = Spreadsheet::new();
    book.sheet_mut(0).unwrap().charts.push(chart);
    book.sheet_mut(0).unwrap().images.push(picture(1));
    let back = rewrite(&book);
    assert_eq!(back.sheet(0).unwrap().drawing_order, [Chart(0), Picture(0)]);
    let drawing = back.sheet(0).unwrap().attachments[0].target.clone();
    let again = rewrite(&back);
    assert_eq!(part(&again, &drawing), part(&back, &drawing));

    // Sent to the back, the picture is written under the chart.
    let mut under = back;
    under.sheet_mut(0).unwrap().drawing_order = vec![Picture(0), Chart(0)];
    let swapped = rewrite(&under);
    assert_eq!(
        swapped.sheet(0).unwrap().drawing_order,
        [Picture(0), Chart(0)]
    );
    let xml = String::from_utf8(part(&swapped, &drawing).to_vec()).unwrap();
    assert!(xml.find(":pic>").unwrap() < xml.find(":graphicFrame>").unwrap());
    let mut bytes = Vec::new();
    excelerate::writer::write_xlsb_to(&under, Cursor::new(&mut bytes)).unwrap();
    let binary = excelerate::reader::xlsb::read_xlsb_from(Cursor::new(bytes)).unwrap();
    assert_eq!(
        binary.sheet(0).unwrap().drawing_order,
        [Picture(0), Chart(0)]
    );

    // A new picture goes where the order puts it, under the read ones; one
    // the order does not name goes on top.
    let mut more = swapped;
    let sheet = more.sheet_mut(0).unwrap();
    sheet.images.push(picture(4));
    sheet.images.push(picture(7));
    sheet.drawing_order.insert(0, Picture(1));
    let want = stacked(&more);
    assert_eq!(
        want.iter().map(|(k, _)| *k).collect::<String>(),
        "ppcp",
        "{want:?}"
    );
    assert_eq!(stacked(&rewrite(&more)), want);
}

#[test]
fn a_book_with_a_megabyte_picture_is_estimated_at_a_megabyte_or_more() {
    let mut book = Spreadsheet::new();
    let empty = book.heap_size();
    let mut data = PNG.to_vec();
    data.resize(1 << 20, 0);
    let image = Image::new(
        data,
        Anchor::OneCell {
            from: at(0, 0),
            width: 9525,
            height: 9525,
        },
    )
    .unwrap();
    book.sheet_mut(0).unwrap().images.push(image);
    let size = book.heap_size();
    assert!(size.owned >= 1 << 20, "{size:?}");
    assert!(size.total() < 2 << 20, "{size:?}");
    assert_eq!(size.cells, empty.cells);
    // A chart from Excel counts, and its cells are told apart from the rest.
    let dashboard = open("chart1.xlsx");
    let sheet = dashboard.sheet(0).unwrap();
    let mut bare = sheet.clone();
    bare.charts.clear();
    assert!(sheet.heap_size().owned > bare.heap_size().owned + 10_000);
    assert!(dashboard.heap_size().total() > sheet.heap_size().total());
}

/// Every kind of drawn object a sheet of `chart1.xlsx` holds, by its list and
/// whether it is hidden.
fn hidden_flags(book: &Spreadsheet) -> Vec<(char, bool)> {
    book.sheets()
        .iter()
        .flat_map(|s| {
            let images = s.images.iter().map(|i| ('i', i.hidden));
            let shapes = s.shapes.iter().map(|s| ('s', s.hidden));
            let charts = s.charts.iter().map(|c| ('c', c.hidden));
            let extended = s.extended_charts.iter().map(|c| ('x', c.hidden));
            images.chain(shapes).chain(charts).chain(extended)
        })
        .collect()
}

#[test]
fn hiding_an_object_is_written_and_read_back() {
    let mut book = open("chart1.xlsx");
    assert!(hidden_flags(&book).iter().all(|(_, h)| !h));
    // One of each kind, alone and in a group alike.
    for index in 0..book.sheets().len() {
        let sheet = book.sheet_mut(index).unwrap();
        for image in sheet.images.iter_mut().step_by(3) {
            image.hidden = true;
        }
        for shape in sheet.shapes.iter_mut().step_by(5) {
            shape.hidden = true;
        }
        for chart in sheet.charts.iter_mut().step_by(2) {
            chart.hidden = true;
        }
        for chart in &mut sheet.extended_charts {
            chart.hidden = true;
        }
    }
    let expected = hidden_flags(&book);
    let back = rewrite(&book);
    assert_eq!(hidden_flags(&back), expected);
    assert!(
        back.sheets()
            .iter()
            .all(|s| s.images.iter().all(Image::is_unchanged))
    );

    // And shown again.
    let mut shown = back;
    for index in 0..shown.sheets().len() {
        let sheet = shown.sheet_mut(index).unwrap();
        sheet.images.iter_mut().for_each(|i| i.hidden = false);
        sheet.shapes.iter_mut().for_each(|s| s.hidden = false);
        sheet.charts.iter_mut().for_each(|c| c.hidden = false);
        sheet
            .extended_charts
            .iter_mut()
            .for_each(|c| c.hidden = false);
    }
    assert!(hidden_flags(&rewrite(&shown)).iter().all(|(_, h)| !h));
}

#[test]
fn a_hidden_picture_made_in_code_is_written_hidden() {
    let mut book = Spreadsheet::new();
    let sheet = book.sheet_mut(0).unwrap();
    sheet
        .images
        .push(Image::new(PNG.to_vec(), Anchor::default()).unwrap());
    let picture = excelerate::model::DrawingRef::Image(0);
    assert!(sheet.set_drawing_hidden(picture, true));
    assert!(!sheet.set_drawing_hidden(excelerate::model::DrawingRef::Shape(0), true));
    assert!(rewrite(&book).sheet(0).unwrap().is_drawing_hidden(picture));
}
