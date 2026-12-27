//! Groups of drawn objects (`xdr:grpSp`): read from `tests/chart1.xlsx`, a
//! dashboard Excel saved with groups nested three deep, made in code, and
//! written back.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use excelerate::model::chart::{Anchor, Marker};
use excelerate::model::shape::Shape;
use excelerate::model::{DrawingRef, Spreadsheet, Worksheet};
use excelerate::reader::xlsx::read_xlsx_from;
use excelerate::writer::xlsx::write_xlsx_to;
use std::io::Cursor;

fn open(name: &str) -> Spreadsheet {
    let path = format!("{}/tests/{name}", env!("CARGO_MANIFEST_DIR"));
    read_xlsx_from(Cursor::new(std::fs::read(path).unwrap())).unwrap()
}

fn rewrite(book: &Spreadsheet) -> Spreadsheet {
    let mut bytes = Vec::new();
    write_xlsx_to(book, Cursor::new(&mut bytes)).unwrap();
    read_xlsx_from(Cursor::new(bytes)).unwrap()
}

fn at(col: u32, col_offset: i64, row: u32, row_offset: i64) -> Marker {
    Marker {
        col: excelerate::Col::new(col).unwrap(),
        col_offset,
        row: excelerate::Row::new(row).unwrap(),
        row_offset,
    }
}

fn cells(from: Marker, to: Marker) -> Anchor {
    Anchor::TwoCell {
        from,
        to,
        edit_as: None,
    }
}

/// A sheet with three boxes side by side.
fn three_boxes() -> Spreadsheet {
    let mut book = Spreadsheet::new();
    let sheet = book.sheet_mut(0).unwrap();
    for (i, col) in [1, 4, 7].into_iter().enumerate() {
        let mut shape = Shape::new(
            "rect",
            cells(
                at(col, 0, 1, 0),
                at(col + 2, 9525, 3 + 2 * u32::try_from(i).unwrap(), 0),
            ),
        );
        shape.name = format!("Box {i}");
        sheet.shapes.push(shape);
    }
    book
}

/// The structure of each group: its name and members, the members of a
/// nested group shown by that group's structure.
fn shape_of(sheet: &Worksheet, group: usize) -> String {
    let g = &sheet.groups[group];
    let mut members: Vec<String> = g
        .members
        .iter()
        .map(|m| match *m {
            DrawingRef::Group(h) => format!("({})", shape_of(sheet, h)),
            DrawingRef::Shape(i) => sheet.shapes[i].name.clone(),
            DrawingRef::Image(i) => sheet.images[i].name.clone(),
            DrawingRef::Chart(i) => sheet.charts[i].name.clone(),
            other => format!("{other:?}"),
        })
        .collect();
    members.sort();
    members.join(" ")
}

fn top_groups(sheet: &Worksheet) -> Vec<String> {
    let mut out: Vec<String> = (0..sheet.groups.len())
        .filter(|&g| sheet.group_of(DrawingRef::Group(g)).is_none())
        .map(|g| shape_of(sheet, g))
        .collect();
    out.sort();
    out
}

#[test]
fn excels_groups_are_read_with_their_members_where_the_group_puts_them() {
    let book = open("chart1.xlsx");
    let sheet = book.sheet(0).unwrap();
    assert_eq!(sheet.groups.len(), 11, "the eleven groups of drawing1.xml");
    // `Group 70`: an oval filling the group and a picture inside it, the
    // group's child space 13 times the size of its frame.
    let group = sheet
        .groups
        .iter()
        .position(|g| g.name == "Group 70")
        .unwrap();
    let oval = sheet
        .shapes
        .iter()
        .position(|s| s.name == "Oval 71")
        .unwrap();
    assert_eq!(sheet.group_of(DrawingRef::Shape(oval)), Some(group));
    // The oval fills its group, so it sits where the group's anchor does.
    assert_eq!(
        sheet.shapes[oval].anchor,
        cells(at(5, 83820, 4, 123_759), at(6, 22860, 7, 134_516))
    );
    assert_eq!(sheet.group_anchor(group), Some(sheet.shapes[oval].anchor));
    // Another member is smaller, inside the frame.
    let other = sheet.groups[group]
        .members
        .iter()
        .copied()
        .find(|&m| m != DrawingRef::Shape(oval))
        .unwrap();
    let inner = match other {
        DrawingRef::Shape(i) => sheet.shapes[i].anchor,
        DrawingRef::Image(i) => sheet.images[i].anchor,
        other => panic!("{other:?}"),
    };
    assert_ne!(inner, sheet.shapes[oval].anchor);
    assert!(sheet.shapes.iter().all(Shape::is_unchanged));
    // Nested groups are read as groups in groups.
    let deep = open("chart1.xlsx");
    let last = deep.sheets().iter().find(|s| {
        s.groups
            .iter()
            .any(|g| g.members.iter().any(|m| matches!(m, DrawingRef::Group(_))))
    });
    assert!(last.is_some(), "drawing15.xml nests its groups");
}

#[test]
fn a_group_left_alone_goes_back_as_it_came() {
    let book = open("chart1.xlsx");
    let again = rewrite(&book);
    for (a, b) in book.sheets().iter().zip(again.sheets()) {
        assert_eq!(top_groups(a), top_groups(b), "sheet {}", a.title());
        for (x, y) in a.shapes.iter().zip(&b.shapes) {
            assert_eq!(x.anchor, y.anchor, "{}", x.name);
        }
    }
}

#[test]
fn a_group_made_in_code_is_written_and_read_back() {
    let mut book = three_boxes();
    let sheet = book.sheet_mut(0).unwrap();
    let before: Vec<Anchor> = sheet.shapes.iter().map(|s| s.anchor).collect();
    let pair = sheet
        .group(&[DrawingRef::Shape(0), DrawingRef::Shape(1)])
        .unwrap();
    assert_eq!(
        sheet.group_anchor(pair),
        Some(cells(at(1, 0, 1, 0), at(6, 9525, 5, 0)))
    );
    // A group of a group and a box.
    let all = sheet
        .group(&[DrawingRef::Group(pair), DrawingRef::Shape(2)])
        .unwrap();
    assert_eq!(sheet.group_of(DrawingRef::Group(pair)), Some(all));
    assert_eq!(
        sheet.group_objects(all),
        [
            DrawingRef::Shape(0),
            DrawingRef::Shape(1),
            DrawingRef::Shape(2)
        ]
    );
    // A member of a group joins no other.
    assert_eq!(
        sheet.group(&[DrawingRef::Shape(0), DrawingRef::Shape(2)]),
        None
    );

    let again = rewrite(&book);
    let sheet = again.sheet(0).unwrap();
    assert_eq!(top_groups(sheet), ["(Box 0 Box 1) Box 2"]);
    let after: Vec<Anchor> = sheet.shapes.iter().map(|s| s.anchor).collect();
    assert_eq!(after, before, "the members stay where they were");
    // Written again untouched, the groups stay the same.
    let third = rewrite(&again);
    assert_eq!(top_groups(third.sheet(0).unwrap()), ["(Box 0 Box 1) Box 2"]);
}

#[test]
fn moving_a_group_moves_what_is_written() {
    let mut book = three_boxes();
    let sheet = book.sheet_mut(0).unwrap();
    sheet
        .group(&[DrawingRef::Shape(0), DrawingRef::Shape(1)])
        .unwrap();
    let mut book = rewrite(&book);
    let sheet = book.sheet_mut(0).unwrap();
    // Two rows down, both members.
    for r in sheet.group_objects(0) {
        let DrawingRef::Shape(i) = r else { panic!() };
        let Anchor::TwoCell { from, to, .. } = &mut sheet.shapes[i].anchor else {
            panic!()
        };
        from.row = excelerate::Row::new(from.row.index() + 2).unwrap();
        to.row = excelerate::Row::new(to.row.index() + 2).unwrap();
    }
    let moved: Vec<Anchor> = sheet.shapes.iter().map(|s| s.anchor).collect();
    let again = rewrite(&book);
    let sheet = again.sheet(0).unwrap();
    assert_eq!(top_groups(sheet), ["Box 0 Box 1"]);
    let after: Vec<Anchor> = sheet.shapes.iter().map(|s| s.anchor).collect();
    assert_eq!(after, moved);
}

#[test]
fn an_ungrouped_or_removed_group_is_gone_from_the_file() {
    let mut book = open("chart1.xlsx");
    let sheet = book.sheet_mut(0).unwrap();
    let group = sheet
        .groups
        .iter()
        .position(|g| g.name == "Group 70")
        .unwrap();
    let members = sheet.group_objects(group);
    let oval = |sheet: &Worksheet| {
        sheet
            .shapes
            .iter()
            .position(|s| s.name == "Oval 71")
            .unwrap()
    };
    let before = sheet.shapes[oval(sheet)].anchor;
    assert!(sheet.ungroup(group));
    assert_eq!(sheet.groups.len(), 10);
    assert!(members.iter().all(|&m| sheet.group_of(m).is_none()));
    let again = rewrite(&book);
    let sheet = again.sheet(0).unwrap();
    assert_eq!(sheet.groups.len(), 10);
    assert!(!sheet.groups.iter().any(|g| g.name == "Group 70"));
    assert_eq!(sheet.group_of(DrawingRef::Shape(oval(sheet))), None);
    assert_eq!(sheet.shapes[oval(sheet)].anchor, before);

    // Removing a group removes what is in it.
    let mut book = open("chart1.xlsx");
    let sheet = book.sheet_mut(0).unwrap();
    let (shapes, images) = (sheet.shapes.len(), sheet.images.len());
    let group = sheet
        .groups
        .iter()
        .position(|g| g.name == "Group 70")
        .unwrap();
    let inside = sheet.group_objects(group).len();
    assert!(sheet.remove_drawing(DrawingRef::Group(group)));
    assert_eq!(
        sheet.shapes.len() + sheet.images.len(),
        shapes + images - inside
    );
    let again = rewrite(&book);
    let sheet = again.sheet(0).unwrap();
    assert_eq!(sheet.groups.len(), 10);
    assert_eq!(
        sheet.shapes.len() + sheet.images.len(),
        shapes + images - inside
    );
}

#[test]
fn a_group_left_with_one_member_dissolves() {
    let mut book = three_boxes();
    let sheet = book.sheet_mut(0).unwrap();
    sheet
        .group(&[DrawingRef::Shape(0), DrawingRef::Shape(2)])
        .unwrap();
    assert!(sheet.remove_drawing(DrawingRef::Shape(0)));
    assert_eq!(sheet.groups.len(), 0);
    assert_eq!(sheet.group_of(DrawingRef::Shape(1)), None);
}

#[test]
fn xlsb_carries_groups_in_the_same_drawing() {
    let mut book = three_boxes();
    let sheet = book.sheet_mut(0).unwrap();
    let pair = sheet
        .group(&[DrawingRef::Shape(0), DrawingRef::Shape(1)])
        .unwrap();
    sheet.groups[pair].name = "Pair".into();
    let mut bytes = Vec::new();
    excelerate::writer::xlsb::write_xlsb_to(&book, Cursor::new(&mut bytes)).unwrap();
    let again = excelerate::reader::xlsb::read_xlsb_from(Cursor::new(bytes)).unwrap();
    let sheet = again.sheet(0).unwrap();
    assert_eq!(top_groups(sheet), ["Box 0 Box 1"]);
    assert_eq!(sheet.groups[0].name, "Pair");
}

/// The text of a carried part.
fn part<'a>(book: &'a Spreadsheet, path: &str) -> &'a str {
    let part = book.parts.iter().find(|p| p.path == path).unwrap();
    std::str::from_utf8(&part.data).unwrap()
}

#[test]
fn moving_a_member_of_a_nested_group_rebuilds_it_with_what_is_not_modelled() {
    let mut book = open("chart1.xlsx");
    let index = book
        .sheets()
        .iter()
        .position(|s| {
            s.attachments
                .iter()
                .any(|a| a.target.ends_with("drawing15.xml"))
        })
        .unwrap();
    let before = part(&book, "xl/drawings/drawing15.xml").to_owned();
    let sheet = book.sheet_mut(index).unwrap();
    let groups = top_groups(sheet);
    // A shape two groups deep, one column to the right.
    let deep = (0..sheet.shapes.len())
        .find(|&i| {
            sheet
                .group_of(DrawingRef::Shape(i))
                .is_some_and(|g| sheet.group_of(DrawingRef::Group(g)).is_some())
        })
        .unwrap();
    let Anchor::TwoCell { from, to, .. } = &mut sheet.shapes[deep].anchor else {
        panic!()
    };
    from.col = excelerate::Col::new(from.col.index() + 1).unwrap();
    to.col = excelerate::Col::new(to.col.index() + 1).unwrap();
    let moved = sheet.shapes[deep].anchor;
    let name = sheet.shapes[deep].name.clone();

    let again = rewrite(&book);
    let sheet = again.sheet(index).unwrap();
    assert_eq!(top_groups(sheet), groups);
    let shape = sheet.shapes.iter().find(|s| s.name == name).unwrap();
    assert_eq!(shape.anchor, moved);
    let after = part(&again, "xl/drawings/drawing15.xml");
    for element in ["<xdr:cxnSp", "<xdr:grpSp>", "<xdr:pic>", "<xdr:sp "] {
        assert_eq!(
            before.matches(element).count(),
            after.matches(element).count(),
            "{element}"
        );
    }
}
