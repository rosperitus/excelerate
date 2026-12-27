//! Stacking the objects of a sheet's drawing in the model's order
//! ([`Worksheet::drawings_in_order`]), after the other drawing writers have
//! brought each object in line with the model.
//!
//! An object read from the file is found by its origin, as the reader found
//! it. A new one is wherever the writers put it: at the end of the sheet's
//! first drawing, the new charts first, then the 2016 charts, the pictures
//! and the shapes, each in its list's order. An element the model does not
//! hold (an OLE object, a picture linked to an outside file) keeps the
//! object it came after.
//!
//! The same pass builds the sheet's groups into the drawing
//! ([`super::group`]), since only here is every anchor's object known.
//!
//! ponytail: a sheet whose new objects are not where that rule expects
//! them - a chart copied from another sheet whose origin still names that
//! sheet's drawing - is written in the order the writers left, and without
//! groups made or changed in the model; telling every object apart there
//! needs each writer to report the id it gave.

use super::chart::Relationship;
use super::chart::{DRAWING_TYPE, drawings, max_object_id, part_text, relationships, set_part};
use super::group::{Unit, arrange};
use crate::model::{DrawingRef, Spreadsheet, Worksheet};
use crate::reader::drawing_order::{Anchor, Key, anchors, owned, owners};
use std::borrow::Cow;
use std::collections::{HashMap, HashSet};

/// The workbook with every drawing's anchors in its sheet's order; a book
/// whose drawings already are passes through.
pub(super) fn prepare(book: Cow<'_, Spreadsheet>) -> Cow<'_, Spreadsheet> {
    let edits: Vec<(String, String)> = book
        .sheets()
        .iter()
        .flat_map(|sheet| reorder(&book, sheet))
        .collect();
    if edits.is_empty() {
        return book;
    }
    let mut book = book.into_owned();
    for (path, xml) in edits {
        set_part(&mut book, &path, Some(DRAWING_TYPE), xml);
    }
    Cow::Owned(book)
}

/// The new text of each of the sheet's drawings that is out of order.
fn reorder(book: &Spreadsheet, sheet: &Worksheet) -> Vec<(String, String)> {
    let paths: Vec<&str> = drawings(sheet).collect();
    if paths.is_empty() {
        return Vec::new();
    }
    let rank: HashMap<DrawingRef, usize> = sheet
        .drawings_in_order()
        .into_iter()
        .enumerate()
        .map(|(i, r)| (r, i))
        .collect();
    let mut scanned = Vec::new();
    for path in &paths {
        let Some(xml) = part_text(book, path) else {
            continue;
        };
        let links = relationships(book, path);
        let found = anchors(xml, |id| {
            links.iter().find(|r| r.id == id).map(|r| r.target.clone())
        });
        let owners = owners(sheet, path);
        let refs = owned(&found, &owners);
        scanned.push((*path, xml, found, refs, owners, links));
    }
    let placed: HashSet<DrawingRef> = scanned
        .iter()
        .flat_map(|(_, _, _, refs, ..)| refs.iter().flatten().copied())
        .collect();
    // What the writers added, in the order they add it.
    let new: Vec<DrawingRef> = (0..sheet.charts.len())
        .map(DrawingRef::Chart)
        .filter(|r| !placed.contains(r))
        .chain(
            sheet
                .extended_charts
                .iter()
                .enumerate()
                .filter(|(_, c)| c.origin.is_none())
                .map(|(i, _)| DrawingRef::ChartEx(i)),
        )
        .chain(
            sheet
                .images
                .iter()
                .enumerate()
                .filter(|(_, i)| i.origin.is_none())
                .map(|(i, _)| DrawingRef::Image(i)),
        )
        .chain(
            sheet
                .shapes
                .iter()
                .enumerate()
                .filter(|(_, s)| s.origin.is_none())
                .map(|(i, _)| DrawingRef::Shape(i)),
        )
        .collect();
    if !new.is_empty() {
        let Some((_, _, found, refs, ..)) = scanned.first_mut() else {
            return Vec::new();
        };
        let Some(tail) = found.len().checked_sub(new.len()) else {
            return Vec::new();
        };
        let fits = new.iter().enumerate().all(|(k, r)| {
            refs[tail + k].is_empty() && drawn_as(*r).contains(&found[tail + k].object.as_str())
        });
        if !fits {
            return Vec::new();
        }
        for (k, r) in new.iter().enumerate() {
            refs[tail + k] = vec![*r];
        }
    }
    scanned
        .into_iter()
        .filter_map(|(path, xml, found, refs, owners, links)| {
            let text = restack(sheet, &rank, xml, &found, &refs, &owners, &links, path)?;
            Some((path.to_owned(), text))
        })
        .collect()
}

/// The new text of one drawing, its anchors in the sheet's order and its
/// groups built; `None` when it already is.
#[expect(
    clippy::too_many_arguments,
    reason = "what the scan of one drawing found, taken apart"
)]
fn restack(
    sheet: &Worksheet,
    rank: &HashMap<DrawingRef, usize>,
    xml: &str,
    found: &[Anchor],
    refs: &[Vec<DrawingRef>],
    owners: &HashMap<Key, DrawingRef>,
    links: &[Relationship],
    path: &str,
) -> Option<String> {
    // An element the model does not hold keeps the one before it.
    let mut last = 0;
    let mut keys: Vec<(usize, usize)> = refs
        .iter()
        .enumerate()
        .map(|(i, refs)| {
            if let Some(r) = refs.iter().filter_map(|r| rank.get(r)).min() {
                last = *r;
            }
            (last, i)
        })
        .collect();
    keys.sort_unstable();
    let units: Vec<Unit<'_>> = keys
        .iter()
        .map(|&(_, at)| Unit {
            text: &xml[found[at].span.clone()],
            object: &found[at].object,
            refs: &refs[at],
        })
        .collect();
    let part_of = |id: &str| links.iter().find(|r| r.id == id).map(|r| r.target.clone());
    let grouped = arrange(sheet, path, &units, owners, &part_of, max_object_id(xml));
    if grouped.is_none() && keys.iter().enumerate().all(|(i, &(_, at))| i == at) {
        return None;
    }
    let (first, end) = (found.first()?, found.last()?);
    let mut text = String::with_capacity(xml.len());
    text.push_str(&xml[..first.span.start]);
    match grouped {
        Some(texts) => texts.iter().for_each(|t| text.push_str(t)),
        None => units.iter().for_each(|u| text.push_str(u.text)),
    }
    text.push_str(&xml[end.span.end..]);
    Some(text)
}

/// The elements a new object of this kind is written as.
fn drawn_as(r: DrawingRef) -> &'static [&'static str] {
    match r {
        DrawingRef::Chart(_) | DrawingRef::ChartEx(_) => &["graphicFrame"],
        DrawingRef::Image(_) => &["pic"],
        DrawingRef::Shape(_) => &["sp", "cxnSp"],
        DrawingRef::Group(_) => &[],
    }
}
