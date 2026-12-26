//! Writing slicers: the carried parts with what the model changed spliced
//! in, and nothing else touched.
//!
//! A slicer cache's part takes its items again when the selection changed,
//! and its pivot tables again when the sheet ids they are named by are no
//! longer the ones the writer gives (it numbers sheets from 1 in tab order).
//! A slicers part takes the start tag of a slicer whose name, caption,
//! layout or style changed. A drawing takes the anchor of a frame whose
//! slicer was moved or sized, and the name of one renamed, the rest of the
//! frame as it came. A renamed cache takes its part's root, its defined
//! name and the slicers that show it along. An untouched slicer in
//! a book whose sheets kept their ids goes back byte for byte.
//!
//! ponytail: the fallback shape a moved frame carries for Excel 2007 keeps
//! its old offset and size; only an application without slicers shows it.

use super::chart::{part_text, set_attr, set_part};
use super::image::reanchor;
use super::xmlesc::escape;
use crate::model::Spreadsheet;
use crate::model::slicer::{Slicer, SlicerCache, SlicerSource};
use crate::reader::chart::children;
use core::ops::Range;
use std::borrow::Cow;
use std::fmt::Write as _;

/// The workbook with its slicer parts brought in line with the model.
pub(super) fn prepare(book: Cow<'_, Spreadsheet>) -> Cow<'_, Spreadsheet> {
    let book = follow_renames(book);
    let mut edits: Vec<(String, String)> = Vec::new();
    for cache in &book.slicer_caches {
        if let Some(edit) = cache_edit(&book, cache) {
            edits.push(edit);
        }
    }
    let slicers = book.sheets().iter().flat_map(|s| &s.slicers);
    let changed = |s: &&Slicer| {
        s.origin
            .as_ref()
            .is_some_and(|o| attributes(&o.read) != attributes(s))
    };
    for slicer in slicers.filter(changed) {
        let Some(origin) = &slicer.origin else {
            continue;
        };
        // Several slicers share a part, so an edit already made is built on.
        let text = match edits.iter().position(|(p, _)| *p == origin.part) {
            Some(at) => Some(edits.swap_remove(at).1),
            None => part_text(&book, &origin.part).map(str::to_owned),
        };
        let Some(text) = text else { continue };
        let out = slicer_edit(&text, &origin.read.name, slicer).unwrap_or(text);
        edits.push((origin.part.clone(), out));
    }
    for sheet in book.sheets() {
        // Slicers moved, sized or renamed, by the name the frame knows.
        let moved = sheet.slicers.iter().filter_map(|s| {
            let origin = s.origin.as_ref()?;
            let anchor = s.anchor.filter(|a| Some(*a) != origin.read.anchor);
            let renamed = (s.name != origin.read.name).then_some(s.name.as_str());
            (anchor.is_some() || renamed.is_some()).then_some((
                origin.read.name.as_str(),
                anchor,
                renamed,
            ))
        });
        for (name, anchor, renamed) in moved {
            let drawings = sheet.attachments.iter().filter(|a| a.role() == "drawing");
            for path in drawings.map(|a| a.target.as_str()) {
                let text = match edits.iter().position(|(p, _)| p == path) {
                    Some(at) => edits.swap_remove(at).1,
                    None => match part_text(&book, path) {
                        Some(text) => text.to_owned(),
                        None => continue,
                    },
                };
                let out = match crate::reader::slicer::frame_span(&text, name) {
                    Some(span) => {
                        let mut object = text[span.clone()].to_owned();
                        if let Some(anchor) = anchor {
                            object = reanchor(&object, anchor);
                        }
                        if let Some(new) = renamed {
                            object = rename_frame(&object, name, new);
                        }
                        splice(&text, vec![(span, object)])
                    }
                    None => text,
                };
                edits.push((path.to_owned(), out));
            }
        }
    }
    if edits.is_empty() {
        return book;
    }
    let mut book = book.into_owned();
    for (path, xml) in edits {
        set_part(&mut book, &path, None, xml);
    }
    Cow::Owned(book)
}

/// The book with what names a renamed slicer cache renamed too: the
/// workbook's defined name of the cache's spelling, and the
/// [`Slicer::cache`] of the slicers that showed it.
fn follow_renames(book: Cow<'_, Spreadsheet>) -> Cow<'_, Spreadsheet> {
    let renamed: Vec<(String, String)> = book
        .slicer_caches
        .iter()
        .filter_map(|c| {
            let old = &c.origin.as_ref()?.read.name;
            (*old != c.name).then(|| (old.clone(), c.name.clone()))
        })
        .collect();
    if renamed.is_empty() {
        return book;
    }
    // Each name is looked up once, so caches that swapped names swap them.
    let new_of = |name: &str| {
        renamed
            .iter()
            .find(|(old, _)| old.eq_ignore_ascii_case(name))
            .map(|(_, new)| new.clone())
    };
    let mut book = book.into_owned();
    for defined in book.defined_names.iter_mut().filter(|n| n.sheet.is_none()) {
        if let Some(new) = new_of(&defined.name) {
            defined.name = new;
        }
    }
    for at in 0..book.sheets().len() {
        let Some(sheet) = book.sheet_mut(at) else {
            continue;
        };
        for slicer in &mut sheet.slicers {
            if let Some(new) = new_of(&slicer.cache) {
                slicer.cache = new;
            }
        }
    }
    Cow::Owned(book)
}

/// A drawing object holding the frame of the slicer `old` with the frame
/// and its shape (`sle:slicer`, `cNvPr`) named `new`.
fn rename_frame(object: &str, old: &str, new: &str) -> String {
    let mut out = String::with_capacity(object.len());
    let mut rest = object;
    while let Some(at) = rest.find('<') {
        out.push_str(&rest[..at]);
        rest = &rest[at..];
        let end = rest.find('>').map_or(rest.len(), |e| e + 1);
        let tag = &rest[..end];
        let name = tag
            .get(1..)
            .and_then(|t| t.split([' ', '\t', '\r', '\n', '/', '>']).next())
            .unwrap_or("");
        let local = name.rsplit(':').next().unwrap_or(name);
        let names_old = crate::reader::chart::tag_attr(tag, "name")
            .and_then(|v| quick_xml::escape::unescape(v).ok())
            .is_some_and(|v| v == old);
        if matches!(local, "slicer" | "cNvPr") && names_old {
            out.push_str(&with_attr(tag, "name", Some(new.to_owned())));
        } else {
            out.push_str(tag);
        }
        rest = &rest[end..];
    }
    out.push_str(rest);
    out
}

/// The new text of a cache's part, when it needs one.
fn cache_edit(book: &Spreadsheet, cache: &SlicerCache) -> Option<(String, String)> {
    let origin = cache.origin.as_ref()?;
    let text = part_text(book, &origin.part)?;
    let mut splices = Vec::new();
    if cache.name != origin.read.name
        && let Some(root) = children(text).into_iter().next()
    {
        let start = root.span.start;
        let tag = with_attr(root.tag, "name", Some(cache.name.clone()));
        splices.push((start..start + root.tag.len(), tag));
    }
    let SlicerSource::Pivot { tables, items } = &cache.source else {
        return (!splices.is_empty()).then(|| (origin.part.clone(), splice(text, splices)));
    };
    let SlicerSource::Pivot {
        tables: read_tables,
        items: read_items,
    } = &origin.read.source
    else {
        return None;
    };
    // The id the writer gives each table's sheet; a table whose sheet is
    // gone is not listed.
    let placed: Vec<(usize, &str)> = tables
        .iter()
        .filter_map(|t| {
            let at = book.sheets().iter().position(|s| s.title() == t.sheet)?;
            Some((at + 1, t.name.as_str()))
        })
        .collect();
    let same_tables = tables == read_tables
        && placed.len() == origin.tab_ids.len()
        && placed
            .iter()
            .zip(&origin.tab_ids)
            .all(|((id, _), read)| u32::try_from(*id).is_ok_and(|id| id == *read));
    if same_tables && items == read_items && splices.is_empty() {
        return None;
    }
    if !same_tables && let Some((span, p)) = element_at(text, &["pivotTables"]) {
        let mut s = format!("<{p}pivotTables>");
        for (id, name) in &placed {
            let _ = write!(
                s,
                r#"<{p}pivotTable tabId="{id}" name="{}"/>"#,
                escape(name)
            );
        }
        let _ = write!(s, "</{p}pivotTables>");
        splices.push((span, s));
    }
    if items != read_items
        && let Some((span, p)) = element_at(text, &["data", "tabular", "items"])
    {
        let mut s = format!(r#"<{p}items count="{}">"#, items.len());
        for item in items {
            let _ = write!(s, r#"<{p}i x="{}""#, item.index);
            if item.selected {
                s.push_str(r#" s="1""#);
            }
            if item.no_data {
                s.push_str(r#" nd="1""#);
            }
            s.push_str("/>");
        }
        let _ = write!(s, "</{p}items>");
        splices.push((span, s));
    }
    Some((origin.part.clone(), splice(text, splices)))
}

/// The part's text with the start tag of the slicer named `name` saying
/// what `slicer` does.
fn slicer_edit(text: &str, name: &str, slicer: &Slicer) -> Option<String> {
    let root = children(text).into_iter().find(|n| n.name == "slicers")?;
    let node = root
        .children()
        .into_iter()
        .find(|n| n.name == "slicer" && n.attr_text("name").as_deref() == Some(name))?;
    let mut tag = node.tag.to_owned();
    let before = slicer.origin.as_ref().map(|o| attributes(&o.read));
    for (i, (key, value)) in attributes(slicer).into_iter().enumerate() {
        if before.as_ref().and_then(|b| b.get(i)).map(|(_, v)| v) != Some(&value) {
            tag = with_attr(&tag, key, value);
        }
    }
    let start = root.inner_start + node.span.start;
    let end = start + node.tag.len();
    Some(splice(text, vec![(start..end, tag)]))
}

/// A start tag with attribute `name` set to `value`, or removed for `None`:
/// a value it had is replaced where it stands, a new one goes last, and a
/// tag that closed itself still does.
fn with_attr(tag: &str, name: &str, value: Option<String>) -> String {
    if let (Some(old), Some(value)) = (crate::reader::chart::tag_attr(tag, name), &value) {
        let at = old.as_ptr().addr() - tag.as_ptr().addr();
        return format!("{}{}{}", &tag[..at], escape(value), &tag[at + old.len()..]);
    }
    let mut out = set_attr(tag, name, value);
    if tag.ends_with("/>") && !out.ends_with("/>") {
        out.truncate(out.len() - 1);
        out.push_str("/>");
    }
    out
}

/// The attributes of `<slicer>` the model holds, in the schema's order.
fn attributes(slicer: &Slicer) -> [(&'static str, Option<String>); 7] {
    let flag = |b: bool| if b { "1" } else { "0" }.to_owned();
    [
        ("name", Some(slicer.name.clone())),
        ("cache", Some(slicer.cache.clone())),
        ("caption", slicer.caption.clone()),
        ("columnCount", slicer.column_count.map(|n| n.to_string())),
        ("showCaption", slicer.show_caption.map(flag)),
        ("style", slicer.style.clone()),
        ("rowHeight", slicer.row_height.map(|n| n.to_string())),
    ]
}

/// Where the element at `path` below the root sits in `text`, and the
/// prefix (with its colon) its name was written with.
fn element_at(text: &str, path: &[&str]) -> Option<(Range<usize>, String)> {
    let mut node = children(text).into_iter().next()?;
    let mut base = 0;
    for name in path {
        let next = node.children().into_iter().find(|n| n.name == *name)?;
        base += node.inner_start;
        node = next;
    }
    let prefix = if node.prefix.is_empty() {
        String::new()
    } else {
        format!("{}:", node.prefix)
    };
    Some((base + node.span.start..base + node.span.end, prefix))
}

/// `text` with each range replaced; the ranges do not overlap.
fn splice(text: &str, mut edits: Vec<(Range<usize>, String)>) -> String {
    edits.sort_by_key(|(r, _)| r.start);
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    for (range, with) in edits {
        if range.start < at || range.end > text.len() {
            continue;
        }
        out.push_str(&text[at..range.start]);
        out.push_str(&with);
        at = range.end;
    }
    out.push_str(&text[at..]);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_element_is_found_and_spliced_by_its_path() {
        let text =
            r#"<?xml version="1.0"?><r><a/><data><t><x:items n="1"><i/></x:items></t></data></r>"#;
        let (span, prefix) = element_at(text, &["data", "t", "items"]).unwrap();
        assert_eq!(&text[span.clone()], r#"<x:items n="1"><i/></x:items>"#);
        assert_eq!(prefix, "x:");
        assert_eq!(
            splice(text, vec![(span, "<y/>".into())]),
            r#"<?xml version="1.0"?><r><a/><data><t><y/></t></data></r>"#
        );
    }
}
