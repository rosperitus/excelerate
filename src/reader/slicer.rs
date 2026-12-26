//! Reading slicers out of the parts a package carries: the caches the
//! workbook lists, the slicers each sheet lists, and the frames that place
//! them in the sheet's drawing. See [`crate::model::slicer`].
//!
//! The parts stay in [`Spreadsheet::parts`]; this is a view of them, and
//! anything it cannot make sense of is simply not in it.

use super::chart::{Node, children, read_anchor};
use super::zipxml::is_true;
use crate::model::Spreadsheet;
use crate::model::chart::Anchor;
use crate::model::slicer::{
    Slicer, SlicerCache, SlicerCacheOrigin, SlicerItem, SlicerOrigin, SlicerPivot, SlicerSource,
};

/// Fills [`Spreadsheet::slicer_caches`] and every sheet's slicers from the
/// carried parts. `tab_ids` is the workbook's `sheetId` of each sheet, in
/// order, which is how a cache names the sheet of a pivot table.
pub(crate) fn read_slicers(book: &mut Spreadsheet, tab_ids: &[Option<u32>]) {
    let titles: Vec<String> = book.sheets().iter().map(|s| s.title().to_owned()).collect();
    let sheet_of = |tab: u32| {
        tab_ids
            .iter()
            .position(|id| *id == Some(tab))
            .and_then(|i| titles.get(i).cloned())
            .unwrap_or_default()
    };
    let caches: Vec<SlicerCache> = linked(
        book,
        &book.extension_links,
        &book.attachments,
        "slicerCache",
    )
    .filter_map(|(path, xml)| read_cache(path, xml, &sheet_of))
    .collect();
    book.slicer_caches = caches;
    for index in 0..book.sheets().len() {
        let Some(sheet) = book.sheet(index) else {
            continue;
        };
        let frames: Vec<(String, Anchor)> = sheet
            .attachments
            .iter()
            .filter(|a| a.role() == "drawing")
            .filter_map(|a| part_text(book, &a.target))
            .flat_map(frames)
            .collect();
        let mut slicers: Vec<Slicer> =
            linked(book, &sheet.extension_links, &sheet.attachments, "slicer")
                .flat_map(|(path, xml)| read_slicer_part(path, xml))
                .collect();
        for slicer in &mut slicers {
            slicer.anchor = frames
                .iter()
                .find(|(name, _)| *name == slicer.name)
                .map(|(_, anchor)| *anchor);
            if let Some(origin) = &mut slicer.origin {
                origin.read.anchor = slicer.anchor;
            }
        }
        if let Some(sheet) = book.sheet_mut(index) {
            sheet.slicers = slicers;
        }
    }
}

/// The text of a carried part.
fn part_text<'a>(book: &'a Spreadsheet, path: &str) -> Option<&'a str> {
    let part = book.parts.iter().find(|p| p.path == path)?;
    core::str::from_utf8(&part.data).ok()
}

/// The parts of one relationship role an `<extLst>` names, in its order,
/// each once.
fn linked<'a>(
    book: &'a Spreadsheet,
    links: &'a [(String, String)],
    attachments: &'a [crate::model::Attachment],
    role: &'a str,
) -> impl Iterator<Item = (&'a str, &'a str)> {
    let mut seen: Vec<&str> = Vec::new();
    links.iter().filter_map(move |(_, target)| {
        let ours = attachments
            .iter()
            .any(|a| a.target == *target && a.role() == role);
        if !ours || seen.contains(&target.as_str()) {
            return None;
        }
        seen.push(target);
        Some((target.as_str(), part_text(book, target)?))
    })
}

/// A node's descendants named `name`, depth first.
fn descendants<'a>(node: &Node<'a>, name: &str, out: &mut Vec<Node<'a>>) {
    for child in node.children() {
        if child.name == name {
            out.push(child);
        } else {
            descendants(&child, name, out);
        }
    }
}

fn first<'a>(node: &Node<'a>, name: &str) -> Option<Node<'a>> {
    let mut found = Vec::new();
    descendants(node, name, &mut found);
    found.into_iter().next()
}

/// A slicer cache part.
fn read_cache(path: &str, xml: &str, sheet_of: &impl Fn(u32) -> String) -> Option<SlicerCache> {
    let root = children(xml)
        .into_iter()
        .find(|n| n.name == "slicerCacheDefinition")?;
    let number = |n: &Node<'_>, key: &str| n.attr(key).and_then(|v| v.parse::<u32>().ok());
    let mut tab_ids = Vec::new();
    let source = if let Some(table) = first(&root, "tableSlicerCache") {
        SlicerSource::Table {
            table: number(&table, "tableId")?,
            column: number(&table, "column")?,
        }
    } else {
        let mut tables = Vec::new();
        if let Some(list) = root.child("pivotTables") {
            for table in list.children().iter().filter(|n| n.name == "pivotTable") {
                let tab = number(table, "tabId").unwrap_or(0);
                tab_ids.push(tab);
                tables.push(SlicerPivot {
                    sheet: sheet_of(tab),
                    name: table.attr_text("name").unwrap_or_default(),
                });
            }
        }
        let mut items = Vec::new();
        if let Some(list) = first(&root, "items") {
            for item in list.children().iter().filter(|n| n.name == "i") {
                let Some(index) = number(item, "x") else {
                    continue;
                };
                let flag = |key| item.attr(key).is_some_and(is_true);
                items.push(SlicerItem {
                    index,
                    selected: flag("s"),
                    no_data: flag("nd"),
                });
            }
        }
        SlicerSource::Pivot { tables, items }
    };
    let mut cache = SlicerCache {
        name: root.attr_text("name")?,
        source_name: root.attr_text("sourceName").unwrap_or_default(),
        source,
        origin: None,
    };
    cache.origin = Some(SlicerCacheOrigin {
        part: path.to_owned(),
        read: Box::new(cache.clone()),
        tab_ids,
    });
    Some(cache)
}

/// The slicers of one slicers part.
fn read_slicer_part(path: &str, xml: &str) -> Vec<Slicer> {
    let Some(root) = children(xml).into_iter().find(|n| n.name == "slicers") else {
        return Vec::new();
    };
    root.children()
        .iter()
        .filter(|n| n.name == "slicer")
        .filter_map(|n| {
            let mut slicer = Slicer {
                name: n.attr_text("name")?,
                cache: n.attr_text("cache")?,
                caption: n.attr_text("caption"),
                show_caption: n.attr("showCaption").map(is_true),
                column_count: n.attr("columnCount").and_then(|v| v.parse().ok()),
                row_height: n.attr("rowHeight").and_then(|v| v.parse().ok()),
                style: n.attr_text("style"),
                anchor: None,
                origin: None,
            };
            slicer.origin = Some(SlicerOrigin {
                part: path.to_owned(),
                read: Box::new(slicer.clone()),
            });
            Some(slicer)
        })
        .collect()
}

/// The slicer frames of a drawing: the name each shows and its anchor.
pub(crate) fn frames(xml: &str) -> Vec<(String, Anchor)> {
    let Some(root) = children(xml).into_iter().find(|n| n.name == "wsDr") else {
        return Vec::new();
    };
    let mut out = Vec::new();
    for object in root.children() {
        // Most objects are not slicers; only those are walked into.
        if !object.inner.contains("/drawing/2010/slicer") {
            continue;
        }
        let kids = object.children();
        let Some(anchor) = read_anchor(&object, &kids) else {
            continue;
        };
        let mut found = Vec::new();
        descendants(&object, "slicer", &mut found);
        out.extend(
            found
                .iter()
                .filter_map(|s| s.attr_text("name"))
                .map(|name| (name, anchor)),
        );
    }
    out
}

/// Where the drawing object holding the frame of the slicer `name` sits
/// in a drawing's text.
pub(crate) fn frame_span(xml: &str, name: &str) -> Option<core::ops::Range<usize>> {
    let root = children(xml).into_iter().find(|n| n.name == "wsDr")?;
    let object = root.children().into_iter().find(|o| {
        o.inner.contains("/drawing/2010/slicer")
            && frames(&format!("<wsDr>{}</wsDr>", o.outer))
                .iter()
                .any(|(n, _)| n == name)
    })?;
    let start = root.inner_start + object.span.start;
    Some(start..start + object.outer.len())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_cache_reads_its_pivots_and_items() {
        let xml = concat!(
            r#"<slicerCacheDefinition xmlns="x14" name="Slicer_A&amp;B" sourceName="A">"#,
            r#"<pivotTables><pivotTable tabId="3" name="P1"/><pivotTable tabId="9" name="P2"/>"#,
            r#"</pivotTables><data><tabular pivotCacheId="7"><items count="3"><i x="0"/>"#,
            r#"<i x="1" s="1"/><i x="2" s="1" nd="1"/><i/></items></tabular></data>"#,
            r#"</slicerCacheDefinition>"#
        );
        let cache = read_cache("p", xml, &|tab| {
            if tab == 3 {
                "Control".into()
            } else {
                String::new()
            }
        })
        .unwrap();
        assert_eq!(cache.name, "Slicer_A&B");
        let SlicerSource::Pivot { tables, items } = &cache.source else {
            panic!("a pivot slicer");
        };
        assert_eq!(tables[0].sheet, "Control");
        assert_eq!(tables[1].sheet, "");
        assert_eq!(items.len(), 3);
        assert!(items[2].selected && items[2].no_data && !items[0].selected);
        assert!(cache.is_unchanged());

        let table = concat!(
            r#"<slicerCacheDefinition name="Slicer_B" sourceName="B"><extLst><x:ext>"#,
            r#"<x15:tableSlicerCache tableId="2" column="4"/></x:ext></extLst>"#,
            r#"</slicerCacheDefinition>"#
        );
        let cache = read_cache("p", table, &|_| String::new()).unwrap();
        assert_eq!(
            cache.source,
            SlicerSource::Table {
                table: 2,
                column: 4
            }
        );
        // Broken markup reads as nothing, without a panic.
        for end in 0..table.len() {
            let _ = read_cache("p", &table[..end], &|_| String::new());
        }
    }
}
