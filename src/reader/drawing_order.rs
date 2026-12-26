//! The stacking order of the objects drawn on a sheet: the order of the
//! top-level anchors in its drawing part, back to front.
//!
//! An object is found in its anchor by what its origin remembers: a chart,
//! classic or 2016, by the part its frame points at, a picture or a shape by
//! its drawing object id (`cNvPr id`). The writer uses the same scan to put
//! the anchors in the model's order.

use super::chart::children;
use super::zipxml::attr;
use crate::model::{DrawingRef, Worksheet};
use core::ops::Range;
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::HashMap;

/// What tells an object apart inside its drawing.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) enum Key {
    /// A drawing object id.
    Id(u32),
    /// The part a chart frame points at.
    Part(String),
}

/// One top-level element of a drawing: an anchor, or the
/// `mc:AlternateContent` around one.
#[derive(Debug)]
#[cfg_attr(
    not(feature = "write"),
    expect(dead_code, reason = "only the writer reorders the anchors")
)]
pub(crate) struct Anchor {
    /// Where it sits in the drawing part.
    pub span: Range<usize>,
    /// The first drawn element in it - `graphicFrame`, `pic`, `sp`,
    /// `cxnSp` or `grpSp` - by local name; empty when it has none.
    pub object: String,
    /// The ids and chart parts inside, in document order.
    pub keys: Vec<Key>,
}

/// The top-level elements of a drawing part. `part_of` turns a chart
/// frame's relationship id into the part it points at.
pub(crate) fn anchors(xml: &str, part_of: impl Fn(&str) -> Option<String>) -> Vec<Anchor> {
    let Some(root) = children(xml).into_iter().find(|n| n.name == "wsDr") else {
        return Vec::new();
    };
    root.children()
        .into_iter()
        .map(|child| {
            let mut object = String::new();
            let mut keys = Vec::new();
            let mut reader = Reader::from_str(child.outer);
            loop {
                match reader.read_event() {
                    Ok(Event::Start(e) | Event::Empty(e)) => {
                        let name = e.local_name();
                        match name.as_ref() {
                            "cNvPr" => {
                                if let Some(id) = attr(&e, "id").and_then(|v| v.parse().ok()) {
                                    keys.push(Key::Id(id));
                                }
                            }
                            "chart" => {
                                if let Some(part) = attr(&e, "id").and_then(|id| part_of(&id)) {
                                    keys.push(Key::Part(part));
                                }
                            }
                            "graphicFrame" | "pic" | "sp" | "cxnSp" | "grpSp"
                                if object.is_empty() =>
                            {
                                name.as_ref().clone_into(&mut object);
                            }
                            _ => {}
                        }
                    }
                    Ok(Event::Eof) | Err(_) => break,
                    Ok(_) => {}
                }
            }
            Anchor {
                span: root.inner_start + child.span.start..root.inner_start + child.span.end,
                object,
                keys,
            }
        })
        .collect()
}

/// The sheet's objects read from drawing `path`, by what finds them there.
pub(crate) fn owners(sheet: &Worksheet, path: &str) -> HashMap<Key, DrawingRef> {
    let mut out = HashMap::new();
    for (i, chart) in sheet.charts.iter().enumerate() {
        if let Some(o) = chart.origin.as_ref().filter(|o| o.drawing == path) {
            out.insert(Key::Part(o.part.clone()), DrawingRef::Chart(i));
        }
    }
    for (i, chart) in sheet.extended_charts.iter().enumerate() {
        if chart.origin.as_ref().is_some_and(|o| o.drawing == path) {
            out.insert(Key::Part(chart.part.clone()), DrawingRef::ChartEx(i));
        }
    }
    for (i, image) in sheet.images.iter().enumerate() {
        if let Some(o) = image.origin.as_ref().filter(|o| o.drawing == path) {
            out.insert(Key::Id(o.id), DrawingRef::Image(i));
        }
    }
    for (i, shape) in sheet.shapes.iter().enumerate() {
        if let Some(o) = shape.origin.as_ref().filter(|o| o.drawing == path) {
            out.insert(Key::Id(o.id), DrawingRef::Shape(i));
        }
    }
    out
}

/// The objects in each anchor, in the order their keys come.
pub(crate) fn owned(anchors: &[Anchor], owners: &HashMap<Key, DrawingRef>) -> Vec<Vec<DrawingRef>> {
    anchors
        .iter()
        .map(|a| {
            let mut refs: Vec<DrawingRef> = Vec::new();
            for r in a.keys.iter().filter_map(|k| owners.get(k)) {
                if !refs.contains(r) {
                    refs.push(*r);
                }
            }
            refs
        })
        .collect()
}

/// The sheet's objects back to front, from its drawings as read: each is
/// a drawing part's path and text, and `rels` gives a drawing's
/// relationship ids with the parts they point at.
pub(crate) fn read_order(
    sheet: &Worksheet,
    drawings: &[(String, String)],
    mut rels: impl FnMut(&str) -> HashMap<String, String>,
) -> Vec<DrawingRef> {
    let mut out = Vec::new();
    let mut seen = std::collections::HashSet::new();
    for (path, xml) in drawings {
        let targets = rels(path);
        let found = anchors(xml, |id| targets.get(id).cloned());
        for refs in owned(&found, &owners(sheet, path)) {
            out.extend(refs.into_iter().filter(|&r| seen.insert(r)));
        }
    }
    out
}
