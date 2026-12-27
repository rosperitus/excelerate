//! Reading groups of drawn objects: the `<xdr:grpSp>` anchors of a drawing.
//!
//! A group places what is in it in a space of its own: its `a:xfrm` maps the
//! child rectangle (`chOff`, `chExt`) onto its frame (`off`, `ext`), which is
//! in the space of the group around it, up to the anchor on the sheet. Each
//! member is followed down that chain and given an anchor of its own between
//! the cells it covers. See [`crate::model::group`].

use super::chart::{Node, children, read_anchor, tag_attr};
use super::drawing_order::{Key, anchors, keys, owners};
use super::shape::{child_element, start_tag};
use crate::model::group::{DrawingGroup, GroupOrigin, Rect, anchor_rect, rect_anchor};
use crate::model::{DrawingRef, Worksheet};
use core::ops::Range;
use std::collections::HashMap;

/// One group as read, its members placed on the sheet.
#[derive(Debug)]
pub(crate) struct ReadGroup {
    /// Its drawing object id.
    pub id: u32,
    pub name: String,
    /// Where its `grpSp` element is in the text read.
    #[cfg_attr(
        not(feature = "write"),
        expect(dead_code, reason = "only a rewrite of the drawing splices by it")
    )]
    pub span: Range<usize>,
    /// Its frame on the sheet.
    #[cfg_attr(
        not(feature = "write"),
        expect(dead_code, reason = "only a rewrite of the drawing places it")
    )]
    pub rect: Rect,
    /// What its `grpSpPr` says besides the transform: fill, outline,
    /// effects.
    #[cfg_attr(
        not(feature = "write"),
        expect(dead_code, reason = "only a rebuilt group writes it")
    )]
    pub look: String,
    pub children: Vec<ReadChild>,
}

/// What a group holds.
#[derive(Debug)]
pub(crate) enum ReadChild {
    /// A drawn element that is not a group.
    Leaf {
        /// Where it is in the text read.
        #[cfg_attr(
            not(feature = "write"),
            expect(dead_code, reason = "only a rewrite of the drawing splices by it")
        )]
        span: Range<usize>,
        /// The ids and chart parts inside.
        keys: Vec<Key>,
        /// Where it is on the sheet.
        rect: Rect,
    },
    Group(ReadGroup),
}

/// A rectangle's corner and size in one space, mapped onto another.
#[derive(Debug, Clone, Copy)]
struct Map {
    from: [f64; 4],
    to: [f64; 4],
}

impl Map {
    /// `x, y` of one space on the other.
    fn point(&self, x: f64, y: f64) -> (f64, f64) {
        let axis = |v: f64, i: usize| {
            if self.from[i + 2] == 0.0 {
                self.to[i]
            } else {
                self.to[i] + (v - self.from[i]) * self.to[i + 2] / self.from[i + 2]
            }
        };
        (axis(x, 0), axis(y, 1))
    }
}

/// `x, y, cx, cy` of an `a:xfrm`'s `off` and `ext`, or `chOff` and `chExt`.
fn frame(xfrm: &str, off: &str, ext: &str) -> Option<[f64; 4]> {
    let number = |tag: Option<&str>, name: &str| -> Option<f64> {
        tag_attr(tag?, name)?.parse::<i64>().ok().map(|v| {
            // EMU on a sheet are far inside the 53 bits a float holds exactly.
            #[expect(clippy::cast_precision_loss)]
            let v = v as f64;
            v
        })
    };
    let (off, ext) = (start_tag(xfrm, off), start_tag(xfrm, ext));
    Some([
        number(off, "x")?,
        number(off, "y")?,
        number(ext, "cx")?,
        number(ext, "cy")?,
    ])
}

/// A rectangle given in a space, on the sheet through `chain`, innermost
/// map first.
fn place(chain: &[Map], r: [f64; 4]) -> Rect {
    let mut corners = [(r[0], r[1]), (r[0] + r[2], r[1] + r[3])];
    for map in chain {
        for c in &mut corners {
            *c = map.point(c.0, c.1);
        }
    }
    let [(x, y), (right, bottom)] = corners;
    // Clamped to what a sheet measures, far inside `i64`.
    #[expect(clippy::cast_possible_truncation)]
    let emu = |v: f64| v.round().clamp(-1e15, 1e15) as i64;
    Rect {
        x: emu(x),
        y: emu(y),
        width: (emu(right) - emu(x)).max(0),
        height: (emu(bottom) - emu(y)).max(0),
    }
}

/// The group in one top-level anchor of a drawing, `None` when it holds
/// none. `part_of` turns a chart frame's relationship id into its part.
pub(crate) fn read_group(
    sheet: &Worksheet,
    unit: &str,
    part_of: &dyn Fn(&str) -> Option<String>,
) -> Option<ReadGroup> {
    let anchor = children(unit).into_iter().next()?;
    let kids = anchor.children();
    let placed = read_anchor(&anchor, &kids)?;
    let group = kids.iter().find(|k| k.name == "grpSp")?;
    let xfrm = group
        .child("grpSpPr")
        .and_then(|p| p.child("xfrm"))
        .map(|x| x.outer)
        .unwrap_or_default();
    let on_sheet = anchor_rect(sheet, placed);
    // The group's frame, in the space Excel measured the sheet in, onto
    // the cells of the anchor as measured here.
    #[expect(clippy::cast_precision_loss, reason = "EMU, far inside 53 bits")]
    let top = Map {
        from: frame(xfrm, "off", "ext").unwrap_or([0.0; 4]),
        to: [
            on_sheet.x as f64,
            on_sheet.y as f64,
            on_sheet.width as f64,
            on_sheet.height as f64,
        ],
    };
    Some(walk(group, anchor.inner_start, &[top], part_of))
}

/// A `grpSp` node read from text where its parent's content starts at
/// `base`; `chain` places its own frame on the sheet.
fn walk(
    group: &Node<'_>,
    base: usize,
    chain: &[Map],
    part_of: &dyn Fn(&str) -> Option<String>,
) -> ReadGroup {
    let props = group.child("nvGrpSpPr").and_then(|n| n.child("cNvPr"));
    let looks = group.child("grpSpPr");
    let xfrm = looks
        .as_ref()
        .and_then(|p| p.child("xfrm"))
        .map(|x| x.outer)
        .unwrap_or_default();
    let own = frame(xfrm, "off", "ext").unwrap_or([0.0; 4]);
    let inner = Map {
        from: frame(xfrm, "chOff", "chExt").unwrap_or(own),
        to: own,
    };
    let mut nested = Vec::with_capacity(chain.len() + 1);
    nested.push(inner);
    nested.extend_from_slice(chain);
    let inside = base + group.inner_start;
    let children = group
        .children()
        .into_iter()
        .filter(|c| !matches!(c.name, "nvGrpSpPr" | "grpSpPr"))
        .map(|c| {
            if c.name == "grpSp" {
                return ReadChild::Group(walk(&c, inside, &nested, part_of));
            }
            let at = child_element(c.outer, "xfrm")
                .and_then(|x| frame(x, "off", "ext"))
                .unwrap_or(inner.from);
            ReadChild::Leaf {
                span: inside + c.span.start..inside + c.span.end,
                keys: keys(c.outer, part_of).1,
                rect: place(&nested, at),
            }
        })
        .collect();
    ReadGroup {
        id: props
            .as_ref()
            .and_then(|p| p.attr("id"))
            .and_then(|v| v.parse().ok())
            .unwrap_or(0),
        name: props
            .as_ref()
            .and_then(|p| p.attr_text("name"))
            .unwrap_or_default(),
        span: base + group.span.start..base + group.span.end,
        rect: place(chain, own),
        look: looks
            .map(|p| {
                p.children()
                    .iter()
                    .filter(|c| c.name != "xfrm")
                    .map(|c| c.outer)
                    .collect()
            })
            .unwrap_or_default(),
        children,
    }
}

impl ReadGroup {
    /// Whether something the sheet models is in it, at any depth.
    #[cfg(feature = "write")]
    pub(crate) fn holds_any(&self, owners: &HashMap<Key, DrawingRef>) -> bool {
        self.children.iter().any(|c| match c {
            ReadChild::Leaf { keys, .. } => keys.iter().any(|k| owners.contains_key(k)),
            ReadChild::Group(g) => g.holds_any(owners),
        })
    }
}

/// The groups of the sheet's drawings, with each object in one given the
/// anchor its group puts it at. `rels` gives a drawing's relationship ids
/// with the parts they point at.
pub(crate) fn read_groups(
    sheet: &mut Worksheet,
    drawings: &[(String, String)],
    mut rels: impl FnMut(&str) -> HashMap<String, String>,
) {
    for (path, xml) in drawings {
        if !xml.contains("grpSp") {
            continue;
        }
        let targets = rels(path);
        let part_of = |id: &str| targets.get(id).cloned();
        let owners = owners(sheet, path);
        for unit in anchors(xml, part_of) {
            if unit.object != "grpSp" {
                continue;
            }
            if let Some(group) = read_group(sheet, &xml[unit.span], &part_of) {
                model(sheet, path, &group, &owners);
            }
        }
    }
}

/// A group read into the sheet, its groups first; `None` when nothing in
/// it is modelled.
fn model(
    sheet: &mut Worksheet,
    path: &str,
    group: &ReadGroup,
    owners: &HashMap<Key, DrawingRef>,
) -> Option<usize> {
    let mut members = Vec::new();
    let mut keys = Vec::new();
    for child in &group.children {
        match child {
            ReadChild::Leaf {
                keys: found, rect, ..
            } => {
                let Some((key, &r)) = found.iter().find_map(|k| Some((k, owners.get(k)?))) else {
                    continue;
                };
                let anchor = rect_anchor(sheet, *rect);
                settle_anchor(sheet, r, anchor);
                members.push(r);
                keys.push(key.clone());
            }
            ReadChild::Group(inner) => {
                if let Some(h) = model(sheet, path, inner, owners) {
                    members.push(DrawingRef::Group(h));
                    keys.push(Key::Id(inner.id));
                }
            }
        }
    }
    if members.is_empty() {
        return None;
    }
    keys.sort();
    sheet.groups.push(DrawingGroup {
        name: group.name.clone(),
        members,
        origin: Some(GroupOrigin {
            drawing: path.to_owned(),
            id: group.id,
            name: group.name.clone(),
            members: keys,
        }),
    });
    Some(sheet.groups.len() - 1)
}

/// Puts an object read where its group places it, as if it had been read
/// there.
fn settle_anchor(sheet: &mut Worksheet, r: DrawingRef, anchor: crate::model::chart::Anchor) {
    match r {
        DrawingRef::Chart(i) => {
            if let Some(c) = sheet.charts.get_mut(i) {
                c.anchor = anchor;
                c.settle();
            }
        }
        DrawingRef::ChartEx(i) => {
            if let Some(c) = sheet.extended_charts.get_mut(i) {
                c.anchor = anchor;
                c.settle();
            }
        }
        DrawingRef::Image(i) => {
            if let Some(c) = sheet.images.get_mut(i) {
                c.anchor = anchor;
                c.settle();
            }
        }
        DrawingRef::Shape(i) => {
            if let Some(c) = sheet.shapes.get_mut(i) {
                c.anchor = anchor;
                c.settle();
            }
        }
        DrawingRef::Group(_) => {}
    }
}
