//! Writing groups of drawn objects ([`crate::model::group`]) into a
//! drawing whose anchors [`super::order`] has put in the sheet's order.
//!
//! A group read and left as it was stays its bytes, a renamed one gets its
//! `name` attribute rewritten. Any other - new, or with a member moved,
//! added or removed - is built anew: the `grpSp` elements in its way are
//! taken apart, and its members' elements go into a new one in sheet
//! coordinates (`chOff` and `chExt` the same as `off` and
//! `ext`), each placed by its anchor. A group taken apart in the model leaves
//! its members on their own anchors. An element the model does not hold (a
//! connector) stays in the group it was read in while that group is in the
//! model.
//!
//! ponytail: a member in its own `mc:AlternateContent` at the top of the
//! drawing (a shape that needs a 2010 feature) is not taken into a group
//! made in code, and stays on its own; taking it means rebuilding both
//! branches of the choice. A group with members in two drawing parts of one
//! sheet is written as one group per part.

use super::chart::render_anchor;
use super::image::set_attribute;
use super::xmlesc::escape;
use crate::model::group::{Rect, anchor_rect, rect_anchor};
use crate::model::{DrawingRef, Worksheet};
use crate::reader::chart::{children, tag_attr};
use crate::reader::drawing_order::Key;
use crate::reader::group::{ReadChild, ReadGroup, read_group};
use crate::reader::shape::child_element;
use std::collections::{HashMap, HashSet};

/// One top-level element of the drawing, in the order it is written.
pub(super) struct Unit<'a> {
    pub text: &'a str,
    /// The first drawn element in it by local name.
    pub object: &'a str,
    /// The sheet's objects in it.
    pub refs: &'a [DrawingRef],
}

/// Something that goes into the drawing, or into a group in it.
enum Item {
    /// Written as it is.
    Raw(String),
    /// A drawn element that a group may take.
    Leaf {
        /// The sheet's object it is, if any.
        object: Option<DrawingRef>,
        /// The groups it was read in, outermost first, by object id.
        read_in: Vec<u32>,
        /// The element itself, without its anchor.
        element: String,
        /// Where it is on the sheet when the model does not say.
        rect: Rect,
        /// Whether it is a group the model does not know, which keeps its
        /// own child space.
        opaque_group: bool,
        /// The anchor it came in as written, when it came alone.
        alone: Option<String>,
    },
}

/// The top-level elements of one drawing with the sheet's groups built in,
/// or `None` when they need nothing. `path` is the drawing, `owners` finds
/// the sheet's objects in it, `next_id` is the highest object id in use.
pub(super) fn arrange(
    sheet: &Worksheet,
    path: &str,
    units: &[Unit<'_>],
    owners: &HashMap<Key, DrawingRef>,
    part_of: &dyn Fn(&str) -> Option<String>,
    next_id: u32,
) -> Option<Vec<String>> {
    let has_groups = units
        .iter()
        .any(|u| u.object == "grpSp" && !u.refs.is_empty());
    if sheet.groups.is_empty() && !has_groups {
        return None;
    }
    let top = |g: usize| top_of(sheet, g);
    let mut kept = HashSet::new();
    let mut looks: HashMap<u32, String> = HashMap::new();
    let mut items = Vec::with_capacity(units.len());
    let mut changed = false;
    for unit in units {
        let read = (unit.object == "grpSp" && !unit.refs.is_empty())
            .then(|| read_group(sheet, unit.text, part_of))
            .flatten()
            .filter(|g| g.holds_any(owners));
        let Some(read) = read else {
            items.push(lone(sheet, unit));
            continue;
        };
        let model = sheet.groups.iter().enumerate().position(|(g, group)| {
            group
                .origin
                .as_ref()
                .is_some_and(|o| o.drawing == path && o.id == read.id)
                && top(g) == g
        });
        if let Some(g) = model.filter(|&g| as_read(sheet, path, g, 0)) {
            kept.insert(g);
            let text = renamed(sheet, g, unit.text.to_owned());
            changed |= text != unit.text;
            items.push(Item::Raw(text));
            continue;
        }
        changed = true;
        take_apart(
            unit.text,
            &read,
            &mut Vec::new(),
            owners,
            &mut items,
            &mut looks,
        );
    }
    // The groups to build, by the top group each item goes into.
    let built = |g: usize| {
        sheet.groups[g]
            .origin
            .as_ref()
            .filter(|o| o.drawing == path)
            .map(|o| o.id)
    };
    let by_id: HashMap<u32, usize> = (0..sheet.groups.len())
        .filter_map(|g| Some((built(g)?, g)))
        .collect();
    let home: Vec<Option<usize>> = items
        .iter()
        .map(|item| {
            let Item::Leaf {
                object, read_in, ..
            } = item
            else {
                return None;
            };
            let g = match object {
                Some(r) => sheet.group_of(*r)?,
                None => read_in.iter().rev().find_map(|id| by_id.get(id).copied())?,
            };
            (!kept.contains(&top(g))).then_some(g)
        })
        .collect();
    let mut front: HashMap<usize, usize> = HashMap::new();
    for (i, g) in home.iter().enumerate() {
        if let Some(g) = g {
            front.insert(top(*g), i);
        }
    }
    if !changed && front.is_empty() {
        return None;
    }
    let mut ids = next_id;
    let mut out = Vec::with_capacity(items.len());
    for (i, item) in items.iter().enumerate() {
        if let Some(g) = home[i] {
            let t = top(g);
            if front.get(&t) == Some(&i)
                && let Some((text, rect)) =
                    build(sheet, t, &items, &home, &looks, built, &mut ids, 0)
            {
                out.push(render_anchor(
                    rect_anchor(sheet, rect),
                    &format!("{text}<xdr:clientData/>"),
                ));
            }
            continue;
        }
        out.push(on_its_own(sheet, item));
    }
    Some(out)
}

/// An item in no group, as a top-level element of the drawing.
fn on_its_own(sheet: &Worksheet, item: &Item) -> String {
    let (object, element, rect, opaque_group) = match item {
        Item::Raw(text)
        | Item::Leaf {
            alone: Some(text), ..
        } => return text.clone(),
        Item::Leaf {
            object,
            element,
            rect,
            opaque_group,
            ..
        } => (object, element, rect, opaque_group),
    };
    let anchor = object
        .and_then(|r| sheet.anchor_of(r))
        .unwrap_or_else(|| rect_anchor(sheet, *rect));
    let rect = anchor_rect(sheet, anchor);
    render_anchor(
        anchor,
        &format!("{}<xdr:clientData/>", placed(element, rect, *opaque_group)),
    )
}

/// The outermost group around group `g`.
fn top_of(sheet: &Worksheet, mut g: usize) -> usize {
    for _ in 0..sheet.groups.len() {
        match sheet.group_of(DrawingRef::Group(g)) {
            Some(parent) => g = parent,
            None => break,
        }
    }
    g
}

/// A top-level element that is not a group with modelled members: the one
/// object in it a group may take, or as written.
fn lone(sheet: &Worksheet, unit: &Unit<'_>) -> Item {
    let raw = || Item::Raw(unit.text.to_owned());
    let [r] = unit.refs else {
        return raw();
    };
    let Some(anchor) = children(unit.text).into_iter().next() else {
        return raw();
    };
    if !anchor.name.ends_with("Anchor") {
        return raw();
    }
    let Some(element) = anchor
        .children()
        .into_iter()
        .find(|c| !matches!(c.name, "from" | "to" | "pos" | "ext" | "clientData"))
    else {
        return raw();
    };
    let Some(placed_at) = sheet.anchor_of(*r) else {
        return raw();
    };
    Item::Leaf {
        object: Some(*r),
        read_in: Vec::new(),
        element: element.outer.to_owned(),
        rect: anchor_rect(sheet, placed_at),
        opaque_group: false,
        alone: Some(unit.text.to_owned()),
    }
}

/// The members of a group read, as items, with the groups the model does
/// not know kept whole.
fn take_apart(
    text: &str,
    group: &ReadGroup,
    read_in: &mut Vec<u32>,
    owners: &HashMap<Key, DrawingRef>,
    items: &mut Vec<Item>,
    looks: &mut HashMap<u32, String>,
) {
    looks.insert(group.id, group.look.clone());
    read_in.push(group.id);
    for child in &group.children {
        match child {
            ReadChild::Leaf { span, keys, rect } => items.push(Item::Leaf {
                object: keys.iter().find_map(|k| owners.get(k).copied()),
                read_in: read_in.clone(),
                element: text[span.clone()].to_owned(),
                rect: *rect,
                opaque_group: false,
                alone: None,
            }),
            ReadChild::Group(inner) if inner.holds_any(owners) => {
                take_apart(text, inner, read_in, owners, items, looks);
            }
            ReadChild::Group(inner) => items.push(Item::Leaf {
                object: None,
                read_in: read_in.clone(),
                element: text[inner.span.clone()].to_owned(),
                rect: inner.rect,
                opaque_group: true,
                alone: None,
            }),
        }
    }
    read_in.pop();
}

/// Whether group `g` is as it was read from drawing `path`: the same
/// members, none of them moved. A new name is written in place
/// ([`renamed`]).
fn as_read(sheet: &Worksheet, path: &str, g: usize, depth: usize) -> bool {
    let Some(group) = sheet.groups.get(g) else {
        return false;
    };
    let Some(origin) = group.origin.as_ref().filter(|o| o.drawing == path) else {
        return false;
    };
    if depth > sheet.groups.len() {
        return false;
    }
    let mut keys = Vec::with_capacity(group.members.len());
    for &m in &group.members {
        let key = match m {
            DrawingRef::Group(h) => {
                if !as_read(sheet, path, h, depth + 1) {
                    return false;
                }
                match sheet.groups.get(h).and_then(|h| h.origin.as_ref()) {
                    Some(o) => Key::Id(o.id),
                    None => return false,
                }
            }
            r => match unmoved(sheet, r) {
                Some((drawing, key)) if drawing == path => key,
                _ => return false,
            },
        };
        keys.push(key);
    }
    keys.sort();
    keys == origin.members
}

/// A group kept as read, with the names of it and the groups in it that
/// were renamed written into their `cNvPr`.
fn renamed(sheet: &Worksheet, g: usize, mut text: String) -> String {
    let mut todo = vec![g];
    let mut seen = HashSet::new();
    while let Some(g) = todo.pop() {
        let Some(group) = sheet.groups.get(g).filter(|_| seen.insert(g)) else {
            continue;
        };
        todo.extend(group.members.iter().filter_map(|m| match m {
            DrawingRef::Group(h) => Some(*h),
            _ => None,
        }));
        let Some(origin) = group.origin.as_ref().filter(|o| o.name != group.name) else {
            continue;
        };
        let id = origin.id.to_string();
        let found = text.match_indices("cNvPr ").find_map(|(at, _)| {
            let end = at + text[at..].find('>')?;
            (tag_attr(&text[at..end], "id") == Some(id.as_str())).then_some(at..end)
        });
        if let Some(span) = found {
            let tag = set_attribute(&text[span.clone()], "name", &group.name);
            text.replace_range(span, &tag);
        }
    }
    text
}

/// What finds an object read in its drawing, when it is where it was read.
fn unmoved(sheet: &Worksheet, r: DrawingRef) -> Option<(&str, Key)> {
    match r {
        DrawingRef::Chart(i) => {
            let c = sheet.charts.get(i)?;
            let o = c.origin.as_ref().filter(|o| o.read.anchor == c.anchor)?;
            Some((&o.drawing, Key::Part(o.part.clone())))
        }
        DrawingRef::ChartEx(i) => {
            let c = sheet.extended_charts.get(i)?;
            let o = c.origin.as_ref().filter(|o| o.read.anchor == c.anchor)?;
            Some((&o.drawing, Key::Part(c.part.clone())))
        }
        DrawingRef::Image(i) => {
            let c = sheet.images.get(i)?;
            let o = c.origin.as_ref().filter(|o| o.anchor == c.anchor)?;
            Some((&o.drawing, Key::Id(o.id)))
        }
        DrawingRef::Shape(i) => {
            let c = sheet.shapes.get(i)?;
            let o = c.origin.as_ref().filter(|o| o.anchor == c.anchor)?;
            Some((&o.drawing, Key::Id(o.id)))
        }
        DrawingRef::Group(_) => None,
    }
}

/// The `grpSp` of group `g` and its frame on the sheet, built from the
/// items that go into it; `None` when none does.
#[expect(
    clippy::too_many_arguments,
    reason = "the state of one arrangement, passed down a recursion"
)]
fn build(
    sheet: &Worksheet,
    g: usize,
    items: &[Item],
    home: &[Option<usize>],
    looks: &HashMap<u32, String>,
    read_id: impl Fn(usize) -> Option<u32> + Copy,
    ids: &mut u32,
    depth: usize,
) -> Option<(String, Rect)> {
    let group = sheet
        .groups
        .get(g)
        .filter(|_| depth <= sheet.groups.len())?;
    // The items and groups in it by where they stack: a group at its
    // frontmost item.
    let mut parts: Vec<(usize, Option<usize>)> = home
        .iter()
        .enumerate()
        .filter(|(_, h)| **h == Some(g))
        .map(|(i, _)| (i, None))
        .collect();
    for &m in &group.members {
        let DrawingRef::Group(h) = m else { continue };
        if h == g || top_of(sheet, h) != top_of(sheet, g) {
            continue;
        }
        let inside = home
            .iter()
            .enumerate()
            .filter(|(_, x)| x.is_some_and(|x| is_within(sheet, x, h)))
            .map(|(i, _)| i)
            .max();
        if let Some(i) = inside {
            parts.push((i, Some(h)));
        }
    }
    parts.sort_unstable();
    let mut body = String::new();
    let mut frame: Option<Rect> = None;
    for (i, nested) in parts {
        let built = if let Some(h) = nested {
            build(sheet, h, items, home, looks, read_id, ids, depth + 1)
        } else if let Item::Leaf {
            object,
            element,
            rect,
            opaque_group,
            ..
        } = &items[i]
        {
            let rect = object
                .and_then(|r| sheet.anchor_of(r))
                .map_or(*rect, |a| anchor_rect(sheet, a));
            Some((placed(element, rect, *opaque_group), rect))
        } else {
            None
        };
        let Some((text, rect)) = built else {
            continue;
        };
        body.push_str(&text);
        frame = Some(frame.map_or(rect, |f| f.union(rect)));
    }
    let r = frame?;
    let id = read_id(g).unwrap_or_else(|| {
        *ids = ids.saturating_add(1);
        *ids
    });
    let name = if group.name.is_empty() {
        format!("Group {id}")
    } else {
        group.name.clone()
    };
    let look = looks.get(&id).map_or("", String::as_str);
    let text = format!(
        concat!(
            r#"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="{id}" name="{name}"/><xdr:cNvGrpSpPr/>"#,
            r#"</xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/>"#,
            r#"<a:chOff x="{x}" y="{y}"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm>{look}</xdr:grpSpPr>"#,
            "{body}</xdr:grpSp>"
        ),
        id = id,
        name = escape(&name),
        x = r.x,
        y = r.y,
        w = r.width,
        h = r.height,
        look = look,
        body = body,
    );
    Some((text, r))
}

/// Whether group `g` is `h` or inside it.
fn is_within(sheet: &Worksheet, mut g: usize, h: usize) -> bool {
    for _ in 0..=sheet.groups.len() {
        if g == h {
            return true;
        }
        match sheet.group_of(DrawingRef::Group(g)) {
            Some(parent) => g = parent,
            None => return false,
        }
    }
    false
}

/// An element with its frame - every `a:xfrm` in it, or only the first for
/// a group, whose own child space stays - set to `rect`.
fn placed(element: &str, rect: Rect, first_only: bool) -> String {
    let mut out = String::with_capacity(element.len());
    let mut tail = element;
    while let Some(xfrm) = child_element(tail, "xfrm") {
        let start = xfrm.as_ptr() as usize - tail.as_ptr() as usize;
        out.push_str(&tail[..start]);
        out.push_str(&reframe(xfrm, rect));
        tail = &tail[start + xfrm.len()..];
        if first_only {
            break;
        }
    }
    out.push_str(tail);
    out
}

/// One `a:xfrm` (or `xdr:xfrm`) with `off` and `ext` set to `rect`, its
/// attributes and other children kept.
fn reframe(xfrm: &str, rect: Rect) -> String {
    let Some(node) = children(xfrm).into_iter().next() else {
        return xfrm.to_owned();
    };
    let qname = if node.prefix.is_empty() {
        node.name.to_owned()
    } else {
        format!("{}:{}", node.prefix, node.name)
    };
    let kids = node.children();
    let a = kids
        .iter()
        .find(|k| matches!(k.name, "off" | "ext"))
        .map_or_else(
            || "a:".to_owned(),
            |k| {
                if k.prefix.is_empty() {
                    String::new()
                } else {
                    format!("{}:", k.prefix)
                }
            },
        );
    let open = node
        .tag
        .strip_suffix("/>")
        .map_or_else(|| node.tag.to_owned(), |t| format!("{}>", t.trim_end()));
    let others: String = kids
        .iter()
        .filter(|k| !matches!(k.name, "off" | "ext"))
        .map(|k| k.outer)
        .collect();
    format!(
        r#"{open}<{a}off x="{}" y="{}"/><{a}ext cx="{}" cy="{}"/>{others}</{qname}>"#,
        rect.x, rect.y, rect.width, rect.height
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_frame_is_set_and_the_rest_of_the_transform_kept() {
        let rect = Rect {
            x: 1,
            y: 2,
            width: 3,
            height: 4,
        };
        assert_eq!(
            placed(
                r#"<xdr:sp><xdr:spPr><a:xfrm rot="60"><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm></xdr:spPr></xdr:sp>"#,
                rect,
                false
            ),
            r#"<xdr:sp><xdr:spPr><a:xfrm rot="60"><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></xdr:spPr></xdr:sp>"#
        );
        assert_eq!(
            placed(
                r#"<xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/><a:chOff x="5" y="5"/><a:chExt cx="1" cy="1"/></a:xfrm></xdr:grpSpPr><xdr:sp><a:xfrm/></xdr:sp></xdr:grpSp>"#,
                rect,
                true
            ),
            r#"<xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/><a:chOff x="5" y="5"/><a:chExt cx="1" cy="1"/></a:xfrm></xdr:grpSpPr><xdr:sp><a:xfrm/></xdr:sp></xdr:grpSp>"#
        );
        assert_eq!(
            placed(
                r"<xdr:graphicFrame><xdr:xfrm/></xdr:graphicFrame>",
                rect,
                false
            ),
            r#"<xdr:graphicFrame><xdr:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></xdr:xfrm></xdr:graphicFrame>"#
        );
    }
}
