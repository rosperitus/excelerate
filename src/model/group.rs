//! Groups of drawn objects: Excel's Group, `<xdr:grpSp>` in a drawing.
//!
//! A group is a set of objects - charts, pictures, shapes and other groups -
//! that is selected, moved and stacked as one. Every member keeps an anchor
//! of its own on the sheet: a member read from a file is placed where its
//! group puts it, between the cells it covers. So a program draws a member
//! the way it draws any object, and moves a group by moving each of
//! [`Worksheet::group_objects`]; [`Worksheet::group_anchor`] is the frame
//! around them.
//!
//! Members stack in the sheet's order ([`Worksheet::drawings_in_order`]),
//! each group together where its frontmost member is.
//!
//! The writer leaves a group as read byte for byte while its name and
//! members are the same and none of them moved; otherwise it builds the
//! `grpSp` anew around the members, in sheet coordinates.
//!
//! ponytail: cells are measured here at the 7-pixel digit of Calibri 11 and
//! rows at 96 dpi, as the VML writer does; on a sheet whose default font is
//! wider a member read from a group, or a group written, lands a few pixels
//! off from where Excel draws it. Measuring by the font takes its metrics.
//!
//! ponytail: a group turned or flipped as a whole (`rot`, `flipH` on its
//! `a:xfrm`) places its members as if it were not; Excel draws them turned
//! about the group's centre. The turn is kept while the group is not
//! rebuilt.

use super::chart::{Anchor, Marker};
use super::{DrawingRef, Worksheet};
use crate::coordinate::{Col, MAX_COL, MAX_ROW, Row};
use crate::reader::drawing_order::Key;
use std::collections::{HashMap, HashSet};

/// A group of drawn objects.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct DrawingGroup {
    /// The name the selection pane shows; empty for a group made in code,
    /// which the writer names `Group N`.
    pub name: String,
    /// What it holds: objects, and groups ([`DrawingRef::Group`]) for groups
    /// in it. Their order does not matter: they stack in the sheet's order.
    pub members: Vec<DrawingRef>,
    pub(crate) origin: Option<GroupOrigin>,
}

/// Where a group came from, so an untouched one goes back as it was.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct GroupOrigin {
    /// The drawing part holding it.
    pub(crate) drawing: String,
    /// Its drawing object id.
    pub(crate) id: u32,
    /// The name read.
    pub(crate) name: String,
    /// What it held as read, sorted: the objects by what finds them in the
    /// drawing, the groups by their object ids.
    pub(crate) members: Vec<Key>,
}

/// A rectangle on the sheet in EMU, from its top left corner.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) struct Rect {
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
}

impl Rect {
    /// The smallest rectangle around both.
    pub(crate) fn union(self, other: Self) -> Self {
        let x = self.x.min(other.x);
        let y = self.y.min(other.y);
        let right = (self.x + self.width).max(other.x + other.width);
        let bottom = (self.y + self.height).max(other.y + other.height);
        Self {
            x,
            y,
            width: right - x,
            height: bottom - y,
        }
    }
}

const EMU_PER_PIXEL: i64 = 9525;

/// A column in pixels, at the maximum digit width of Calibri 11 - seven
/// pixels - that Excel's widths assume.
#[expect(
    clippy::cast_possible_truncation,
    clippy::cast_sign_loss,
    reason = "clamped to a u32 range first"
)]
pub(crate) fn column_pixels(sheet: &Worksheet, index: u32) -> u32 {
    let Some(col) = Col::new(index) else {
        return 0;
    };
    if sheet.column_run(col).is_some_and(|run| run.hidden) {
        return 0;
    }
    // 8.43 characters and five pixels of padding: 64 pixels.
    let width = sheet.column_width(col).unwrap_or(9.140_625);
    (width * 7.0).round().clamp(0.0, f64::from(u32::MAX)) as u32
}

/// A row in pixels at 96 dpi.
pub(crate) fn row_pixels(sheet: &Worksheet, index: u32) -> u32 {
    let Some(row) = Row::new(index) else {
        return 0;
    };
    if sheet.rows.get(&row).is_some_and(|r| r.hidden) {
        return 0;
    }
    points_to_pixels(sheet.row_height(row).unwrap_or(15.0))
}

#[expect(
    clippy::cast_possible_truncation,
    clippy::cast_sign_loss,
    reason = "clamped to a u32 range first"
)]
pub(crate) fn points_to_pixels(points: f64) -> u32 {
    (points * 96.0 / 72.0)
        .round()
        .clamp(0.0, f64::from(u32::MAX)) as u32
}

fn column_emu(sheet: &Worksheet, index: u32) -> i64 {
    i64::from(column_pixels(sheet, index)) * EMU_PER_PIXEL
}

fn row_emu(sheet: &Worksheet, index: u32) -> i64 {
    i64::from(row_pixels(sheet, index)) * EMU_PER_PIXEL
}

/// The height of a row the sheet says nothing about.
fn default_row_emu(sheet: &Worksheet) -> i64 {
    i64::from(points_to_pixels(sheet.default_row_height.unwrap_or(15.0))) * EMU_PER_PIXEL
}

/// Where a column's left edge is.
fn column_x(sheet: &Worksheet, col: u32) -> i64 {
    (0..col.min(MAX_COL)).map(|c| column_emu(sheet, c)).sum()
}

/// Where a row's top edge is: the rows the sheet says nothing about at the
/// default height, the others at their own.
fn row_y(sheet: &Worksheet, row: u32) -> i64 {
    let normal = default_row_emu(sheet);
    let mut y = i64::from(row.min(MAX_ROW)) * normal;
    let before: Box<dyn Iterator<Item = &Row>> = match Row::new(row) {
        Some(end) => Box::new(sheet.rows.range(..end).map(|(r, _)| r)),
        None => Box::new(sheet.rows.keys()),
    };
    for r in before {
        y += row_emu(sheet, r.index()) - normal;
    }
    y
}

/// The column `x` falls in, and how far into it.
fn column_at(sheet: &Worksheet, x: i64) -> (u32, i64) {
    let mut left = 0;
    for c in 0..MAX_COL - 1 {
        let width = column_emu(sheet, c);
        if x < left + width {
            return (c, x - left);
        }
        left += width;
    }
    (MAX_COL - 1, x - left)
}

/// The row `y` falls in, and how far into it.
fn row_at(sheet: &Worksheet, y: i64) -> (u32, i64) {
    let normal = default_row_emu(sheet);
    let last = MAX_ROW - 1;
    let mut top = 0;
    let mut next = 0u32;
    let within_normal = |top: i64, next: u32, count: u32| -> Option<(u32, i64)> {
        if normal <= 0 {
            return None;
        }
        let fit = (y - top) / normal;
        (fit < i64::from(count)).then(|| {
            // Fewer than `count` rows, so within `u32`.
            let k = u32::try_from(fit).unwrap_or(0);
            (next + k, y - top - i64::from(k) * normal)
        })
    };
    for r in sheet.rows.keys() {
        let r = r.index().min(last);
        if r < next {
            continue;
        }
        if let Some(found) = within_normal(top, next, r - next) {
            return found;
        }
        top += i64::from(r - next) * normal;
        let height = row_emu(sheet, r);
        if y < top + height {
            return (r, y - top);
        }
        top += height;
        next = r + 1;
    }
    within_normal(top, next, last.saturating_sub(next)).unwrap_or_else(|| (last.min(next), y - top))
}

/// Where an anchor puts its object on the sheet, in EMU.
pub(crate) fn anchor_rect(sheet: &Worksheet, anchor: Anchor) -> Rect {
    let corner = |m: Marker| {
        (
            column_x(sheet, m.col.index()) + m.col_offset,
            row_y(sheet, m.row.index()) + m.row_offset,
        )
    };
    match anchor {
        Anchor::TwoCell { from, to, .. } => {
            let (x, y) = corner(from);
            let (right, bottom) = corner(to);
            Rect {
                x,
                y,
                width: (right - x).max(0),
                height: (bottom - y).max(0),
            }
        }
        Anchor::OneCell {
            from,
            width,
            height,
        } => {
            let (x, y) = corner(from);
            Rect {
                x,
                y,
                width,
                height,
            }
        }
        Anchor::Absolute {
            x,
            y,
            width,
            height,
        } => Rect {
            x,
            y,
            width,
            height,
        },
    }
}

/// The anchor between the cells a rectangle covers.
pub(crate) fn rect_anchor(sheet: &Worksheet, rect: Rect) -> Anchor {
    let marker = |x: i64, y: i64| {
        let (col, col_offset) = column_at(sheet, x.max(0));
        let (row, row_offset) = row_at(sheet, y.max(0));
        Marker {
            col: Col::new(col).unwrap_or_default(),
            col_offset,
            row: Row::new(row).unwrap_or_default(),
            row_offset,
        }
    };
    Anchor::TwoCell {
        from: marker(rect.x, rect.y),
        to: marker(rect.x + rect.width, rect.y + rect.height),
        edit_as: None,
    }
}

impl Worksheet {
    /// Groups objects, as Excel's Group does, and gives the new group's
    /// index in [`Worksheet::groups`]. A member may be a group, which nests
    /// it. `None`, and nothing grouped, unless there are two members or more,
    /// each on the sheet and in no group yet - or when one is a 2016 chart,
    /// which this crate cannot write inside a group.
    pub fn group(&mut self, members: &[DrawingRef]) -> Option<usize> {
        let mut unique = Vec::new();
        for &m in members {
            if !unique.contains(&m) {
                unique.push(m);
            }
        }
        let fits = |m: &DrawingRef| {
            !matches!(m, DrawingRef::ChartEx(_)) && self.exists(*m) && self.group_of(*m).is_none()
        };
        if unique.len() < 2 || !unique.iter().all(fits) {
            return None;
        }
        self.groups.push(DrawingGroup {
            name: String::new(),
            members: unique,
            origin: None,
        });
        Some(self.groups.len() - 1)
    }

    /// Takes a group apart, as Excel's Ungroup does: its members go to the
    /// group it was in, or stand on their own. The groups after it in
    /// [`Worksheet::groups`] move down by one. `false` when there is no
    /// such group.
    pub fn ungroup(&mut self, group: usize) -> bool {
        if group >= self.groups.len() {
            return false;
        }
        let gone = self.groups.remove(group);
        let me = DrawingRef::Group(group);
        if let Some(parent) = self.groups.iter_mut().find(|g| g.members.contains(&me)) {
            parent.members.retain(|m| *m != me);
            parent.members.extend(gone.members);
        }
        self.renumber_groups(group);
        true
    }

    /// The group that holds an object or a group directly, if any.
    #[must_use]
    pub fn group_of(&self, drawing: DrawingRef) -> Option<usize> {
        self.groups
            .iter()
            .position(|g| g.members.contains(&drawing))
    }

    /// The objects in a group and in the groups inside it, in the order of
    /// [`Worksheet::drawings_in_order`]: what moving the group moves. Empty
    /// when there is no such group.
    #[must_use]
    pub fn group_objects(&self, group: usize) -> Vec<DrawingRef> {
        let mut inside = HashSet::new();
        let mut seen = HashSet::new();
        let mut todo = vec![group];
        while let Some(g) = todo.pop() {
            if !seen.insert(g) {
                continue;
            }
            for &m in self.groups.get(g).map_or(&[][..], |g| &g.members) {
                match m {
                    DrawingRef::Group(h) => todo.push(h),
                    m => drop(inside.insert(m)),
                }
            }
        }
        self.drawings_in_order()
            .into_iter()
            .filter(|r| inside.contains(r))
            .collect()
    }

    /// The frame around a group's objects, between the cells it covers;
    /// `None` for a group with none.
    #[must_use]
    pub fn group_anchor(&self, group: usize) -> Option<Anchor> {
        self.group_objects(group)
            .into_iter()
            .filter_map(|r| self.anchor_of(r))
            .map(|a| anchor_rect(self, a))
            .reduce(Rect::union)
            .map(|r| rect_anchor(self, r))
    }

    /// An object's anchor; `None` for a group or no such object.
    pub(crate) fn anchor_of(&self, drawing: DrawingRef) -> Option<Anchor> {
        match drawing {
            DrawingRef::Chart(i) => self.charts.get(i).map(|c| c.anchor),
            DrawingRef::ChartEx(i) => self.extended_charts.get(i).map(|c| c.anchor),
            DrawingRef::Image(i) => self.images.get(i).map(|c| c.anchor),
            DrawingRef::Shape(i) => self.shapes.get(i).map(|c| c.anchor),
            DrawingRef::Group(_) => None,
        }
    }

    /// Whether the sheet has the object or group.
    pub(crate) fn exists(&self, drawing: DrawingRef) -> bool {
        match drawing {
            DrawingRef::Group(i) => i < self.groups.len(),
            r => self.anchor_of(r).is_some(),
        }
    }

    /// Removes a group with every object and group in it.
    pub(super) fn remove_group(&mut self, group: usize) -> bool {
        if group >= self.groups.len() {
            return false;
        }
        let objects = self.group_objects(group);
        let mut nested = vec![group];
        let mut at = 0;
        while let Some(&g) = nested.get(at) {
            at += 1;
            for &m in self.groups.get(g).map_or(&[][..], |g| &g.members) {
                if let DrawingRef::Group(h) = m
                    && !nested.contains(&h)
                {
                    nested.push(h);
                }
            }
        }
        nested.sort_unstable();
        for &g in nested.iter().rev() {
            self.groups.remove(g);
            let me = DrawingRef::Group(g);
            for other in &mut self.groups {
                other.members.retain(|m| *m != me);
            }
            self.renumber_groups(g);
        }
        // Later entries of a list first, so the earlier ones keep their index.
        let mut objects = objects;
        objects.sort_unstable();
        for r in objects.into_iter().rev() {
            self.remove_drawing(r);
        }
        true
    }

    /// After group `removed` left [`Worksheet::groups`]: the later ones one
    /// lower wherever they are members.
    fn renumber_groups(&mut self, removed: usize) {
        for g in &mut self.groups {
            for m in &mut g.members {
                if let DrawingRef::Group(i) = m
                    && *i > removed
                {
                    *i -= 1;
                }
            }
        }
    }

    /// After an object left its list: out of its group, the later entries of
    /// the list renumbered by `shift`, and a group left with one member or
    /// none taken apart.
    pub(super) fn forget_in_groups(&mut self, shift: impl Fn(DrawingRef) -> Option<DrawingRef>) {
        let mut shrunk = Vec::new();
        for (i, g) in self.groups.iter_mut().enumerate() {
            let before = g.members.len();
            g.members = g
                .members
                .iter()
                .filter_map(|&m| match m {
                    DrawingRef::Group(_) => Some(m),
                    m => shift(m),
                })
                .collect();
            if g.members.len() < before && g.members.len() < 2 {
                shrunk.push(i);
            }
        }
        // From the last, so the earlier indices hold.
        for g in shrunk.into_iter().rev() {
            self.ungroup(g);
        }
    }

    /// The objects back to front with every group's members together, at
    /// the place of its frontmost member: see [`Worksheet::drawings_in_order`].
    pub(super) fn stack_groups(&self, order: Vec<DrawingRef>) -> Vec<DrawingRef> {
        if self.groups.is_empty() {
            return order;
        }
        let place: HashMap<DrawingRef, usize> =
            order.iter().enumerate().map(|(i, &r)| (r, i)).collect();
        // Each member belongs to the first group that names it.
        let mut parent: HashMap<DrawingRef, usize> = HashMap::new();
        for (g, group) in self.groups.iter().enumerate() {
            for &m in &group.members {
                parent.entry(m).or_insert(g);
            }
        }
        let mut frontmost: HashMap<usize, usize> = HashMap::new();
        for (&r, &i) in &place {
            // Up the groups it is in, guarded against a group holding itself.
            let mut at = r;
            for _ in 0..=self.groups.len() {
                let Some(&g) = parent.get(&at) else { break };
                let front = frontmost.entry(g).or_insert(i);
                *front = (*front).max(i);
                at = DrawingRef::Group(g);
            }
        }
        let position = |r: DrawingRef| match r {
            DrawingRef::Group(g) => frontmost.get(&g).copied(),
            r => place.get(&r).copied(),
        };
        let mut out = Vec::with_capacity(order.len());
        let mut done = HashSet::new();
        let mut tops: Vec<(usize, DrawingRef)> = order
            .iter()
            .copied()
            .chain((0..self.groups.len()).map(DrawingRef::Group))
            .filter(|r| !parent.contains_key(r))
            .filter_map(|r| Some((position(r)?, r)))
            .collect();
        tops.sort_unstable();
        let mut todo: Vec<DrawingRef> = tops.into_iter().rev().map(|(_, r)| r).collect();
        while let Some(r) = todo.pop() {
            let DrawingRef::Group(g) = r else {
                if done.insert(r) {
                    out.push(r);
                }
                continue;
            };
            if !done.insert(r) {
                continue;
            }
            let mut kids: Vec<(usize, DrawingRef)> = self.groups[g]
                .members
                .iter()
                .copied()
                .filter(|m| parent.get(m) == Some(&g))
                .filter_map(|m| Some((position(m)?, m)))
                .collect();
            kids.sort_unstable();
            todo.extend(kids.into_iter().rev().map(|(_, m)| m));
        }
        // What a group holding itself kept out, where it was.
        out.extend(order.into_iter().filter(|r| !done.contains(r)));
        out
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::shape::Shape;

    fn sheet(shapes: usize) -> Worksheet {
        let mut sheet = Worksheet::default();
        for _ in 0..shapes {
            sheet.shapes.push(Shape::new("rect", Anchor::default()));
        }
        sheet
    }

    #[test]
    fn a_group_stacks_together_where_its_frontmost_member_was() {
        use DrawingRef::Shape as S;
        let mut sheet = sheet(5);
        // 0 and 3 grouped, with 1 between them.
        let g = sheet.group(&[S(3), S(0)]).unwrap_or_default();
        assert_eq!(sheet.drawings_in_order(), [S(1), S(2), S(0), S(3), S(4)]);
        let outer = sheet
            .group(&[DrawingRef::Group(g), S(1)])
            .unwrap_or_default();
        assert_eq!(sheet.drawings_in_order(), [S(2), S(1), S(0), S(3), S(4)]);
        assert_eq!(sheet.group_objects(outer), [S(1), S(0), S(3)]);
        sheet.drawing_order = vec![S(4), S(3)];
        assert_eq!(sheet.drawings_in_order(), [S(4), S(3), S(0), S(1), S(2)]);
    }

    #[test]
    fn rows_and_columns_measure_both_ways() {
        let mut sheet = Worksheet {
            default_row_height: Some(15.0),
            ..Worksheet::default()
        };
        sheet
            .rows
            .entry(Row::new(3).unwrap_or_default())
            .or_default()
            .height = Some(30.0);
        sheet
            .rows
            .entry(Row::new(9).unwrap_or_default())
            .or_default()
            .hidden = true;
        // Rows of 20 pixels, row 3 of 40, row 9 of none.
        assert_eq!(row_y(&sheet, 3), 60 * EMU_PER_PIXEL);
        assert_eq!(row_y(&sheet, 5), 120 * EMU_PER_PIXEL);
        assert_eq!(row_y(&sheet, 11), (20 * 9 + 40) * EMU_PER_PIXEL);
        for y in [
            0,
            5,
            60 * EMU_PER_PIXEL + 7,
            100 * EMU_PER_PIXEL,
            10_000_000,
        ] {
            let (row, offset) = row_at(&sheet, y);
            assert_eq!(row_y(&sheet, row) + offset, y, "{y}");
        }
        assert_eq!(row_at(&sheet, 100 * EMU_PER_PIXEL), (4, 0));
        let anchor = Anchor::TwoCell {
            from: Marker {
                col: Col::new(2).unwrap_or_default(),
                col_offset: 100,
                row: Row::new(3).unwrap_or_default(),
                row_offset: 200,
            },
            to: Marker {
                col: Col::new(5).unwrap_or_default(),
                row: Row::new(12).unwrap_or_default(),
                ..Marker::default()
            },
            edit_as: None,
        };
        assert_eq!(rect_anchor(&sheet, anchor_rect(&sheet, anchor)), anchor);
    }
}
