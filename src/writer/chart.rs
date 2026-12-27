//! Writing charts: an untouched chart as the bytes it came in, a changed or
//! new one from the model.
//!
//! The rest of the xlsx writer knows nothing of charts. It writes the carried
//! parts and the attachments a sheet has, so this module's whole job is to
//! hand it a workbook where those already say the right thing: a changed
//! chart's part replaced, a drawing's frames moved, added or dropped, a new
//! drawing attached to a sheet that had none. When no chart changed, that
//! workbook is the one passed in.
//!
//! A drawing is edited by splicing, never rebuilt: pictures, shapes, slicers
//! and 2016 charts share it with the classic charts and are not modelled, so
//! everything but the frames being changed stays byte for byte.

use super::xlsx::relative_target;
use super::xmlesc::escape;
use crate::error::{Error, Result};
use crate::model::chart::{Anchor, ChartText, DataSource, Marker, Plot, PlotKind, Series, Title};
use crate::model::chart::{BarDirection, Chart, ChartAxis, Legend, ManualLayout, View3D};
use crate::model::chart::{
    ChartColor, ChartFont, ColorBase, DataLabel, DataLabels, DataPoint, DataTable, Fill,
    GradientPath, GradientStop, LabelPosition, LineFormat, SeriesMarker, ShapeFormat, Trendline,
    TrendlineKind, UpDownBars,
};
use crate::model::chart::{ErrorBarDirection, ErrorBars};
use crate::model::{Attachment, OpaquePart, Spreadsheet, Worksheet};
use crate::reader::chart::{FILLS, Node, children, read_chart, rich_text, scan_drawing};
use crate::reader::chart::{
    read_chart_font, read_data_table, read_fill, read_label, read_labels, read_line, read_marker,
    read_point, read_shape_format, read_trendline, read_up_down_bars, tag_attr,
};
use crate::reader::chart::{read_data, read_error_bars};
use core::ops::Range;
use std::borrow::Cow;
use std::fmt::Write as _;

const CHART_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
pub(super) const DRAWING_NS: &str =
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
pub(super) const MAIN_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub(super) const REL_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CHART_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
pub(super) const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
pub(super) const XML_DECL: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;

/// The workbook as the writer should see it, charts applied.
///
/// # Errors
/// [`Error::Xlsx`] for a chart the file format cannot say: a plot drawn
/// against axes the chart does not have.
pub(super) fn prepare(book: &Spreadsheet) -> Result<Cow<'_, Spreadsheet>> {
    let dirty: Vec<usize> = book
        .sheets()
        .iter()
        .enumerate()
        .filter(|(_, sheet)| {
            sheet.charts.iter().any(|c| !c.is_unchanged())
                || drawings(sheet).any(|d| lost_frames(book, sheet, d))
        })
        .map(|(i, _)| i)
        .collect();
    if dirty.is_empty() {
        return Ok(Cow::Borrowed(book));
    }
    for sheet in dirty.iter().filter_map(|&i| book.sheet(i)) {
        for chart in &sheet.charts {
            check(chart)?;
        }
    }
    // A clone shares the cells of every sheet (`Worksheet::cells`), so what
    // it copies is the parts and the furniture, not the grid.
    let mut out = book.clone();
    for index in dirty {
        apply_sheet(&mut out, index);
    }
    Ok(Cow::Owned(out))
}

pub(super) fn drawings(sheet: &Worksheet) -> impl Iterator<Item = &str> {
    sheet
        .attachments
        .iter()
        .filter(|a| a.role() == "drawing")
        .map(|a| a.target.as_str())
}

/// Whether a drawing shows a chart the sheet no longer has.
///
/// Asked of the drawing's relationships, which are small, rather than of the
/// drawing, which is not: every frame of a chart has one.
fn lost_frames(book: &Spreadsheet, sheet: &Worksheet, drawing: &str) -> bool {
    relationships(book, drawing)
        .iter()
        .filter(|r| r.kind.ends_with("/chart"))
        .any(|r| !claimed_by(sheet, drawing, &r.target) && is_modelled(book, &r.target))
}

fn claimed_by(sheet: &Worksheet, drawing: &str, part: &str) -> bool {
    sheet.charts.iter().any(|c| {
        c.origin
            .as_ref()
            .is_some_and(|o| o.drawing == drawing && o.part == part)
    })
}

/// Whether a part is a chart the reader turns into the model. A chart part it
/// cannot read never reached the sheet, so its absence there is no removal,
/// and dropping its frame would lose it.
fn is_modelled(book: &Spreadsheet, part: &str) -> bool {
    part_text(book, part).is_some_and(|xml| read_chart(xml).is_some())
}

fn check(chart: &Chart) -> Result<()> {
    for plot in &chart.plots {
        // `0` is no axis: Excel's third id of a 3-D plot with no series axis.
        let ids = plot.axis_ids.iter().filter(|&&id| id != 0);
        let missing = ids
            .clone()
            .any(|id| !chart.axes.iter().any(|a| a.id == *id));
        if plot.kind.has_axes() && (ids.count() < 2 || missing) {
            return Err(Error::Xlsx(format!(
                "chart {:?}: a {:?} plot needs two axes the chart has",
                chart.name, plot.kind
            )));
        }
    }
    Ok(())
}

pub(super) fn part_text<'a>(book: &'a Spreadsheet, path: &str) -> Option<&'a str> {
    let part = book.parts.iter().find(|p| p.path == path)?;
    core::str::from_utf8(&part.data).ok()
}

/// One entry of a relationship part.
pub(super) struct Relationship {
    pub id: String,
    pub kind: String,
    /// The package path it resolves to.
    pub target: String,
    /// Where the element sits in the relationship part.
    pub span: Range<usize>,
}

pub(super) fn relationships(book: &Spreadsheet, part: &str) -> Vec<Relationship> {
    part_text(book, &rels_path(part)).map_or_else(Vec::new, |xml| parse_relationships(xml, part))
}

pub(super) fn parse_relationships(xml: &str, part: &str) -> Vec<Relationship> {
    let base = part.rsplit_once('/').map_or("", |(dir, _)| dir);
    let Some(root) = children(xml)
        .into_iter()
        .find(|n| n.name == "Relationships")
    else {
        return Vec::new();
    };
    root.children()
        .iter()
        .filter(|n| n.name == "Relationship")
        .filter_map(|n| {
            Some(Relationship {
                id: n.attr("Id")?.to_owned(),
                kind: n.attr("Type")?.to_owned(),
                target: resolve(base, &n.attr_text("Target")?),
                span: root.inner_start + n.span.start..root.inner_start + n.span.end,
            })
        })
        .collect()
}

pub(super) fn rels_path(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

fn resolve(base: &str, target: &str) -> String {
    if let Some(abs) = target.strip_prefix('/') {
        return abs.to_owned();
    }
    let mut parts: Vec<&str> = base.split('/').filter(|p| !p.is_empty()).collect();
    let mut rest = target;
    while let Some(up) = rest.strip_prefix("../") {
        parts.pop();
        rest = up;
    }
    parts.push(rest);
    parts.join("/")
}

/// A part path of the form `{stem}{n}.xml` that no part uses yet.
fn free_path(book: &Spreadsheet, stem: &str) -> String {
    (1..=u32::MAX)
        .map(|n| format!("{stem}{n}.xml"))
        .find(|p| !book.parts.iter().any(|part| &part.path == p))
        .unwrap_or_default()
}

pub(super) fn set_part(
    book: &mut Spreadsheet,
    path: &str,
    content_type: Option<&str>,
    data: String,
) {
    if let Some(part) = book.parts.iter_mut().find(|p| p.path == path) {
        part.data = data.into_bytes();
    } else {
        book.parts.push(OpaquePart {
            path: path.to_owned(),
            content_type: content_type.map(str::to_owned),
            data: data.into_bytes(),
        });
    }
}

/// The highest drawing object id in use, so a new frame's is unique. Every
/// object carries one on its `cNvPr`, whatever kind of object it is.
pub(super) fn max_object_id(xml: &str) -> u32 {
    xml.match_indices("cNvPr ")
        .filter_map(|(i, _)| {
            let tag = &xml[i..];
            let tag = &tag[..tag.find('>')?];
            let value = tag.split(" id=\"").nth(1)?;
            value.split('"').next()?.parse().ok()
        })
        .max()
        .unwrap_or(0)
}

/// Where a frame is placed in its drawing.
struct Placed {
    /// The relationship id the frame uses.
    rel: String,
    /// The drawing object id.
    id: u32,
}

fn apply_sheet(book: &mut Spreadsheet, index: usize) {
    let Some(sheet) = book.sheet(index) else {
        return;
    };
    let charts = sheet.charts.clone();
    let mut paths: Vec<String> = drawings(sheet).map(str::to_owned).collect();
    // A sheet with a new chart and no drawing gets one.
    if paths.is_empty() {
        let path = free_path(book, "xl/drawings/drawing");
        let empty = format!(
            r#"{XML_DECL}<xdr:wsDr xmlns:xdr="{DRAWING_NS}" xmlns:a="{MAIN_NS}"></xdr:wsDr>"#
        );
        set_part(book, &path, Some(DRAWING_TYPE), empty);
        if let Some(sheet) = book.sheet_mut(index) {
            sheet.attachments.push(Attachment {
                kind: format!("{REL_NS}/drawing"),
                target: path.clone(),
            });
        }
        paths.push(path);
    }
    // Every drawing drops the frames of charts that are gone and moves the
    // ones that moved. The first also takes the new charts, and goes last, so
    // the charts of the others are claimed before anything counts as new.
    let first = paths.first().cloned().unwrap_or_default();
    paths.rotate_left(1);
    let mut claimed = vec![false; charts.len()];
    for path in &paths {
        rewrite_drawing(book, path, &charts, &mut claimed, *path == first);
    }
}

/// Rewrites one drawing part and its relationships.
fn rewrite_drawing(
    book: &mut Spreadsheet,
    path: &str,
    charts: &[Chart],
    claimed: &mut [bool],
    takes_new: bool,
) {
    let Some(xml) = part_text(book, path).map(str::to_owned) else {
        return;
    };
    let rels = relationships(book, path);
    // What replaces which stretch of the drawing; an empty text drops it.
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
    let mut removed: Vec<String> = Vec::new();

    for object in scan_drawing(&xml) {
        let alone = matches!(object.frames.as_slice(), [f] if !f.grouped);
        for frame in object.frames.iter().filter(|f| !f.extended) {
            let Some(target) = rels.iter().find(|r| r.id == frame.rel).map(|r| &r.target) else {
                continue;
            };
            let found = charts.iter().zip(claimed.iter()).position(|(c, taken)| {
                !taken
                    && c.origin
                        .as_ref()
                        .is_some_and(|o| o.drawing == path && o.part == *target)
            });
            let Some(i) = found else {
                if is_modelled(book, target) {
                    // The frame goes, and so does the relationship pointing at
                    // it. Inside a group only the frame goes.
                    let span = if alone { &object.span } else { &frame.span };
                    edits.push((span.clone(), String::new()));
                    removed.push(frame.rel.clone());
                }
                continue;
            };
            claimed[i] = true;
            let chart = &charts[i];
            let Some(origin) = &chart.origin else {
                continue;
            };
            if !chart.same_content(&origin.read) {
                set_part(book, target, Some(CHART_TYPE), render_chart(chart));
            }
            // A frame inside a group is placed by the group.
            if alone && !chart.same_placement(&origin.read) {
                let placed = Placed {
                    rel: frame.rel.clone(),
                    id: frame.id,
                };
                edits.push((object.span.clone(), render_frame(chart, &placed)));
            } else if chart.hidden != origin.read.hidden {
                let text = super::image::hide(&xml[frame.span.clone()], chart.hidden);
                edits.push((frame.span.clone(), text));
            }
        }
    }

    let mut added: Vec<(String, String)> = Vec::new();
    if takes_new {
        let mut frames = String::new();
        let mut next_id = max_object_id(&xml);
        for (chart, taken) in charts.iter().zip(claimed.iter_mut()) {
            if *taken {
                continue;
            }
            *taken = true;
            next_id = next_id.saturating_add(1);
            let part = free_path(book, "xl/charts/chart");
            set_part(book, &part, Some(CHART_TYPE), render_chart(chart));
            let rel = (1..=u32::MAX)
                .map(|n| format!("rId{n}"))
                .find(|id| !rels.iter().any(|r| r.id == *id) && !added.iter().any(|a| a.0 == *id))
                .unwrap_or_default();
            let placed = Placed {
                rel: rel.clone(),
                id: next_id,
            };
            frames.push_str(&render_frame(chart, &placed));
            added.push((rel, part));
        }
        if !frames.is_empty() {
            // New frames go last, just before the root closes.
            let close = xml.rfind("</").unwrap_or(xml.len());
            edits.push((close..close, frames));
        }
    }
    if edits.is_empty() {
        return;
    }

    edits.sort_by_key(|(span, _)| span.start);
    let mut out = String::with_capacity(xml.len());
    let mut at = 0;
    for (span, text) in edits {
        // Nothing nests inside a stretch already replaced; this only guards
        // against a file whose spans do.
        if span.start < at {
            continue;
        }
        out.push_str(&xml[at..span.start]);
        out.push_str(&text);
        at = span.end;
    }
    out.push_str(&xml[at..]);
    set_part(book, path, Some(DRAWING_TYPE), out);
    edit_relationships(book, path, &removed, &added, "chart");
}

/// Drops and adds relationships of a drawing, creating its relationship part
/// when it had none. The added ones are all of one kind: the last segment of
/// an Office relationship type (`chart`, `image`), or a whole type.
pub(super) fn edit_relationships(
    book: &mut Spreadsheet,
    drawing: &str,
    removed: &[String],
    added: &[(String, String)],
    kind: &str,
) {
    if removed.is_empty() && added.is_empty() {
        return;
    }
    let rels_part = rels_path(drawing);
    let base = drawing.rsplit_once('/').map_or("", |(dir, _)| dir);
    let text = part_text(book, &rels_part).map_or_else(
        || {
            format!(
                r#"{XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#
            )
        },
        str::to_owned,
    );
    let kind = if kind.contains("://") {
        kind.to_owned()
    } else {
        format!("{REL_NS}/{kind}")
    };
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    for rel in parse_relationships(&text, drawing) {
        if removed.contains(&rel.id) {
            out.push_str(&text[at..rel.span.start]);
            at = rel.span.end;
        }
    }
    let close = text.rfind("</").filter(|&c| c >= at).unwrap_or(text.len());
    out.push_str(&text[at..close]);
    for (id, target) in added {
        let _ = write!(
            out,
            r#"<Relationship Id="{id}" Type="{kind}" Target="{}"/>"#,
            escape(&relative_target(base, target))
        );
    }
    out.push_str(&text[close..]);
    set_part(book, &rels_part, None, out);
}

/// A frame for a chart, declaring its own namespaces so it can go into a
/// drawing whose root binds them to other prefixes, or not at all.
fn render_frame(chart: &Chart, placed: &Placed) -> String {
    let frame = format!(
        concat!(
            r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{id}" name="{name}"/>"#,
            r#"<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"#,
            r#"<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>"#,
            r#"<a:graphic><a:graphicData uri="{chart_ns}">"#,
            r#"<c:chart xmlns:c="{chart_ns}" r:id="{rel}"/></a:graphicData></a:graphic>"#,
            r#"</xdr:graphicFrame><xdr:clientData/>"#
        ),
        id = placed.id,
        name = escape(&chart.name),
        chart_ns = CHART_NS,
        rel = escape(&placed.rel),
    );
    if chart.hidden {
        render_anchor(chart.anchor, &super::image::hide(&frame, true))
    } else {
        render_anchor(chart.anchor, &frame)
    }
}

/// An anchor element around the object it places, declaring the namespaces
/// its own markup uses so it can go into any drawing.
pub(super) fn render_anchor(anchor: Anchor, object: &str) -> String {
    let ns = format!(r#" xmlns:xdr="{DRAWING_NS}" xmlns:a="{MAIN_NS}" xmlns:r="{REL_NS}""#);
    match anchor {
        Anchor::TwoCell { from, to, edit_as } => {
            let edit = edit_as.map_or(String::new(), |e| format!(r#" editAs="{}""#, e.as_str()));
            format!(
                "<xdr:twoCellAnchor{ns}{edit}>{}{}{object}</xdr:twoCellAnchor>",
                marker("from", from),
                marker("to", to)
            )
        }
        Anchor::OneCell {
            from,
            width,
            height,
        } => format!(
            r#"<xdr:oneCellAnchor{ns}>{}<xdr:ext cx="{width}" cy="{height}"/>{object}</xdr:oneCellAnchor>"#,
            marker("from", from)
        ),
        Anchor::Absolute {
            x,
            y,
            width,
            height,
        } => format!(
            r#"<xdr:absoluteAnchor{ns}><xdr:pos x="{x}" y="{y}"/><xdr:ext cx="{width}" cy="{height}"/>{object}</xdr:absoluteAnchor>"#
        ),
    }
}

fn marker(tag: &str, m: Marker) -> String {
    format!(
        concat!(
            "<xdr:{tag}><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff>",
            "<xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:{tag}>"
        ),
        m.col.index(),
        m.col_offset,
        m.row.index(),
        m.row_offset,
        tag = tag
    )
}

/// Renders a chart part from the model.
///
/// A chart that was read keeps its root's namespace declarations and the
/// prefix it gave the chart namespace, because the markup it carries was
/// written against them. A chart made in code gets what Excel writes for a
/// new one wherever the model leaves a slot empty.
pub(crate) fn render_chart(chart: &Chart) -> String {
    let fresh = chart.origin.is_none();
    let (prefix, root) = chart.origin.as_ref().map_or_else(
        || {
            (
                "c:".to_owned(),
                format!(r#"xmlns:c="{CHART_NS}" xmlns:a="{MAIN_NS}" xmlns:r="{REL_NS}""#),
            )
        },
        |o| {
            let p = if o.prefix.is_empty() {
                String::new()
            } else {
                format!("{}:", o.prefix)
            };
            (p, o.root_attributes.clone())
        },
    );
    let mut w = Out {
        s: String::new(),
        p: prefix,
    };
    let _ = write!(w.s, "{XML_DECL}<{}chartSpace {root}>", w.p);
    let m = &chart.markup;
    if fresh && m.before_chart.is_empty() {
        w.empty("roundedCorners", Some("0"));
    }
    // The pivot source follows the style and the colour mapping, and goes
    // before protection, all of which the carried markup may hold.
    let kept = children(&m.before_chart);
    let at = kept
        .iter()
        .find(|n| {
            !matches!(
                n.name,
                "date1904" | "lang" | "roundedCorners" | "AlternateContent" | "style" | "clrMapOvr"
            )
        })
        .map_or(m.before_chart.len(), |n| n.span.start);
    w.s.push_str(&m.before_chart[..at]);
    if let Some(source) = &chart.pivot_source {
        w.open("pivotSource");
        let _ = write!(w.s, "<{p}name>{}</{p}name>", escape(&source.name), p = w.p);
        w.empty("fmtId", Some(&source.fmt_id.to_string()));
        w.close("pivotSource");
    }
    w.s.push_str(&m.before_chart[at..]);
    w.open("chart");
    if let Some(title) = &chart.title {
        w.title(title, fresh);
    }
    w.empty(
        "autoTitleDeleted",
        Some(if chart.auto_title_deleted { "1" } else { "0" }),
    );
    // The view stands after the pivot field buttons and before the floor
    // and walls, all of which the carried markup may hold.
    let kept = children(&m.before_plot_area);
    let at = kept
        .iter()
        .find(|n| n.name != "pivotFmts")
        .map_or(m.before_plot_area.len(), |n| n.span.start);
    w.s.push_str(&m.before_plot_area[..at]);
    if let Some(view) = &chart.view_3d {
        w.view_3d(view);
    }
    w.s.push_str(&m.before_plot_area[at..]);
    w.open("plotArea");
    if m.plot_area_layout.is_empty() {
        w.empty("layout", None);
    } else {
        w.s.push_str(&m.plot_area_layout);
    }
    for plot in &chart.plots {
        w.plot(plot);
    }
    for axis in &chart.axes {
        w.axis(axis, fresh);
    }
    w.plot_area_tail(chart);
    w.close("plotArea");
    if let Some(legend) = &chart.legend {
        w.legend(legend, fresh);
    }
    if fresh && m.after_legend.is_empty() {
        w.empty("plotVisOnly", Some("1"));
    }
    w.s.push_str(&m.after_legend);
    w.close("chart");
    // `spPr` is the first child after `c:chart`.
    if let Some(format) = &chart.format {
        w.s.push_str(&shape_format(&w.p, format));
    }
    w.s.push_str(&chart_text(&w.p, chart.text.as_ref(), &m.chart_text));
    w.s.push_str(&m.after_chart);
    w.close("chartSpace");
    w.s
}

/// The carried markup of a title or a legend (past its hidden entries) with
/// its `c:spPr` and its `c:txPr` in place: after the layout and the
/// overlay, before text formatting carried in the markup and the extension
/// list.
fn with_format(
    markup: &str,
    p: &str,
    format: Option<&ShapeFormat>,
    font: Option<&ChartFont>,
) -> String {
    if format.is_none() && font.is_none() {
        return markup.to_owned();
    }
    let at = [format!("<{p}txPr"), format!("<{p}extLst")]
        .iter()
        .filter_map(|tag| markup.find(tag.as_str()))
        .min()
        .unwrap_or(markup.len());
    let format = format.map_or_else(String::new, |f| shape_format(p, f));
    [&markup[..at], &format, &text_props(p, font), &markup[at..]].concat()
}

/// `c:txPr` of an element's own font: the element as read while the font
/// says what it said, else built from the model; empty for none.
fn text_props(p: &str, font: Option<&ChartFont>) -> String {
    font.map_or_else(String::new, |f| {
        chart_text(p, Some(f), f.source.as_deref().unwrap_or_default())
    })
}

/// `c:majorGridlines` or `c:minorGridlines`, bare when the format says
/// nothing of its own.
fn gridlines(p: &str, name: &str, format: &ShapeFormat) -> String {
    if *format == ShapeFormat::default() {
        return format!("<{p}{name}/>");
    }
    format!("<{p}{name}>{}</{p}{name}>", shape_format(p, format))
}

/// Carried markup without its `c:layout`, which a layout set by hand
/// replaces.
fn without_layout(markup: &str, p: &str) -> String {
    let empty = format!("<{p}layout/>");
    let (open, close) = (format!("<{p}layout>"), format!("</{p}layout>"));
    if let Some(at) = markup.find(&empty) {
        return [&markup[..at], &markup[at + empty.len()..]].concat();
    }
    match (markup.find(&open), markup.find(&close)) {
        (Some(a), Some(b)) if a < b => [&markup[..a], &markup[b + close.len()..]].concat(),
        _ => markup.to_owned(),
    }
}

/// The text being built, and the prefix chart elements take in it.
struct Out {
    s: String,
    p: String,
}

impl Out {
    /// `<c:layout>` placing the element by edges.
    fn manual_layout(&mut self, layout: &ManualLayout) {
        self.open("layout");
        self.open("manualLayout");
        self.empty("xMode", Some("edge"));
        self.empty("yMode", Some("edge"));
        let share = |v: i32| (f64::from(v) / 100_000.0).to_string();
        self.empty("x", Some(&share(layout.x)));
        self.empty("y", Some(&share(layout.y)));
        if let Some(v) = layout.w {
            self.empty("w", Some(&share(v)));
        }
        if let Some(v) = layout.h {
            self.empty("h", Some(&share(v)));
        }
        self.close("manualLayout");
        self.close("layout");
    }

    /// `<c:view3D>` with what the view says, in the schema's order.
    fn view_3d(&mut self, view: &View3D) {
        self.open("view3D");
        let numbers = [
            ("rotX", view.rot_x.map(i32::from)),
            ("hPercent", view.height_percent.map(i32::from)),
            ("rotY", view.rot_y.map(i32::from)),
            ("depthPercent", view.depth_percent.map(i32::from)),
        ];
        for (name, value) in numbers {
            if let Some(v) = value {
                self.empty(name, Some(&v.to_string()));
            }
        }
        if let Some(on) = view.right_angle_axes {
            self.empty("rAngAx", Some(if on { "1" } else { "0" }));
        }
        if let Some(v) = view.perspective {
            self.empty("perspective", Some(&v.to_string()));
        }
        self.close("view3D");
    }

    /// What follows the axes in the plot area: the data table, the carried
    /// markup, and the plot area's `spPr` before the extensions the markup
    /// may hold.
    fn plot_area_tail(&mut self, chart: &Chart) {
        if let Some(table) = &chart.data_table {
            self.s.push_str(&data_table(&self.p, table));
        }
        let after = &chart.markup.after_axes;
        let tail = after
            .find(&format!("<{}extLst", self.p))
            .unwrap_or(after.len());
        self.s.push_str(&after[..tail]);
        if let Some(format) = &chart.plot_format {
            self.s.push_str(&shape_format(&self.p, format));
        }
        self.s.push_str(&after[tail..]);
    }

    fn open(&mut self, name: &str) {
        let _ = write!(self.s, "<{}{name}>", self.p);
    }

    fn close(&mut self, name: &str) {
        let _ = write!(self.s, "</{}{name}>", self.p);
    }

    fn empty(&mut self, name: &str, val: Option<&str>) {
        match val {
            Some(v) => {
                let _ = write!(self.s, r#"<{}{name} val="{}"/>"#, self.p, escape(v));
            }
            None => {
                let _ = write!(self.s, "<{}{name}/>", self.p);
            }
        }
    }

    fn text_element(&mut self, name: &str, text: &str) {
        let _ = write!(
            self.s,
            "<{p}{name}>{}</{p}{name}>",
            escape(text),
            p = self.p
        );
    }

    fn legend(&mut self, legend: &Legend, fresh: bool) {
        self.open("legend");
        self.empty("legendPos", Some(legend.position.as_str()));
        let markup = if legend.layout.is_some() {
            without_layout(&legend.markup, &self.p)
        } else {
            legend.markup.clone()
        };
        // The layout goes after the hidden entries and before the rest.
        let (open, close) = (
            format!("<{}legendEntry", self.p),
            format!("</{}legendEntry>", self.p),
        );
        let mut entries = 0;
        while markup[entries..].starts_with(&open) {
            let Some(end) = markup[entries..].find(&close) else {
                break;
            };
            entries += end + close.len();
        }
        self.s.push_str(&markup[..entries]);
        if let Some(layout) = &legend.layout {
            self.manual_layout(layout);
        }
        if fresh && markup.is_empty() {
            self.empty("overlay", Some("0"));
        }
        self.s.push_str(&with_format(
            &markup[entries..],
            &self.p,
            legend.format.as_ref(),
            legend.font.as_ref(),
        ));
        self.close("legend");
    }

    fn title(&mut self, title: &Title, fresh: bool) {
        self.open("title");
        if let Some(text) = &title.text {
            self.open("tx");
            match text {
                ChartText::Reference { .. } => self.reference(text),
                ChartText::Text { text, rich } => match rich {
                    Some(r) if rich_text(r) == *text => self.s.push_str(r),
                    _ => self.rich(text),
                },
            }
            self.close("tx");
        }
        let markup = match &title.layout {
            Some(layout) => {
                self.manual_layout(layout);
                without_layout(&title.markup, &self.p)
            }
            None => title.markup.clone(),
        };
        if fresh && markup.is_empty() {
            self.empty("overlay", Some("0"));
        }
        self.s.push_str(&with_format(
            &markup,
            &self.p,
            title.format.as_ref(),
            title.font.as_ref(),
        ));
        self.close("title");
    }

    /// `<c:strRef>` for text read from a cell.
    fn reference(&mut self, text: &ChartText) {
        let ChartText::Reference { formula, cache } = text else {
            return;
        };
        self.open("strRef");
        self.text_element("f", formula);
        if let Some(cache) = cache {
            self.open("strCache");
            self.empty("ptCount", Some("1"));
            let _ = write!(self.s, r#"<{}pt idx="0">"#, self.p);
            self.text_element("v", cache);
            self.close("pt");
            self.close("strCache");
        }
        self.close("strRef");
    }

    /// Plain text as a formatted text element, a paragraph per line.
    fn rich(&mut self, text: &str) {
        let _ = write!(
            self.s,
            r#"<{}rich><a:bodyPr xmlns:a="{MAIN_NS}"/><a:lstStyle xmlns:a="{MAIN_NS}"/>"#,
            self.p
        );
        for line in text.split('\n') {
            let _ = write!(
                self.s,
                r#"<a:p xmlns:a="{MAIN_NS}"><a:r><a:t>{}</a:t></a:r></a:p>"#,
                escape(line)
            );
        }
        self.close("rich");
    }

    fn plot(&mut self, plot: &Plot) {
        let element = plot.kind.element();
        self.open(element);
        match plot.kind {
            PlotKind::Bar {
                direction,
                grouping,
                ..
            } => {
                let dir = match direction {
                    BarDirection::Column => "col",
                    BarDirection::Bar => "bar",
                };
                self.empty("barDir", Some(dir));
                self.empty("grouping", Some(grouping.as_str()));
            }
            PlotKind::Line { grouping, .. } | PlotKind::Area { grouping, .. } => {
                self.empty("grouping", Some(grouping.as_str()));
            }
            PlotKind::OfPie { bar } => {
                self.empty("ofPieType", Some(if bar { "bar" } else { "pie" }));
            }
            PlotKind::Scatter(style) => self.empty("scatterStyle", Some(style.as_str())),
            PlotKind::Radar(style) => self.empty("radarStyle", Some(style.as_str())),
            PlotKind::Surface { wireframe, .. } => {
                self.empty("wireframe", Some(if wireframe { "1" } else { "0" }));
            }
            _ => {}
        }
        // A surface has no such element; its colours come from bands.
        if let Some(vary) = plot.vary_colors
            && !matches!(plot.kind, PlotKind::Surface { .. } | PlotKind::Stock)
        {
            self.empty("varyColors", Some(if vary { "1" } else { "0" }));
        }
        let xy = plot.kind.plots_xy();
        for series in &plot.series {
            self.series(series, xy);
        }
        if let Some(labels) = &plot.labels {
            self.s.push_str(&data_labels(&self.p, labels));
        }
        for (name, lines) in [
            ("dropLines", &plot.drop_lines),
            ("hiLowLines", &plot.high_low_lines),
        ] {
            match lines.as_ref().map(|l| &l.format) {
                Some(Some(format)) => {
                    self.open(name);
                    self.s.push_str(&shape_format(&self.p, format));
                    self.close(name);
                }
                Some(None) => self.empty(name, None),
                None => {}
            }
        }
        if let Some(bars) = &plot.up_down_bars {
            self.s.push_str(&up_down_bars(&self.p, bars));
        }
        if let Some(on) = plot.show_markers
            && matches!(plot.kind, PlotKind::Line { three_d: false, .. })
        {
            self.empty("marker", Some(if on { "1" } else { "0" }));
        }
        self.s.push_str(&plot.markup);
        for id in &plot.axis_ids {
            self.empty("axId", Some(&id.to_string()));
        }
        self.close(element);
    }

    fn series(&mut self, series: &Series, xy: bool) {
        self.open("ser");
        self.empty("idx", Some(&series.index.to_string()));
        self.empty("order", Some(&series.order.to_string()));
        match &series.name {
            Some(text @ ChartText::Reference { .. }) => {
                self.open("tx");
                self.reference(text);
                self.close("tx");
            }
            Some(ChartText::Text { text, .. }) => {
                self.open("tx");
                self.text_element("v", text);
                self.close("tx");
            }
            None => {}
        }
        if let Some(format) = &series.format {
            self.s.push_str(&shape_format(&self.p, format));
        }
        self.s.push_str(&series.markup.after_format);
        if let Some(marker) = &series.marker {
            self.s.push_str(&series_marker(&self.p, marker));
        }
        for point in &series.data_points {
            self.s.push_str(&data_point(&self.p, point));
        }
        if let Some(labels) = &series.labels {
            self.s.push_str(&data_labels(&self.p, labels));
        }
        for trendline in &series.trendlines {
            self.s.push_str(&trendline_xml(&self.p, trendline));
        }
        for bars in &series.error_bars {
            self.s.push_str(&error_bars_xml(&self.p, bars));
        }
        self.s.push_str(&series.markup.before_data);
        let (cat, val) = if xy { ("xVal", "yVal") } else { ("cat", "val") };
        if let Some(data) = &series.categories {
            self.data(cat, data);
        }
        if let Some(data) = &series.values {
            self.data(val, data);
        }
        if let Some(data) = &series.bubble_sizes {
            self.data("bubbleSize", data);
        }
        self.s.push_str(&series.markup.after_data);
        self.close("ser");
    }

    fn data(&mut self, name: &str, data: &DataSource) {
        self.open(name);
        match data {
            DataSource::Numbers {
                formula,
                format_code,
                count,
                points,
            } => {
                let (outer, cache) = if formula.is_some() {
                    ("numRef", Some("numCache"))
                } else {
                    ("numLit", None)
                };
                self.open(outer);
                if let Some(f) = formula {
                    self.text_element("f", f);
                }
                let has_cache = format_code.is_some() || count.is_some() || !points.is_empty();
                if has_cache || cache.is_none() {
                    if let Some(c) = cache {
                        self.open(c);
                    }
                    if let Some(code) = format_code {
                        self.text_element("formatCode", code);
                    }
                    let n =
                        count.unwrap_or_else(|| points.iter().map(|p| p.0 + 1).max().unwrap_or(0));
                    self.empty("ptCount", Some(&n.to_string()));
                    for (idx, value) in points {
                        let _ = write!(self.s, r#"<{}pt idx="{idx}">"#, self.p);
                        self.text_element("v", &value.to_string());
                        self.close("pt");
                    }
                    if let Some(c) = cache {
                        self.close(c);
                    }
                }
                self.close(outer);
            }
            DataSource::Strings {
                formula,
                count,
                points,
            } => {
                let (outer, cache) = if formula.is_some() {
                    ("strRef", Some("strCache"))
                } else {
                    ("strLit", None)
                };
                self.open(outer);
                if let Some(f) = formula {
                    self.text_element("f", f);
                }
                if count.is_some() || !points.is_empty() || cache.is_none() {
                    if let Some(c) = cache {
                        self.open(c);
                    }
                    let n =
                        count.unwrap_or_else(|| points.iter().map(|p| p.0 + 1).max().unwrap_or(0));
                    self.empty("ptCount", Some(&n.to_string()));
                    for (idx, value) in points {
                        let _ = write!(self.s, r#"<{}pt idx="{idx}">"#, self.p);
                        self.text_element("v", value);
                        self.close("pt");
                    }
                    if let Some(c) = cache {
                        self.close(c);
                    }
                }
                self.close(outer);
            }
            DataSource::Levels { markup, .. } => self.s.push_str(markup),
        }
        self.close(name);
    }

    fn axis(&mut self, axis: &ChartAxis, fresh: bool) {
        let element = axis.kind.element();
        self.open(element);
        self.empty("axId", Some(&axis.id.to_string()));
        self.open("scaling");
        if let Some(base) = axis.log_base {
            self.empty("logBase", Some(&base.to_string()));
        }
        self.empty(
            "orientation",
            Some(if axis.reversed { "maxMin" } else { "minMax" }),
        );
        if let Some(max) = axis.max {
            self.empty("max", Some(&max.to_string()));
        }
        if let Some(min) = axis.min {
            self.empty("min", Some(&min.to_string()));
        }
        self.close("scaling");
        self.empty("delete", Some(if axis.deleted { "1" } else { "0" }));
        self.empty("axPos", Some(axis.position.as_str()));
        if axis.major_gridlines.is_none() && axis.minor_gridlines.is_none() {
            self.s.push_str(&axis.markup.gridlines);
        }
        for (name, lines) in [
            ("majorGridlines", &axis.major_gridlines),
            ("minorGridlines", &axis.minor_gridlines),
        ] {
            if let Some(format) = lines {
                self.s.push_str(&gridlines(&self.p, name, format));
            }
        }
        if let Some(title) = &axis.title {
            self.title(title, fresh);
        }
        if let Some((code, linked)) = &axis.number_format {
            let _ = write!(
                self.s,
                r#"<{}numFmt formatCode="{}" sourceLinked="{}"/>"#,
                self.p,
                escape(code),
                u8::from(*linked)
            );
        }
        if fresh && axis.markup.ticks.is_empty() {
            self.empty("majorTickMark", Some("out"));
            self.empty("minorTickMark", Some("none"));
            self.empty("tickLblPos", Some("nextTo"));
        }
        self.s.push_str(&axis.markup.ticks);
        // `c:txPr` is the last of the formatting, before what it crosses.
        self.s.push_str(&text_props(&self.p, axis.font.as_ref()));
        self.empty("crossAx", Some(&axis.cross_axis.to_string()));
        if fresh && axis.markup.tail.is_empty() {
            self.empty("crosses", Some("autoZero"));
            match axis.kind {
                crate::model::chart::AxisKind::Value => {
                    self.empty("crossBetween", Some("between"));
                }
                crate::model::chart::AxisKind::Category => {
                    self.empty("auto", Some("1"));
                    self.empty("lblAlgn", Some("ctr"));
                    self.empty("lblOffset", Some("100"));
                }
                _ => {}
            }
        }
        self.s.push_str(&axis.markup.tail);
        self.close(element);
    }
}

// Formatting the model names inside elements it does not fully model: each is
// written back as read while the model still says what the element says, and
// otherwise rebuilt from what was read with the model's children put in.

/// Children of `c:spPr`, in schema order; names that share a slot are
/// alternatives.
const SHAPE: &[&[&str]] = &[
    &["xfrm"],
    &["custGeom", "prstGeom"],
    &FILLS,
    &["ln"],
    &["effectLst", "effectDag"],
    &["scene3d"],
    &["sp3d"],
    &["extLst"],
];
const LINE: &[&[&str]] = &[
    &FILLS,
    &["prstDash", "custDash"],
    &["round", "bevel", "miter"],
    &["headEnd"],
    &["tailEnd"],
    &["extLst"],
];
const MARKER: &[&[&str]] = &[&["symbol"], &["size"], &["spPr"], &["extLst"]];
const POINT: &[&[&str]] = &[
    &["idx"],
    &["invertIfNegative"],
    &["marker"],
    &["bubble3D"],
    &["explosion"],
    &["spPr"],
    &["pictureOptions"],
    &["extLst"],
];
const UP_DOWN: &[&[&str]] = &[&["gapWidth"], &["upBars"], &["downBars"], &["extLst"]];
const DATA_TABLE: &[&[&str]] = &[
    &["showHorzBorder"],
    &["showVertBorder"],
    &["showOutline"],
    &["showKeys"],
    &["spPr"],
    &["txPr"],
    &["extLst"],
];
const ERROR_BARS: &[&[&str]] = &[
    &["errDir"],
    &["errBarType"],
    &["errValType"],
    &["noEndCap"],
    &["plus"],
    &["minus"],
    &["val"],
    &["spPr"],
    &["extLst"],
];
const TRENDLINE: &[&[&str]] = &[
    &["name"],
    &["spPr"],
    &["trendlineType"],
    &["order"],
    &["period"],
    &["forward"],
    &["backward"],
    &["intercept"],
    &["dispRSqr"],
    &["dispEq"],
    &["trendlineLbl"],
    &["extLst"],
];
const LABEL: &[&[&str]] = &[
    &["idx"],
    &["delete"],
    &["layout"],
    &["tx"],
    &["numFmt"],
    &["spPr"],
    &["txPr"],
    &["dLblPos"],
    &["showLegendKey"],
    &["showVal"],
    &["showCatName"],
    &["showSerName"],
    &["showPercent"],
    &["showBubbleSize"],
    &["separator"],
    &["extLst"],
];
const LABELS: &[&[&str]] = &[
    &["dLbl"],
    &["delete"],
    &["numFmt"],
    &["spPr"],
    &["txPr"],
    &["dLblPos"],
    &["showLegendKey"],
    &["showVal"],
    &["showCatName"],
    &["showSerName"],
    &["showPercent"],
    &["showBubbleSize"],
    &["separator"],
    &["showLeaderLines"],
    &["leaderLines"],
    &["extLst"],
];

/// The element a stretch of carried markup is.
fn element(xml: &str) -> Option<Node<'_>> {
    children(xml).into_iter().next()
}

/// An element that was read, rewritten: the children in the `owned` slots of
/// `order` are replaced by the text given (dropped when it is empty), those in
/// slots `drop` accepts go, and everything else stays as it was. `tag`
/// replaces the start tag.
pub(super) fn rebuild(
    node: &Node<'_>,
    order: &[&[&str]],
    owned: &[(usize, String)],
    drop: impl Fn(usize) -> bool,
    tag: Option<String>,
) -> String {
    let mut items: Vec<(usize, &str)> = Vec::new();
    let mut last = 0;
    for kid in node.children() {
        // A child the schema does not list stays beside the one before it.
        let slot = order
            .iter()
            .position(|names| names.contains(&kid.name))
            .unwrap_or(last);
        last = slot;
        if !drop(slot) && !owned.iter().any(|(s, _)| *s == slot) {
            items.push((slot, kid.outer));
        }
    }
    for (slot, text) in owned.iter().filter(|(_, t)| !t.is_empty()) {
        let at = items
            .iter()
            .position(|(s, _)| s > slot)
            .unwrap_or(items.len());
        items.insert(at, (*slot, text));
    }
    let tag = tag.unwrap_or_else(|| node.tag.to_owned());
    let open = match tag.strip_suffix("/>") {
        Some(start) => format!("{}>", start.trim_end()),
        None => tag,
    };
    let name = if node.prefix.is_empty() {
        node.name.to_owned()
    } else {
        format!("{}:{}", node.prefix, node.name)
    };
    let mut out = open;
    for (_, text) in items {
        out.push_str(text);
    }
    let _ = write!(out, "</{name}>");
    out
}

/// A start tag with one attribute set to `value`, or removed.
pub(super) fn set_attr(tag: &str, name: &str, value: Option<String>) -> String {
    let body = tag.trim_end_matches('>').trim_end_matches('/').trim_end();
    let body = match tag_attr(body, name) {
        Some(old) => {
            let at = old.as_ptr().addr() - body.as_ptr().addr();
            let start = body[..at].rfind(name).unwrap_or(at);
            let end = (at + old.len() + 1).min(body.len());
            format!("{}{}", body[..start].trim_end(), &body[end..])
        }
        None => body.to_owned(),
    };
    match value {
        Some(v) => format!(r#"{body} {name}="{}">"#, escape(&v)),
        None => format!("{body}>"),
    }
}

fn color_xml(color: &ChartColor) -> String {
    let (name, val) = match &color.base {
        ColorBase::Rgb(rgb) => ("srgbClr", format!("{:06X}", rgb & 0x00FF_FFFF)),
        ColorBase::Scheme(scheme) => ("schemeClr", escape(scheme)),
    };
    if color.transforms.is_empty() {
        return format!(r#"<a:{name} val="{val}"/>"#);
    }
    let mut out = format!(r#"<a:{name} val="{val}">"#);
    for t in &color.transforms {
        let (t, v) = t.parts();
        let _ = write!(out, r#"<a:{t} val="{v}"/>"#);
    }
    let _ = write!(out, "</a:{name}>");
    out
}

/// A fill made from the model, declaring the namespace it is written in.
pub(super) fn fill_xml(fill: &Fill) -> String {
    match fill {
        Fill::None => format!(r#"<a:noFill xmlns:a="{MAIN_NS}"/>"#),
        Fill::Solid(color) => format!(
            r#"<a:solidFill xmlns:a="{MAIN_NS}">{}</a:solidFill>"#,
            color_xml(color)
        ),
        Fill::Gradient { stops, angle, path } => format!(
            r#"<a:gradFill xmlns:a="{MAIN_NS}">{}{}</a:gradFill>"#,
            stops_xml(stops, ""),
            shade_xml(*angle, *path, None, "")
        ),
        Fill::Pattern {
            preset,
            foreground,
            background,
        } => {
            let prst = preset
                .as_ref()
                .map_or_else(String::new, |p| format!(r#" prst="{}""#, escape(p)));
            let color = |name: &str, c: &Option<ChartColor>| {
                c.as_ref().map_or_else(String::new, |c| {
                    format!("<a:{name}>{}</a:{name}>", color_xml(c))
                })
            };
            format!(
                r#"<a:pattFill xmlns:a="{MAIN_NS}"{prst}>{}{}</a:pattFill>"#,
                color("fgClr", foreground),
                color("bgClr", background)
            )
        }
        // Nothing to say it with: a picture is only ever kept as read.
        Fill::Other => String::new(),
    }
}

/// Children of `a:gradFill`, in schema order.
const GRADIENT: &[&[&str]] = &[&["gsLst"], &["lin", "path"], &["tileRect"]];

/// `a:gsLst`; `ns` is a namespace declaration for its start tag, or nothing.
/// No stops, no list: the schema wants at least two in one, and a gradient
/// without it takes its colours from the style.
fn stops_xml(stops: &[GradientStop], ns: &str) -> String {
    if stops.is_empty() {
        return String::new();
    }
    let mut out = format!("<a:gsLst{ns}>");
    for stop in stops {
        let _ = write!(
            out,
            r#"<a:gs pos="{}">{}</a:gs>"#,
            stop.position,
            color_xml(&stop.color)
        );
    }
    out.push_str("</a:gsLst>");
    out
}

/// `a:lin` or `a:path`: `read` if it still says the same, else one from the
/// model. A new radial gradient spreads from the centre, as Excel's presets do.
fn shade_xml(
    angle: Option<u32>,
    path: Option<GradientPath>,
    read: Option<&Node<'_>>,
    ns: &str,
) -> String {
    let same = read.is_some_and(|n| match n.name {
        "lin" => path.is_none() && n.attr("ang").and_then(|v| v.parse().ok()) == angle,
        "path" => path.is_some() && n.attr("path").and_then(GradientPath::parse) == path,
        _ => false,
    });
    match (read, path, angle) {
        (Some(n), ..) if same => n.outer.to_owned(),
        (_, Some(p), _) => format!(
            r#"<a:path{ns} path="{}"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>"#,
            p.as_str()
        ),
        (_, None, Some(a)) => format!(r#"<a:lin{ns} ang="{a}" scaled="0"/>"#),
        _ => String::new(),
    }
}

/// The fill among `kids` if the model still says it, else one from the model.
/// A gradient that was read is rebuilt, so what the model does not name stays.
fn fill_or_kept(model: Option<&Fill>, kids: &[Node<'_>]) -> String {
    let read = kids.iter().find(|n| FILLS.contains(&n.name));
    if read.map(read_fill).as_ref() == model {
        return read.map_or_else(String::new, |n| n.outer.to_owned());
    }
    match (model, read) {
        (Some(Fill::Gradient { stops, angle, path }), Some(node)) if node.name == "gradFill" => {
            let ns = format!(r#" xmlns:a="{MAIN_NS}""#);
            let parts = node.children();
            let shade = parts.iter().find(|n| matches!(n.name, "lin" | "path"));
            rebuild(
                node,
                GRADIENT,
                &[
                    (0, stops_xml(stops, &ns)),
                    (1, shade_xml(*angle, *path, shade, &ns)),
                ],
                |_| false,
                None,
            )
        }
        _ => model.map_or_else(String::new, fill_xml),
    }
}

fn line_xml(line: &LineFormat, read: Option<&Node<'_>>) -> String {
    let width = line.width.map(|w| w.to_string());
    match read {
        Some(node) if read_line(node) == *line => node.outer.to_owned(),
        Some(node) => rebuild(
            node,
            LINE,
            &[(0, fill_or_kept(line.fill.as_ref(), &node.children()))],
            |_| false,
            Some(set_attr(node.tag, "w", width)),
        ),
        None => format!(
            r#"<a:ln xmlns:a="{MAIN_NS}"{}>{}</a:ln>"#,
            width.map_or_else(String::new, |w| format!(r#" w="{w}""#)),
            line.fill.as_ref().map_or_else(String::new, fill_xml)
        ),
    }
}

/// `c:spPr` for a series or a point; `p` is the chart namespace prefix.
pub(super) fn shape_format(p: &str, format: &ShapeFormat) -> String {
    let read = format.source.as_deref().and_then(element);
    let Some(node) = read else {
        return format!(
            "<{p}spPr>{}{}</{p}spPr>",
            format.fill.as_ref().map_or_else(String::new, fill_xml),
            format
                .line
                .as_ref()
                .map_or_else(String::new, |l| line_xml(l, None))
        );
    };
    if read_shape_format(&node) == *format {
        return node.outer.to_owned();
    }
    let kids = node.children();
    let line = format.line.as_ref().map_or_else(String::new, |l| {
        line_xml(l, kids.iter().find(|n| n.name == "ln"))
    });
    rebuild(
        &node,
        SHAPE,
        &[(2, fill_or_kept(format.fill.as_ref(), &kids)), (3, line)],
        |_| false,
        None,
    )
}

fn series_marker(p: &str, marker: &SeriesMarker) -> String {
    let symbol = marker.symbol.map_or_else(String::new, |s| {
        format!(r#"<{p}symbol val="{}"/>"#, s.as_str())
    });
    let size = marker
        .size
        .map_or_else(String::new, |s| format!(r#"<{p}size val="{s}"/>"#));
    let format = marker
        .format
        .as_ref()
        .map_or_else(String::new, |f| shape_format(p, f));
    match marker.source.as_deref().and_then(element) {
        Some(node) if read_marker(&node) == *marker => node.outer.to_owned(),
        Some(node) => rebuild(
            &node,
            MARKER,
            &[(0, symbol), (1, size), (2, format)],
            |_| false,
            None,
        ),
        None => format!("<{p}marker>{symbol}{size}{format}</{p}marker>"),
    }
}

fn data_point(p: &str, point: &DataPoint) -> String {
    let idx = format!(r#"<{p}idx val="{}"/>"#, point.index);
    let format = point
        .format
        .as_ref()
        .map_or_else(String::new, |f| shape_format(p, f));
    let marker = point
        .marker
        .as_ref()
        .map_or_else(String::new, |m| series_marker(p, m));
    match point.source.as_deref().and_then(element) {
        Some(node) if read_point(&node) == *point => node.outer.to_owned(),
        Some(node) => rebuild(
            &node,
            POINT,
            &[(0, idx), (2, marker), (5, format)],
            |_| false,
            None,
        ),
        None => format!("<{p}dPt>{idx}{marker}{format}</{p}dPt>"),
    }
}

fn up_down_bars(p: &str, bars: &UpDownBars) -> String {
    let gap = bars
        .gap_width
        .map_or_else(String::new, |g| format!(r#"<{p}gapWidth val="{g}"/>"#));
    // Excel writes both bars even with nothing to say about them.
    let bar = |name: &str, format: Option<&ShapeFormat>| match format {
        Some(f) => format!("<{p}{name}>{}</{p}{name}>", shape_format(p, f)),
        None => format!("<{p}{name}/>"),
    };
    let up = bar("upBars", bars.up.as_ref());
    let down = bar("downBars", bars.down.as_ref());
    match bars.source.as_deref().and_then(element) {
        Some(node) if read_up_down_bars(&node) == *bars => node.outer.to_owned(),
        Some(node) => rebuild(
            &node,
            UP_DOWN,
            &[(0, gap), (1, up), (2, down)],
            |_| false,
            None,
        ),
        None => format!("<{p}upDownBars>{gap}{up}{down}</{p}upDownBars>"),
    }
}

fn data_table(p: &str, table: &DataTable) -> String {
    let read = table.source.as_deref().and_then(element);
    if let Some(node) = &read
        && read_data_table(node) == *table
    {
        return node.outer.to_owned();
    }
    let flag = |name: &str, on: bool| format!(r#"<{p}{name} val="{}"/>"#, u8::from(on));
    let owned = [
        flag("showHorzBorder", table.show_horizontal_border),
        flag("showVertBorder", table.show_vertical_border),
        flag("showOutline", table.show_outline),
        flag("showKeys", table.show_keys),
    ];
    match read {
        Some(node) => {
            let owned: Vec<(usize, String)> = owned.into_iter().enumerate().collect();
            rebuild(&node, DATA_TABLE, &owned, |_| false, None)
        }
        None => format!("<{p}dTable>{}</{p}dTable>", owned.concat()),
    }
}

fn error_bars_xml(p: &str, bars: &ErrorBars) -> String {
    let read = bars.source.as_deref().and_then(element);
    if let Some(node) = &read
        && read_error_bars(node) == *bars
    {
        return node.outer.to_owned();
    }
    let kids = read.as_ref().map(Node::children).unwrap_or_default();
    // A custom amount the model did not change goes back as read: its cache
    // keeps the `#N/A` that tells Excel to draw no bar at a point.
    let data = |name: &str, data: Option<&DataSource>| {
        let Some(data) = data else {
            return String::new();
        };
        if let Some(kept) = kids.iter().find(|n| n.name == name)
            && read_data(kept).as_ref() == Some(data)
        {
            return kept.outer.to_owned();
        }
        let mut w = Out {
            s: String::new(),
            p: p.to_owned(),
        };
        w.data(name, data);
        w.s
    };
    let direction = bars.direction.map_or_else(String::new, |d| {
        let d = if d == ErrorBarDirection::X { "x" } else { "y" };
        format!(r#"<{p}errDir val="{d}"/>"#)
    });
    let owned = [
        direction,
        format!(r#"<{p}errBarType val="{}"/>"#, bars.bar_type.as_str()),
        format!(r#"<{p}errValType val="{}"/>"#, bars.value_type.as_str()),
        format!(r#"<{p}noEndCap val="{}"/>"#, u8::from(bars.no_end_cap)),
        data("plus", bars.plus.as_ref()),
        data("minus", bars.minus.as_ref()),
        bars.value
            .filter(|v| v.is_finite())
            .map_or_else(String::new, |v| format!(r#"<{p}val val="{v}"/>"#)),
        bars.format
            .as_ref()
            .map_or_else(String::new, |f| shape_format(p, f)),
    ];
    match read {
        Some(node) => {
            let owned: Vec<(usize, String)> = owned.into_iter().enumerate().collect();
            rebuild(&node, ERROR_BARS, &owned, |_| false, None)
        }
        None => format!("<{p}errBars>{}</{p}errBars>", owned.concat()),
    }
}

fn trendline_xml(p: &str, line: &Trendline) -> String {
    let read = line.source.as_deref().and_then(element);
    if let Some(node) = &read
        && read_trendline(node) == *line
    {
        return node.outer.to_owned();
    }
    let number = |name: &str, v: Option<f64>| {
        v.filter(|v| v.is_finite())
            .map_or_else(String::new, |v| format!(r#"<{p}{name} val="{v}"/>"#))
    };
    let flag = |name: &str, on: bool| format!(r#"<{p}{name} val="{}"/>"#, u8::from(on));
    let (order, period) = match line.kind {
        TrendlineKind::Polynomial(order) => (Some(u32::from(order.clamp(2, 6))), None),
        TrendlineKind::MovingAverage(period) => (None, Some(period.max(2))),
        _ => (None, None),
    };
    let order = order.map_or_else(String::new, |v| format!(r#"<{p}order val="{v}"/>"#));
    let period = period.map_or_else(String::new, |v| format!(r#"<{p}period val="{v}"/>"#));
    let owned = [
        line.name
            .as_ref()
            .map_or_else(String::new, |n| format!("<{p}name>{}</{p}name>", escape(n))),
        line.format
            .as_ref()
            .map_or_else(String::new, |f| shape_format(p, f)),
        format!(r#"<{p}trendlineType val="{}"/>"#, line.kind.as_str()),
        order,
        period,
        number("forward", line.forward),
        number("backward", line.backward),
        number("intercept", line.intercept),
        flag("dispRSqr", line.display_r_squared),
        flag("dispEq", line.display_equation),
    ];
    match read {
        Some(node) => {
            let owned: Vec<(usize, String)> = owned.into_iter().enumerate().collect();
            rebuild(&node, TRENDLINE, &owned, |_| false, None)
        }
        None => format!("<{p}trendline>{}</{p}trendline>", owned.concat()),
    }
}

fn data_labels(p: &str, labels: &DataLabels) -> String {
    let read = labels.source.as_deref().and_then(element);
    if let Some(node) = &read
        && read_labels(node) == *labels
    {
        return node.outer.to_owned();
    }
    let mut owned = label_switches(
        p,
        LABELS,
        labels.deleted,
        labels.position,
        [
            labels.show_legend_key,
            labels.show_value,
            labels.show_category_name,
            labels.show_series_name,
            labels.show_percent,
        ],
    );
    owned.push((0, labels.points.iter().map(|l| data_label(p, l)).collect()));
    owned.push((
        num_fmt_slot(LABELS),
        label_num_fmt(p, labels.number_format.as_ref()),
    ));
    let font_slot = LABELS
        .iter()
        .position(|names| names.contains(&"txPr"))
        .unwrap_or(0);
    // Hidden labels state nothing but that.
    if !labels.deleted {
        owned.push((font_slot, text_props(p, labels.font.as_ref())));
    }
    label_element(p, "dLbls", LABELS, read, owned, labels.deleted)
}

fn data_label(p: &str, label: &DataLabel) -> String {
    let read = label.source.as_deref().and_then(element);
    if let Some(node) = &read
        && read_label(node) == *label
    {
        return node.outer.to_owned();
    }
    let mut owned = label_switches(
        p,
        LABEL,
        label.deleted,
        label.position,
        [
            label.show_legend_key,
            label.show_value,
            label.show_category_name,
            label.show_series_name,
            label.show_percent,
        ],
    );
    owned.push((0, format!(r#"<{p}idx val="{}"/>"#, label.index)));
    owned.push((
        num_fmt_slot(LABEL),
        label_num_fmt(p, label.number_format.as_ref()),
    ));
    label_element(p, "dLbl", LABEL, read, owned, label.deleted)
}

/// Slot `c:numFmt` takes in the order of a label element.
fn num_fmt_slot(order: &[&[&str]]) -> usize {
    order
        .iter()
        .position(|names| names.contains(&"numFmt"))
        .unwrap_or(0)
}

/// `<c:numFmt>` of a label, empty when it has none of its own.
fn label_num_fmt(p: &str, format: Option<&(String, bool)>) -> String {
    format.map_or_else(String::new, |(code, linked)| {
        format!(
            r#"<{p}numFmt formatCode="{}" sourceLinked="{}"/>"#,
            escape(code),
            u8::from(*linked)
        )
    })
}

/// The chart's text properties: the element as read while the font says what
/// it said, one built from the model otherwise.
fn chart_text(p: &str, font: Option<&ChartFont>, read: &str) -> String {
    let node = element(read);
    match (font, node) {
        (None, _) => read.to_owned(),
        (Some(font), Some(node)) if read_chart_font(&node) == *font => read.to_owned(),
        (Some(font), node) => {
            if let Some(text) = node.and_then(|n| patched_text(&n, font)) {
                return text;
            }
            let mut attrs = String::new();
            if let Some(size) = font.size {
                let _ = write!(attrs, r#" sz="{:.0}""#, size * 100.0);
            }
            for (name, on) in [("b", font.bold), ("i", font.italic)] {
                if let Some(on) = on {
                    let _ = write!(attrs, r#" {name}="{}""#, u8::from(on));
                }
            }
            let color = font.color.as_ref().map_or_else(String::new, |c| {
                format!("<a:solidFill>{}</a:solidFill>", color_xml(c))
            });
            let latin = font.name.as_ref().map_or_else(String::new, |name| {
                format!(r#"<a:latin typeface="{}"/>"#, escape(name))
            });
            format!(
                r#"<{p}txPr xmlns:a="{MAIN_NS}"><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr{attrs}>{color}{latin}</a:defRPr></a:pPr></a:p></{p}txPr>"#
            )
        }
    }
}

/// A `c:txPr` as read with the default run properties of its first
/// paragraph set to `font`; the rest - the rotation, the other properties
/// of the run - stays. `None` when it has no `a:p/a:pPr/a:defRPr`, or
/// spells the drawing namespace with a prefix other than `a`.
fn patched_text(read: &Node<'_>, font: &ChartFont) -> Option<String> {
    let p = read.child("p")?;
    let ppr = p.child("pPr")?;
    let def = ppr.child("defRPr")?;
    if def.prefix != "a" {
        return None;
    }
    let start = read.inner_start + p.inner_start + ppr.inner_start + def.span.start;
    let end = start.checked_add(def.outer.len())?;
    let flag = |on: Option<bool>| on.map(|on| u8::from(on).to_string());
    let mut tag = set_attr(
        def.tag,
        "sz",
        font.size.map(|size| format!("{:.0}", size * 100.0)),
    );
    tag = set_attr(&tag, "b", flag(font.bold));
    tag = set_attr(&tag, "i", flag(font.italic));
    // The fill follows `a:ln`; the typeface goes before the East Asian and
    // complex script ones and what follows them.
    let mut kids: Vec<(&str, String)> = def
        .children()
        .into_iter()
        .filter(|k| {
            k.name != "latin"
                && !(k.name == "solidFill" || font.color.is_some() && FILLS.contains(&k.name))
        })
        .map(|k| (k.name, k.outer.to_owned()))
        .collect();
    if let Some(color) = &font.color {
        let at = usize::from(kids.first().is_some_and(|(n, _)| *n == "ln"));
        kids.insert(
            at,
            (
                "solidFill",
                format!("<a:solidFill>{}</a:solidFill>", color_xml(color)),
            ),
        );
    }
    if let Some(name) = &font.name {
        let after = [
            "ea",
            "cs",
            "sym",
            "hlinkClick",
            "hlinkMouseOver",
            "rtl",
            "extLst",
        ];
        let at = kids
            .iter()
            .position(|(n, _)| after.contains(n))
            .unwrap_or(kids.len());
        kids.insert(
            at,
            (
                "latin",
                format!(r#"<a:latin typeface="{}"/>"#, escape(name)),
            ),
        );
    }
    let body: String = kids.into_iter().map(|(_, text)| text).collect();
    let outer = read.outer;
    let base = read.span.start;
    let (start, end) = (start.checked_sub(base)?, end.checked_sub(base)?);
    Some(format!(
        "{}{tag}{body}</a:defRPr>{}",
        outer.get(..start)?,
        outer.get(end..)?
    ))
}

/// What a label element says through the model, as slots of `order`: the
/// position and the five `show*` switches, or only `delete` - the schema makes
/// hidden labels a choice against the rest.
fn label_switches(
    p: &str,
    order: &[&[&str]],
    deleted: bool,
    position: Option<LabelPosition>,
    shown: [bool; 5],
) -> Vec<(usize, String)> {
    let slot = |name: &str| order.iter().position(|n| n.contains(&name)).unwrap_or(0);
    let flag = |name: &str, on: bool| format!(r#"<{p}{name} val="{}"/>"#, u8::from(on));
    if deleted {
        return vec![(slot("delete"), flag("delete", true))];
    }
    let mut out = vec![
        (slot("delete"), String::new()),
        (
            slot("dLblPos"),
            position.map_or_else(String::new, |pos| {
                format!(r#"<{p}dLblPos val="{}"/>"#, pos.as_str())
            }),
        ),
    ];
    let names = [
        "showLegendKey",
        "showVal",
        "showCatName",
        "showSerName",
        "showPercent",
    ];
    out.extend(
        names
            .iter()
            .zip(shown)
            .map(|(n, on)| (slot(n), flag(n, on))),
    );
    out
}

/// A label element rebuilt from what was read, or made from `owned` alone.
/// Hidden labels drop everything between `delete` and the extensions.
fn label_element(
    p: &str,
    name: &str,
    order: &[&[&str]],
    read: Option<Node<'_>>,
    mut owned: Vec<(usize, String)>,
    deleted: bool,
) -> String {
    if let Some(node) = read {
        let last = order.len() - 1;
        return rebuild(
            &node,
            order,
            &owned,
            |slot| deleted && slot > 1 && slot < last,
            None,
        );
    }
    owned.sort_by_key(|(slot, _)| *slot);
    let body: String = owned.into_iter().map(|(_, text)| text).collect();
    format!("<{p}{name}>{body}</{p}{name}>")
}
