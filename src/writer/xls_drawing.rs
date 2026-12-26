//! Pictures and form controls in BIFF8.
//!
//! A drawn object is two things in the stream. Its shape - kind, anchor,
//! properties - is a piece of the sheet's Office drawing in `MSODRAWING`;
//! what Excel does with it is the `OBJ` record that follows: a picture, a
//! check box linked to a cell. A caption adds a text box atom to the shape and
//! a `TXO` with the characters. The pictures themselves sit once in the
//! workbook's store, `MSODRAWINGGROUP`, and a shape names one by its place.
//!
//! The layout copies what Excel writes: `tests/corpus/foreign/picture.xls`
//! for pictures, MS-XLS for the controls (no workbook of Excel's with check
//! boxes or lists was at hand).

use super::comment::{column_pixels, row_pixels};
use super::control::pixel_anchor;
use super::xls_formula::{self, Compiled, Links, Place};
use crate::model::control::{CheckState, ControlKind, FormControl};
use crate::model::{DrawingRef, Spreadsheet, Worksheet};
use crate::shared::escher::{blip_of, header};
use std::collections::HashMap;

/// Shape ids in one cluster. A drawing with more shapes takes several
/// clusters in a row.
const CLUSTER: usize = 1024;

/// Objects a sheet holds at most: the object id in `ftCmo` is 16 bits.
///
/// ponytail: a sheet with more drawn objects loses the rest; nothing short
/// of a second id space would lift it, and BIFF8 has none.
const MAX_OBJECTS: usize = 0xFFFF;

/// The most a BIFF8 record carries.
const MAX_PAYLOAD: usize = 8224;

/// The drawn objects of the workbook, worked out before anything is written.
#[derive(Default)]
pub(super) struct Art {
    /// The distinct pictures: the sheet and image that first showed each,
    /// with its store entry's fields. A shape names one by its place, from 1.
    store: Vec<(usize, usize)>,
    /// The objects of each sheet, by sheet index.
    sheets: Vec<Vec<Object>>,
}

/// One drawn object of a sheet.
enum Object {
    /// The image at this index of the sheet, showing this store entry.
    Picture { image: usize, pib: u32 },
    /// The control at this index of the sheet, with its links compiled and
    /// the font index of its caption.
    Control {
        control: usize,
        link: Option<Compiled>,
        range: Option<Compiled>,
        font: u16,
    },
}

impl Art {
    /// Collects the pictures and controls BIFF8 can hold. `font` gives a
    /// caption's font its index in the font table.
    pub(super) fn plan(
        book: &Spreadsheet,
        links: &mut Links,
        mut font: impl FnMut(&crate::style::Font) -> u16,
    ) -> Self {
        let mut art = Self::default();
        let mut known: HashMap<&[u8], u32> = HashMap::new();
        for (index, sheet) in book.sheets().iter().enumerate() {
            let mut objects = Vec::new();
            // Pictures back to front as the model stacks them; BIFF8 stacks
            // shapes in the order of the drawing. Controls go on top.
            let pictures = sheet
                .drawings_in_order()
                .into_iter()
                .filter_map(|r| match r {
                    DrawingRef::Image(i) => Some(i),
                    _ => None,
                });
            for (i, image) in pictures.filter_map(|i| Some((i, sheet.images.get(i)?))) {
                if blip_of(image.format, &image.data).is_none() {
                    continue;
                }
                let next = u32::try_from(art.store.len() + 1).unwrap_or(u32::MAX);
                let pib = *known.entry(&image.data).or_insert_with(|| {
                    art.store.push((index, i));
                    next
                });
                objects.push(Object::Picture { image: i, pib });
            }
            for (i, control) in sheet.controls.iter().enumerate() {
                let compile = |text: &Option<String>, links: &mut Links| {
                    let expr = crate::formula::parser::parse(text.as_deref()?).ok()?;
                    xls_formula::compile_reference(&expr, Place::Cell(index), links)
                };
                objects.push(Object::Control {
                    control: i,
                    link: compile(&control.linked_cell, links),
                    range: compile(&control.input_range, links),
                    font: control.font.as_ref().map_or(0, &mut font),
                });
            }
            objects.truncate(MAX_OBJECTS);
            art.sheets.push(objects);
        }
        art
    }

    /// `MSODRAWINGGROUP`, with `CONTINUE` for what does not fit: the drawing
    /// settings - one id cluster per sheet with objects - and the pictures.
    /// Nothing when no sheet draws anything.
    pub(super) fn group(&self, book: &Spreadsheet, out: &mut Vec<u8>) {
        // Each drawing's shapes, its group included.
        let drawings: Vec<usize> = self
            .sheets
            .iter()
            .map(Vec::len)
            .filter(|&n| n > 0)
            .map(|n| n + 1)
            .collect();
        if drawings.is_empty() {
            return;
        }
        // One FIDCL per cluster: its drawing and the ids it uses.
        let mut clusters = Vec::new();
        for (dg, &shapes) in drawings.iter().enumerate() {
            for used in (0..shapes).step_by(CLUSTER) {
                clusters.push((dg + 1, (shapes - used).min(CLUSTER)));
            }
        }
        let saved: usize = drawings.iter().sum();
        let last = clusters.last().map_or(0, |&(_, used)| used);
        let mut dgg = Vec::new();
        dgg.extend_from_slice(&u32_of(clusters.len() * CLUSTER + last).to_le_bytes());
        dgg.extend_from_slice(&u32_of(clusters.len() + 1).to_le_bytes());
        dgg.extend_from_slice(&u32_of(saved).to_le_bytes());
        dgg.extend_from_slice(&u32_of(drawings.len()).to_le_bytes());
        for (dg, used) in clusters {
            dgg.extend_from_slice(&u32_of(dg).to_le_bytes());
            dgg.extend_from_slice(&u32_of(used).to_le_bytes());
        }
        let mut body = Vec::new();
        body.extend_from_slice(&header(0, 0, 0xF006, dgg.len()));
        body.extend_from_slice(&dgg);

        let mut store = Vec::new();
        for (entry, &(sheet, image)) in self.store.iter().enumerate() {
            let Some(image) = book.sheet(sheet).and_then(|s| s.images.get(image)) else {
                continue;
            };
            let Some((bt, kind, instance, bytes)) = blip_of(image.format, &image.data) else {
                continue;
            };
            let uid = digest(&image.data);
            let mut blip = Vec::with_capacity(bytes.len() + 25);
            blip.extend_from_slice(&header(0, instance, kind, bytes.len() + 17));
            blip.extend_from_slice(&uid);
            blip.push(0xFF);
            blip.extend_from_slice(bytes);
            let uses = self
                .sheets
                .iter()
                .flatten()
                .filter(|o| matches!(o, Object::Picture { pib, .. } if *pib as usize == entry + 1))
                .count();
            let mut fbse = vec![bt, bt];
            fbse.extend_from_slice(&uid);
            fbse.extend_from_slice(&0x00FFu16.to_le_bytes());
            fbse.extend_from_slice(&u32_of(blip.len()).to_le_bytes());
            fbse.extend_from_slice(&u32_of(uses).to_le_bytes());
            fbse.extend_from_slice(&[0; 8]);
            store.extend_from_slice(&header(2, u16::from(bt), 0xF007, fbse.len() + blip.len()));
            store.extend_from_slice(&fbse);
            store.extend_from_slice(&blip);
        }
        if !store.is_empty() {
            let count = u16::try_from(self.store.len()).unwrap_or(u16::MAX);
            body.extend_from_slice(&header(0xF, count, 0xF001, store.len()));
            body.extend_from_slice(&store);
        }
        let mut data = header(0xF, 0, 0xF000, body.len()).to_vec();
        data.extend_from_slice(&body);
        let mut chunks = data.chunks(MAX_PAYLOAD);
        if let Some(first) = chunks.next() {
            super::xls::record(out, 0x00EB, first);
        }
        for chunk in chunks {
            super::xls::record(out, 0x003C, chunk);
        }
    }

    /// The drawing of one sheet: `MSODRAWING`, `OBJ` and `TXO` records, in
    /// the order Excel reads them. Nothing for a sheet without objects.
    pub(super) fn sheet(&self, index: usize, sheet: &Worksheet, out: &mut Vec<u8>) {
        let Some(objects) = self.sheets.get(index).filter(|o| !o.is_empty()) else {
            return;
        };
        let before = self.sheets[..index].iter().filter(|o| !o.is_empty());
        let dg = before.clone().count() + 1;
        // The drawing's clusters follow those of the drawings before it,
        // numbered from 1; shape `i`, the group being 0, has id `i` counted
        // on from the first of them.
        let first_cluster: usize = before.map(|o| (o.len() + CLUSTER) / CLUSTER).sum::<usize>() + 1;
        let first_id = first_cluster * CLUSTER;

        let radios: Vec<usize> = objects
            .iter()
            .enumerate()
            .filter(|(_, o)| matches!(o, Object::Control { control, .. } if sheet.controls[*control].kind == ControlKind::OptionButton))
            .map(|(i, _)| i + 1)
            .collect();

        let mut pieces = Vec::new();
        for (i, object) in objects.iter().enumerate() {
            let id = i + 1;
            let spid = first_id + id;
            let piece = match object {
                Object::Picture { image, pib } => {
                    let image = &sheet.images[*image];
                    picture(spid, id, *pib, image, sheet)
                }
                Object::Control {
                    control,
                    link,
                    range,
                    font,
                } => {
                    let control = &sheet.controls[*control];
                    let next = radios
                        .iter()
                        .position(|&r| r == id)
                        .map(|p| (radios[(p + 1) % radios.len()], p == 0));
                    form_control(
                        spid,
                        id,
                        control,
                        link.as_ref(),
                        range.as_ref(),
                        *font,
                        next,
                        sheet,
                    )
                }
            };
            pieces.push(piece);
        }

        // The group every shape sits in, which the drawing opens with.
        let mut group = Vec::new();
        group.extend_from_slice(&header(1, 0, 0xF009, 16));
        group.extend_from_slice(&[0; 16]);
        group.extend_from_slice(&header(2, 0, 0xF00A, 8));
        group.extend_from_slice(&u32_of(first_id).to_le_bytes());
        group.extend_from_slice(&0x0005u32.to_le_bytes());
        let mut group_shape = header(0xF, 0, 0xF004, group.len()).to_vec();
        group_shape.extend_from_slice(&group);

        let shapes: usize = pieces.iter().map(Piece::shape_length).sum();
        let tree = group_shape.len() + shapes;
        let mut head = Vec::new();
        head.extend_from_slice(&header(0xF, 0, 0xF002, 16 + 8 + tree));
        head.extend_from_slice(&header(0, u16::try_from(dg).unwrap_or(0), 0xF008, 8));
        head.extend_from_slice(&u32_of(objects.len() + 1).to_le_bytes());
        head.extend_from_slice(&u32_of(first_id + objects.len()).to_le_bytes());
        head.extend_from_slice(&header(0xF, 0, 0xF003, tree));
        head.extend_from_slice(&group_shape);

        for (i, piece) in pieces.into_iter().enumerate() {
            let mut drawing = if i == 0 {
                std::mem::take(&mut head)
            } else {
                Vec::new()
            };
            drawing.extend_from_slice(&piece.shape);
            super::xls::record(out, 0x00EC, &drawing);
            super::xls::record(out, 0x005D, &piece.obj);
            if let Some((txo, text, runs)) = piece.caption {
                super::xls::record(out, 0x00EC, &header(0, 0, 0xF00D, 0));
                super::xls::record(out, 0x01B6, &txo);
                super::xls::record(out, 0x003C, &text);
                super::xls::record(out, 0x003C, &runs);
            }
        }
    }
}

/// One object's records: its shape container (without the text box atom,
/// which goes in a record of its own), its `OBJ`, and its caption.
struct Piece {
    shape: Vec<u8>,
    obj: Vec<u8>,
    caption: Option<(Vec<u8>, Vec<u8>, Vec<u8>)>,
}

impl Piece {
    /// What the shape adds to the drawing's length: its container and the
    /// text box atom that belongs to it.
    fn shape_length(&self) -> usize {
        self.shape.len() + if self.caption.is_some() { 8 } else { 0 }
    }
}

fn u32_of(n: usize) -> u32 {
    u32::try_from(n).unwrap_or(u32::MAX)
}

/// The sixteen bytes a store entry is known by. Excel takes MD4; any digest
/// that tells pictures apart serves.
fn digest(data: &[u8]) -> [u8; 16] {
    use sha1::Digest;
    let hash = sha1::Sha1::digest(data);
    core::array::from_fn(|i| hash[i])
}

/// A shape container: the shape record, its properties, its anchor and the
/// client data atom, plus room counted for a text box when it has one.
fn shape(
    kind: u16,
    spid: usize,
    properties: &[(u16, u32)],
    names: &[(u16, &str)],
    (flags, place): (u16, [u16; 8]),
    text: bool,
) -> Vec<u8> {
    let mut table = Vec::new();
    let mut complex = Vec::new();
    let mut all: Vec<(u16, u32, Option<Vec<u8>>)> =
        properties.iter().map(|&(id, v)| (id, v, None)).collect();
    for &(id, text) in names {
        if text.is_empty() {
            continue;
        }
        let mut bytes: Vec<u8> = text
            .encode_utf16()
            .chain([0])
            .flat_map(u16::to_le_bytes)
            .collect();
        bytes.truncate(0xFFFF);
        all.push((id | 0x8000, u32_of(bytes.len()), Some(bytes)));
    }
    all.sort_by_key(|p| p.0 & 0x3FFF);
    for (id, value, bytes) in &all {
        table.extend_from_slice(&id.to_le_bytes());
        table.extend_from_slice(&value.to_le_bytes());
        if let Some(bytes) = bytes {
            complex.extend_from_slice(bytes);
        }
    }
    let count = u16::try_from(all.len()).unwrap_or(0);
    let mut body = Vec::new();
    body.extend_from_slice(&header(2, kind, 0xF00A, 8));
    body.extend_from_slice(&u32_of(spid).to_le_bytes());
    // fHaveAnchor and fHaveSpt.
    body.extend_from_slice(&0x0A00u32.to_le_bytes());
    body.extend_from_slice(&header(3, count, 0xF00B, table.len() + complex.len()));
    body.extend_from_slice(&table);
    body.extend_from_slice(&complex);
    body.extend_from_slice(&header(0, 0, 0xF010, 18));
    body.extend_from_slice(&flags.to_le_bytes());
    for n in place {
        body.extend_from_slice(&n.to_le_bytes());
    }
    body.extend_from_slice(&header(0, 0, 0xF011, 0));
    let text_box = if text { 8 } else { 0 };
    let mut out = header(0xF, 0, 0xF004, body.len() + text_box).to_vec();
    out.extend_from_slice(&body);
    out
}

/// The anchor in BIFF units: column, 1024ths of it, row, 256ths of it, for
/// each corner. `None` past the edge of a BIFF8 sheet, which puts the object
/// at `A1`.
fn biff_place(sheet: &Worksheet, anchor: crate::model::chart::Anchor) -> Option<[u16; 8]> {
    let [c1, x1, r1, y1, c2, x2, r2, y2] = pixel_anchor(sheet, anchor);
    let part = |pixels: u32, whole: u32, units: u32| {
        if whole == 0 {
            0
        } else {
            u16::try_from(
                ((u64::from(pixels) * u64::from(units) + u64::from(whole) / 2) / u64::from(whole))
                    .min(u64::from(units - 1)),
            )
            .unwrap_or(0)
        }
    };
    let col = |c: u32| u16::try_from(c).ok().filter(|&c| c < 256);
    let row = |r: u32| u16::try_from(r).ok();
    Some([
        col(c1)?,
        part(x1, column_pixels(sheet, c1), 1024),
        row(r1)?,
        part(y1, row_pixels(sheet, r1), 256),
        col(c2)?,
        part(x2, column_pixels(sheet, c2), 1024),
        row(r2)?,
        part(y2, row_pixels(sheet, r2), 256),
    ])
}

/// `ftCmo`, the common part of every `OBJ`.
fn common(kind: u16, id: usize, flags: u16) -> Vec<u8> {
    let mut out = vec![0x15, 0x00, 0x12, 0x00];
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&u16::try_from(id).unwrap_or(0).to_le_bytes());
    out.extend_from_slice(&flags.to_le_bytes());
    out.extend_from_slice(&[0; 12]);
    out
}

/// A subrecord of `OBJ`: its type, its length, its body.
fn sub(out: &mut Vec<u8>, ft: u16, body: &[u8]) {
    out.extend_from_slice(&ft.to_le_bytes());
    out.extend_from_slice(&u16::try_from(body.len()).unwrap_or(0).to_le_bytes());
    out.extend_from_slice(body);
}

/// An `ObjFmla`: the length, the token count, four unused bytes, the tokens,
/// and a byte of padding to an even length.
fn object_formula(compiled: &Compiled) -> Vec<u8> {
    let mut formula = u16::try_from(compiled.tokens.len())
        .unwrap_or(0)
        .to_le_bytes()
        .to_vec();
    formula.extend_from_slice(&[0; 4]);
    formula.extend_from_slice(&compiled.tokens);
    if formula.len() % 2 == 1 {
        formula.push(0);
    }
    formula
}

fn picture(
    spid: usize,
    id: usize,
    pib: u32,
    image: &crate::model::image::Image,
    sheet: &Worksheet,
) -> Piece {
    // The properties Excel gives a picture, with its place in the store.
    let properties = [
        (0x007F, 0x01FB_0080),
        (0x4104, pib),
        (0x013F, 0x0006_0000),
        (0x01BF, 0x0010_0000),
        (0x01FF, 0x0008_0000),
        (0x033F, 0x0018_0010),
        // `fUsefHidden` with `fHidden` (bit 1) when the picture is hidden.
        (0x03BF, 0x0002_0000 | if image.hidden { 0x2 } else { 0 }),
    ];
    let names = [
        (0x0380, image.name.as_str()),
        (0x0381, image.description.as_str()),
    ];
    let place = (0x0002, biff_place(sheet, image.anchor).unwrap_or_default());
    let mut obj = common(0x08, id, 0x6011);
    sub(&mut obj, 0x07, &0xFFFFu16.to_le_bytes());
    sub(&mut obj, 0x08, &0x0001u16.to_le_bytes());
    obj.extend_from_slice(&[0; 4]);
    Piece {
        shape: shape(75, spid, &properties, &names, place, false),
        obj,
        caption: None,
    }
}

/// A form control. `radio` is, for an option button, the id of the next one
/// in its group and whether it is the first: the buttons of a sheet form one
/// ring.
#[expect(
    clippy::too_many_arguments,
    reason = "one call site, each argument a different part"
)]
fn form_control(
    spid: usize,
    id: usize,
    control: &FormControl,
    link: Option<&Compiled>,
    range: Option<&Compiled>,
    font: u16,
    radio: Option<(usize, bool)>,
    sheet: &Worksheet,
) -> Piece {
    let kind = control.kind;
    let (ot, flags) = match kind {
        ControlKind::Label => (0x0E, 0x2011),
        ControlKind::Button => (0x07, 0x4001),
        ControlKind::CheckBox => (0x0B, 0x2011),
        ControlKind::OptionButton => (0x0C, 0x2011),
        ControlKind::Spinner => (0x10, 0x2011),
        ControlKind::ScrollBar => (0x11, 0x2011),
        ControlKind::ListBox => (0x12, 0x2011),
        ControlKind::GroupBox => (0x13, 0x2011),
        _ => (0x14, 0x2011),
    };
    let mut obj = common(ot, id, flags);
    let checked = match control.checked {
        Some(CheckState::Checked) => 1u16,
        Some(CheckState::Mixed) => 2,
        _ => 0,
    };
    match kind {
        ControlKind::CheckBox | ControlKind::OptionButton => {
            // ftCbls: the state first, as Excel and LibreOffice read it.
            let mut cbls = checked.to_le_bytes().to_vec();
            cbls.resize(12, 0);
            sub(&mut obj, 0x0A, &cbls);
            let (next, first) = radio.unwrap_or((0, false));
            if kind == ControlKind::OptionButton {
                let mut rbo = vec![0; 4];
                rbo.extend_from_slice(&u16::from(first).to_le_bytes());
                sub(&mut obj, 0x0B, &rbo);
            }
            if let Some(link) = link {
                sub(&mut obj, 0x14, &object_formula(link));
            }
            let mut data = checked.to_le_bytes().to_vec();
            data.resize(8, 0);
            sub(&mut obj, 0x12, &data);
            if kind == ControlKind::OptionButton {
                let mut data = u16::try_from(next).unwrap_or(0).to_le_bytes().to_vec();
                data.extend_from_slice(&u16::from(first).to_le_bytes());
                sub(&mut obj, 0x11, &data);
            }
        }
        ControlKind::Spinner
        | ControlKind::ScrollBar
        | ControlKind::ListBox
        | ControlKind::ComboBox => scroll_and_list(&mut obj, control, link, range, sheet),
        ControlKind::GroupBox => sub(&mut obj, 0x0F, &[0; 6]),
        _ => {}
    }
    obj.extend_from_slice(&[0; 4]);

    let caption = control
        .text
        .as_deref()
        .map(|text| caption(kind, text, font));

    let (_, label) = kind.names();
    let name = format!("{label} {id}");
    let properties = [
        (0x007F, 0x0104_0104),
        (0x00BF, 0x0008_0008),
        (0x01BF, 0x0010_0000),
        (0x01FF, 0x0008_0000),
        (0x03BF, 0x0002_0000),
    ];
    let place = (
        0x0001,
        biff_place(sheet, control.anchor).unwrap_or_default(),
    );
    Piece {
        shape: shape(
            201,
            spid,
            &properties,
            &[(0x0380, name.as_str())],
            place,
            caption.is_some(),
        ),
        obj,
        caption,
    }
}

/// The scrolling part of a spinner, a scroll bar or a list (`ftSbs`), the
/// cell link, and for a list the source range and how it shows
/// (`ftLbsData`).
fn scroll_and_list(
    obj: &mut Vec<u8>,
    control: &FormControl,
    link: Option<&Compiled>,
    range: Option<&Compiled>,
    sheet: &Worksheet,
) {
    let kind = control.kind;
    let values = control.scroll.unwrap_or_default();
    let small = |n: i32| {
        i16::try_from(n.clamp(-30_000, 30_000))
            .unwrap_or(0)
            .to_le_bytes()
    };
    let mut sbs = vec![0; 4];
    let list = matches!(kind, ControlKind::ListBox | ControlKind::ComboBox);
    let (value, min, max, step, page) = if list {
        (0, 0, 0, 1, 5)
    } else {
        (
            values.value,
            values.min,
            values.max,
            values.step.max(1),
            values.page.max(1),
        )
    };
    for n in [value, min, max, step, page] {
        sbs.extend_from_slice(&small(n));
    }
    let [c1, _, r1, _, c2, _, r2, _] = pixel_anchor(sheet, control.anchor);
    let horizontal = u16::from(!list && c2.saturating_sub(c1) > r2.saturating_sub(r1));
    sbs.extend_from_slice(&horizontal.to_le_bytes());
    sbs.extend_from_slice(&16u16.to_le_bytes());
    sbs.extend_from_slice(&u16::from(!list).to_le_bytes());
    sub(obj, 0x0C, &sbs);
    if let Some(link) = link {
        sub(obj, 0x0E, &object_formula(link));
    }
    if !list {
        return;
    }
    let mut lbs = Vec::new();
    lbs.extend_from_slice(&0x1FEEu16.to_le_bytes());
    let formula = range.map_or_else(|| vec![0; 6], object_formula);
    lbs.extend_from_slice(&u16::try_from(formula.len()).unwrap_or(0).to_le_bytes());
    lbs.extend_from_slice(&formula);
    let lines = range_rows(control.input_range.as_deref());
    lbs.extend_from_slice(&lines.to_le_bytes());
    lbs.extend_from_slice(&0u16.to_le_bytes()); // nothing selected
    lbs.extend_from_slice(&0u16.to_le_bytes()); // flags: 3-D, single selection
    lbs.extend_from_slice(&0u16.to_le_bytes()); // no edit box
    if kind == ControlKind::ComboBox {
        // Drop-down style, eight lines when dropped, no minimum width, an
        // empty edit text, a byte to even the length.
        lbs.extend_from_slice(&0u16.to_le_bytes());
        lbs.extend_from_slice(&8u16.to_le_bytes());
        lbs.extend_from_slice(&0u16.to_le_bytes());
        lbs.extend_from_slice(&[0, 0, 0, 0]);
    }
    // ftLbsData carries its own length scheme, not the usual one.
    obj.extend_from_slice(&0x13u16.to_le_bytes());
    obj.extend_from_slice(&lbs);
}

/// A caption's `TXO`, its characters and its one formatting run.
fn caption(kind: ControlKind, text: &str, font: u16) -> (Vec<u8>, Vec<u8>, Vec<u8>) {
    let units: Vec<u16> = text.encode_utf16().take(4000).collect();
    let count = u16::try_from(units.len()).unwrap_or(0);
    let (horizontal, vertical) = match kind {
        ControlKind::Button => (2u16, 2u16),
        ControlKind::GroupBox => (1, 1),
        _ => (1, 2),
    };
    let mut txo = (horizontal << 1 | vertical << 4 | 0x0200)
        .to_le_bytes()
        .to_vec();
    txo.extend_from_slice(&[0; 8]);
    txo.extend_from_slice(&count.to_le_bytes());
    txo.extend_from_slice(&16u16.to_le_bytes());
    txo.extend_from_slice(&font.to_le_bytes());
    txo.extend_from_slice(&[0; 2]);
    let mut chars = vec![1];
    chars.extend(units.iter().flat_map(|u| u.to_le_bytes()));
    let mut runs = vec![0, 0];
    runs.extend_from_slice(&font.to_le_bytes());
    runs.extend_from_slice(&[0; 4]);
    runs.extend_from_slice(&count.to_le_bytes());
    runs.extend_from_slice(&[0; 6]);
    (txo, chars, runs)
}

/// How many rows a list's source range spans, for the number of lines it
/// starts with; Excel refills the list from the range when it opens.
fn range_rows(range: Option<&str>) -> u16 {
    let Some(range) = range else { return 0 };
    let cells = range.rsplit('!').next().unwrap_or(range).replace('$', "");
    crate::coordinate::Range::parse(&cells)
        .ok()
        .and_then(|r| u16::try_from(r.end.row.index() - r.start.row.index() + 1).ok())
        .unwrap_or(0)
}
