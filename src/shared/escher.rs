//! The Office drawing format (MS-ODRAW, "Escher") as BIFF8 carries it in
//! `MSODRAWINGGROUP` and `MSODRAWING`: records of an eight-byte header -
//! version and instance in one word, the type, the length - whose version
//! 0xF marks a container of further records.
//!
//! Only what pictures and form controls need is here: walking the records,
//! the property table of a shape, and the picture formats a blip holds.

use crate::model::image::ImageFormat;

/// The record header: version in the low four bits, instance in the rest.
pub(crate) fn header(version: u16, instance: u16, kind: u16, length: usize) -> [u8; 8] {
    let mut out = [0; 8];
    out[..2].copy_from_slice(&(version | instance << 4).to_le_bytes());
    out[2..4].copy_from_slice(&kind.to_le_bytes());
    out[4..].copy_from_slice(&u32::try_from(length).unwrap_or(u32::MAX).to_le_bytes());
    out
}

/// Every atom in a piece of drawing, depth first: its type, its instance and
/// its body, cut short where the data ends. Containers are stepped into, not
/// reported; a record split across BIFF records is seen as far as this piece
/// goes.
pub(crate) fn walk(data: &[u8], mut atom: impl FnMut(u16, u16, &[u8])) {
    let mut at = 0;
    while let Some(head) = data.get(at..at + 8) {
        let word = u16::from_le_bytes([head[0], head[1]]);
        let kind = u16::from_le_bytes([head[2], head[3]]);
        let length = u32::from_le_bytes([head[4], head[5], head[6], head[7]]) as usize;
        at += 8;
        if word & 0x0F == 0x0F {
            continue;
        }
        let end = at.saturating_add(length).min(data.len());
        atom(kind, word >> 4, &data[at..end]);
        at = at.saturating_add(length);
    }
}

/// The properties of an `OfficeArtFOPT`: each id (without its two flag bits)
/// with its value, and the bytes of a complex one, which follow the table in
/// the order of their properties.
pub(crate) fn properties(count: u16, body: &[u8]) -> Vec<(u16, u32, Option<&[u8]>)> {
    let table = usize::from(count) * 6;
    let mut extra = table;
    let mut out = Vec::new();
    for &[a, b, c, d, e, f] in body.get(..table).unwrap_or(&[]).as_chunks::<6>().0 {
        let id = u16::from_le_bytes([a, b]);
        let value = u32::from_le_bytes([c, d, e, f]);
        let complex = (id & 0x8000 != 0).then(|| {
            let end = extra.saturating_add(value as usize).min(body.len());
            let bytes = body.get(extra..end).unwrap_or(&[]);
            extra = end;
            bytes
        });
        out.push((id & 0x3FFF, value, complex));
    }
    out
}

/// A string property: UTF-16 with a closing nul.
pub(crate) fn wide_text(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|&c| u16::from_le_bytes(c))
        .take_while(|&u| u != 0)
        .collect();
    String::from_utf16_lossy(&units)
}

/// The image file a blip record holds, by the record's type and instance;
/// `None` for the metafiles, whose compressed form is not unpacked.
pub(crate) fn blip_file(kind: u16, instance: u16, body: &[u8]) -> Option<Vec<u8>> {
    // One digest of the picture, two when the instance is odd; then a tag byte.
    let skip = if instance & 1 == 1 { 33 } else { 17 };
    let data = body.get(skip..)?;
    match kind {
        0xF01D | 0xF01E | 0xF029 | 0xF02A => Some(data.to_vec()),
        0xF01F => Some(bitmap_file(data)),
        _ => None,
    }
}

/// A DIB as a `.bmp` file: the file header the blip leaves out, pointing past
/// the info header and the colour table.
fn bitmap_file(dib: &[u8]) -> Vec<u8> {
    let u32_at = |at: usize| {
        dib.get(at..at + 4)
            .map_or(0, |b| u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
    };
    let info = u32_at(0);
    let bits = dib
        .get(14..16)
        .map_or(0, |b| u16::from_le_bytes([b[0], b[1]]));
    let used = u32_at(32);
    let colours = if used != 0 {
        used
    } else if bits <= 8 {
        1 << bits
    } else {
        0
    };
    // BI_BITFIELDS after a plain info header: three masks.
    let masks = if info == 40 && u32_at(16) == 3 { 12 } else { 0 };
    let offset = 14 + info + colours * 4 + masks;
    let size = u32::try_from(dib.len() + 14).unwrap_or(u32::MAX);
    let mut out = Vec::with_capacity(dib.len() + 14);
    out.extend_from_slice(b"BM");
    out.extend_from_slice(&size.to_le_bytes());
    out.extend_from_slice(&[0; 4]);
    out.extend_from_slice(&offset.to_le_bytes());
    out.extend_from_slice(dib);
    out
}

/// How a picture is stored as a blip: the `FBSE` type, the blip record's
/// type and instance, and the bytes after its digest and tag. `None` for the
/// formats BIFF8 has no bitmap blip for (GIF, SVG, metafiles).
pub(crate) fn blip_of(format: ImageFormat, data: &[u8]) -> Option<(u8, u16, u16, &[u8])> {
    Some(match format {
        ImageFormat::Png => (6, 0xF01E, 0x6E0, data),
        ImageFormat::Jpeg => (5, 0xF01D, 0x46A, data),
        ImageFormat::Tiff => (0x11, 0xF029, 0x6E4, data),
        // A DIB is the file without its fourteen-byte header.
        ImageFormat::Bmp => (7, 0xF01F, 0x7A8, data.get(14..)?),
        _ => return None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_bitmap_gets_its_file_header_back() {
        // A 1x1 24-bit DIB: forty bytes of header, four of pixel.
        let mut dib = vec![0u8; 44];
        dib[0] = 40;
        dib[14] = 24;
        let file = bitmap_file(&dib);
        assert_eq!(&file[..2], b"BM");
        assert_eq!(
            u32::from_le_bytes([file[10], file[11], file[12], file[13]]),
            54
        );
        assert_eq!(
            blip_of(ImageFormat::Bmp, &file).map(|b| b.3.len()),
            Some(44)
        );
    }

    #[test]
    fn complex_properties_follow_the_table() {
        let mut body = Vec::new();
        body.extend_from_slice(&0x4104u16.to_le_bytes());
        body.extend_from_slice(&1u32.to_le_bytes());
        body.extend_from_slice(&0xC380u16.to_le_bytes());
        body.extend_from_slice(&4u32.to_le_bytes());
        body.extend_from_slice(&[b'A', 0, 0, 0]);
        let found = properties(2, &body);
        assert_eq!(found[0], (0x0104, 1, None));
        assert_eq!(found[1].0, 0x0380);
        assert_eq!(wide_text(found[1].2.unwrap_or_default()), "A");
    }
}
