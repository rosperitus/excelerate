//! The sheet background in BIFF8: a `BITMAP` record ([MS-XLS] 2.4.19,
//! `BkHim`) with a 24-bit device-independent bitmap, continued in
//! `CONTINUE` records where it does not fit in one.
//!
//! The bitmap opens with a `BITMAPCOREHEADER`, the way Excel and the other
//! writers of the format store it, and `LibreOffice` reads nothing else. A
//! background read from BMP or PNG is turned into one; a JPEG, GIF, TIFF or
//! a metafile background is left out, since the crate has no decoder for
//! them.

use crate::model::image::{Background, ImageFormat};
use std::io::Read as _;

/// The most pixels a background is turned into a bitmap with.
///
/// ponytail: 16 M pixels (48 MB of bitmap) bounds what an untrusted header
/// makes us allocate; a larger picture is left out. Lift it if a real
/// background needs more.
const MAX_PIXELS: u64 = 1 << 24;

/// A bitmap's pixels: blue, green, red, rows bottom-up, each padded to four
/// bytes - the pixel data of a 24-bit DIB.
struct Pixels {
    width: u16,
    height: u16,
    bgr: Vec<u8>,
}

/// Writes the `BITMAP` record of a background, nothing for one this module
/// cannot turn into a bitmap.
pub(super) fn write(background: &Background, out: &mut Vec<u8>) {
    let pixels = match background.format {
        ImageFormat::Bmp => from_bmp(&background.data),
        ImageFormat::Png => from_png(&background.data),
        _ => None,
    };
    let Some(pixels) = pixels else {
        return;
    };
    let Ok(lcb) = u32::try_from(12 + pixels.bgr.len()) else {
        return;
    };
    let mut data = Vec::with_capacity(20 + pixels.bgr.len());
    data.extend_from_slice(&0x0009u16.to_le_bytes()); // cf: a bitmap
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(&lcb.to_le_bytes());
    data.extend_from_slice(&12u32.to_le_bytes());
    data.extend_from_slice(&pixels.width.to_le_bytes());
    data.extend_from_slice(&pixels.height.to_le_bytes());
    data.extend_from_slice(&1u16.to_le_bytes());
    data.extend_from_slice(&24u16.to_le_bytes());
    data.extend_from_slice(&pixels.bgr);
    let mut chunks = data.chunks(super::xls::MAX_PAYLOAD);
    if let Some(first) = chunks.next() {
        super::xls::record(out, 0x00E9, first);
    }
    for chunk in chunks {
        super::xls::record(out, 0x003C, chunk);
    }
}

/// The bytes a 24-bit row of `width` pixels takes, padded to four.
fn stride(width: u16) -> usize {
    (usize::from(width) * 3).div_ceil(4) * 4
}

/// Width and height as a bitmap holds them, `None` past what fits or
/// [`MAX_PIXELS`].
fn size(width: u64, height: u64) -> Option<(u16, u16)> {
    let (w, h) = (u16::try_from(width).ok()?, u16::try_from(height).ok()?);
    (w > 0 && h > 0 && width * height <= MAX_PIXELS).then_some((w, h))
}

fn u16_le(data: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(data.get(at..at + 2)?.try_into().ok()?))
}

fn u32_le(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(data.get(at..at + 4)?.try_into().ok()?))
}

fn u32_be(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_be_bytes(data.get(at..at + 4)?.try_into().ok()?))
}

/// The pixels of an uncompressed 24- or 32-bit BMP file, bottom-up or
/// top-down, with any header; `None` for a palette or a compressed one.
fn from_bmp(data: &[u8]) -> Option<Pixels> {
    let offset = usize::try_from(u32_le(data, 10)?).ok()?;
    let header = u32_le(data, 14)?;
    let (width, height, bits, compression) = if header == 12 {
        let (w, h) = (u16_le(data, 18)?, u16_le(data, 20)?);
        (i64::from(w), i64::from(h), u16_le(data, 24)?, 0)
    } else if header >= 40 {
        let w = i64::from(u32_le(data, 18)?.cast_signed());
        let h = i64::from(u32_le(data, 22)?.cast_signed());
        (w, h, u16_le(data, 28)?, u32_le(data, 30)?)
    } else {
        return None;
    };
    if compression != 0 || !matches!(bits, 24 | 32) {
        return None;
    }
    let (w, h) = size(u64::try_from(width).ok()?, height.unsigned_abs())?;
    let depth = usize::from(bits / 8);
    let source = (usize::from(w) * depth).div_ceil(4) * 4;
    let rows = data.get(offset..offset.checked_add(source * usize::from(h))?)?;
    if bits == 24 && height > 0 {
        return Some(Pixels {
            width: w,
            height: h,
            bgr: rows.to_vec(),
        });
    }
    let mut bgr = Vec::with_capacity(stride(w) * usize::from(h));
    let lines: Box<dyn Iterator<Item = &[u8]>> = if height > 0 {
        Box::new(rows.chunks_exact(source))
    } else {
        Box::new(rows.chunks_exact(source).rev())
    };
    for line in lines {
        let start = bgr.len();
        for pixel in line.chunks_exact(depth).take(usize::from(w)) {
            bgr.extend_from_slice(pixel.get(..3)?);
        }
        bgr.resize(start + stride(w), 0);
    }
    Some(Pixels {
        width: w,
        height: h,
        bgr,
    })
}

/// The pixels of a PNG file, transparency laid over white as the sheet
/// shows it; `None` for an interlaced or broken one.
fn from_png(data: &[u8]) -> Option<Pixels> {
    let mut at = 8;
    let mut header = None;
    let mut palette: &[u8] = &[];
    let mut transparency: &[u8] = &[];
    let mut compressed = Vec::new();
    while let Some(length) = u32_be(data, at) {
        let length = usize::try_from(length).ok()?;
        let kind = data.get(at + 4..at + 8)?;
        let body = data.get(at + 8..(at + 8).checked_add(length)?)?;
        match kind {
            b"IHDR" => header = Some(body),
            b"PLTE" => palette = body,
            b"tRNS" => transparency = body,
            b"IDAT" => compressed.extend_from_slice(body),
            b"IEND" => break,
            _ => {}
        }
        at += 12 + length;
    }
    let header = header?;
    let (width, height) = size(u64::from(u32_be(header, 0)?), u64::from(u32_be(header, 4)?))?;
    let (depth, color, interlace) = (*header.get(8)?, *header.get(9)?, *header.get(12)?);
    let channels: usize = match color {
        0 | 3 => 1,
        4 => 2,
        2 => 3,
        6 => 4,
        _ => return None,
    };
    let valid = match color {
        0 => matches!(depth, 1 | 2 | 4 | 8 | 16),
        3 => matches!(depth, 1 | 2 | 4 | 8),
        _ => matches!(depth, 8 | 16),
    };
    if !valid || interlace != 0 {
        return None;
    }
    let bits = channels * usize::from(depth);
    let line = (usize::from(width) * bits).div_ceil(8);
    let expected = (line + 1) * usize::from(height);
    let mut raw = Vec::new();
    flate2::read::ZlibDecoder::new(compressed.as_slice())
        .take(u64::try_from(expected).ok()?)
        .read_to_end(&mut raw)
        .ok()?;
    if raw.len() != expected {
        return None;
    }
    // A filter looks back by a whole pixel, at least one byte.
    let rows = unfilter(&raw, line, bits.div_ceil(8))?;
    // Sample `i` of a row, scaled to eight bits; a palette index as it is.
    let sample = |row: &[u8], i: usize| -> u8 {
        match depth {
            8 => row[i],
            16 => row[2 * i],
            _ => {
                let bit = i * usize::from(depth);
                let max = (1u16 << depth) - 1;
                let shift = 8 - usize::from(depth) - bit % 8;
                let value = u16::from(row[bit / 8] >> shift) & max;
                let scaled = if color == 3 { value } else { value * 255 / max };
                u8::try_from(scaled).unwrap_or(0)
            }
        }
    };
    let mut bgr = Vec::with_capacity(stride(width) * usize::from(height));
    for row in rows.chunks_exact(line).rev() {
        let start = bgr.len();
        for x in 0..usize::from(width) {
            let at = x * channels;
            let one = |i: usize| sample(row, at + i);
            let [red, green, blue, alpha] = match color {
                0 => [one(0), one(0), one(0), 255],
                4 => [one(0), one(0), one(0), one(1)],
                2 => [one(0), one(1), one(2), 255],
                6 => [one(0), one(1), one(2), one(3)],
                _ => {
                    let index = usize::from(one(0));
                    let rgb = palette.get(index * 3..index * 3 + 3)?;
                    let opacity = transparency.get(index).copied().unwrap_or(255);
                    [rgb[0], rgb[1], rgb[2], opacity]
                }
            };
            bgr.extend([blue, green, red].map(|v| over_white(v, alpha)));
        }
        bgr.resize(start + stride(width), 0);
    }
    Some(Pixels { width, height, bgr })
}

/// The rows of a non-interlaced PNG image with their filters undone: `raw`
/// is a filter byte and `line` bytes for each row, `step` the bytes of a
/// pixel.
fn unfilter(raw: &[u8], line: usize, step: usize) -> Option<Vec<u8>> {
    let mut rows = vec![0u8; raw.len() / (line + 1) * line];
    for (y, input) in raw.chunks_exact(line + 1).enumerate() {
        let (done, rest) = rows.split_at_mut(y * line);
        let above = done
            .get(done.len().saturating_sub(line)..)
            .filter(|_| y > 0);
        let current = &mut rest[..line];
        for x in 0..line {
            let left = if x >= step { current[x - step] } else { 0 };
            let up = above.map_or(0, |p| p[x]);
            let corner = if x >= step {
                above.map_or(0, |p| p[x - step])
            } else {
                0
            };
            let predicted = match input[0] {
                0 => 0,
                1 => left,
                2 => up,
                3 => u8::midpoint(left, up),
                4 => paeth(left, up, corner),
                _ => return None,
            };
            current[x] = input[x + 1].wrapping_add(predicted);
        }
    }
    Some(rows)
}

fn paeth(a: u8, b: u8, c: u8) -> u8 {
    let (ia, ib, ic) = (i16::from(a), i16::from(b), i16::from(c));
    let p = ia + ib - ic;
    let (pa, pb, pc) = ((p - ia).abs(), (p - ib).abs(), (p - ic).abs());
    if pa <= pb && pa <= pc {
        a
    } else if pb <= pc {
        b
    } else {
        c
    }
}

/// A channel of a pixel with this alpha laid over white.
fn over_white(value: u8, alpha: u8) -> u8 {
    let (v, a) = (u32::from(value), u32::from(alpha));
    u8::try_from((v * a + 255 * (255 - a) + 127) / 255).unwrap_or(255)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write as _;

    /// A PNG of the given header fields and filtered rows.
    fn png(
        width: u32,
        height: u32,
        depth: u8,
        color: u8,
        extra: &[(&[u8; 4], &[u8])],
        rows: &[u8],
    ) -> Vec<u8> {
        let chunk = |out: &mut Vec<u8>, kind: &[u8; 4], body: &[u8]| {
            out.extend_from_slice(&u32::try_from(body.len()).unwrap().to_be_bytes());
            out.extend_from_slice(kind);
            out.extend_from_slice(body);
            out.extend_from_slice(&[0; 4]); // the CRC, which the reader skips
        };
        let mut out = b"\x89PNG\r\n\x1a\n".to_vec();
        let mut ihdr = Vec::new();
        ihdr.extend_from_slice(&width.to_be_bytes());
        ihdr.extend_from_slice(&height.to_be_bytes());
        ihdr.extend_from_slice(&[depth, color, 0, 0, 0]);
        chunk(&mut out, b"IHDR", &ihdr);
        for (kind, body) in extra {
            chunk(&mut out, kind, body);
        }
        let mut z = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
        z.write_all(rows).unwrap();
        chunk(&mut out, b"IDAT", &z.finish().unwrap());
        chunk(&mut out, b"IEND", &[]);
        out
    }

    #[test]
    fn png_rows_are_unfiltered_and_turned_bottom_up() {
        // 2 x 2 RGB: the first row unfiltered, the second "up" (deltas).
        let rows = [0, 10, 20, 30, 40, 50, 60, 2, 1, 1, 1, 2, 2, 2];
        let got = from_png(&png(2, 2, 8, 2, &[], &rows)).unwrap();
        assert_eq!((got.width, got.height), (2, 2));
        // Bottom row first, blue-green-red, padded to eight bytes.
        assert_eq!(
            got.bgr,
            [31, 21, 11, 62, 52, 42, 0, 0, 30, 20, 10, 60, 50, 40, 0, 0]
        );
    }

    #[test]
    fn png_palette_and_transparency_lay_over_white() {
        // 1-bit palette: black, and red fully transparent.
        let got = from_png(&png(
            2,
            1,
            1,
            3,
            &[(b"PLTE", &[0, 0, 0, 255, 0, 0]), (b"tRNS", &[255, 0])],
            &[0, 0b0100_0000],
        ))
        .unwrap();
        assert_eq!(got.bgr, [0, 0, 0, 255, 255, 255, 0, 0]);
        // Paeth on RGBA, half-transparent black.
        let got = from_png(&png(1, 1, 8, 6, &[], &[4, 0, 0, 0, 128])).unwrap();
        assert_eq!(got.bgr, [127, 127, 127, 0]);
    }

    #[test]
    fn a_broken_or_oversized_png_is_left_out() {
        let rows = [0, 1, 2, 3];
        let good = png(1, 1, 8, 2, &[], &rows);
        assert!(from_png(&good).is_some());
        assert!(from_png(&good[..good.len() - 20]).is_none());
        // A header claiming 65 535 x 65 535 pixels allocates nothing.
        assert!(from_png(&png(0xFFFF, 0xFFFF, 8, 2, &[], &rows)).is_none());
        // Interlaced.
        let mut interlaced = good;
        interlaced[28] = 1;
        assert!(from_png(&interlaced).is_none());
    }

    #[test]
    fn a_top_down_32_bit_bmp_becomes_bottom_up_24_bit() {
        let mut bmp = b"BM".to_vec();
        bmp.extend_from_slice(&[0; 8]);
        bmp.extend_from_slice(&54u32.to_le_bytes());
        bmp.extend_from_slice(&40u32.to_le_bytes());
        bmp.extend_from_slice(&1i32.to_le_bytes());
        bmp.extend_from_slice(&(-2i32).to_le_bytes());
        bmp.extend_from_slice(&1u16.to_le_bytes());
        bmp.extend_from_slice(&32u16.to_le_bytes());
        bmp.extend_from_slice(&[0; 24]);
        bmp.extend_from_slice(&[1, 2, 3, 255, 4, 5, 6, 255]);
        let got = from_bmp(&bmp).unwrap();
        assert_eq!(got.bgr, [4, 5, 6, 0, 1, 2, 3, 0]);
        // An 8-bit palette bitmap is not one this module converts.
        bmp[28] = 8;
        assert!(from_bmp(&bmp).is_none());
    }
}
