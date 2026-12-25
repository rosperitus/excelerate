//! Builds the xls workbooks that ask Excel whether it takes the pictures and
//! form controls this crate writes into BIFF8, one question per file, so a
//! refusal or a crash names its cause.
//!
//! `cargo run --release --example probe_xls_drawing -- /tmp/probe-xls`
//!
//! Open each file in Excel. Note whether it opens without a repair prompt and
//! what it draws, then save it as xls under a new name, which this crate reads
//! back to see what Excel kept.

use excelerate::coordinate::{CellRef, Col, Row};
use excelerate::model::chart::{Anchor, Marker};
use excelerate::model::control::{CheckState, ControlKind, FormControl, ScrollValues};
use excelerate::model::image::Image;
use excelerate::model::{CellValue, Spreadsheet};
use excelerate::writer::write_xls;

type Fallible = Result<(), Box<dyn std::error::Error>>;

fn main() -> Fallible {
    let dir = std::env::args()
        .nth(1)
        .unwrap_or_else(|| "probe-xls".to_owned());
    std::fs::create_dir_all(&dir)?;
    pictures(&dir)?;
    many_pictures(&dir)?;
    check_and_button(&dir)?;
    lists(&dir)?;
    options(&dir)?;
    println!("Файлы лежат в {dir}");
    Ok(())
}

/// From column `c1`, row `r1` to column `c2`, row `r2`, counted from 0.
fn span(c1: u32, r1: u32, c2: u32, r2: u32) -> Anchor {
    let marker = |c, r| Marker {
        col: Col::new(c).unwrap_or_default(),
        col_offset: 0,
        row: Row::new(r).unwrap_or_default(),
        row_offset: 0,
    };
    Anchor::TwoCell {
        from: marker(c1, r1),
        to: marker(c2, r2),
        edit_as: None,
    }
}

fn note(book: &mut Spreadsheet, at: &str, text: &str) -> Fallible {
    let sheet = book.sheet_mut(0).ok_or("no sheet")?;
    sheet.set(CellRef::parse(at)?, CellValue::text(text));
    Ok(())
}

fn control(
    kind: ControlKind,
    anchor: Anchor,
    text: Option<&str>,
    link: Option<&str>,
) -> FormControl {
    let mut c = FormControl::new(kind, anchor);
    c.text = text.map(str::to_owned);
    c.linked_cell = link.map(str::to_owned);
    c
}

/// A PNG of a horizontal gradient, built here so the probe needs no file.
fn gradient_png(width: u32, height: u32) -> Vec<u8> {
    use std::io::Write;
    // Each row: the filter byte, then the pixels.
    let mut line = vec![0];
    for x in 0..width {
        let red = u8::try_from(x * 255 / width.max(1)).unwrap_or(255);
        line.extend_from_slice(&[red, 64, 255 - red]);
    }
    let raw = line.repeat(height as usize);
    let mut z = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
    let _ = z.write_all(&raw);
    let compressed = z.finish().unwrap_or_default();
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut chunk = |kind: &[u8], data: &[u8]| {
        png.extend_from_slice(&u32::try_from(data.len()).unwrap_or(0).to_be_bytes());
        let mut crc = flate2::Crc::new();
        crc.update(kind);
        crc.update(data);
        png.extend_from_slice(kind);
        png.extend_from_slice(data);
        png.extend_from_slice(&crc.sum().to_be_bytes());
    };
    let mut header = width.to_be_bytes().to_vec();
    header.extend_from_slice(&height.to_be_bytes());
    header.extend_from_slice(&[8, 2, 0, 0, 0]);
    chunk(b"IHDR", &header);
    chunk(b"IDAT", &compressed);
    chunk(b"IEND", &[]);
    png
}

/// A 24-bit BMP of one colour.
fn plain_bmp(width: u32, height: u32) -> Vec<u8> {
    let row = (width * 3).div_ceil(4) * 4;
    let pixels = row * height;
    let mut bmp = b"BM".to_vec();
    bmp.extend_from_slice(&(54 + pixels).to_le_bytes());
    bmp.extend_from_slice(&[0; 4]);
    bmp.extend_from_slice(&54u32.to_le_bytes());
    bmp.extend_from_slice(&40u32.to_le_bytes());
    bmp.extend_from_slice(&width.to_le_bytes());
    bmp.extend_from_slice(&height.to_le_bytes());
    bmp.extend_from_slice(&1u16.to_le_bytes());
    bmp.extend_from_slice(&24u16.to_le_bytes());
    bmp.extend_from_slice(&[0; 24]);
    for _ in 0..height {
        for _ in 0..width {
            bmp.extend_from_slice(&[0x30, 0xA0, 0x30]);
        }
        bmp.resize(bmp.len() + (row - width * 3) as usize, 0);
    }
    bmp
}

/// A PNG twice (one store entry for both) and a BMP, on two sheets.
fn pictures(dir: &str) -> Fallible {
    let mut book = Spreadsheet::new();
    note(
        &mut book,
        "A1",
        "Градиент PNG в B2:D8 и тот же PNG на листе 2; зелёный BMP в F2:G6",
    )?;
    let png = gradient_png(96, 64);
    let mut first = Image::new(png.clone(), span(1, 1, 4, 8)).ok_or("png")?;
    "Градиент".clone_into(&mut first.name);
    "Картинка из пробы".clone_into(&mut first.description);
    let bmp = Image::new(plain_bmp(40, 30), span(5, 1, 7, 6)).ok_or("bmp")?;
    let sheet = book.sheet_mut(0).ok_or("no sheet")?;
    sheet.images.push(first);
    sheet.images.push(bmp);
    let mut second = excelerate::model::Worksheet::new("Лист2")?;
    second
        .images
        .push(Image::new(png, span(0, 0, 3, 7)).ok_or("png")?);
    book.add_sheet(second)?;
    write_xls(&book, format!("{dir}/xls-pictures.xls"))?;
    Ok(())
}

/// 1500 pictures on one sheet, more than a cluster of shape ids holds, and
/// one on the next sheet, whose drawing starts past those clusters.
fn many_pictures(dir: &str) -> Fallible {
    let mut book = Spreadsheet::new();
    note(
        &mut book,
        "A1",
        "1500 картинок в столбцах B:K, по десять в строке; одна на листе 2",
    )?;
    let png = gradient_png(16, 16);
    let sheet = book.sheet_mut(0).ok_or("no sheet")?;
    for i in 0..1500 {
        let (c, r) = (1 + i % 10, 1 + i / 10);
        sheet
            .images
            .push(Image::new(png.clone(), span(c, r, c + 1, r + 1)).ok_or("png")?);
    }
    let mut second = excelerate::model::Worksheet::new("Лист2")?;
    second
        .images
        .push(Image::new(png, span(0, 0, 2, 2)).ok_or("png")?);
    book.add_sheet(second)?;
    write_xls(&book, format!("{dir}/xls-many-pictures.xls"))?;
    Ok(())
}

/// A check box linked to a cell, a button with a caption.
fn check_and_button(dir: &str) -> Fallible {
    let mut book = Spreadsheet::new();
    note(
        &mut book,
        "A1",
        "Флажок в B3 связан с E3; кнопка «Пуск» в B6:C7",
    )?;
    let mut check = control(
        ControlKind::CheckBox,
        span(1, 2, 3, 3),
        Some("Флажок"),
        Some("$E$3"),
    );
    check.checked = Some(CheckState::Checked);
    let button = control(ControlKind::Button, span(1, 5, 3, 7), Some("Пуск"), None);
    book.sheet_mut(0).ok_or("no sheet")?.controls = vec![check, button];
    note(&mut book, "E3", "")?;
    write_xls(&book, format!("{dir}/xls-check-button.xls"))?;
    Ok(())
}

/// A drop-down and a list over E1:E5, a scroll bar and a spinner, each with
/// a cell of its own.
fn lists(dir: &str) -> Fallible {
    let mut book = Spreadsheet::new();
    for (i, fruit) in ["яблоко", "груша", "слива", "вишня", "персик"]
        .iter()
        .enumerate()
    {
        note(&mut book, &format!("E{}", i + 1), fruit)?;
    }
    note(
        &mut book,
        "A1",
        "Список B2:C2 → G1; список B4:C8 → G2; полоса B10:D10 → G3; счётчик B12 → G4",
    )?;
    let mut combo = control(ControlKind::ComboBox, span(1, 1, 3, 2), None, Some("$G$1"));
    combo.input_range = Some("$E$1:$E$5".to_owned());
    let mut list = control(ControlKind::ListBox, span(1, 3, 3, 8), None, Some("$G$2"));
    list.input_range = Some("$E$1:$E$5".to_owned());
    let values = ScrollValues {
        value: 3,
        min: 0,
        max: 10,
        step: 1,
        page: 2,
    };
    let mut scroll = control(
        ControlKind::ScrollBar,
        span(1, 9, 4, 10),
        None,
        Some("$G$3"),
    );
    scroll.scroll = Some(values);
    let mut spin = control(ControlKind::Spinner, span(1, 11, 2, 13), None, Some("$G$4"));
    spin.scroll = Some(values);
    book.sheet_mut(0).ok_or("no sheet")?.controls = vec![combo, list, scroll, spin];
    write_xls(&book, format!("{dir}/xls-lists.xls"))?;
    Ok(())
}

/// Two option buttons in a group box, linked to one cell, and a label.
fn options(dir: &str) -> Fallible {
    let mut book = Spreadsheet::new();
    note(
        &mut book,
        "A1",
        "Рамка B2:D7, переключатели внутри → F3; надпись в B9",
    )?;
    let controls = vec![
        control(ControlKind::GroupBox, span(1, 1, 4, 7), Some("Выбор"), None),
        control(
            ControlKind::OptionButton,
            span(1, 2, 3, 3),
            Some("Первый"),
            Some("$F$3"),
        ),
        control(
            ControlKind::OptionButton,
            span(1, 4, 3, 5),
            Some("Второй"),
            Some("$F$3"),
        ),
        control(ControlKind::Label, span(1, 8, 4, 9), Some("Надпись"), None),
    ];
    book.sheet_mut(0).ok_or("no sheet")?.controls = controls;
    write_xls(&book, format!("{dir}/xls-options.xls"))?;
    Ok(())
}
