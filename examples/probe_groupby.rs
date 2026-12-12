//! Builds a workbook that asks Excel how it lays out `GROUPBY` and `PIVOTBY`:
//! headers, subtotals, sort orders, several functions, `PERCENTOF` and
//! `relative_to`.
//!
//! `cargo run --release --example probe_groupby -- /tmp/probe`
//!
//! Each formula is a dynamic array in column B of sheet Сводки, twenty rows
//! below the previous one, with its text in column A. The cells hold this
//! engine's answer; the workbook asks Excel to recalculate on opening, so the
//! copy Excel saves holds Excel's, and a test can compare the two.

use excelerate::formula::eval::recalculate;
use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::progress::Options;
use excelerate::{CellRef, Range};

/// The formulas, one per block.
pub const FORMULAS: &[&str] = &[
    "GROUPBY(Данные!B2:B13,Данные!D2:D13,SUM)",
    "GROUPBY(Данные!B1:B13,Данные!D1:D13,SUM)",
    "GROUPBY(Данные!A1:B13,Данные!D1:D13,SUM)",
    "GROUPBY(Данные!A2:B13,Данные!D2:D13,SUM,0,2)",
    "GROUPBY(Данные!A2:B13,Данные!D2:D13,SUM,0,-2)",
    "GROUPBY(Данные!A2:B13,Данные!D2:D13,SUM,0,1,{-1,2})",
    "GROUPBY(Данные!A2:B13,Данные!D2:D13,SUM,0,2,-3)",
    "GROUPBY(Данные!A2:B13,Данные!D2:D13,SUM,0,,,,1)",
    "GROUPBY(Данные!B2:B13,Данные!D2:D13,HSTACK(SUM,AVERAGE),0)",
    "GROUPBY(Данные!B1:B13,Данные!D1:D13,HSTACK(SUM,COUNT),3)",
    "GROUPBY(Данные!B2:B13,Данные!D2:D13,LAMBDA(x,MAX(x)),2)",
    "GROUPBY(Данные!B2:B13,Данные!D2:D13,PERCENTOF,0)",
    "GROUPBY(Данные!A2:B13,Данные!D2:D13,PERCENTOF,0,2)",
    "GROUPBY(Данные!B2:B13,Данные!D2:E13,SUM,0)",
    "GROUPBY(Данные!B2:B13,Данные!D2:D13,SUM,0,1,,Данные!A2:A13=2025)",
    "GROUPBY(Данные!B2:B13,Данные!D2:D13,VSTACK(SUM,MAX),0)",
    "PIVOTBY(Данные!B2:B13,Данные!A2:A13,Данные!D2:D13,SUM)",
    "PIVOTBY(Данные!B1:B13,Данные!A1:A13,Данные!D1:D13,SUM)",
    "PIVOTBY(Данные!B2:C13,Данные!A2:A13,Данные!D2:D13,SUM)",
    "PIVOTBY(Данные!B2:B13,HSTACK(Данные!A2:A13,Данные!C2:C13),Данные!D2:D13,SUM)",
    "PIVOTBY(Данные!B2:B13,Данные!A2:A13,Данные!D2:E13,SUM,0)",
    "PIVOTBY(Данные!B2:B13,Данные!A2:A13,Данные!D2:D13,HSTACK(SUM,COUNT),0)",
    "PIVOTBY(Данные!B2:B13,Данные!A2:A13,Данные!D2:D13,SUM,0,1,-2)",
    "PIVOTBY(Данные!B2:C13,Данные!A2:A13,Данные!D2:D13,PERCENTOF,0,2,,1,,,0)",
    "PIVOTBY(Данные!B2:C13,Данные!A2:A13,Данные!D2:D13,PERCENTOF,0,2,,1,,,1)",
    "PIVOTBY(Данные!B2:C13,Данные!A2:A13,Данные!D2:D13,PERCENTOF,0,2,,1,,,2)",
    "PIVOTBY(Данные!B2:C13,Данные!A2:A13,Данные!D2:D13,PERCENTOF,0,2,,1,,,3)",
    "PIVOTBY(Данные!B2:C13,Данные!A2:A13,Данные!D2:D13,PERCENTOF,0,2,,1,,,4)",
];

/// Rows between two formulas.
pub const STRIDE: u32 = 20;

type Fallible = Result<(), Box<dyn std::error::Error>>;

fn main() -> Fallible {
    let dir = std::env::args()
        .nth(1)
        .unwrap_or_else(|| "probe".to_owned());
    std::fs::create_dir_all(&dir)?;

    let mut book = Spreadsheet::empty();
    book.add_sheet(data_sheet()?)?;
    let mut sheet = Worksheet::new("Сводки")?;
    for (i, text) in FORMULAS.iter().enumerate() {
        let row = u32::try_from(i)? * STRIDE + 1;
        sheet.set(CellRef::parse(&format!("A{row}"))?, format!("={text}"));
        let anchor = CellRef::parse(&format!("B{row}"))?;
        sheet.set(anchor, CellValue::formula(*text));
        sheet.array_formulas.push(Range::new(anchor, anchor));
        sheet.dynamic_arrays.insert(anchor);
    }
    book.add_sheet(sheet)?;
    recalculate(&mut book, None, &Options::default());
    book.calculation_properties
        .push(("fullCalcOnLoad".to_owned(), "1".to_owned()));

    let path = format!("{dir}/probe-groupby.xlsx");
    excelerate::writer::xlsx::write_xlsx(&book, &path)?;
    println!("{path}");
    Ok(())
}

/// Year, region, product, amount and quantity; amounts distinct so that
/// sorts by value have no ties.
fn data_sheet() -> Result<Worksheet, Box<dyn std::error::Error>> {
    let mut data = Worksheet::new("Данные")?;
    for (c, name) in ["Год", "Регион", "Товар", "Сумма", "Кол-во"]
        .iter()
        .enumerate()
    {
        data.set_at(1, u32::try_from(c)? + 1, *name)?;
    }
    let rows = [
        (2024.0, "Север", "Чай", 120.0, 3.0),
        (2024.0, "Юг", "Кофе", 80.0, 2.0),
        (2025.0, "Север", "Кофе", 200.0, 5.0),
        (2024.0, "Запад", "Чай", 50.0, 1.0),
        (2025.0, "Юг", "Чай", 170.0, 4.0),
        (2025.0, "Север", "Чай", 90.0, 2.0),
        (2024.0, "Юг", "Чай", 140.0, 3.0),
        (2025.0, "Запад", "Кофе", 60.0, 1.0),
        (2024.0, "Север", "Кофе", 75.0, 2.0),
        (2025.0, "Юг", "Кофе", 110.0, 3.0),
        (2024.0, "Запад", "Кофе", 35.0, 1.0),
        (2025.0, "Запад", "Чай", 95.0, 2.0),
    ];
    for (i, (year, region, product, amount, count)) in rows.iter().enumerate() {
        let row = u32::try_from(i)? + 2;
        data.set_at(row, 1, *year)?;
        data.set_at(row, 2, *region)?;
        data.set_at(row, 3, *product)?;
        data.set_at(row, 4, *amount)?;
        data.set_at(row, 5, *count)?;
    }
    Ok(data)
}
