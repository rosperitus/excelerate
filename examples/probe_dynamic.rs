//! Builds a workbook that asks Excel whether it reads the formulas this crate
//! writes: functions newer than 2007 typed without a prefix, `LET` and
//! `LAMBDA` parameters, `@`, `A1#` and dynamic arrays that spill.
//!
//! `cargo run --release --example probe_dynamic -- /tmp/probe`
//!
//! Every formula is typed bare, the way a person or a program would, and the
//! writer adds what the file needs. The workbook asks Excel to recalculate on
//! opening, so a formula it cannot read shows `#NAME?` instead of the value
//! this engine stored. Column C holds this engine's answer as plain text.

use excelerate::formula::eval::recalculate;
use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::progress::Options;
use excelerate::{CellRef, Range};

/// The dynamic arrays of the sheet Разлив: column, formula, caption.
const ARRAYS: &[(&str, &str, &str)] = &[
    ("A", "SEQUENCE(4)", "SEQUENCE(4): A2:A5"),
    ("C", "UNIQUE(Данные!B2:B8)", "UNIQUE: три города"),
    (
        "E",
        "SORT(Данные!C2:C8,,-1)",
        "SORT по убыванию: семь чисел",
    ),
    (
        "G",
        "FILTER(Данные!A2:A8,Данные!B2:B8=\"Москва\")",
        "FILTER: Анна, Вера, Егор",
    ),
    ("I", "SEQUENCE(3,2,10,10)", "SEQUENCE(3,2): I2:J4"),
    ("L", "MAP(Данные!C2:C4,LAMBDA(v,v/10))", "MAP: 12, 8, 20"),
    ("N", "SEQUENCE(3)", "SEQUENCE(3) упирается в N3: #SPILL!"),
    (
        "P",
        "FILTER(Данные!A2:A8,Данные!B2:B8=\"Тула\")",
        "FILTER без совпадений: #CALC!",
    ),
];

type Fallible = Result<(), Box<dyn std::error::Error>>;

fn at(address: &str) -> Result<CellRef, excelerate::Error> {
    CellRef::parse(address)
}

fn main() -> Fallible {
    let dir = std::env::args()
        .nth(1)
        .unwrap_or_else(|| "probe".to_owned());
    std::fs::create_dir_all(&dir)?;

    let mut book = Spreadsheet::empty();

    book.add_sheet(data_sheet()?)?;

    // One formula per row: what it checks, the formula, our answer.
    let mut checks = Worksheet::new("Функции")?;
    checks.set(at("A1")?, "Что проверяется");
    checks.set(at("B1")?, "Формула (Excel)");
    checks.set(at("C1")?, "Ответ excelerate");
    checks.set(at("D1")?, "Текст формулы");
    let questions = [
        ("XLOOKUP", "XLOOKUP(\"Вера\",Данные!A2:A8,Данные!C2:C8)"),
        ("CONCAT", "CONCAT(Данные!A2:A4)"),
        ("TEXTJOIN", "TEXTJOIN(\", \",TRUE,Данные!A2:A4)"),
        ("IFS", "IFS(Данные!C3>100,\"много\",TRUE,\"мало\")"),
        ("SWITCH", "SWITCH(Данные!B2,\"Москва\",1,\"Казань\",2,0)"),
        ("MAXIFS", "MAXIFS(Данные!C2:C8,Данные!B2:B8,\"Москва\")"),
        ("ACOT (в xlsb-книге стала _xludf)", "ACOT(1)"),
        (
            "NETWORKDAYS.INTL без префикса",
            "NETWORKDAYS.INTL(DATE(2026,1,1),DATE(2026,1,31),\"0000011\")",
        ),
        (
            "WORKDAY.INTL без префикса (догадка)",
            "WORKDAY.INTL(DATE(2026,1,1),10,\"0000011\")",
        ),
        ("LET, параметры _xlpm", "LET(x,2,y,x*3,x+y)"),
        ("LAMBDA, вызов сразу", "LAMBDA(v,v*2)(21)"),
        (
            "LAMBDA внутри REDUCE",
            "REDUCE(0,Данные!C2:C8,LAMBDA(acc,v,acc+v))",
        ),
        ("@A1:A20 - берёт A этой строки", "@A1:A20"),
        ("SUM по разливу A2# на листе Разлив", "SUM(Разлив!A2#)"),
        ("FORMULATEXT", "FORMULATEXT(B2)"),
    ];
    for (i, (what, text)) in questions.iter().enumerate() {
        let row = u32::try_from(i)? + 2;
        checks.set(at(&format!("A{row}"))?, *what);
        checks.set(at(&format!("B{row}"))?, CellValue::formula(*text));
        checks.set(at(&format!("D{row}"))?, format!("={text}"));
    }
    book.add_sheet(checks)?;

    // Dynamic arrays, a few columns apart so they spill into empty cells.
    let mut spill = Worksheet::new("Разлив")?;
    for &(col, text, what) in ARRAYS {
        let anchor = at(&format!("{col}2"))?;
        spill.set(at(&format!("{col}1"))?, what);
        spill.set(anchor, CellValue::formula(text));
        spill.array_formulas.push(Range::new(anchor, anchor));
        spill.dynamic_arrays.insert(anchor);
    }
    spill.set(at("N3")?, "мешаю");
    book.add_sheet(spill)?;

    recalculate(&mut book, None, &Options::default());
    // Our answers as text beside the formulas, before Excel replaces them.
    for row in 2..=16 {
        let shown = book.formatted(1, at(&format!("B{row}"))?);
        if let Some(sheet) = book.sheet_mut(1) {
            sheet.set(at(&format!("C{row}"))?, shown);
        }
    }
    book.calculation_properties
        .push(("fullCalcOnLoad".to_owned(), "1".to_owned()));

    let path = format!("{dir}/probe-dynamic.xlsx");
    excelerate::writer::xlsx::write_xlsx(&book, &path)?;
    println!("{path}");

    Ok(())
}

/// Names, cities and amounts the formulas read.
fn data_sheet() -> Result<Worksheet, Box<dyn std::error::Error>> {
    let mut data = Worksheet::new("Данные")?;
    let rows = [
        ("Имя", "Город", 0.0),
        ("Анна", "Москва", 120.0),
        ("Борис", "Казань", 80.0),
        ("Вера", "Москва", 200.0),
        ("Глеб", "Сочи", 50.0),
        ("Дина", "Казань", 170.0),
        ("Егор", "Москва", 90.0),
        ("Жанна", "Сочи", 140.0),
    ];
    for (i, (name, city, amount)) in rows.iter().enumerate() {
        let row = u32::try_from(i)? + 1;
        data.set(at(&format!("A{row}"))?, *name);
        data.set(at(&format!("B{row}"))?, *city);
        if i == 0 {
            data.set(at(&format!("C{row}"))?, "Сумма");
        } else {
            data.set(at(&format!("C{row}"))?, *amount);
        }
    }
    Ok(data)
}
