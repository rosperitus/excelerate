//! Read, write and recalculate Excel files in pure Rust.
//!
//! Excelerate opens xlsx, xlsm, xlsb, xls (BIFF8 and BIFF5), ods, csv, html,
//! SYLK, Gnumeric and `SpreadsheetML` 2003, hands you the workbook as a plain
//! struct ([`model::Spreadsheet`]), evaluates its formulas with 518 Excel
//! functions and writes it back to xlsx, xls, ods, csv or html. No Excel, no
//! `LibreOffice`, no `unsafe`; the same crate builds for WebAssembly and ships
//! on npm as `@rosperitus/excelerate`.
//!
//! The formula engine is an Excel-like, Excel-compatible calculation engine: it
//! follows Excel's rules for implicit intersection, array lifting, error
//! propagation, the 1900 leap-year bug and binary-search lookups, and
//! recalculates incrementally after an edit. On a 23-sheet workbook with
//! 651,614 formulas it reproduces the values Excel stored for all but 9.
//!
//! ```
//! use excelerate::{at, reader};
//!
//! // The bytes decide the format; the extension is only a fallback.
//! let book = reader::read("tests/fixtures/sample.xlsx")?;
//! let data = book.sheet_index_by_name("Data").unwrap();
//! let b1 = book.sheets()[data].get(at!("B1")).and_then(|c| c.value.as_number());
//! assert_eq!(b1, Some(42.0));
//! # Ok::<(), excelerate::Error>(())
//! ```
//!
//! # Where to start
//!
//! | You want to | Look at |
//! |---|---|
//! | open a file or bytes in any format | [`reader::read`], [`reader::read_bytes`] |
//! | walk sheets, cells, styles, tables, charts | [`model`], [`style`] |
//! | write xlsx, xls, ods, csv, html | `writer::write_xlsx` and its siblings (feature `write`) |
//! | recalculate the book or what an edit touched | `formula::eval::recalculate`, `formula::eval::Dependencies` (feature `formulas`) |
//! | insert rows, sort, copy, rename sheets with formulas following | [`edit`] |
//! | report progress, add your own functions | [`progress::Options`] |
//!
//! # Guides
//!
//! The [README](https://github.com/rosperitus/excelerate#readme) walks through
//! eleven tasks with tested code. Longer pages:
//! [getting started](https://github.com/rosperitus/excelerate/blob/main/docs/getting-started.md),
//! [recipes](https://github.com/rosperitus/excelerate/blob/main/docs/recipes.md),
//! [editing the grid](https://github.com/rosperitus/excelerate/blob/main/docs/editing.md),
//! [formulas](https://github.com/rosperitus/excelerate/blob/main/docs/formulas.md),
//! [file formats](https://github.com/rosperitus/excelerate/blob/main/docs/formats.md),
//! [styles](https://github.com/rosperitus/excelerate/blob/main/docs/styles.md),
//! [WebAssembly](https://github.com/rosperitus/excelerate/blob/main/docs/wasm.md).
//!
//! # Features
//!
//! Both are on by default. `--no-default-features` leaves reading, values and
//! styles.
//!
//! - `formulas`: the parser, the evaluator and the 518 built-in functions.
//! - `write`: the writers for xlsx, xls, ods, csv and html.

// Tests assert on known-good values; a panic there is the failure report.
#![cfg_attr(test, allow(clippy::unwrap_used, clippy::expect_used, clippy::panic))]

pub mod coordinate;
pub mod edit;
pub mod error;
#[cfg(feature = "formulas")]
pub mod formula;

pub use coordinate::{CellRef, Col, Range, Row};
pub use error::{CellError, Error, Result};

pub mod model;
pub mod progress;
pub mod reader;
pub mod shared;
pub mod style;
#[cfg(feature = "write")]
pub mod writer;

#[cfg(target_arch = "wasm32")]
pub mod wasm;

/// The README and the pages under `docs/`, pulled in so that `cargo test`
/// compiles every example in them. Nothing else uses this type, and it exists
/// only while doctests are collected.
///
/// A page that needs a file on disk marks its block `no_run`; a block that is
/// an excerpt of a type rather than code to run is fenced as `text`.
#[cfg(doctest)]
#[doc = include_str!("../README.md")]
#[doc = include_str!("../docs/getting-started.md")]
#[doc = include_str!("../docs/model.md")]
#[doc = include_str!("../docs/editing.md")]
#[doc = include_str!("../docs/sheet-features.md")]
#[doc = include_str!("../docs/long-operations.md")]
#[doc = include_str!("../docs/recipes.md")]
#[doc = include_str!("../docs/formats.md")]
#[doc = include_str!("../docs/formulas.md")]
#[doc = include_str!("../docs/styles.md")]
#[doc = include_str!("../docs/external-links.md")]
#[doc = include_str!("../docs/wasm.md")]
pub struct Documentation;
