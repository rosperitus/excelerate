//! A formula worked out one part at a time, as Excel's Evaluate Formula
//! window shows it: the formula with the part to be worked out next
//! underlined, then the same formula with that part replaced by its value.
//!
//! The order is Excel's: left to right, the innermost part first. A reference
//! to one cell is a part of its own and shows the cell's value; a reference
//! to several cells is left as written, for the function that takes it. `IF`
//! works out its condition and then only the branch it takes, and `IFERROR`
//! and `IFNA` their fallback only when the value calls for it. Every other
//! function that chooses what to evaluate for itself - `LET`, `LAMBDA` and
//! its kin, `OFFSET`, `INDIRECT`, `CHOOSE`, `SUBTOTAL` - is one part, worked
//! out whole.
//!
//! ponytail: the text is the formula as this module prints it from the parse
//! tree, not as it was typed: spaces are dropped and function names are
//! upper case. Keeping the typed text means positions in the tree, which the
//! parser does not record.
//!
//! ponytail: each part is worked out on its own, where one value is wanted;
//! a function that takes an argument as an array (`SUMPRODUCT(A1:A3*2)` in a
//! formula that is not an array one) gets its result right, but the shown
//! value of that argument narrows as a value would. Telling the two apart
//! takes each function's parameter kinds.

use super::eval::{Engine, Origin};
use super::parser::{BinaryOp, Expr, Structured, TablePart, UnaryOp, parse};
use super::value::Value;
use crate::CellRef;
use crate::coordinate::Range as CellRange;
use crate::coordinate::{MAX_COL, MAX_ROW};
use crate::error::CellError;
use crate::model::{CellValue, Spreadsheet};
use crate::progress::Options;
use core::ops::Range;
use std::collections::HashMap;
use std::fmt::Write as _;

/// One step of [`steps`].
#[derive(Debug, Clone, PartialEq)]
pub struct Step {
    /// The formula as it stands before the step, `=` first, with the parts
    /// already worked out shown as their values.
    pub text: String,
    /// Where in [`Step::text`] the part this step works out is: what the
    /// window underlines. Byte offsets.
    pub span: Range<usize>,
    /// What that part comes to. The last step's is the formula's result.
    pub value: Value,
}

/// The steps of working out the formula in a cell, in order; empty when the
/// cell holds no formula or one that does not parse.
///
/// The cells it reads are taken as they show now, their stored results,
/// as Excel's window does.
#[must_use]
pub fn steps(book: &Spreadsheet, sheet: usize, at: CellRef) -> Vec<Step> {
    steps_with(book, sheet, at, &Options::default())
}

/// The same, told which of the caller's functions to know about
/// ([`Options::with_functions`]); the other options do not bear on it.
#[must_use]
pub fn steps_with(
    book: &Spreadsheet,
    sheet: usize,
    at: CellRef,
    options: &Options<'_>,
) -> Vec<Step> {
    let Some(CellValue::Formula { formula, .. }) =
        book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value)
    else {
        return Vec::new();
    };
    let Ok(tree) = parse(formula) else {
        return Vec::new();
    };
    let mut walk = Walk {
        engine: match options.functions() {
            Some(custom) => Engine::with_functions(book, custom),
            None => Engine::new(book),
        }
        .on_stored_results(),
        origin: Origin::new(sheet, at),
        root: &tree,
        done: HashMap::new(),
        steps: Vec::new(),
    };
    walk.visit(&tree);
    if !walk.done.contains_key(&key(&tree)) {
        walk.step(&tree);
    }
    walk.steps
}

/// A node of the tree, by address: the tree outlives the walk and does not
/// move.
fn key(expr: &Expr) -> *const Expr {
    core::ptr::from_ref(expr)
}

/// The walk over one formula's tree.
struct Walk<'a, 't> {
    engine: Engine<'a>,
    origin: Origin,
    root: &'t Expr,
    /// The parts worked out so far and their values.
    done: HashMap<*const Expr, Value>,
    steps: Vec<Step>,
}

impl Walk<'_, '_> {
    /// Works out the parts of `expr` in order, then `expr` itself.
    fn visit(&mut self, expr: &Expr) {
        match expr {
            Expr::Number(_)
            | Expr::Text(_)
            | Expr::Bool(_)
            | Expr::Error(_)
            | Expr::Missing
            | Expr::Array(_) => {}
            Expr::Range { .. } | Expr::Name(_) | Expr::Structured(_) => self.reference(expr),
            // The reference operators make one reference out of two.
            Expr::Binary(BinaryOp::Span | BinaryOp::Intersect | BinaryOp::Union, ..) => {
                self.reference(expr);
            }
            Expr::Unary(_, x) => {
                self.visit(x);
                self.step(expr);
            }
            Expr::Binary(_, a, b) => {
                self.visit(a);
                self.visit(b);
                self.step(expr);
            }
            Expr::Call { name, args } => self.call(expr, name, args),
            Expr::Apply { .. } => self.step(expr),
        }
    }

    /// A reference is a step when it comes to one value; several cells stay
    /// as written, for the function that takes them.
    fn reference(&mut self, expr: &Expr) {
        // Not narrowed to one cell, as a value would be: the question is
        // what the reference covers.
        let value = if core::ptr::eq(expr, self.root) {
            self.engine.eval_tree(self.origin, expr)
        } else {
            self.engine.eval_expr(self.origin, expr)
        };
        if !matches!(&value, Value::Array(rows) if rows.len() * rows.first().map_or(0, Vec::len) > 1)
        {
            self.record(expr, value);
        }
    }

    fn call(&mut self, expr: &Expr, name: &str, args: &[Expr]) {
        match (name, args) {
            ("IF", [condition, rest @ ..]) => {
                self.visit(condition);
                let taken = match self.done.get(&key(condition)).map(Value::boolean) {
                    Some(Ok(true)) => rest.first(),
                    Some(Ok(false)) => rest.get(1),
                    // An error or text: the call is that error.
                    _ => None,
                };
                if let Some(branch) = taken {
                    self.visit(branch);
                }
            }
            ("IFERROR" | "IFNA", [value, fallback, ..]) => {
                self.visit(value);
                let caught = match self.done.get(&key(value)) {
                    Some(Value::Error(CellError::Na)) => true,
                    Some(Value::Error(_)) => name == "IFERROR",
                    _ => false,
                };
                if caught {
                    self.visit(fallback);
                }
            }
            _ if super::functions::is_lazy(name) => {}
            _ => args.iter().for_each(|arg| self.visit(arg)),
        }
        self.step(expr);
    }

    /// Works out `expr` as one step.
    fn step(&mut self, expr: &Expr) {
        let value = self.value_of(expr);
        self.record(expr, value);
    }

    fn value_of(&mut self, expr: &Expr) -> Value {
        if core::ptr::eq(expr, self.root) {
            self.engine.eval_tree(self.origin, expr)
        } else {
            self.engine.eval_part(self.origin, expr)
        }
    }

    fn record(&mut self, expr: &Expr, value: Value) {
        let mut text = String::from("=");
        let mut span = 0..0;
        print(self.root, &self.done, key(expr), &mut text, &mut span);
        self.steps.push(Step {
            text,
            span,
            value: value.clone(),
        });
        self.done.insert(key(expr), value);
    }
}

/// How tightly a printed part binds, as the parser reads it: a part that
/// binds looser than its place needs brackets.
fn precedence(expr: &Expr, done: &HashMap<*const Expr, Value>) -> u8 {
    if let Some(value) = done.get(&key(expr)) {
        return match value {
            Value::Number(n) if *n < 0.0 => 60,
            _ => 100,
        };
    }
    match expr {
        Expr::Binary(op, ..) => match op {
            BinaryOp::Span => 90,
            BinaryOp::Intersect => 80,
            // Always bracketed when printed, so an atom here.
            BinaryOp::Union => 100,
            BinaryOp::Pow => 40,
            BinaryOp::Mul | BinaryOp::Div => 30,
            BinaryOp::Add | BinaryOp::Sub => 20,
            BinaryOp::Concat => 10,
            BinaryOp::Eq
            | BinaryOp::Ne
            | BinaryOp::Lt
            | BinaryOp::Le
            | BinaryOp::Gt
            | BinaryOp::Ge => 5,
        },
        Expr::Unary(UnaryOp::Percent, _) => 50,
        Expr::Unary(..) => 60,
        _ => 100,
    }
}

/// Prints `expr`, the parts in `done` as their values, and notes where
/// `target` lands in `out`.
fn print(
    expr: &Expr,
    done: &HashMap<*const Expr, Value>,
    target: *const Expr,
    out: &mut String,
    span: &mut Range<usize>,
) {
    let start = out.len();
    if let Some(value) = done.get(&key(expr)) {
        print_value(value, out);
    } else {
        print_node(expr, done, target, out, span);
    }
    if core::ptr::eq(expr, target) {
        *span = start..out.len();
    }
}

/// `print` with brackets when the part binds looser than `at_least`.
fn print_at(
    expr: &Expr,
    at_least: u8,
    done: &HashMap<*const Expr, Value>,
    target: *const Expr,
    out: &mut String,
    span: &mut Range<usize>,
) {
    if precedence(expr, done) < at_least {
        out.push('(');
        print(expr, done, target, out, span);
        out.push(')');
    } else {
        print(expr, done, target, out, span);
    }
}

fn print_node(
    expr: &Expr,
    done: &HashMap<*const Expr, Value>,
    target: *const Expr,
    out: &mut String,
    span: &mut Range<usize>,
) {
    match expr {
        Expr::Number(n) => print_value(&Value::Number(*n), out),
        Expr::Text(t) => print_value(&Value::Text(t.clone()), out),
        Expr::Bool(b) => print_value(&Value::Bool(*b), out),
        Expr::Error(e) => out.push_str(e.as_str()),
        Expr::Missing => {}
        Expr::Range {
            sheet,
            range,
            anchors,
        } => {
            if let Some(sheet) = sheet {
                out.push_str(&crate::reader::xls_formula::quote(sheet));
                out.push('!');
            }
            print_range(*range, *anchors, out);
        }
        Expr::Name(name) => out.push_str(name),
        Expr::Structured(reference) => print_structured(reference, out),
        Expr::Unary(UnaryOp::Percent, x) => {
            print_at(x, 50, done, target, out, span);
            out.push('%');
        }
        Expr::Unary(op, x) => {
            out.push(if *op == UnaryOp::Neg { '-' } else { '+' });
            print_at(x, 60, done, target, out, span);
        }
        Expr::Binary(BinaryOp::Union, a, b) => {
            out.push('(');
            print(a, done, target, out, span);
            out.push(',');
            print(b, done, target, out, span);
            out.push(')');
        }
        Expr::Binary(op, a, b) => {
            let own = precedence(expr, &HashMap::new());
            print_at(a, own, done, target, out, span);
            out.push_str(match op {
                BinaryOp::Add => "+",
                BinaryOp::Sub => "-",
                BinaryOp::Mul => "*",
                BinaryOp::Div => "/",
                BinaryOp::Pow => "^",
                BinaryOp::Concat => "&",
                BinaryOp::Eq => "=",
                BinaryOp::Ne => "<>",
                BinaryOp::Lt => "<",
                BinaryOp::Le => "<=",
                BinaryOp::Gt => ">",
                BinaryOp::Ge => ">=",
                BinaryOp::Intersect => " ",
                BinaryOp::Span => ":",
                BinaryOp::Union => ",",
            });
            // Left to right: an operand on the right binding as tightly as
            // the operator was bracketed when it was read.
            print_at(b, own + 1, done, target, out, span);
        }
        // `A1#` is read as a call of `ANCHORARRAY`.
        Expr::Call { name, args } if name == "ANCHORARRAY" && args.len() == 1 => {
            print_at(&args[0], 100, done, target, out, span);
            out.push('#');
        }
        Expr::Call { name, args } => {
            out.push_str(name);
            print_args(args, done, target, out, span);
        }
        Expr::Apply { callee, args } => {
            print_at(callee, 100, done, target, out, span);
            print_args(args, done, target, out, span);
        }
        Expr::Array(rows) => {
            out.push('{');
            for (r, row) in rows.iter().enumerate() {
                if r > 0 {
                    out.push(';');
                }
                for (c, item) in row.iter().enumerate() {
                    if c > 0 {
                        out.push(',');
                    }
                    print(item, done, target, out, span);
                }
            }
            out.push('}');
        }
    }
}

fn print_args(
    args: &[Expr],
    done: &HashMap<*const Expr, Value>,
    target: *const Expr,
    out: &mut String,
    span: &mut Range<usize>,
) {
    out.push('(');
    for (i, arg) in args.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        print(arg, done, target, out, span);
    }
    out.push(')');
}

/// A range as A1 text: whole columns as `A:B`, whole rows as `1:3`.
fn print_range(range: CellRange, anchors: super::parser::Anchors, out: &mut String) {
    let dollar = |on: bool| if on { "$" } else { "" };
    let (start, end) = (range.start, range.end);
    let whole_columns = start.row.index() == 0 && end.row.one_based() == MAX_ROW;
    let whole_rows = start.col.index() == 0 && end.col.one_based() == MAX_COL;
    if whole_columns && !whole_rows {
        let _ = write!(
            out,
            "{}{}:{}{}",
            dollar(anchors.start_col),
            start.col.to_letters(),
            dollar(anchors.end_col),
            end.col.to_letters()
        );
    } else if whole_rows && !whole_columns {
        let _ = write!(
            out,
            "{}{}:{}{}",
            dollar(anchors.start_row),
            start.row.one_based(),
            dollar(anchors.end_row),
            end.row.one_based()
        );
    } else {
        let cell = |at: CellRef, col: bool, row: bool| {
            format!(
                "{}{}{}{}",
                dollar(col),
                at.col.to_letters(),
                dollar(row),
                at.row.one_based()
            )
        };
        out.push_str(&cell(start, anchors.start_col, anchors.start_row));
        if start != end || !anchors.is_single() {
            out.push(':');
            out.push_str(&cell(end, anchors.end_col, anchors.end_row));
        }
    }
}

/// A structured reference as Excel writes it.
///
/// ponytail: a column name holding `[`, `]`, `#` or `'` is printed without
/// the `'` Excel puts before each.
fn print_structured(reference: &Structured, out: &mut String) {
    if let Some(table) = &reference.table {
        out.push_str(table);
    }
    let part = match reference.part {
        TablePart::Data | TablePart::ThisRow => None,
        TablePart::All => Some("[#All]"),
        TablePart::Headers => Some("[#Headers]"),
        TablePart::Totals => Some("[#Totals]"),
        TablePart::HeadersData => Some("[#Headers],[#Data]"),
        TablePart::DataTotals => Some("[#Data],[#Totals]"),
    };
    let this_row = reference.part == TablePart::ThisRow;
    let _ = match (&reference.columns, part) {
        (None, None) if this_row => write!(out, "[#This Row]"),
        (None, None) => write!(out, "[]"),
        (None, Some(part)) => write!(out, "[{part}]"),
        (Some((first, None)), None) if this_row => write!(out, "[@{first}]"),
        (Some((first, Some(last))), None) if this_row => write!(out, "[@[{first}]:[{last}]]"),
        (Some((first, None)), None) => write!(out, "[{first}]"),
        (Some((first, Some(last))), None) => write!(out, "[[{first}]:[{last}]]"),
        (Some((first, None)), Some(part)) => write!(out, "[{part},[{first}]]"),
        (Some((first, Some(last))), Some(part)) => write!(out, "[{part},[{first}]:[{last}]]"),
    };
}

/// The most cells of an array printed; a bigger one is cut with `…`.
const MAX_PRINTED_CELLS: usize = 100;

/// A value as a formula would spell it.
fn print_value(value: &Value, out: &mut String) {
    match value {
        // ponytail: an empty cell shows as 0, what it comes to in
        // arithmetic; Excel's window may show it otherwise in text.
        Value::Blank => out.push('0'),
        Value::Number(n) => out.push_str(&super::value::number_to_text(*n)),
        Value::Text(t) => {
            out.push('"');
            out.push_str(&t.replace('"', "\"\""));
            out.push('"');
        }
        Value::Bool(b) => out.push_str(if *b { "TRUE" } else { "FALSE" }),
        Value::Error(e) => out.push_str(e.as_str()),
        Value::Lambda(_) => out.push_str(CellError::Calc.as_str()),
        Value::Array(rows) => {
            out.push('{');
            let mut printed = 0;
            'rows: for (r, row) in rows.iter().enumerate() {
                if r > 0 {
                    out.push(';');
                }
                for (c, item) in row.iter().enumerate() {
                    if c > 0 {
                        out.push(',');
                    }
                    if printed == MAX_PRINTED_CELLS {
                        out.push('…');
                        break 'rows;
                    }
                    printed += 1;
                    print_value(item, out);
                }
            }
            out.push('}');
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::at;

    fn book(cells: &[(&str, CellValue)]) -> Spreadsheet {
        let mut book = Spreadsheet::new();
        let sheet = book.sheet_mut(0).expect("a new book has a sheet");
        for (address, value) in cells {
            sheet.set(
                CellRef::parse(address).expect("test address"),
                value.clone(),
            );
        }
        book
    }

    fn formula(text: &str) -> CellValue {
        CellValue::Formula {
            formula: text.to_owned(),
            cached: None,
        }
    }

    /// Each step as its text with the underlined part in brackets, and the
    /// value.
    fn shown(steps: &[Step]) -> Vec<(String, Value)> {
        steps
            .iter()
            .map(|s| {
                let t = &s.text;
                (
                    format!(
                        "{}[{}]{}",
                        &t[..s.span.start],
                        &t[s.span.clone()],
                        &t[s.span.end..]
                    ),
                    s.value.clone(),
                )
            })
            .collect()
    }

    #[test]
    fn the_callers_functions_are_known_to_the_steps() {
        let book = book(&[
            ("A1", CellValue::Number(4.0)),
            ("B1", formula("TWICE(A1)+1")),
        ]);
        let mut custom = crate::formula::CustomFunctions::new();
        custom.register("TWICE", |args: &[Value]| match args {
            [Value::Number(n)] => Value::Number(n * 2.0),
            _ => Value::Error(CellError::Value),
        });
        let options = Options::new().with_functions(&custom);
        let got = shown(&steps_with(&book, 0, at!("B1"), &options));
        assert_eq!(got.last(), Some(&("=[8+1]".to_owned(), Value::Number(9.0))));
        // Without them the name is unknown.
        assert_eq!(
            steps(&book, 0, at!("B1")).last().map(|s| s.value.clone()),
            Some(Value::Error(CellError::Name))
        );
    }

    #[test]
    fn microsofts_example_takes_one_branch() {
        // The example of Microsoft's help page on Evaluate Formula.
        let book = book(&[
            ("D2", CellValue::Number(10.0)),
            ("D3", CellValue::Number(40.0)),
            ("D4", CellValue::Number(50.0)),
            ("D5", CellValue::Number(60.0)),
            ("A1", formula("IF(AVERAGE(D2:D5)>50,SUM(E2:E5),0)")),
        ]);
        assert_eq!(
            shown(&steps(&book, 0, at!("A1"))),
            [
                (
                    "=IF([AVERAGE(D2:D5)]>50,SUM(E2:E5),0)".to_owned(),
                    Value::Number(40.0)
                ),
                ("=IF([40>50],SUM(E2:E5),0)".to_owned(), Value::Bool(false)),
                ("=[IF(FALSE,SUM(E2:E5),0)]".to_owned(), Value::Number(0.0)),
            ]
        );
    }

    #[test]
    fn cells_operators_and_brackets_go_innermost_first() {
        let book = book(&[
            ("A1", CellValue::Number(2.0)),
            ("B1", CellValue::Text("x".into())),
            ("C1", formula("-(A1+3)*$A$1^2&B1")),
        ]);
        let got = shown(&steps(&book, 0, at!("C1")));
        let texts: Vec<&str> = got.iter().map(|(t, _)| t.as_str()).collect();
        assert_eq!(
            texts,
            [
                "=-([A1]+3)*$A$1^2&B1",
                "=-([2+3])*$A$1^2&B1",
                "=[-5]*$A$1^2&B1",
                "=-5*[$A$1]^2&B1",
                "=-5*[2^2]&B1",
                "=[-5*4]&B1",
                "=-20&[B1]",
                "=[-20&\"x\"]",
            ]
        );
        assert_eq!(
            got.last().map(|s| s.1.clone()),
            Some(Value::Text("-20x".into()))
        );
    }

    #[test]
    fn a_caught_error_shows_its_fallback_and_let_is_one_step() {
        let book = book(&[
            ("A1", formula("IFERROR(1/0,\"none\")")),
            ("A2", formula("LET(x,2,x*3)+1")),
            ("A3", formula("5")),
        ]);
        let got = shown(&steps(&book, 0, at!("A1")));
        assert_eq!(
            got[0],
            (
                "=IFERROR([1/0],\"none\")".to_owned(),
                Value::Error(CellError::Div0)
            )
        );
        assert_eq!(
            got.last().map(|s| s.1.clone()),
            Some(Value::Text("none".into()))
        );
        assert_eq!(
            shown(&steps(&book, 0, at!("A2"))),
            [
                ("=[LET(x,2,x*3)]+1".to_owned(), Value::Number(6.0)),
                ("=[6+1]".to_owned(), Value::Number(7.0)),
            ]
        );
        // A formula of one literal is one step, and a cell without a formula none.
        assert_eq!(steps(&book, 0, at!("A3")).len(), 1);
        assert_eq!(steps(&book, 0, at!("B9")), Vec::new());
    }

    #[test]
    fn the_printed_formula_reads_back_as_the_same_tree() {
        for text in [
            "2^3^2",
            "-A1^2",
            "-(A1^2)",
            "(1+2)*3",
            "1-(2-3)",
            "1-2-3",
            "1=2=3",
            "A1:B2 B1:C3",
            "SUM((A1,B2),C3)",
            "A1#",
            "LAMBDA(x,x+1)(5)",
            "{1,2;3,-4}",
            "-5%",
            "(-5)%",
            "\"a\"\"b\"&\"\"",
            "Sheet1!A1:B2+'a b'!$A$1",
            "SUM(A:A,$3:$3,A1:A1)",
            "Table1[[#Headers],[A]:[B]]+Table1[@B]+Table1[#All]+Table1[]",
            "SUM(Table1[[A]:[B]],Table1[@[A]:[B]],Table1[[#Totals],[A]],Table1[#This Row])",
            "IF(,1,)",
            "--TRUE",
        ] {
            let tree = parse(text).expect("test formula parses");
            let mut printed = String::new();
            print(
                &tree,
                &HashMap::new(),
                core::ptr::null(),
                &mut printed,
                &mut (0..0),
            );
            assert_eq!(
                parse(&printed).ok(),
                Some(tree),
                "{text} printed as {printed}"
            );
        }
    }

    #[test]
    fn references_print_as_excel_writes_them() {
        let book = book(&[(
            "A1",
            formula("SUM('My sheet'!A:A,Sheet1!$2:$3,Table1[@Qty])"),
        )]);
        let first = &steps(&book, 0, at!("A1"))[0];
        assert!(
            first
                .text
                .starts_with("=SUM('My sheet'!A:A,Sheet1!$2:$3,Table1[@Qty])"),
            "{}",
            first.text
        );
    }
}
