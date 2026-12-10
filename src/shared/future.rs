//! Formula text as an xlsx file stores it.
//!
//! A formula is typed as `FILTER(A1:A9,B1:B9>0)`, but Excel stores every
//! function added after 2007 under a prefix, `_xlfn.` (and `_xlfn._xlws.` for
//! `FILTER` and `SORT`), the parameters of `LET` and `LAMBDA` under `_xlpm.`,
//! `@x` as `_xlfn.SINGLE(x)` and `A1#` as `_xlfn.ANCHORARRAY(A1)`. A file
//! without them opens with `#NAME?` in every such cell.
//!
//! [`for_display`] goes the other way, so that a formula read from a file
//! reads as Excel's formula bar shows it, and [`for_file`] gives the file's
//! text back character for character.

use std::borrow::Cow;

/// The text of `formula` as an xlsx file stores it.
pub(crate) fn for_file(formula: &str) -> Cow<'_, str> {
    if !formula.contains(['(', '@', '#']) {
        return Cow::Borrowed(formula);
    }
    let tokens = tokens(formula);
    let mut out = String::with_capacity(formula.len() + 16);
    emit(&tokens, &[], &mut out);
    if out == formula {
        Cow::Borrowed(formula)
    } else {
        Cow::Owned(out)
    }
}

/// The text of `formula` as Excel's formula bar shows it: no `_xlfn.`,
/// `_xlws.` or `_xlpm.`, `@x` for `_xlfn.SINGLE(x)` and `A1#` for
/// `_xlfn.ANCHORARRAY(A1)`.
///
/// Only where [`for_file`] puts all of it back: a prefix on a function this
/// crate does not know, or a `SINGLE` around something `@` cannot be written
/// before, would be lost on the next write, so such a formula keeps the text
/// it was stored with.
pub(crate) fn for_display(formula: &str) -> Cow<'_, str> {
    if !formula
        .as_bytes()
        .windows(3)
        .any(|w| w.eq_ignore_ascii_case(b"_xl"))
    {
        return Cow::Borrowed(formula);
    }
    let tokens = tokens(formula);
    let mut out = String::with_capacity(formula.len());
    display(&tokens, &mut out);
    if out != formula && for_file(&out) == formula {
        Cow::Owned(out)
    } else {
        Cow::Borrowed(formula)
    }
}

/// [`for_display`] over tokens, without the check.
fn display(tokens: &[Token<'_>], out: &mut String) {
    let mut i = 0;
    while i < tokens.len() {
        let t = tokens[i];
        let call = tokens.get(i + 1).map(|t| t.kind) == Some(Kind::Other('('));
        if t.kind == Kind::Word && call && is_xl(t.text) {
            let mut name = t.text;
            for prefix in ["_xlfn.", "_xlws."] {
                if name.len() > prefix.len() && name[..prefix.len()].eq_ignore_ascii_case(prefix) {
                    name = &name[prefix.len()..];
                }
            }
            let close = closing(tokens, i + 1);
            let inner = &tokens[i + 2..close.min(tokens.len())];
            if name.eq_ignore_ascii_case("SINGLE") {
                out.push('@');
                display(inner, out);
            } else if name.eq_ignore_ascii_case("ANCHORARRAY") {
                display(inner, out);
                out.push('#');
            } else {
                out.push_str(name);
                out.push('(');
                display(inner, out);
                if close < tokens.len() {
                    out.push(')');
                }
            }
            i = close + 1;
            continue;
        }
        let parameter =
            t.kind == Kind::Word && t.text.len() > 6 && t.text[..6].eq_ignore_ascii_case("_xlpm.");
        out.push_str(if parameter { &t.text[6..] } else { t.text });
        i += 1;
    }
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum Kind {
    /// A run of letters, digits, `_`, `.`, `\` and `$`: a name, a function, a
    /// cell or a number.
    Word,
    /// `"..."`, `'...'` or `[...]`: passed through untouched.
    Literal,
    /// Any other single character.
    Other(char),
}

#[derive(Debug, Clone, Copy)]
struct Token<'a> {
    kind: Kind,
    text: &'a str,
}

fn is_word(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '$')
}

fn tokens(formula: &str) -> Vec<Token<'_>> {
    let mut out = Vec::new();
    let mut chars = formula.char_indices().peekable();
    while let Some((start, c)) = chars.next() {
        let kind = match c {
            '"' | '\'' => {
                // A doubled quote is the quote itself.
                while let Some((_, d)) = chars.next() {
                    if d == c && chars.next_if(|&(_, e)| e == c).is_none() {
                        break;
                    }
                }
                Kind::Literal
            }
            '[' => {
                let mut depth = 1;
                while let Some((_, d)) = chars.next() {
                    match d {
                        // An apostrophe escapes the next character.
                        '\'' => {
                            chars.next();
                        }
                        '[' => depth += 1,
                        ']' => {
                            depth -= 1;
                            if depth == 0 {
                                break;
                            }
                        }
                        _ => {}
                    }
                }
                Kind::Literal
            }
            c if is_word(c) => {
                while chars.next_if(|&(_, d)| is_word(d)).is_some() {}
                Kind::Word
            }
            c => Kind::Other(c),
        };
        let end = chars.peek().map_or(formula.len(), |&(i, _)| i);
        out.push(Token {
            kind,
            text: &formula[start..end],
        });
    }
    out
}

/// The index of the `)` that closes the `(` at `open`, or the end.
fn closing(tokens: &[Token<'_>], open: usize) -> usize {
    let mut depth = 0;
    for (i, t) in tokens.iter().enumerate().skip(open) {
        match t.kind {
            Kind::Other('(') => depth += 1,
            Kind::Other(')') => {
                depth -= 1;
                if depth == 0 {
                    return i;
                }
            }
            _ => {}
        }
    }
    tokens.len()
}

/// The prefix Excel stores a function under, if it uses one.
fn prefix(upper: &str) -> Option<&'static str> {
    use crate::shared::biff_functions::{ADD_IN, by_name, is_extended};
    if matches!(upper, "FILTER" | "SORT") {
        return Some("_xlfn._xlws.");
    }
    // Functions numbered in BIFF8, the analysis add-in and the five Excel
    // 2007 added stand written by name. So does NETWORKDAYS.INTL: Excel
    // saved it bare in tests/corpus/Finance_Ledger_100_Unique_Functions.xlsx,
    // next to `_xludf.ACOT` for an ACOT it did not recognise bare.
    // WORKDAY.INTL, its twin from the same release, is taken to be the same
    // without a file to show it.
    let old = by_name(upper).is_some()
        || ADD_IN.contains(&upper)
        || is_extended(upper)
        || matches!(upper, "NETWORKDAYS.INTL" | "WORKDAY.INTL");
    (!old && known(upper)).then_some("_xlfn.")
}

#[cfg(feature = "formulas")]
fn known(upper: &str) -> bool {
    crate::formula::functions::is_known(upper)
}

// ponytail: without the engine there is no list of functions to tell a new
// Excel function from a user's macro, so new functions go out unprefixed.
#[cfg(not(feature = "formulas"))]
fn known(_: &str) -> bool {
    false
}

/// The parameter names `LET` or `LAMBDA` binds, given its arguments.
fn parameters<'a>(upper: &str, tokens: &[Token<'a>]) -> Vec<&'a str> {
    let mut args: Vec<&[Token<'a>]> = Vec::new();
    let (mut depth, mut from) = (0, 0);
    for (i, t) in tokens.iter().enumerate() {
        match t.kind {
            Kind::Other('(' | '{') => depth += 1,
            Kind::Other(')' | '}') => depth -= 1,
            Kind::Other(',') if depth == 0 => {
                args.push(&tokens[from..i]);
                from = i + 1;
            }
            _ => {}
        }
    }
    args.push(&tokens[from..]);
    // The last argument is the body; `LET` binds every other one before it.
    let step = if upper == "LET" { 2 } else { 1 };
    args[..args.len() - 1]
        .iter()
        .step_by(step)
        .filter_map(|arg| {
            let mut words = arg.iter().filter(|t| t.kind != Kind::Other(' '));
            match (words.next(), words.next()) {
                (Some(t), None) if t.kind == Kind::Word => Some(t.text),
                _ => None,
            }
        })
        .collect()
}

fn is_xl(word: &str) -> bool {
    word.get(..3).is_some_and(|p| p.eq_ignore_ascii_case("_xl"))
}

/// Where the reference that starts at `i` ends: a word, or a sheet and `!`
/// and a word.
fn reference_end(tokens: &[Token<'_>], i: usize) -> Option<usize> {
    let kind = |k: usize| tokens.get(k).map(|t| t.kind);
    match (kind(i)?, kind(i + 1), kind(i + 2)) {
        (Kind::Word | Kind::Literal, Some(Kind::Other('!')), Some(Kind::Word)) => Some(i + 3),
        (Kind::Word, ..) => Some(i + 1),
        _ => None,
    }
}

fn emit(tokens: &[Token<'_>], scope: &[&str], out: &mut String) {
    let mut i = 0;
    while i < tokens.len() {
        let t = tokens[i];
        let next = tokens.get(i + 1).map(|t| t.kind);
        // A function call: prefix the name, and bind parameters inside it.
        if t.kind == Kind::Word && next == Some(Kind::Other('(')) {
            let upper = t.text.to_uppercase();
            if !is_xl(&upper) {
                out.push_str(if scope.iter().any(|p| p.eq_ignore_ascii_case(t.text)) {
                    "_xlpm."
                } else {
                    prefix(&upper).unwrap_or("")
                });
            }
            out.push_str(t.text);
            let close = closing(tokens, i + 1);
            let inner = &tokens[i + 2..close.min(tokens.len())];
            let mut inner_scope = scope.to_vec();
            if matches!(upper.as_str(), "LET" | "LAMBDA") {
                inner_scope.extend(parameters(&upper, inner));
            }
            out.push('(');
            emit(inner, &inner_scope, out);
            if close < tokens.len() {
                out.push(')');
            }
            i = close + 1;
            continue;
        }
        // `A1#`, the spill of the array at A1.
        if let Some(end) = reference_end(tokens, i)
            && tokens.get(end).map(|t| t.kind) == Some(Kind::Other('#'))
            && tokens.get(end + 1).map(|t| t.kind) != Some(Kind::Word)
        {
            out.push_str("_xlfn.ANCHORARRAY(");
            emit(&tokens[i..end], scope, out);
            out.push(')');
            i = end + 1;
            continue;
        }
        // `@x`: x narrowed to one cell. `x` is a reference, a range of them
        // or a call.
        if t.kind == Kind::Other('@')
            && let Some(mut end) = reference_end(tokens, i + 1)
        {
            if tokens.get(end).map(|t| t.kind) == Some(Kind::Other('(')) {
                end = closing(tokens, end) + 1;
            }
            while tokens.get(end).map(|t| t.kind) == Some(Kind::Other(':'))
                && let Some(more) = reference_end(tokens, end + 1)
            {
                end = more;
            }
            let end = end.min(tokens.len());
            out.push_str("_xlfn.SINGLE(");
            emit(&tokens[i + 1..end], scope, out);
            out.push(')');
            i = end;
            continue;
        }
        let parameter = t.kind == Kind::Word
            && next != Some(Kind::Other('!'))
            && !is_xl(t.text)
            && scope.iter().any(|p| p.eq_ignore_ascii_case(t.text));
        if parameter {
            out.push_str("_xlpm.");
        }
        out.push_str(t.text);
        i += 1;
    }
}

// The prefixes come from the engine's list of functions; without it there
// are none to check.
#[cfg(all(test, feature = "formulas"))]
mod tests {
    use super::{for_display, for_file};

    #[test]
    fn a_stored_formula_reads_as_excel_shows_it() {
        for (stored, shown) in [
            (
                "_xlfn._xlws.FILTER(A2:A8,_xlfn.SINGLE(C2:C8)=1)",
                "FILTER(A2:A8,@C2:C8=1)",
            ),
            ("_xlfn.LET(_xlpm.x,2,_xlpm.x+1)", "LET(x,2,x+1)"),
            (
                "SUM(_xlfn.ANCHORARRAY('My sheet'!B2))",
                "SUM('My sheet'!B2#)",
            ),
            ("_xlfn.UNIQUE(B2:B8)", "UNIQUE(B2:B8)"),
            // Left as stored: no prefix, or one the writer could not restore.
            ("SUM(A1)", "SUM(A1)"),
            ("_xlfn.STOCKHISTORY(\"X\",1)", "_xlfn.STOCKHISTORY(\"X\",1)"),
            (
                "_xludf.MAXIFS(A1:A3,B1:B3,1)",
                "_xludf.MAXIFS(A1:A3,B1:B3,1)",
            ),
            ("_xlfn.SINGLE(A1+1)", "_xlfn.SINGLE(A1+1)"),
            ("\"_xlfn.SEQUENCE(\"", "\"_xlfn.SEQUENCE(\""),
        ] {
            assert_eq!(for_display(stored), shown);
            assert_eq!(for_file(&for_display(stored)), stored);
        }
    }

    #[test]
    fn new_functions_get_the_prefix_excel_stores() {
        // The forms Excel 365 wrote in tests/fixtures/dynarrays_1.xlsx.
        assert_eq!(for_file("UNIQUE(B2:B8)"), "_xlfn.UNIQUE(B2:B8)");
        assert_eq!(for_file("SORT(A2:A8)"), "_xlfn._xlws.SORT(A2:A8)");
        assert_eq!(
            for_file("FILTER(A2:A8,@C2:C8=\"Москва\")"),
            "_xlfn._xlws.FILTER(A2:A8,_xlfn.SINGLE(C2:C8)=\"Москва\")"
        );
        assert_eq!(for_file("SEQUENCE(5,4)"), "_xlfn.SEQUENCE(5,4)");
        // Old functions, add-in functions and Excel 2007's own stay bare.
        assert_eq!(
            for_file("IFERROR(SUMIFS(A:A,B:B,1),EDATE(C1,1))+SUM(A1)"),
            "IFERROR(SUMIFS(A:A,B:B,1),EDATE(C1,1))+SUM(A1)"
        );
        assert_eq!(for_file("xlookup(1,A:A,B:B)"), "_xlfn.xlookup(1,A:A,B:B)");
        // A user's function is not Excel's.
        assert_eq!(for_file("MYFUNC(A1)"), "MYFUNC(A1)");
    }

    #[test]
    fn text_that_only_looks_like_a_call_is_left_alone() {
        assert_eq!(
            for_file("\"XLOOKUP(\"&'CONCAT(x'!A1"),
            "\"XLOOKUP(\"&'CONCAT(x'!A1"
        );
        assert_eq!(for_file("Sales[@Amount]*2"), "Sales[@Amount]*2");
        assert_eq!(for_file("IFERROR(A1,#N/A)"), "IFERROR(A1,#N/A)");
    }

    #[test]
    fn a_prefixed_formula_is_not_prefixed_twice() {
        for f in [
            "_xlfn._xlws.FILTER(A2:A8,_xlfn.SINGLE(C2:C8)=1)",
            "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)",
            "SUM(_xlfn.ANCHORARRAY(A1))",
        ] {
            assert_eq!(for_file(f), f);
        }
    }

    #[test]
    fn spills_and_parameters() {
        assert_eq!(for_file("SUM(A1#)"), "SUM(_xlfn.ANCHORARRAY(A1))");
        assert_eq!(
            for_file("'My sheet'!B2#*2"),
            "_xlfn.ANCHORARRAY('My sheet'!B2)*2"
        );
        assert_eq!(
            for_file("LET(x, 2, y, x*3, x+y)"),
            "_xlfn.LET(_xlpm.x, 2, _xlpm.y, _xlpm.x*3, _xlpm.x+_xlpm.y)"
        );
        assert_eq!(
            for_file("MAP(A1:A3,LAMBDA(v,v*2))+x"),
            "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))+x"
        );
        assert_eq!(for_file("@INDEX(A:A,2)"), "_xlfn.SINGLE(INDEX(A:A,2))");
    }
}
