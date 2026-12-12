//! Summaries of a table in one formula: `GROUPBY` and `PIVOTBY`, with two
//! small relatives, `PERCENTOF` and `TRIMRANGE`.
//!
//! The summarising function is a lambda or a bare function name, as Excel
//! lets it be written: `GROUPBY(A2:A9, C2:C9, SUM)`. A bare name is not a value
//! anywhere else in this engine, so these two look for it themselves. Several
//! functions side by side (`HSTACK(SUM, AVERAGE)`) give a column each.
//!
//! The layout - headers, where the totals go, how groups sort - follows
//! Microsoft's description of the functions. No other engine at hand
//! implements them, so it has not been checked against Excel itself.

use super::{Arg, aggregate_numbers, first_error, is_known};
use crate::error::CellError;
use crate::formula::eval::{Engine, Origin};
use crate::formula::parser::Expr;
use crate::formula::value::{Value, compare};
use std::cmp::Ordering;

/// One function a group of values is summarised with.
enum Function {
    Lambda(Value),
    Builtin(String),
}

/// The names a bare function's arguments are bound to while it runs.
const ETA: &str = "_xleta.values";
const ETA_TOTAL: &str = "_xleta.total";

impl Function {
    fn read(engine: &mut Engine<'_>, origin: Origin, expr: &Expr) -> Result<Self, Value> {
        let value = engine.eval_expr(origin, expr);
        match (&value, expr) {
            (Value::Lambda(_), _) => Ok(Self::Lambda(value)),
            (Value::Error(CellError::Name), Expr::Name(name)) if is_known(&bare(name)) => {
                Ok(Self::Builtin(bare(name)))
            }
            (Value::Error(e), _) => Err(Value::Error(*e)),
            _ => Err(Value::Error(CellError::Calc)),
        }
    }

    /// Whether the function wants the total set as well, as `PERCENTOF` does.
    fn takes_total(&self) -> bool {
        match self {
            Self::Lambda(Value::Lambda(l)) => l.params.len() == 2,
            Self::Lambda(_) => false,
            Self::Builtin(name) => name == "PERCENTOF",
        }
    }

    /// The function's name for a header row.
    fn caption(&self) -> Value {
        match self {
            Self::Builtin(name) => Value::Text(name.clone()),
            // ponytail: Excel's caption for a lambda is not known; blank until
            // the probe says otherwise.
            Self::Lambda(_) => Value::Blank,
        }
    }

    /// The summary of `values`; `total` is what a two-argument function gets
    /// second, `values` themselves when there is no other.
    fn apply(
        &self,
        engine: &mut Engine<'_>,
        origin: Origin,
        values: Vec<Value>,
        total: Option<Vec<Value>>,
    ) -> Value {
        let column = |v: Vec<Value>| Value::array(v.into_iter().map(|v| vec![v]).collect());
        let mut args = vec![column(values.clone())];
        if self.takes_total() {
            args.push(column(total.unwrap_or(values)));
        }
        let out = match self {
            Self::Lambda(f) => engine.apply(origin, f, args),
            Self::Builtin(name) => {
                let names = [ETA, ETA_TOTAL];
                let bound = names.iter().map(|n| (*n).to_owned()).zip(args).collect();
                let exprs: Vec<Expr> = names
                    .iter()
                    .take(if self.takes_total() { 2 } else { 1 })
                    .map(|n| Expr::Name((*n).to_owned()))
                    .collect();
                engine.scoped(bound, |engine| super::call(engine, origin, name, &exprs))
            }
        };
        out.scalar().clone()
    }
}

/// The functions of a summary: one, or a row of them in `HSTACK`.
fn functions(engine: &mut Engine<'_>, origin: Origin, expr: &Expr) -> Result<Vec<Function>, Value> {
    match expr {
        Expr::Call { name, args } if bare(name) == "HSTACK" => args
            .iter()
            .map(|a| Function::read(engine, origin, a))
            .collect(),
        // ponytail: a column of functions lays each group out over several
        // rows; that layout is not written, so it is refused rather than
        // guessed.
        Expr::Call { name, .. } if bare(name) == "VSTACK" => Err(Value::Error(CellError::Value)),
        _ => Ok(vec![Function::read(engine, origin, expr)?]),
    }
}

/// A function name written as a value, without the prefix a file stores it
/// under: Excel saves `GROUPBY(A2:A9,C2:C9,SUM)` as `..._xleta.SUM)`.
fn bare(name: &str) -> String {
    let upper = name.to_ascii_uppercase();
    let mut rest = upper.as_str();
    for prefix in ["_XLFN.", "_XLETA.", "_XLWS."] {
        rest = rest.strip_prefix(prefix).unwrap_or(rest);
    }
    rest.to_owned()
}

/// A value as rows of cells.
fn grid(value: Value) -> Vec<Vec<Value>> {
    match value {
        Value::Array(rows) => std::sync::Arc::unwrap_or_clone(rows),
        other => vec![vec![other]],
    }
}

/// An optional numeric argument, `None` when left out.
fn given(
    engine: &mut Engine<'_>,
    origin: Origin,
    args: &[Expr],
    at: usize,
) -> Result<Option<f64>, Value> {
    match args.get(at) {
        None | Some(Expr::Missing) => Ok(None),
        Some(expr) => engine
            .eval_expr(origin, expr)
            .scalar()
            .number()
            .map(|n| Some(n.trunc()))
            .map_err(Value::Error),
    }
}

/// An optional numeric argument, `default` when left out.
fn option(
    engine: &mut Engine<'_>,
    origin: Origin,
    args: &[Expr],
    at: usize,
    default: f64,
) -> Result<f64, Value> {
    Ok(given(engine, origin, args, at)?.unwrap_or(default))
}

/// Header handling: whether the first row is headers, and whether to show them.
#[derive(Clone, Copy)]
struct Headers {
    present: bool,
    shown: bool,
    generated: bool,
}

impl Headers {
    /// Reads `field_headers`. Left out, the first row counts as headers when
    /// the first value is text and the one under it a number, and they are
    /// shown when there are several levels of fields.
    fn read(mode: Option<f64>, values: &[Vec<Value>], levels: bool) -> Result<Self, Value> {
        let mode = mode.unwrap_or_else(|| {
            let first = values.first().and_then(|r| r.first());
            let second = values.get(1).and_then(|r| r.first());
            let looks =
                matches!(first, Some(Value::Text(_))) && matches!(second, Some(Value::Number(_)));
            match (looks, levels) {
                (false, _) => 0.0,
                (true, false) => 1.0,
                (true, true) => 3.0,
            }
        });
        Ok(match mode {
            0.0 => Self {
                present: false,
                shown: false,
                generated: false,
            },
            1.0 => Self {
                present: true,
                shown: false,
                generated: false,
            },
            2.0 => Self {
                present: false,
                shown: true,
                generated: true,
            },
            3.0 => Self {
                present: true,
                shown: true,
                generated: false,
            },
            _ => return Err(Value::Error(CellError::Value)),
        })
    }

    /// The header row taken off `rows`, or names made up for its columns.
    fn take(self, rows: &mut Vec<Vec<Value>>, width: usize, stem: &str) -> Vec<Value> {
        if self.present && !rows.is_empty() {
            return rows.remove(0);
        }
        (1..=width)
            .map(|i| {
                Value::Text(if self.generated {
                    format!("{stem} {i}")
                } else {
                    String::new()
                })
            })
            .collect()
    }
}

/// The rows the filter keeps, all of them when there is none.
fn kept(
    engine: &mut Engine<'_>,
    origin: Origin,
    filter: Option<&Expr>,
    height: usize,
    headers: bool,
) -> Result<Vec<usize>, Value> {
    let Some(expr) = filter.filter(|e| !matches!(e, Expr::Missing)) else {
        return Ok((0..height).collect());
    };
    let mut flat: Vec<Value> = grid(engine.eval_expr(origin, expr))
        .into_iter()
        .flatten()
        .collect();
    // A filter may cover the header row or not.
    if headers && flat.len() == height + 1 {
        flat.remove(0);
    }
    if flat.len() != height {
        return Err(Value::Error(CellError::Value));
    }
    let mut rows = Vec::new();
    for (r, v) in flat.iter().enumerate() {
        match v {
            Value::Error(e) => return Err(Value::Error(*e)),
            other if other.boolean().unwrap_or(false) => rows.push(r),
            _ => {}
        }
    }
    Ok(rows)
}

fn error_in(rows: &[Vec<Value>]) -> Option<CellError> {
    rows.iter().flatten().find_map(|v| match v {
        Value::Error(e) => Some(*e),
        _ => None,
    })
}

/// Rows in both lists; both ascending.
fn both(a: &[usize], b: &[usize]) -> Vec<usize> {
    let (mut i, mut j, mut out) = (0, 0, Vec::new());
    while i < a.len() && j < b.len() {
        match a[i].cmp(&b[j]) {
            Ordering::Less => i += 1,
            Ordering::Greater => j += 1,
            Ordering::Equal => {
                out.push(a[i]);
                i += 1;
                j += 1;
            }
        }
    }
    out
}

/// A one-based column number as an index.
#[expect(
    clippy::cast_possible_truncation,
    clippy::cast_sign_loss,
    reason = "a small column index"
)]
fn index(n: f64) -> usize {
    (n.abs() as usize).saturating_sub(1)
}

/// How an axis sorts: by its field columns, each ascending unless named
/// negative, or by one summary column.
enum Sort {
    Fields(Vec<f64>),
    Summary { column: usize, descending: bool },
}

impl Sort {
    /// Reads `sort_order` against `width` field columns and `columns` summary
    /// columns. A vector may name field columns only.
    fn read(
        engine: &mut Engine<'_>,
        origin: Origin,
        args: &[Expr],
        at: usize,
        width: usize,
        columns: usize,
    ) -> Result<Self, Value> {
        let order: Vec<f64> = match args.get(at) {
            None | Some(Expr::Missing) => return Ok(Self::Fields(Vec::new())),
            Some(expr) => grid(engine.eval_expr(origin, expr))
                .into_iter()
                .flatten()
                .map(|v| v.number().map(f64::trunc).map_err(Value::Error))
                .collect::<Result<_, _>>()?,
        };
        if order
            .iter()
            .any(|&n| n == 0.0 || index(n) >= width + columns)
        {
            return Err(Value::Error(CellError::Value));
        }
        match order.as_slice() {
            [n] if index(*n) >= width => Ok(Self::Summary {
                column: index(*n) - width,
                descending: *n < 0.0,
            }),
            _ if order.iter().any(|&n| index(n) >= width) => Err(Value::Error(CellError::Value)),
            _ => Ok(Self::Fields(order)),
        }
    }

    /// Whether field column `c` sorts descending.
    fn descending(&self, c: usize) -> bool {
        match self {
            Self::Fields(order) => order.iter().any(|&n| index(n) == c && n < 0.0),
            Self::Summary { .. } => false,
        }
    }
}

/// One row (or column) of a report: the key it shows, how many of its
/// leading key columns pick its rows (none for the grand total), and the rows.
#[derive(Clone)]
struct Entry {
    key: Vec<Value>,
    depth: usize,
    members: Vec<usize>,
}

/// The rows (or the columns) of a report, laid out from their fields.
struct Axis<'f> {
    fields: &'f [Vec<Value>],
    width: usize,
    /// Total depth: 0 none, 1 the grand total, 2 and on subtotals too;
    /// negative puts them before what they total.
    depth: i64,
    sort: Sort,
    /// `field_relationship` 1: every field column sorts on its own, no
    /// subtotals.
    table: bool,
}

impl Axis<'_> {
    /// The entries over `rows`; `score` gives a group's summary in a column,
    /// for a sort by summary.
    fn entries(
        &self,
        rows: &[usize],
        score: &mut dyn FnMut(&[usize], usize) -> Value,
    ) -> Vec<Entry> {
        let mut out = Vec::new();
        if self.width == 0 {
            // No fields on this axis: one entry for all the rows.
            out.push(Entry {
                key: Vec::new(),
                depth: 0,
                members: rows.to_vec(),
            });
            return out;
        }
        let grand = Entry {
            key: total_label(self.width),
            depth: 0,
            members: rows.to_vec(),
        };
        if self.depth < 0 {
            out.push(grand.clone());
        }
        if self.table {
            let mut leaves = self.groups(rows, self.width);
            leaves.sort_by(|a, b| {
                (0..self.width)
                    .map(|c| {
                        let o = compare(&a.key[c], &b.key[c]);
                        if self.sort.descending(c) {
                            o.reverse()
                        } else {
                            o
                        }
                    })
                    .find(|o| o.is_ne())
                    .unwrap_or(Ordering::Equal)
            });
            self.by_summary(&mut leaves, score);
            out.extend(leaves);
        } else {
            self.level(0, rows, score, &mut out);
        }
        if self.depth > 0 {
            out.push(grand);
        }
        out
    }

    /// The distinct keys among `rows` on the first `depth` columns, in order
    /// of first appearance, each padded with blanks to the full width.
    fn groups(&self, rows: &[usize], depth: usize) -> Vec<Entry> {
        let mut out: Vec<Entry> = Vec::new();
        for &r in rows {
            let k = self.fields[r][..depth].to_vec();
            if let Some(e) = out.iter_mut().find(|e| same_key(&e.key[..depth], &k)) {
                e.members.push(r);
            } else {
                let mut padded = k;
                padded.resize(self.width, Value::Blank);
                out.push(Entry {
                    key: padded,
                    depth,
                    members: vec![r],
                });
            }
        }
        out
    }

    fn by_summary(&self, entries: &mut [Entry], score: &mut dyn FnMut(&[usize], usize) -> Value) {
        if let Sort::Summary { column, descending } = self.sort {
            let mut scored: Vec<(Value, Entry)> = entries
                .iter()
                .map(|e| (score(&e.members, column), e.clone()))
                .collect();
            scored.sort_by(|a, b| {
                let o = compare(&a.0, &b.0);
                if descending { o.reverse() } else { o }
            });
            for (slot, (_, e)) in entries.iter_mut().zip(scored) {
                *slot = e;
            }
        }
    }

    /// The groups of field `level` among `rows`, with what is under them.
    fn level(
        &self,
        level: usize,
        rows: &[usize],
        score: &mut dyn FnMut(&[usize], usize) -> Value,
        out: &mut Vec<Entry>,
    ) {
        let mut groups = self.groups(rows, level + 1);
        groups.sort_by(|a, b| {
            let o = compare(&a.key[level], &b.key[level]);
            if self.sort.descending(level) {
                o.reverse()
            } else {
                o
            }
        });
        self.by_summary(&mut groups, score);
        let last = level + 1 == self.width;
        let subtotal = !last && level as u64 + 2 <= self.depth.unsigned_abs();
        for group in groups {
            if last {
                out.push(group);
                continue;
            }
            if subtotal && self.depth < 0 {
                out.push(group.clone());
            }
            self.level(level + 1, &group.members, score, out);
            if subtotal && self.depth > 0 {
                out.push(group);
            }
        }
    }

    /// The rows of the group one level above `entry`: all of `rows` for a
    /// top-level group or a total.
    fn parent(&self, entry: &Entry, rows: &[usize]) -> Vec<usize> {
        let depth = entry.depth.saturating_sub(1);
        rows.iter()
            .copied()
            .filter(|&r| same_key(&self.fields[r][..depth], &entry.key[..depth]))
            .collect()
    }
}

/// Reads an axis's total depth: left out, the grand total and every subtotal
/// the fields allow (none in a table).
fn depth(given: Option<f64>, width: usize, table: bool) -> i64 {
    let most = i64::try_from(width.max(1)).unwrap_or(1);
    match given {
        #[expect(clippy::cast_possible_truncation, reason = "clamped below")]
        Some(d) => (d.clamp(-1e9, 1e9) as i64).clamp(-most, most),
        None if table => 1,
        None => most,
    }
}

/// Keys equal the way Excel groups them: by value, text without case.
fn same_key(a: &[Value], b: &[Value]) -> bool {
    a.len() == b.len()
        && a.iter()
            .zip(b)
            .all(|(x, y)| compare(x, y) == Ordering::Equal)
}

fn total_label(width: usize) -> Vec<Value> {
    let mut row = vec![Value::Blank; width];
    if let Some(first) = row.first_mut() {
        *first = Value::Text("Total".into());
    }
    row
}

/// The summary columns: each value column with each function.
fn summary_columns(values: usize, functions: usize) -> Vec<(usize, usize)> {
    (0..values)
        .flat_map(|v| (0..functions).map(move |f| (v, f)))
        .collect()
}

/// The column of `values` at `c` over `rows`.
fn pick(values: &[Vec<Value>], rows: &[usize], c: usize) -> Vec<Value> {
    rows.iter().map(|&r| values[r][c].clone()).collect()
}

/// `GROUPBY(row_fields, values, function, [field_headers], [total_depth],
/// [sort_order], [filter_array], [field_relationship])`
pub fn groupby(engine: &mut Engine<'_>, origin: Origin, args: &[Expr]) -> Value {
    match groupby_inner(engine, origin, args) {
        Ok(v) | Err(v) => v,
    }
}

fn groupby_inner(engine: &mut Engine<'_>, origin: Origin, args: &[Expr]) -> Result<Value, Value> {
    if args.len() < 3 || args.len() > 8 {
        return Err(Value::Error(CellError::Value));
    }
    let mut fields = grid(engine.eval_expr(origin, &args[0]));
    let mut values = grid(engine.eval_expr(origin, &args[1]));
    let functions = functions(engine, origin, &args[2])?;
    if let Some(e) = error_in(&fields).or_else(|| error_in(&values)) {
        return Err(Value::Error(e));
    }
    if fields.len() != values.len() || fields.is_empty() {
        return Err(Value::Error(CellError::Value));
    }
    let width = fields[0].len();
    let value_width = values[0].len();
    let headers = Headers::read(given(engine, origin, args, 3)?, &values, width > 1)?;
    let table = match option(engine, origin, args, 7, 0.0)? {
        0.0 => false,
        1.0 => true,
        _ => return Err(Value::Error(CellError::Value)),
    };
    let columns = summary_columns(value_width, functions.len());
    let total_depth = depth(given(engine, origin, args, 4)?, width, table);
    let sort = Sort::read(engine, origin, args, 5, width, columns.len())?;
    let field_names = headers.take(&mut fields, width, "Row Field");
    let value_names = headers.take(&mut values, value_width, "Value");
    let axis = Axis {
        fields: &fields,
        width,
        depth: total_depth,
        sort,
        table,
    };
    let rows = kept(engine, origin, args.get(6), fields.len(), headers.present)?;

    let cell = |engine: &mut Engine<'_>, members: &[usize], c: usize| {
        let (v, f) = columns[c];
        let total = functions[f].takes_total().then(|| pick(&values, &rows, v));
        functions[f].apply(engine, origin, pick(&values, members, v), total)
    };
    let entries = axis.entries(&rows, &mut |members, c| cell(engine, members, c));

    let mut out = Vec::new();
    if headers.shown {
        let mut row = field_names;
        row.extend(columns.iter().map(|&(v, _)| value_names[v].clone()));
        out.push(row);
    }
    if functions.len() > 1 {
        let mut row = vec![Value::Blank; width];
        row.extend(columns.iter().map(|&(_, f)| functions[f].caption()));
        out.push(row);
    }
    for entry in entries {
        let mut row = entry.key;
        for c in 0..columns.len() {
            row.push(cell(engine, &entry.members, c));
        }
        out.push(row);
    }
    Ok(Value::array(out))
}

/// `PIVOTBY(row_fields, col_fields, values, function, [field_headers],
/// [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order],
/// [filter_array], [relative_to])`
pub fn pivotby(engine: &mut Engine<'_>, origin: Origin, args: &[Expr]) -> Value {
    match pivotby_inner(engine, origin, args) {
        Ok(v) | Err(v) => v,
    }
}

fn pivotby_inner(engine: &mut Engine<'_>, origin: Origin, args: &[Expr]) -> Result<Value, Value> {
    if args.len() < 4 || args.len() > 11 {
        return Err(Value::Error(CellError::Value));
    }
    let mut row_fields = grid(engine.eval_expr(origin, &args[0]));
    let mut col_fields = grid(engine.eval_expr(origin, &args[1]));
    let mut values = grid(engine.eval_expr(origin, &args[2]));
    let functions = functions(engine, origin, &args[3])?;
    for g in [&row_fields, &col_fields, &values] {
        if let Some(e) = error_in(g) {
            return Err(Value::Error(e));
        }
    }
    if row_fields.len() != values.len() || col_fields.len() != values.len() || values.is_empty() {
        return Err(Value::Error(CellError::Value));
    }
    let (row_width, col_width, value_width) =
        (row_fields[0].len(), col_fields[0].len(), values[0].len());
    let levels = row_width > 1 || col_width > 1;
    let headers = Headers::read(given(engine, origin, args, 4)?, &values, levels)?;
    let summaries = summary_columns(value_width, functions.len());
    let row_depth = depth(given(engine, origin, args, 5)?, row_width, false);
    let row_sort = Sort::read(engine, origin, args, 6, row_width, summaries.len())?;
    let col_depth = depth(given(engine, origin, args, 7)?, col_width, false);
    let col_sort = Sort::read(engine, origin, args, 8, col_width, summaries.len())?;
    let relative @ 0.0..=4.0 = option(engine, origin, args, 10, 0.0)? else {
        return Err(Value::Error(CellError::Value));
    };
    let row_names = headers.take(&mut row_fields, row_width, "Row Field");
    let _ = headers.take(&mut col_fields, col_width, "Col Field");
    let value_names = headers.take(&mut values, value_width, "Value");
    let rows = kept(engine, origin, args.get(9), values.len(), headers.present)?;

    let row_axis = Axis {
        fields: &row_fields,
        width: row_width,
        depth: row_depth,
        sort: row_sort,
        table: false,
    };
    let col_axis = Axis {
        fields: &col_fields,
        width: col_width,
        depth: col_depth,
        sort: col_sort,
        table: false,
    };
    let summarise = |engine: &mut Engine<'_>, members: &[usize], c: usize| {
        let (v, f) = summaries[c];
        functions[f].apply(engine, origin, pick(&values, members, v), None)
    };
    let row_entries = row_axis.entries(&rows, &mut |m, c| summarise(engine, m, c));
    let col_entries = col_axis.entries(&rows, &mut |m, c| summarise(engine, m, c));

    // Each column of the report: a column entry and a summary column.
    let columns: Vec<(&Entry, usize)> = col_entries
        .iter()
        .flat_map(|e| (0..summaries.len()).map(move |c| (e, c)))
        .collect();

    let mut out = pivot_headers(
        &columns,
        col_width,
        headers,
        row_names,
        &value_names,
        &summaries,
        &functions,
    );
    for row_entry in &row_entries {
        let mut line = row_entry.key.clone();
        for (col_entry, c) in &columns {
            let members = both(&row_entry.members, &col_entry.members);
            if members.is_empty() {
                line.push(Value::Blank);
                continue;
            }
            let (v, f) = summaries[*c];
            let total = functions[f].takes_total().then(|| {
                let set = match relative {
                    0.0 => col_entry.members.clone(),
                    1.0 => row_entry.members.clone(),
                    2.0 => rows.clone(),
                    3.0 => both(&col_entry.members, &row_axis.parent(row_entry, &rows)),
                    _ => both(&row_entry.members, &col_axis.parent(col_entry, &rows)),
                };
                pick(&values, &set, v)
            });
            line.push(functions[f].apply(engine, origin, pick(&values, &members, v), total));
        }
        out.push(line);
    }
    Ok(Value::array(out))
}

/// The header rows of a `PIVOTBY`: a row per column field with its keys over
/// the columns, then the row of value names and the row of function names
/// when there are any.
fn pivot_headers(
    columns: &[(&Entry, usize)],
    col_width: usize,
    headers: Headers,
    row_names: Vec<Value>,
    value_names: &[Value],
    summaries: &[(usize, usize)],
    functions: &[Function],
) -> Vec<Vec<Value>> {
    let row_width = row_names.len();
    let mut out: Vec<Vec<Value>> = Vec::new();
    for level in 0..col_width {
        let mut row = vec![Value::Blank; row_width];
        row.extend(columns.iter().map(|(e, c)| {
            if *c == 0 {
                e.key[level].clone()
            } else {
                Value::Blank
            }
        }));
        out.push(row);
    }
    if value_names.len() > 1 || headers.shown {
        let mut row = if headers.shown {
            row_names
        } else {
            vec![Value::Blank; row_width]
        };
        row.extend(columns.iter().map(|(_, c)| {
            if headers.shown {
                value_names[summaries[*c].0].clone()
            } else {
                Value::Blank
            }
        }));
        out.push(row);
    }
    if functions.len() > 1 {
        let mut row = vec![Value::Blank; row_width];
        row.extend(
            columns
                .iter()
                .map(|(_, c)| functions[summaries[*c].1].caption()),
        );
        out.push(row);
    }
    out
}

/// `ROLLING(array, window, function, [min_periods])` - `function` over the
/// last `window` rows up to each row, column by column.
///
/// Not an Excel function: proposed in the 2026 specification this engine
/// follows for its newest functions. A window holding fewer than
/// `min_periods` values (all of them unless given) is `#N/A`, so the first
/// `window - 1` rows are.
pub fn rolling(engine: &mut Engine<'_>, origin: Origin, args: &[Expr]) -> Value {
    rolling_inner(engine, origin, args).unwrap_or_else(|e| e)
}

fn rolling_inner(engine: &mut Engine<'_>, origin: Origin, args: &[Expr]) -> Result<Value, Value> {
    let ([array, _, function] | [array, _, function, _]) = args else {
        return Err(Value::Error(CellError::Value));
    };
    let values = engine.eval_expr(origin, array);
    if let Value::Error(e) = values {
        return Err(Value::Error(e));
    }
    let values = grid(values);
    let window = option(engine, origin, args, 1, 0.0)?;
    let window = super::lookup::index_within(window, values.len())
        .ok_or(Value::Error(CellError::Value))?
        + 1;
    #[expect(
        clippy::cast_precision_loss,
        reason = "a window is at most the rows of an array"
    )]
    let least = option(engine, origin, args, 3, window as f64)?;
    if least < 1.0 {
        return Err(Value::Error(CellError::Value));
    }
    let summary = Function::read(engine, origin, function)?;
    let columns = values.first().map_or(0, Vec::len);
    let mut out = vec![Vec::with_capacity(columns); values.len()];
    for c in 0..columns {
        for (i, line) in out.iter_mut().enumerate() {
            let start = (i + 1).saturating_sub(window);
            let slice: Vec<Value> = values[start..=i].iter().map(|r| r[c].clone()).collect();
            let present = slice.iter().filter(|v| !matches!(v, Value::Blank)).count();
            // ponytail: the function runs on every window from scratch, so
            // the cost is rows x window; running sums would make SUM and
            // AVERAGE linear, if a million-row window ever matters.
            #[expect(clippy::cast_precision_loss, reason = "a count of cells")]
            line.push(if (present as f64) < least {
                Value::Error(CellError::Na)
            } else {
                summary.apply(engine, origin, slice, None)
            });
        }
    }
    Ok(Value::array(out))
}

/// `PERCENTOF(data_subset, data_all)`
pub fn percentof(args: &[Arg]) -> Value {
    let [subset, all] = args else {
        return Value::Error(CellError::Value);
    };
    if let Some(e) = first_error(args) {
        return Value::Error(e);
    }
    let (Ok(part), Ok(whole)) = (
        aggregate_numbers(std::slice::from_ref(subset)),
        aggregate_numbers(std::slice::from_ref(all)),
    ) else {
        return Value::Error(CellError::Value);
    };
    let whole: f64 = whole.iter().sum();
    if whole == 0.0 {
        return Value::Error(CellError::Div0);
    }
    Value::Number(part.iter().sum::<f64>() / whole)
}

/// `TRIMRANGE(range, [trim_rows], [trim_cols])`: the range without its empty
/// outer rows and columns. 0 trims nothing, 1 the leading ones, 2 the
/// trailing ones, 3 (the default) both.
pub fn trimrange(args: &[Arg]) -> Value {
    let Some((range, rest)) = args.split_first() else {
        return Value::Error(CellError::Value);
    };
    if rest.len() > 2 {
        return Value::Error(CellError::Value);
    }
    let how = |i: usize| -> Result<u8, CellError> {
        match rest.get(i) {
            None => Ok(3),
            Some(a) if a.missing() => Ok(3),
            Some(a) => match a.number()?.trunc() {
                #[expect(
                    clippy::cast_possible_truncation,
                    clippy::cast_sign_loss,
                    reason = "checked to be 0..=3"
                )]
                n if (0.0..=3.0).contains(&n) => Ok(n as u8),
                _ => Err(CellError::Value),
            },
        }
    };
    let (rows_how, cols_how) = match (how(0), how(1)) {
        (Ok(r), Ok(c)) => (r, c),
        (Err(e), _) | (_, Err(e)) => return Value::Error(e),
    };
    let grid = grid(range.value.clone());
    let blank = |v: &Value| matches!(v, Value::Blank);
    let height = grid.len();
    let width = grid.first().map_or(0, Vec::len);
    let row_empty = |r: usize| grid[r].iter().all(blank);
    let col_empty = |c: usize| grid.iter().all(|row| row.get(c).is_none_or(blank));
    let span = |len: usize, how: u8, empty: &dyn Fn(usize) -> bool| {
        let mut start = 0;
        let mut end = len;
        if how & 1 == 1 {
            while start < end && empty(start) {
                start += 1;
            }
        }
        if how & 2 == 2 {
            while end > start && empty(end - 1) {
                end -= 1;
            }
        }
        start..end
    };
    let rows = span(height, rows_how, &row_empty);
    let cols = span(width, cols_how, &col_empty);
    if rows.is_empty() || cols.is_empty() {
        return Value::Error(CellError::Calc);
    }
    Value::array(
        grid[rows]
            .iter()
            .map(|row| row[cols.clone()].to_vec())
            .collect(),
    )
}
