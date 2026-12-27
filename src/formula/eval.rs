//! Computing a parsed formula against a workbook.
//!
//!
//! An engine could walk a stack in reverse Polish notation; this walks the tree the
//! parser built. A cell that holds a formula is computed when something reads
//! it, and the result is remembered, so a sheet of formulas that all refer to
//! one another is evaluated once rather than once per reader.

use crate::coordinate::{CellRef, Col, Range, Row};
use crate::error::CellError;
use crate::formula::custom::CustomFunctions;
use crate::formula::functions;
use crate::formula::parser::{BinaryOp, Expr, Structured, TablePart, UnaryOp, parse};
pub use crate::formula::steps::{Step, steps, steps_with};
use crate::formula::value::{Value, compare};
use crate::formula::what_if::SeekLimits;
use crate::model::{CellValue, Spreadsheet};
use crate::progress::{Options, Stage};
use std::collections::{HashMap, HashSet};

/// The maps of the pass, keyed by positions: a cell, a rectangle, a formula's
/// number in the index. Hashing those keys with the default `SipHash` was 5 %
/// of a recalculation. Keys made from text in the file - a formula, a name -
/// stay on `SipHash`, which a file cannot pick collisions for.
type CellMap<K, V> = HashMap<K, V, std::hash::BuildHasherDefault<Positions>>;
/// A set of the same keys.
type CellSet<K> = HashSet<K, std::hash::BuildHasherDefault<Positions>>;

/// A multiply-and-add hash of integer keys, as `rustc-hash` does it. A file
/// chooses which cells hold formulas, so it can crowd a bucket, but only
/// among the cells of one workbook, which the sheet size bounds.
#[derive(Default)]
struct Positions(u64);

impl std::hash::Hasher for Positions {
    fn write(&mut self, bytes: &[u8]) {
        for chunk in bytes.chunks(8) {
            let mut word = [0; 8];
            word[..chunk.len()].copy_from_slice(chunk);
            self.add(u64::from_le_bytes(word));
        }
    }
    fn write_u32(&mut self, n: u32) {
        self.add(u64::from(n));
    }
    fn write_u64(&mut self, n: u64) {
        self.add(n);
    }
    fn write_usize(&mut self, n: usize) {
        self.add(n as u64);
    }
    fn finish(&self) -> u64 {
        // The multiply leaves its best bits at the top; the table indexes by
        // the bottom ones.
        self.0.rotate_left(26)
    }
}

impl Positions {
    fn add(&mut self, word: u64) {
        const K: u64 = 0xf135_7aea_2e62_a9c5;
        self.0 = self.0.wrapping_add(word).wrapping_mul(K);
    }
}
use std::sync::{Arc, OnceLock};

/// Where a formula sits: which sheet it belongs to and which cell holds it.
///
/// A relative reference means nothing without it, and neither do `ROW()` or
/// `COLUMN()` called with no argument.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Origin {
    /// Tab index of the sheet the formula lives on.
    pub sheet: usize,
    /// The cell the formula lives in.
    pub at: CellRef,
}

impl Origin {
    /// A formula in cell `at` of sheet `sheet`.
    #[must_use]
    pub const fn new(sheet: usize, at: CellRef) -> Self {
        Self { sheet, at }
    }
}

/// Largest number of cells a single reference may pull in.
///
/// `A:A` is a million cells and `1:1` sixteen thousand; the reference is
/// clipped to the part of the sheet that holds anything, but a workbook is
/// untrusted input, so there is a hard ceiling as well. The same ceiling holds
/// for an array a formula builds: `EXPAND`, a row times a column, a function
/// lifted over two arrays.
pub(crate) const MAX_RANGE_CELLS: usize = 4_000_000;

/// How deep a chain of formulas reading formulas is followed in one go.
///
/// A cell is computed when something reads it, so `A1=A2+1, A2=A3+1, ...` down
/// a whole column recurses once per link, and a few thousand links overflow
/// the stack of a normal thread. So the chain is cut here: the cell at this
/// depth is set aside ([`Engine::deferred`]), everything above it unwinds
/// without being cached, the cell is computed from the top, and the read that
/// needed it is tried again. A chain of any length costs its length in work
/// and this much in stack. A hundred links fit the two megabytes of a test
/// thread in a debug build with room to spare; five hundred did not.
const MAX_CHAIN_DEPTH: usize = 100;

/// A sheet, as a reference names it (`None` for the formula's own), and a
/// rectangle on it.
type Reference = (Option<String>, Range);

/// Evaluates formulas against a workbook.
pub struct Engine<'a> {
    book: &'a Spreadsheet,
    /// Values already computed, so a cell read many times is computed once.
    cache: CellMap<(usize, CellRef), Value>,
    /// Cells being computed right now, which is how a cycle is spotted.
    running: CellSet<(usize, CellRef)>,
    /// Names being resolved right now, for the same reason: a name may stand
    /// for a formula that mentions the name.
    resolving: HashSet<String>,
    /// Functions the caller added, which are tried after the built-ins.
    custom: Option<&'a CustomFunctions>,
    /// Names bound by `LET` and by the parameters of a running `LAMBDA`, the
    /// innermost last. A name is looked up here before the workbook's defined
    /// names, so a parameter shadows a name of the book, as it does in Excel.
    scope: Vec<(String, Value)>,
    /// Beside each binding of `scope`, the reference it was bound to, when
    /// `LET` named a range: `LET(r, A1:A9, r)` narrows and `r:B9` spans as the
    /// range would, which a value without an address cannot.
    scope_refs: Vec<Option<Reference>>,
    /// Used range of each sheet, computed on demand. `Worksheet::dimension`
    /// walks every cell of the sheet, and `clip` asks for it on every
    /// reference; on a workbook of a quarter million cells that scan is the
    /// whole cost of a recalculation. An empty sheet stays `None` and is asked
    /// again, which costs nothing: it has no cells to walk.
    dims: Vec<Option<Range>>,
    /// Rectangles already read, by sheet. A column a thousand formulas read,
    /// as `SKEW(E$17:E$316)` down a sheet, would otherwise be rebuilt cell by
    /// cell a thousand times.
    ranges: CellMap<(usize, Range), Value>,
    /// Rectangles only one formula has read so far, kept while it is
    /// computed ([`Engine::next_formula`] lets them go). On COIN 94 % of the
    /// cells kept for a pass were in such rectangles - `AC100:FO100`,
    /// `AD100:FO100`, ... one per formula, each read a few times by it alone -
    /// 11 million values held to the end for nothing.
    own_ranges: CellMap<(usize, Range), Value>,
    /// The first formula to read each rectangle; a second one moves it to
    /// `ranges`. A pass on several threads keeps this in [`Shared`].
    first_reader: CellMap<(usize, Range), (usize, CellRef)>,
    /// How many times a cell was read while it was still being computed. A
    /// rectangle read across such a moment holds a stand-in error, not the
    /// cell's value, and must not be kept.
    cycle_hits: u64,
    /// A cell too deep in a chain to compute where it was asked for, to be
    /// computed from the top first. While it is set, nothing computed is
    /// cached: those values stand on its stand-in error.
    deferred: Option<(usize, CellRef)>,
    /// Cells set aside for a deeper one they read, still to be finished.
    waiting: CellSet<(usize, CellRef)>,
    /// Files a reference named by file asked for and no link held, as
    /// [`missing_files`] reports them for references built while computing.
    missing: Vec<String>,
    /// The defined names by their lower-cased name, built on first use. A
    /// book with seven hundred names and formulas naming them on every row
    /// cannot afford a walk of the list per mention.
    name_index: Option<HashMap<String, Vec<usize>>>,
    /// Formula texts already parsed that are read again and again: what a
    /// defined name stands for, and the text `INDIRECT` is handed. `None` for
    /// a text that does not parse.
    parsed: HashMap<String, Option<Arc<Expr>>>,
    /// Whether a range given where one value goes narrows to one cell: on
    /// while a formula that is not an array formula runs.
    implicit: bool,
    /// The top left cells of the workbook's array formulas, built on first
    /// use.
    array_starts: Option<CellSet<(usize, CellRef)>>,
    /// Every cell of an array formula's area but its top left one, and the
    /// area, built on first use.
    array_cells: Option<CellMap<(usize, CellRef), Range>>,
    /// Results other engines finished in a parallel pass, looked at before a
    /// formula cell is computed here.
    shared: Option<&'a Shared>,
    /// The formula cells this pass recomputes. Any other formula cell answers
    /// with the result stored beside it, which is what makes an edit cost the
    /// formulas it touched rather than everything above them as well.
    stale: Option<&'a CellSet<(usize, CellRef)>>,
    /// What each formula on a cycle worked out to on the previous round of
    /// an iterative pass. Set, a cell read while it is still being computed
    /// answers this instead of `#REF!`, which is how Excel steps a circular
    /// reference when iteration is on.
    previous: Option<&'a CellMap<(usize, CellRef), Value>>,
    /// Whether a cell was met while it was still being computed: a cycle,
    /// one the index could not see when it is met outside the pass's tail.
    circular: bool,
    /// Whether a cell met again while it is being computed answers what it
    /// holds rather than `#REF!` ([`Options::keeping_circular_values`]).
    keep_circular: bool,
}

/// The results of a parallel pass, one slot per formula of the index, which
/// every engine of the pass reads and the one that computes a formula fills.
pub(crate) struct Shared {
    slots: CellMap<(usize, CellRef), usize>,
    values: Vec<std::sync::OnceLock<Value>>,
    /// Whether an engine has taken a formula on. One that finds a cell taken
    /// waits a little for the answer instead of computing the same chain
    /// beside it.
    claimed: Vec<std::sync::atomic::AtomicBool>,
    /// Rectangles read, as `Engine::ranges` keeps them for one engine: a
    /// table sixteen engines each read into a copy of their own was sixteen
    /// copies.
    ranges: std::sync::RwLock<CellMap<(usize, Range), Value>>,
    /// The first formula to read each rectangle, as `Engine::first_reader`.
    first_reader: std::sync::Mutex<CellMap<(usize, Range), (usize, CellRef)>>,
    /// Whether any engine met a cycle, as `Engine::circular` for one.
    circular: std::sync::atomic::AtomicBool,
}

impl Shared {
    fn slot(&self, sheet: usize, at: CellRef) -> Option<usize> {
        self.slots.get(&(sheet, at)).copied()
    }

    fn range(&self, sheet: usize, range: Range) -> Option<Value> {
        self.ranges.read().ok()?.get(&(sheet, range)).cloned()
    }

    /// Whether a formula other than `reader` has read the rectangle; the
    /// first to ask is remembered.
    fn read_by_another(&self, sheet: usize, range: Range, reader: (usize, CellRef)) -> bool {
        self.first_reader
            .lock()
            .is_ok_and(|mut first| *first.entry((sheet, range)).or_insert(reader) != reader)
    }

    fn keep_range(&self, sheet: usize, range: Range, value: &Value) {
        if let Ok(mut ranges) = self.ranges.write() {
            ranges
                .entry((sheet, range))
                .or_insert_with(|| value.clone());
        }
    }

    fn get(&self, sheet: usize, at: CellRef) -> Option<&Value> {
        self.slots
            .get(&(sheet, at))
            .and_then(|&slot| self.values[slot].get())
    }

    /// Takes the formula on, or waits briefly for whoever did.
    ///
    /// The wait is bounded: two engines can be waiting for cells that read
    /// each other - a circular reference through a reference built at
    /// evaluation time - and each has to get on with it rather than hold.
    fn claim(&self, slot: usize) -> Option<&Value> {
        use std::sync::atomic::Ordering;
        if !self.claimed[slot].swap(true, Ordering::AcqRel) {
            return None;
        }
        for _ in 0..WAIT_SPINS {
            if let Some(value) = self.values[slot].get() {
                return Some(value);
            }
            std::thread::yield_now();
        }
        None
    }
}

/// No formula cell to recompute: see [`Engine::on_stored_results`].
static NONE_STALE: std::sync::LazyLock<CellSet<(usize, CellRef)>> =
    std::sync::LazyLock::new(CellSet::default);

impl<'a> Engine<'a> {
    /// The same engine reading every formula cell that has a stored result
    /// as that result, the way a cell shows it, rather than computing it and
    /// what it reads again. For questions about what the sheet shows now -
    /// conditional formatting, validation - where recomputing the book under
    /// each cell costs the whole dependency chain. A formula cell with no
    /// stored result is still computed.
    #[must_use]
    pub fn on_stored_results(mut self) -> Self {
        self.stale = Some(&NONE_STALE);
        self
    }

    /// The same engine answering a cell met while it is being computed with
    /// what it holds, 0 when that is nothing, rather than `#REF!`.
    #[cfg(feature = "write")]
    pub(crate) fn keeping_circular_values(mut self) -> Self {
        self.keep_circular = true;
        self
    }

    /// An engine over a workbook.
    #[must_use]
    pub fn new(book: &'a Spreadsheet) -> Self {
        Self {
            book,
            cache: CellMap::default(),
            running: CellSet::default(),
            resolving: HashSet::new(),
            custom: None,
            scope: Vec::new(),
            scope_refs: Vec::new(),
            dims: vec![None; book.sheets().len()],
            ranges: CellMap::default(),
            own_ranges: CellMap::default(),
            first_reader: CellMap::default(),
            cycle_hits: 0,
            deferred: None,
            waiting: CellSet::default(),
            missing: Vec::new(),
            name_index: None,
            parsed: HashMap::new(),
            implicit: false,
            array_starts: None,
            array_cells: None,
            shared: None,
            stale: None,
            previous: None,
            circular: false,
            keep_circular: false,
        }
    }

    /// An engine that also knows the caller's own functions.
    ///
    /// A name the built-ins claim stays theirs: a workbook where `SUM` means
    /// something else is a workbook nobody else can read.
    #[must_use]
    pub fn with_functions(book: &'a Spreadsheet, custom: &'a CustomFunctions) -> Self {
        Self {
            custom: Some(custom),
            ..Self::new(book)
        }
    }

    /// The caller's functions, if any were given.
    #[must_use]
    pub const fn custom(&self) -> Option<&'a CustomFunctions> {
        self.custom
    }

    /// The workbook being evaluated.
    #[must_use]
    pub const fn book(&self) -> &'a Spreadsheet {
        self.book
    }

    /// Computes a formula as if it sat at `origin`.
    ///
    /// A formula that does not parse is `#NAME?`, which is what Excel shows
    /// for text it cannot make sense of.
    ///
    /// A whole formula never answers "empty": `=B3` over an empty cell is 0,
    /// as it is in Excel. Inside the formula emptiness is still itself, which
    /// is what lets `ISBLANK` and `COUNTBLANK` tell the two apart. An answer
    /// covering a single cell is likewise handed back as that cell's value.
    pub fn eval(&mut self, origin: Origin, formula: &str) -> Value {
        match parse(formula) {
            Ok(expr) => self.eval_tree(origin, &expr),
            Err(_) => Value::Error(CellError::Name),
        }
    }

    /// The same for a formula already parsed.
    pub fn eval_tree(&mut self, origin: Origin, expr: &Expr) -> Value {
        let value = self.eval_part(origin, expr);
        // A result of one cell is that cell: `INDEX(A1:A3,2)` is a number, not
        // a one-element array, and neither is `{5}`.
        let value = match value {
            Value::Array(rows) if rows.len() == 1 && rows[0].len() == 1 => {
                rows.first().and_then(|r| r.first()).cloned()
            }
            other => Some(other),
        };
        match value {
            Some(Value::Blank) | None => Value::Number(0.0),
            Some(other) => other,
        }
    }

    /// Computes a part of the formula at `origin` where one value is
    /// wanted, as the formula itself would: a range narrows unless the
    /// formula is an array one.
    pub(crate) fn eval_part(&mut self, origin: Origin, expr: &Expr) -> Value {
        let single = self.holds_single_formula(origin);
        let saved = std::mem::replace(&mut self.implicit, single);
        let value = self.eval_value(origin, expr);
        self.implicit = saved;
        value
    }

    /// Computes an expression where one value is wanted.
    ///
    /// Outside an array formula a range given where a value goes stands for
    /// one of its cells, the one in the formula's own row or column: `=A1:A9`
    /// in B5 is A5, and so is `A1:A9*2` read as `A5*2`. Excel calls this
    /// implicit intersection. A range the formula's row and column miss is
    /// `#VALUE!`. Inside an array formula, or an array parameter, the range
    /// stays whole.
    ///
    /// A reference narrows when it can be told before its cells are read: a
    /// range, a table column, a defined name, `INDEX` with literal
    /// positions, `OFFSET` and `INDIRECT`, and the branch `IF` or `CHOOSE`
    /// takes when that branch is one of these.
    ///
    /// `INDEX` narrows with computed positions too, and so does a `LET` whose
    /// body is one of these or a name bound to a reference: its body is
    /// computed here, where one value is wanted, rather than handed back.
    ///
    /// ponytail: a reference that crosses a lambda call or comes out of any
    /// other function arrives as an array and shows its top left value,
    /// because values carry no address. Narrowing those means a reference
    /// value in `Value`.
    pub(crate) fn eval_value(&mut self, origin: Origin, expr: &Expr) -> Value {
        if self.implicit
            && let Expr::Call { name, args } = expr
            && name == "LET"
        {
            return crate::formula::functions::lambda::let_in(self, origin, args, true);
        }
        match self.narrowed(origin, expr) {
            Some(Ok(cell)) => self.eval_expr(origin, &cell),
            Some(Err(e)) => Value::Error(e),
            None => self.eval_expr(origin, expr),
        }
    }

    /// The cell a reference narrows to where one value is wanted, as an
    /// expression; `None` when nothing narrows: the formula is an array one,
    /// or the expression is not a reference to several cells.
    pub(crate) fn narrowed(
        &mut self,
        origin: Origin,
        expr: &Expr,
    ) -> Option<std::result::Result<Expr, CellError>> {
        if !self.implicit {
            return None;
        }
        let (sheet, area) = self.area_within(origin, expr, 0, false)?;
        let at = origin.at;
        let col = if area.width() == 1 {
            area.start.col
        } else if (area.start.col..=area.end.col).contains(&at.col) {
            at.col
        } else {
            return Some(Err(CellError::Value));
        };
        let row = if area.height() == 1 {
            area.start.row
        } else if (area.start.row..=area.end.row).contains(&at.row) {
            at.row
        } else {
            return Some(Err(CellError::Value));
        };
        let cell = CellRef::new(col, row);
        Some(Ok(Expr::Range {
            sheet,
            range: Range {
                start: cell,
                end: cell,
            },
            anchors: crate::formula::parser::Anchors::default(),
        }))
    }

    /// Runs `body` where ranges stay whole, as an array parameter takes them:
    /// `SUMPRODUCT((A1:A9>1)*B1:B9)` compares every cell.
    pub(crate) fn in_array<T>(&mut self, body: impl FnOnce(&mut Self) -> T) -> T {
        let saved = std::mem::replace(&mut self.implicit, false);
        let out = body(self);
        self.implicit = saved;
        out
    }

    /// Whether the cell holds a formula that is not an array formula: the
    /// formulas implicit intersection applies to. A formula asked about from
    /// outside any cell - `Book.evaluate` - keeps its ranges whole.
    fn holds_single_formula(&mut self, origin: Origin) -> bool {
        let book = self.book;
        let Some(sheet) = book.sheet(origin.sheet) else {
            return false;
        };
        if !matches!(
            sheet.get(origin.at).map(|c| &c.value),
            Some(CellValue::Formula { .. })
        ) {
            return false;
        }
        let starts = self.array_starts.get_or_insert_with(|| {
            book.sheets()
                .iter()
                .enumerate()
                .flat_map(|(i, ws)| ws.array_formulas.iter().map(move |r| (i, r.start)))
                .collect()
        });
        !starts.contains(&(origin.sheet, origin.at))
    }

    /// The rectangle of several cells an expression refers to: a range, a
    /// structured reference, a defined name or `LET` name standing for one of
    /// those, `OFFSET`, `INDIRECT`, or the branch `IF` or `CHOOSE` takes. The
    /// sheet is named as the reference names it; `None` is the formula's own.
    /// `None` overall for a single cell, except the one cell `INDEX`,
    /// `OFFSET` or `INDIRECT` picks, whose positions are computed to tell it.
    pub fn area_of(&mut self, origin: Origin, expr: &Expr) -> Option<(Option<String>, Range)> {
        self.area_within(origin, expr, 0, false)
    }

    /// The sheet and rectangle any reference expression means, one cell
    /// included: a range or cell, a structured reference, a defined name,
    /// `INDEX`, `OFFSET`, `INDIRECT`, the branch `IF` or `CHOOSE` takes. What a
    /// form control's linked cell or input range points at. `None` for an
    /// expression that is not a reference.
    pub fn reference_of(&mut self, origin: Origin, expr: &Expr) -> Option<(Option<String>, Range)> {
        self.area_within(origin, expr, 0, true)
    }

    /// The sheet and rectangle `OFFSET(reference, rows, cols, [height],
    /// [width])` means, its arguments as parsed; a negative height or width
    /// grows the rectangle up or left from the moved corner, as Excel does.
    ///
    /// # Errors
    /// [`CellError::Ref`] off the sheet or for a zero size, [`CellError::Value`]
    /// for a wrong argument count, and any error an argument computes to.
    pub fn offset_area(
        &mut self,
        origin: Origin,
        args: &[Expr],
    ) -> core::result::Result<(Option<String>, Range), CellError> {
        crate::formula::functions::lookup::offset_area(self, origin, args)
    }

    fn area_within(
        &mut self,
        origin: Origin,
        expr: &Expr,
        depth: u8,
        single: bool,
    ) -> Option<(Option<String>, Range)> {
        let (sheet, area) = match expr {
            Expr::Range { sheet, range, .. } if single || range.start != range.end => {
                (sheet.clone(), *range)
            }
            Expr::Structured(reference) => {
                let (sheet, range) = self.resolve_table(origin, reference).ok()?;
                (Some(sheet), range)
            }
            // `A1:INDEX(A:A, n)`: each side is any reference, one cell or
            // computed, and the answer is the rectangle covering both.
            Expr::Binary(BinaryOp::Span, a, b) => self.span_area(origin, a, b, depth)?,
            // A `LET` name stands for what it was bound to, shadowing the book.
            Expr::Name(name) if self.scope.iter().any(|(b, _)| b.eq_ignore_ascii_case(name)) => {
                self.bound_reference(name)?
            }
            // A name standing for a name is followed, but not for ever.
            Expr::Name(name)
                if depth < 8 && !self.scope.iter().any(|(b, _)| b.eq_ignore_ascii_case(name)) =>
            {
                let (scope, bare) = self.name_scope(origin, name);
                let found = self.defined_name(bare, scope)?;
                let book = self.book;
                let tree = self.parsed(book.defined_names[found].formula.as_str())?;
                return self.area_within(origin, &tree, depth + 1, single);
            }
            Expr::Call { name, args } if name == "INDEX" => {
                let (sheet, area) = self.area_within(origin, args.first()?, depth, single)?;
                let mut row = self.index_position(origin, args.get(1))?;
                let mut col = self.index_position(origin, args.get(2))?;
                // `INDEX(B5:F5, 3)` picks the column, as the function does.
                if args.len() == 2 && area.height() == 1 {
                    (row, col) = (1, row);
                }
                let pick = |from: u32, len: u32, at: u32| match at {
                    0 => Some((from, from + len - 1)),
                    k if k <= len => Some((from + k - 1, from + k - 1)),
                    _ => None,
                };
                let (r1, r2) = pick(area.start.row.index(), area.height(), row)?;
                let (c1, c2) = pick(area.start.col.index(), area.width(), col)?;
                let area = Range {
                    start: CellRef::new(Col::new(c1)?, Row::new(r1)?),
                    end: CellRef::new(Col::new(c2)?, Row::new(r2)?),
                };
                // One cell too: the positions are computed now, and a caller
                // told nothing would compute them a second time to read it.
                return Some((sheet, area));
            }
            Expr::Call { name, args } if name == "IF" && args.len() >= 2 => {
                if !single && !args[1..].iter().any(may_be_area) {
                    return None;
                }
                // ponytail: when the branch taken is not a reference after
                // all, the whole `IF` runs again and so does its condition.
                let taken = match self.eval_value(origin, &args[0]).boolean() {
                    Ok(true) => &args[1],
                    Ok(false) => args.get(2)?,
                    Err(_) => return None,
                };
                return self.area_within(origin, taken, depth, single);
            }
            Expr::Call { name, args } if name == "CHOOSE" && args.len() >= 2 => {
                if !single && !args[1..].iter().any(may_be_area) {
                    return None;
                }
                let index = self.eval_value(origin, &args[0]).number().ok()?;
                if index < 1.0 {
                    return None;
                }
                #[expect(
                    clippy::cast_possible_truncation,
                    clippy::cast_sign_loss,
                    reason = "at least 1, and an index past the list misses it"
                )]
                let taken = args.get(index as usize)?;
                return self.area_within(origin, taken, depth, single);
            }
            // `XLOOKUP` answers with a row or column of its return range, so
            // `XLOOKUP(...):A9` and `SUM(XLOOKUP(...))` read cells.
            Expr::Call { name, args } if name == "XLOOKUP" && args.len() >= 3 => {
                if !single && !may_be_area(&args[2]) {
                    return None;
                }
                self.xlookup_area(origin, args, depth)?
            }
            // Built at run time, so a single cell is returned too: the caller
            // would otherwise compute the reference a second time to read it.
            Expr::Call { name, args } if name == "OFFSET" => {
                return crate::formula::functions::lookup::offset_area(self, origin, args).ok();
            }
            Expr::Call { name, args } if name == "INDIRECT" => {
                return crate::formula::functions::lookup::indirect_area(self, origin, args).ok();
            }
            _ => return None,
        };
        (single || area.start != area.end).then_some((sheet, area))
    }

    /// The rectangle covering both sides of `:`, each any reference.
    fn span_area(
        &mut self,
        origin: Origin,
        a: &Expr,
        b: &Expr,
        depth: u8,
    ) -> Option<(Option<String>, Range)> {
        let (left, x) = self.area_within(origin, a, depth, true)?;
        let (right, y) = self.area_within(origin, b, depth, true)?;
        // Two sheets named apart is not one rectangle.
        if let (Some(l), Some(r)) = (&left, &right)
            && !same_name(l, r)
        {
            return None;
        }
        let area = Range {
            start: CellRef::new(x.start.col.min(y.start.col), x.start.row.min(y.start.row)),
            end: CellRef::new(x.end.col.max(y.end.col), x.end.row.max(y.end.row)),
        };
        Some((left.or(right), area))
    }

    /// The row or column of its return range that `XLOOKUP` answers with.
    fn xlookup_area(
        &mut self,
        origin: Origin,
        args: &[Expr],
        depth: u8,
    ) -> Option<(Option<String>, Range)> {
        let (_, lookup) = self.area_within(origin, &args[1], depth, true)?;
        let (sheet, back) = self.area_within(origin, &args[2], depth, true)?;
        let mut wanted = vec![args[0].clone(), args[1].clone()];
        wanted.extend(args.get(4..).into_iter().flatten().cloned());
        let call = Expr::Call {
            name: "XMATCH".into(),
            args: wanted,
        };
        let at = self.eval_value(origin, &call).number().ok()?;
        #[expect(
            clippy::cast_possible_truncation,
            clippy::cast_sign_loss,
            reason = "a position XMATCH found, within the sheet"
        )]
        let k = (at as u32).checked_sub(1)?;
        let area = if lookup.height() == 1 && lookup.width() > 1 {
            let col = Col::new(back.start.col.index().checked_add(k)?)?;
            (col <= back.end.col).then_some(Range {
                start: CellRef::new(col, back.start.row),
                end: CellRef::new(col, back.end.row),
            })?
        } else {
            let row = Row::new(back.start.row.index().checked_add(k)?)?;
            (row <= back.end.row).then_some(Range {
                start: CellRef::new(back.start.col, row),
                end: CellRef::new(back.end.col, row),
            })?
        };
        Some((sheet, area))
    }

    /// An `INDEX` position computed: 0 or left out for the whole row or
    /// column, a fraction truncated as Excel does.
    fn index_position(&mut self, origin: Origin, e: Option<&Expr>) -> Option<u32> {
        let n = match e {
            None | Some(Expr::Missing) => return Some(0),
            Some(e) => self.eval_value(origin, e).number().ok()?,
        };
        position(Some(&Expr::Number(n)))
    }

    /// `value`, read from the reference `expr`, with the cells whose formula
    /// calls `SUBTOTAL` or `AGGREGATE` blanked, so that a total over totals
    /// counts each figure once. Anything that is not a reference is returned
    /// as it is.
    pub(crate) fn without_totals(&mut self, origin: Origin, expr: &Expr, value: Value) -> Value {
        let found = match expr {
            Expr::Range { sheet, range, .. } => Some((sheet.clone(), *range)),
            _ => self.area_within(origin, expr, 0, false),
        };
        let Some((sheet, range)) = found else {
            return value;
        };
        let book = self.book;
        let Some(ws) = self
            .sheet_index(origin, sheet.as_deref())
            .and_then(|i| book.sheet(i))
        else {
            return value;
        };
        let mut is_total = |at: CellRef| match ws.get(at).map(|c| &c.value) {
            Some(CellValue::Formula { formula, .. }) => {
                self.parsed(formula).is_some_and(|e| calls_total(&e))
            }
            _ => false,
        };
        match value {
            // The array starts where the reference does: clipping to the used
            // part of the sheet only pulls the far corner in.
            Value::Array(rows) => {
                let (top, left) = (range.start.row.index(), range.start.col.index());
                let rows = Arc::unwrap_or_clone(rows)
                    .into_iter()
                    .zip(top..)
                    .map(|(row, r)| {
                        row.into_iter()
                            .zip(left..)
                            .map(|(v, c)| match (Col::new(c), Row::new(r)) {
                                (Some(c), Some(r)) if is_total(CellRef::new(c, r)) => Value::Blank,
                                _ => v,
                            })
                            .collect()
                    })
                    .collect();
                Value::array(rows)
            }
            _ if range.start == range.end && is_total(range.start) => Value::Blank,
            other => other,
        }
    }

    /// The value of one cell, computing its formula if it holds one.
    ///
    /// A cell holds one value. A formula that works out to an array -
    /// `{=TRANSPOSE(...)}` entered over a column - shows its top left value in
    /// its own cell, and the rest of its range holds the rest as stored
    /// values; read through a reference, the whole array would otherwise be
    /// counted again for every cell. [`Engine::spilled`] has the array whole.
    ///
    /// The rest of that range is read from the array too, while its formula
    /// is being computed in this pass: what the range stores is the answer to
    /// the inputs before the edit.
    pub fn cell(&mut self, sheet: usize, at: CellRef) -> Value {
        if let Some(area) = self.array_area(sheet, at)
            && self
                .stale
                .is_none_or(|stale| stale.contains(&(sheet, area.start)))
        {
            let whole = self.spilled(sheet, area.start);
            return area_value(&whole, area, at);
        }
        match self.spilled(sheet, at) {
            Value::Array(rows) => rows
                .first()
                .and_then(|row| row.first())
                .cloned()
                .unwrap_or(Value::Blank),
            other => other,
        }
    }

    /// The area of the array formula `at` lies inside, when it is not the
    /// formula's own cell.
    fn array_area(&mut self, sheet: usize, at: CellRef) -> Option<Range> {
        let book = self.book;
        let cells = self.array_cells.get_or_insert_with(|| {
            let mut cells = CellMap::default();
            for (index, ws) in book.sheets().iter().enumerate() {
                for &area in &ws.array_formulas {
                    if !small_area(area)
                        || !matches!(
                            ws.get(area.start).map(|c| &c.value),
                            Some(CellValue::Formula { .. })
                        )
                    {
                        continue;
                    }
                    for cell in area.cells().skip(1) {
                        cells.insert((index, cell), area);
                    }
                }
            }
            cells
        });
        cells.get(&(sheet, at)).copied()
    }

    /// What a cell's formula works out to, an array included, which is what
    /// `A1#` asks for.
    pub fn spilled(&mut self, sheet: usize, at: CellRef) -> Value {
        if !self.running.is_empty() {
            return self.spilled_once(sheet, at);
        }
        // From the top, cells set aside by a chain too deep are computed
        // first, deepest last in, and the read that needed each is tried again.
        // A cell waiting on the one being computed reads it, so reading the
        // waiting cell again from there is a cycle (`Engine::waiting`).
        let mut pending = vec![(sheet, at)];
        loop {
            let Some(&(s, a)) = pending.last() else {
                return Value::Blank;
            };
            let value = self.spilled_once(s, a);
            if let Some(cell) = self.deferred.take() {
                self.waiting.insert((s, a));
                pending.push(cell);
                continue;
            }
            pending.pop();
            match pending.last() {
                Some(below) => {
                    self.waiting.remove(below);
                }
                None => return value,
            }
        }
    }

    fn spilled_once(&mut self, sheet: usize, at: CellRef) -> Value {
        let hits = self.cycle_hits;
        if let Some(v) = self.cache.get(&(sheet, at)) {
            return v.clone();
        }
        // A formula another engine of a parallel pass finished: only formulas
        // of the index have a slot there, so the answer is the same as below,
        // without looking the cell up in the book first.
        if let Some(done) = self.shared.and_then(|sh| sh.get(sheet, at)) {
            return done.clone();
        }
        let book = self.book;
        let Some(ws) = book.sheet(sheet) else {
            return Value::Error(CellError::Ref);
        };
        // Borrowed from the book, which outlives the engine: a copy of the
        // cell was a copy of its formula text on every read.
        let stored = ws.get(at).map(|c| &c.value);
        // A formula cell answered without computing it here: outside this
        // pass and so as stored, or claimed from another engine now.
        let ready = match stored {
            Some(CellValue::Formula { cached, .. }) => {
                if let Some(cached) = cached
                    && self
                        .stale
                        .is_some_and(|stale| !stale.contains(&(sheet, at)))
                {
                    Some(stored_value(cached))
                } else {
                    self.shared
                        .and_then(|sh| sh.slot(sheet, at).and_then(|slot| sh.claim(slot)))
                        .cloned()
                }
            }
            _ => None,
        };
        let value = match (ready, stored) {
            (Some(done), _) => done,
            (None, None | Some(CellValue::Empty)) => Value::Blank,
            (None, Some(CellValue::Number(n))) => Value::Number(*n),
            (None, Some(CellValue::Text(t))) => Value::Text(t.to_string()),
            // Formatting inside the cell is presentation; a formula reads the
            // text it spells.
            (None, Some(rich @ CellValue::RichText(_))) => {
                Value::Text(rich.plain_text().unwrap_or_default())
            }
            (None, Some(CellValue::Bool(b))) => Value::Bool(*b),
            (None, Some(CellValue::Error(e))) => Value::Error(*e),
            (None, Some(CellValue::Formula { formula, .. })) => {
                // A formula that refers back to its own cell would recurse for
                // ever. Excel answers 0 and warns; making it visible is more
                // use than a silent zero.
                if self.waiting.contains(&(sheet, at)) || !self.running.insert((sheet, at)) {
                    self.cycle_hits += 1;
                    self.circular = true;
                    if let Some(shared) = self.shared {
                        shared
                            .circular
                            .store(true, std::sync::atomic::Ordering::Relaxed);
                    }
                    if let Some(value) = self.previous.and_then(|p| p.get(&(sheet, at))) {
                        return value.clone();
                    }
                    return if self.keep_circular {
                        held(self.book, sheet, at)
                    } else {
                        Value::Error(CellError::Ref)
                    };
                }
                if self.running.len() > MAX_CHAIN_DEPTH {
                    self.running.remove(&(sheet, at));
                    self.deferred.get_or_insert((sheet, at));
                    // Keeps a rectangle read across this from being cached.
                    self.cycle_hits += 1;
                    return Value::Error(CellError::Value);
                }
                let value = self.eval(Origin::new(sheet, at), formula);
                self.running.remove(&(sheet, at));
                value
            }
        };
        if self.deferred.is_none() {
            // In a parallel pass a formula's result goes where every engine
            // sees it, and not into this one's cache as well.
            match self
                .shared
                .and_then(|sh| sh.slot(sheet, at).map(|slot| (sh, slot)))
            {
                Some((sh, slot)) if self.cycle_hits == hits => {
                    let _ = sh.values[slot].set(value.clone());
                }
                _ => {
                    self.cache.insert((sheet, at), value.clone());
                }
            }
        }
        value
    }

    /// Keeps what a formula cell worked out to, computed from the top of a
    /// pass, for the formulas after it that read the cell. Without this each
    /// of them computed it again.
    pub(crate) fn remember(&mut self, sheet: usize, at: CellRef, value: &Value) {
        if self.deferred.is_none() {
            self.cache.insert((sheet, at), value.clone());
        }
    }

    /// Computes an already parsed expression.
    pub fn eval_expr(&mut self, origin: Origin, expr: &Expr) -> Value {
        match expr {
            Expr::Number(n) => Value::Number(*n),
            Expr::Text(t) => Value::Text(t.clone()),
            Expr::Bool(b) => Value::Bool(*b),
            Expr::Error(e) => Value::Error(*e),
            Expr::Missing => Value::Blank,
            Expr::Range { sheet, range, .. } => self.range(origin, sheet.as_deref(), *range),
            Expr::Structured(reference) => match self.resolve_table(origin, reference) {
                Ok((sheet, range)) => self.range(origin, Some(&sheet), range),
                Err(e) => Value::Error(e),
            },
            Expr::Name(name) => self.name(origin, name),
            Expr::Unary(op, x) => {
                let v = self.eval_value(origin, x);
                unary(*op, &v)
            }
            Expr::Binary(op, a, b) => self.binary(origin, *op, a, b),
            // A name bound by `LET` or a lambda's parameter is called before
            // the library is asked, as it is read before the workbook's names.
            Expr::Call { name, args } => match self.bound(name) {
                Some(callee) => self.apply_args(origin, &callee, args),
                None => functions::call(self, origin, name, args),
            },
            Expr::Apply { callee, args } => {
                let callee = self.eval_expr(origin, callee);
                self.apply_args(origin, &callee, args)
            }
            Expr::Array(rows) => Value::array(
                rows.iter()
                    .map(|r| r.iter().map(|e| self.eval_expr(origin, e)).collect())
                    .collect(),
            ),
        }
    }

    /// Binds `names` for the duration of `body`, then puts the scope back.
    ///
    /// The bindings are pushed as a block, so a `LET` naming three things and
    /// a `LAMBDA` taking three parameters cost one push each.
    pub fn scoped<T>(
        &mut self,
        names: Vec<(String, Value)>,
        body: impl FnOnce(&mut Self) -> T,
    ) -> T {
        let names = names
            .into_iter()
            .map(|(name, value)| (name, value, None))
            .collect();
        self.scoped_refs(names, body)
    }

    /// The same, each binding with the reference it stands for, if any.
    pub(crate) fn scoped_refs<T>(
        &mut self,
        names: Vec<(String, Value, Option<Reference>)>,
        body: impl FnOnce(&mut Self) -> T,
    ) -> T {
        let depth = self.scope.len();
        for (name, value, reference) in names {
            self.scope.push((name, value));
            self.scope_refs.push(reference);
        }
        let out = body(self);
        self.scope.truncate(depth);
        self.scope_refs.truncate(depth);
        out
    }

    /// What `LET` binds a name to: the value, and the reference it was when
    /// it was one. The reference is told first, so a computed one (`INDEX`,
    /// `OFFSET`) is computed once and its cells read.
    pub(crate) fn bind(&mut self, origin: Origin, expr: &Expr) -> (Value, Option<Reference>) {
        if (matches!(expr, Expr::Range { .. }) || may_be_area(expr))
            && let Some((sheet, range)) = self.area_within(origin, expr, 0, true)
        {
            let value = self.range(origin, sheet.as_deref(), range);
            return (value, Some((sheet, range)));
        }
        (self.eval_expr(origin, expr), None)
    }

    /// The reference a name in scope was bound to; `None` when it is not
    /// bound, or bound to a value with no address.
    fn bound_reference(&self, name: &str) -> Option<Reference> {
        let at = self
            .scope
            .iter()
            .rposition(|(bound, _)| bound.eq_ignore_ascii_case(name))?;
        self.scope_refs.get(at)?.clone()
    }

    /// What a name is bound to right now, if anything: the innermost binding
    /// wins, which is what lets an inner `LET` shadow an outer one.
    fn bound(&self, name: &str) -> Option<Value> {
        self.scope
            .iter()
            .rev()
            .find(|(bound, _)| bound.eq_ignore_ascii_case(name))
            .map(|(_, value)| value.clone())
    }

    /// Calls a value that should be a lambda, with arguments already computed.
    ///
    /// A lambda called with the wrong number of arguments is `#VALUE!`, and a
    /// value that is not a lambda at all is `#CALC!` - the error Excel shows
    /// when something is asked to be a function and is not.
    pub fn apply(&mut self, origin: Origin, callee: &Value, args: Vec<Value>) -> Value {
        // An error where the function should be is that error, not a
        // complaint that it is not a function.
        if let Some(e) = callee.error() {
            return Value::Error(e);
        }
        let Value::Lambda(lambda) = callee.scalar() else {
            return Value::Error(CellError::Calc);
        };
        if args.len() != lambda.params.len() {
            return Value::Error(CellError::Value);
        }
        let lambda = std::sync::Arc::clone(lambda);
        // What the lambda captured where it was written comes first, so its
        // own parameters shadow it.
        let mut bindings = lambda.captured.clone();
        bindings.extend(lambda.params.iter().cloned().zip(args));
        self.scoped(bindings, |engine| engine.eval_expr(origin, &lambda.body))
    }

    /// The bindings in view right now, which is what a new lambda captures.
    #[must_use]
    pub fn captured(&self) -> Vec<(String, Value)> {
        self.scope.clone()
    }

    /// Calls `callee` with arguments still to be computed: `LAMBDA(x,x+1)(5)`,
    /// or `f(5)` where `f` is bound to a lambda.
    fn apply_args(&mut self, origin: Origin, callee: &Value, args: &[Expr]) -> Value {
        let args: Vec<Value> = args.iter().map(|a| self.eval_expr(origin, a)).collect();
        self.apply(origin, callee, args)
    }

    /// Calls a name the library does not know: a defined name holding a
    /// `LAMBDA` is a function the workbook defined. Anything else is `#NAME?`.
    pub(crate) fn call_defined(&mut self, origin: Origin, name: &str, args: &[Expr]) -> Value {
        match self.name(origin, name) {
            callee @ Value::Lambda(_) => self.apply_args(origin, &callee, args),
            _ => Value::Error(CellError::Name),
        }
    }

    /// The sheet a name is looked up in, and the name without its sheet.
    fn name_scope<'n>(&self, origin: Origin, name: &'n str) -> (Option<usize>, &'n str) {
        match name.rsplit_once('!') {
            Some((sheet, bare)) => (self.sheet_index(origin, Some(sheet)), bare),
            None => (Some(origin.sheet), name),
        }
    }

    /// Resolves a defined name to what it stands for.
    ///
    /// A name scoped to the sheet asking wins over one that covers the whole
    /// workbook, which is how Excel lets two sheets give the same name two
    /// meanings.
    fn name(&mut self, origin: Origin, name: &str) -> Value {
        // A `LET` binding or a lambda parameter is in view before anything the
        // workbook defines.
        if let Some(value) = self.bound(name) {
            return value;
        }
        // A name may be written qualified, as `Sheet1!Total`; the sheet part
        // only says which scope to look in.
        let (scope, bare) = self.name_scope(origin, name);
        let Some(found) = self.defined_name(bare, scope) else {
            return Value::Error(CellError::Name);
        };
        let key = bare.to_lowercase();
        if !self.resolving.insert(key.clone()) {
            // A name that stands for itself has nothing to stand for.
            return Value::Error(CellError::Ref);
        }
        let formula = self.book.defined_names[found].formula.as_str();
        let value = match self.parsed(formula) {
            Some(expr) => self.eval_expr(origin, &expr),
            None => Value::Error(CellError::Name),
        };
        self.resolving.remove(&key);
        value
    }

    /// The defined name `name` means from a sheet, by its position in the
    /// book's list: the sheet's own name wins over the workbook's, and a name
    /// scoped to another sheet is not in view.
    pub(crate) fn defined_name(&mut self, name: &str, scope: Option<usize>) -> Option<usize> {
        let book = self.book;
        let index = self.name_index.get_or_insert_with(|| {
            let mut index: HashMap<String, Vec<usize>> = HashMap::new();
            for (i, defined) in book.defined_names.iter().enumerate() {
                index
                    .entry(defined.name.to_lowercase())
                    .or_default()
                    .push(i);
            }
            index
        });
        let candidates = index.get(&name.to_lowercase())?;
        let names = &book.defined_names;
        candidates
            .iter()
            .copied()
            .find(|&i| names[i].sheet.is_some() && names[i].sheet == scope)
            .or_else(|| {
                candidates
                    .iter()
                    .copied()
                    .find(|&i| names[i].sheet.is_none())
            })
    }

    /// A formula text parsed once however often it is asked for.
    pub(crate) fn parsed(&mut self, text: &str) -> Option<Arc<Expr>> {
        if let Some(expr) = self.parsed.get(text) {
            return expr.clone();
        }
        let expr = parse(text).ok().map(Arc::new);
        self.parsed.insert(text.to_owned(), expr.clone());
        expr
    }

    /// The sheet and rectangle a structured reference means, the sheet by
    /// its name: see [`resolve_table`].
    ///
    /// # Errors
    /// As [`resolve_table`].
    pub fn resolve_table(
        &self,
        origin: Origin,
        reference: &Structured,
    ) -> core::result::Result<(String, Range), CellError> {
        let (index, range) = resolve_table(self.book, origin, reference)?;
        let sheet = self.book.sheet(index).ok_or(CellError::Ref)?;
        Ok((sheet.title().to_owned(), range))
    }

    pub(crate) fn range(&mut self, origin: Origin, sheet: Option<&str>, range: Range) -> Value {
        if let Some((book, name)) = sheet.and_then(|s| external_ref(self.book, s)) {
            if book >= self.book.external.len()
                && let Some(file) = sheet.and_then(named_file)
            {
                self.missing.push(file);
            }
            return self.external(book, name, range);
        }
        let Some(index) = self.sheet_index(origin, sheet) else {
            return Value::Error(CellError::Ref);
        };
        let Some(range) = self.clip(index, range) else {
            return Value::Blank;
        };
        if range.start == range.end {
            return self.cell(index, range.start);
        }
        if (range.width() as usize).saturating_mul(range.height() as usize) > MAX_RANGE_CELLS {
            return Value::Error(CellError::Value);
        }
        if let Some(value) = self
            .ranges
            .get(&(index, range))
            .or_else(|| self.own_ranges.get(&(index, range)))
        {
            return value.clone();
        }
        if let Some(value) = self.shared.and_then(|sh| sh.range(index, range)) {
            return value;
        }
        let hits = self.cycle_hits;
        let rows = (range.start.row.index()..=range.end.row.index())
            .filter_map(Row::new)
            .map(|row| {
                (range.start.col.index()..=range.end.col.index())
                    .filter_map(Col::new)
                    .map(|col| self.cell(index, CellRef::new(col, row)))
                    .collect()
            })
            .collect();
        let value = Value::array(rows);
        if self.cycle_hits == hits && self.deferred.is_none() {
            let reader = (origin.sheet, origin.at);
            let shared = match self.shared {
                Some(sh) => sh.read_by_another(index, range, reader),
                None => *self.first_reader.entry((index, range)).or_insert(reader) != reader,
            };
            match self.shared {
                Some(sh) if shared => sh.keep_range(index, range, &value),
                None if shared => {
                    self.ranges.insert((index, range), value.clone());
                }
                _ => {
                    self.own_ranges.insert((index, range), value.clone());
                }
            }
        }
        value
    }

    /// Lets go of the rectangles only the formulas computed so far have
    /// read: a pass calls it before each formula it starts.
    fn next_formula(&mut self) {
        self.own_ranges.clear();
    }

    /// Trims a reference to the part of the sheet that holds anything.
    ///
    /// `SUM(A:A)` must not build a million values; the end of the reference is
    /// pulled back to the last used row and column, while its start stays put
    /// so that offsets counted from it - `INDEX`, `VLOOKUP` - still land where
    /// the formula meant them to.
    fn clip(&mut self, sheet: usize, range: Range) -> Option<Range> {
        let used = if let Some(used) = self.dims.get(sheet).copied().flatten() {
            used
        } else {
            let used = self.book.sheet(sheet)?.dimension()?;
            if let Some(slot) = self.dims.get_mut(sheet) {
                *slot = Some(used);
            }
            used
        };
        if range.start.row > used.end.row || range.start.col > used.end.col {
            return None;
        }
        Some(Range {
            start: range.start,
            end: CellRef::new(
                range.end.col.min(used.end.col),
                range.end.row.min(used.end.row),
            ),
        })
    }

    /// Resolves a sheet name to its tab index.
    /// Reads a reference into a linked workbook out of its cached values.
    ///
    /// The cache holds only the cells the links asked for, so a gap in it is
    /// blank rather than an error: that is what Excel shows too until the link
    /// is refreshed. A book or sheet that is not there at all is `#REF!`.
    fn external(&self, book: usize, sheet: &str, range: Range) -> Value {
        let Some(cells) = self
            .book
            .external
            .get(book)
            .and_then(|b| b.sheet(sheet))
            .map(|s| &s.cells)
        else {
            return Value::Error(CellError::Ref);
        };
        let at = |row, col| match cells.get(&(row, col)) {
            None | Some(CellValue::Empty) => Value::Blank,
            Some(CellValue::Number(n)) => Value::Number(*n),
            Some(CellValue::Text(t)) => Value::Text(t.to_string()),
            Some(CellValue::Bool(b)) => Value::Bool(*b),
            Some(CellValue::Error(e)) => Value::Error(*e),
            // The cache never holds a formula or rich text: it is values only.
            Some(other) => Value::Text(other.plain_text().unwrap_or_default()),
        };
        if range.start == range.end {
            return at(range.start.row, range.start.col);
        }
        // A whole-column reference into a cache would build a million blanks;
        // the last cached cell is as far as there is anything to read.
        let Some(&(last_row, _)) = cells.keys().next_back() else {
            return Value::Blank;
        };
        let end = range.end.row.min(last_row);
        let rows = (range.start.row.index()..=end.index())
            .filter_map(Row::new)
            .map(|row| {
                (range.start.col.index()..=range.end.col.index())
                    .filter_map(Col::new)
                    .map(|col| at(row, col))
                    .collect()
            })
            .collect();
        Value::array(rows)
    }

    pub(crate) fn sheet_index(&self, origin: Origin, sheet: Option<&str>) -> Option<usize> {
        match sheet {
            None => Some(origin.sheet),
            Some(name) => self
                .book
                .sheets()
                .iter()
                .position(|s| same_name(s.title(), name)),
        }
    }

    fn binary(&mut self, origin: Origin, op: BinaryOp, a: &Expr, b: &Expr) -> Value {
        // The reference operators work on the references themselves, so they
        // are handled before either side is read.
        match op {
            BinaryOp::Intersect => return self.intersect(origin, a, b),
            BinaryOp::Union => return self.union(origin, a, b),
            BinaryOp::Span => return self.span(origin, a, b),
            _ => {}
        }
        let (x, y) = (self.eval_value(origin, a), self.eval_value(origin, b));
        binary_values(op, &x, &y)
    }

    /// The cells two references have in common.
    fn intersect(&mut self, origin: Origin, a: &Expr, b: &Expr) -> Value {
        let (
            Expr::Range {
                sheet, range: x, ..
            },
            Expr::Range { range: y, .. },
        ) = (a, b)
        else {
            return Value::Error(CellError::Value);
        };
        let (start, end) = (
            CellRef::new(x.start.col.max(y.start.col), x.start.row.max(y.start.row)),
            CellRef::new(x.end.col.min(y.end.col), x.end.row.min(y.end.row)),
        );
        if start.col > end.col || start.row > end.row {
            // Excel calls an empty intersection `#NULL!`.
            return Value::Error(CellError::Null);
        }
        self.range(origin, sheet.as_deref(), Range { start, end })
    }

    /// The smallest rectangle holding both references.
    ///
    /// `A1:A2:B1` is `A1:B2`: a colon between two areas spans them, the same
    /// as it does between two cells.
    fn span(&mut self, origin: Origin, a: &Expr, b: &Expr) -> Value {
        let whole = Expr::Binary(BinaryOp::Span, Box::new(a.clone()), Box::new(b.clone()));
        let Some((sheet, range)) = self.reference_of(origin, &whole) else {
            // A side that fails says why, as `INDEX` past its range says `#REF!`.
            for side in [a, b] {
                if let Some(e) = self.eval_expr(origin, side).error() {
                    return Value::Error(e);
                }
            }
            return Value::Error(CellError::Value);
        };
        self.range(origin, sheet.as_deref(), range)
    }

    /// Both areas of a union, one after the other.
    fn union(&mut self, origin: Origin, left: &Expr, right: &Expr) -> Value {
        let areas = [self.eval_expr(origin, left), self.eval_expr(origin, right)];
        let mut rows = Vec::new();
        for v in areas {
            match v {
                Value::Array(r) => rows.extend(std::sync::Arc::unwrap_or_clone(r)),
                other => rows.push(vec![other]),
            }
        }
        Value::array(rows)
    }
}

/// Whether a formula calls `SUBTOTAL` or `AGGREGATE` anywhere in it: Excel
/// leaves such a cell out of another total's references, not only a cell that
/// is the bare call.
fn calls_total(expr: &Expr) -> bool {
    match expr {
        Expr::Call { name, args } => {
            name == "SUBTOTAL" || name == "AGGREGATE" || args.iter().any(calls_total)
        }
        Expr::Apply { callee, args } => calls_total(callee) || args.iter().any(calls_total),
        Expr::Unary(_, x) => calls_total(x),
        Expr::Binary(_, a, b) => calls_total(a) || calls_total(b),
        Expr::Array(rows) => rows.iter().flatten().any(calls_total),
        _ => false,
    }
}

/// A position written into `INDEX` as a literal: 0 or left out for the whole
/// row or column. Excel truncates a fractional one.
/// Whether an expression could turn out a reference to several cells, read
/// from its shape alone: what lets `IF` skip computing its condition twice
/// when no branch could be one.
fn may_be_area(expr: &Expr) -> bool {
    match expr {
        Expr::Range { range, .. } => range.start != range.end,
        Expr::Structured(_) | Expr::Name(_) => true,
        Expr::Call { name, args } => match name.as_str() {
            "INDEX" | "OFFSET" | "INDIRECT" | "XLOOKUP" => true,
            "IF" | "CHOOSE" => args.iter().skip(1).any(may_be_area),
            _ => false,
        },
        _ => false,
    }
}

fn position(e: Option<&Expr>) -> Option<u32> {
    match e {
        None | Some(Expr::Missing) => Some(0),
        #[expect(
            clippy::cast_possible_truncation,
            clippy::cast_sign_loss,
            reason = "the guard keeps it within a sheet's rows"
        )]
        Some(Expr::Number(n)) if (0.0..1_048_577.0).contains(n) => Some(n.trunc() as u32),
        _ => None,
    }
}

/// Whether two sheet or defined names are the same name. Excel compares them
/// without case, Cyrillic included, and every qualified reference and every
/// name in a formula asks this, so it compares in place rather than
/// lower-casing copies of both.
pub(crate) fn same_name(a: &str, b: &str) -> bool {
    a == b
        || a.chars()
            .flat_map(char::to_lowercase)
            .eq(b.chars().flat_map(char::to_lowercase))
}

/// Applies a one-operand operator.
///
/// A leading `+` is no operator at all in Excel: `=+Sheet!A1` is how Lotus
/// users write a reference, and it gives the text or the logical the cell
/// holds, not `#VALUE!` for failing to be a number.
fn unary(op: UnaryOp, v: &Value) -> Value {
    if op == UnaryOp::Plus {
        return v.clone();
    }
    if let Value::Array(rows) = v {
        return Value::array(
            rows.iter()
                .map(|r| r.iter().map(|x| unary(op, x)).collect())
                .collect(),
        );
    }
    let n = match v.number() {
        Ok(n) => n,
        Err(e) => return Value::Error(e),
    };
    Value::Number(match op {
        UnaryOp::Neg => -n,
        UnaryOp::Plus => n,
        UnaryOp::Percent => n / 100.0,
    })
}

/// Applies a two-operand operator to values that are already computed.
///
/// Arrays are combined element by element, the way an array formula does.
#[must_use]
pub fn binary_values(op: BinaryOp, a: &Value, b: &Value) -> Value {
    if matches!(a, Value::Array(_)) || matches!(b, Value::Array(_)) {
        return broadcast(op, a, b);
    }
    match op {
        BinaryOp::Eq | BinaryOp::Ne | BinaryOp::Lt | BinaryOp::Le | BinaryOp::Gt | BinaryOp::Ge => {
            if let Some(e) = a.error().or_else(|| b.error()) {
                return Value::Error(e);
            }
            let ord = compare(a, b);
            Value::Bool(match op {
                BinaryOp::Eq => ord.is_eq(),
                BinaryOp::Ne => ord.is_ne(),
                BinaryOp::Lt => ord.is_lt(),
                BinaryOp::Le => ord.is_le(),
                BinaryOp::Gt => ord.is_gt(),
                _ => ord.is_ge(),
            })
        }
        BinaryOp::Concat => match (a.text(), b.text()) {
            (Ok(x), Ok(y)) => Value::Text(x + &y),
            (Err(e), _) | (_, Err(e)) => Value::Error(e),
        },
        _ => {
            let (left, right) = match (a.number(), b.number()) {
                (Ok(x), Ok(y)) => (x, y),
                (Err(e), _) | (_, Err(e)) => return Value::Error(e),
            };
            match op {
                BinaryOp::Add => Value::Number(left + right),
                BinaryOp::Sub => Value::Number(left - right),
                BinaryOp::Mul => Value::Number(left * right),
                BinaryOp::Div => {
                    if right == 0.0 {
                        Value::Error(CellError::Div0)
                    } else {
                        Value::Number(left / right)
                    }
                }
                BinaryOp::Pow => {
                    let r = left.powf(right);
                    if r.is_finite() {
                        Value::Number(r)
                    } else {
                        // A power Excel cannot express, such as a negative
                        // base with a fractional exponent.
                        Value::Error(CellError::Num)
                    }
                }
                _ => Value::Error(CellError::Value),
            }
        }
    }
}

/// Combines two operands element by element, stretching a scalar or a single
/// row or column over the shape of the other side.
fn broadcast(op: BinaryOp, a: &Value, b: &Value) -> Value {
    let (ar, ac) = shape(a);
    let (br, bc) = shape(b);
    let (rows, cols) = (ar.max(br), ac.max(bc));
    if rows.saturating_mul(cols) > MAX_RANGE_CELLS {
        return Value::Error(CellError::Num);
    }
    let out = (0..rows)
        .map(|r| {
            (0..cols)
                .map(|c| binary_values(op, &at(a, r, c), &at(b, r, c)))
                .collect()
        })
        .collect();
    Value::array(out)
}

/// Rows and columns a value covers; a scalar covers one of each.
pub(crate) fn shape(v: &Value) -> (usize, usize) {
    match v {
        Value::Array(rows) => (rows.len(), rows.iter().map(Vec::len).max().unwrap_or(0)),
        _ => (1, 1),
    }
}

/// The element at a position, repeating the only row or column when the value
/// is narrower than the shape being filled - Excel stretches a single row or
/// column across the whole result and pads the rest with `#N/A`.
pub(crate) fn at(v: &Value, row: usize, col: usize) -> Value {
    match v {
        Value::Array(rows) => {
            let r = if rows.len() == 1 { 0 } else { row };
            let Some(line) = rows.get(r) else {
                return Value::Error(CellError::Na);
            };
            let c = if line.len() == 1 { 0 } else { col };
            line.get(c).cloned().unwrap_or(Value::Error(CellError::Na))
        }
        other => other.clone(),
    }
}

/// The reference an expression names, following chains of `:`.
///
/// `E5:H7:B1` is one reference - the rectangle covering all of them - and it
/// is the reference `ROWS` and `COLUMNS` measure, not the values behind it.
#[must_use]
pub fn spanned(expr: &Expr) -> Option<(Option<String>, Range)> {
    match expr {
        Expr::Range { sheet, range, .. } => Some((sheet.clone(), *range)),
        Expr::Binary(BinaryOp::Span, a, b) => {
            let (sheet, x) = spanned(a)?;
            let (_, y) = spanned(b)?;
            Some((
                sheet,
                Range {
                    start: CellRef::new(x.start.col.min(y.start.col), x.start.row.min(y.start.row)),
                    end: CellRef::new(x.end.col.max(y.end.col), x.end.row.max(y.end.row)),
                },
            ))
        }
        _ => None,
    }
}

/// Recomputes every formula of a workbook, or of one sheet, and stores each
/// result as that cell's cached value. Returns how many formulas were computed.
///
/// The cache beside a formula is whatever application saved the file last, so
/// this is what makes it ours: after it, a reader that trusts the cache - CSV,
/// HTML, or anything reading the value rather than the formula - sees this
/// engine's answers.
///
/// Reading and writing cannot overlap (the engine borrows the workbook), so the
/// results are collected first and stored after. Every formula is therefore
/// computed against the values the file was opened with, which is also what
/// makes the pass independent of the order cells are visited in.
///
/// `options` carries the two things a pass over a whole workbook needs from
/// the outside: somewhere to report how far along it is, and the functions a
/// workbook may call that this crate does not define. Neither of those is
/// wanted often enough to have its own entry point, so a caller with neither
/// passes `&Options::default()`.
pub fn recalculate(book: &mut Spreadsheet, sheet: Option<usize>, options: &Options<'_>) -> usize {
    let deps = Dependencies::of_with(book, options);
    // Formulas the index knows come first, each after what it reads; one that
    // does not parse is not in the index and is computed after, where it
    // answers `#NAME?` on its own.
    let indexed: Vec<usize> = (0..deps.formulas.len())
        .filter(|&i| sheet.is_none_or(|only| only == deps.formulas[i].sheet))
        .collect();
    let mut results = pass(book, &deps, &indexed, None, options);
    let known: CellSet<(usize, CellRef)> = indexed
        .iter()
        .map(|&i| (deps.formulas[i].sheet, deps.formulas[i].at))
        .collect();
    {
        let mut engine = match options.functions() {
            Some(custom) => Engine::with_functions(book, custom),
            None => Engine::new(book),
        };
        for (index, s) in book.sheets().iter().enumerate() {
            if sheet.is_some_and(|only| only != index) {
                continue;
            }
            for (at, cell) in s.iter() {
                if let CellValue::Formula { formula, .. } = &cell.value
                    && !known.contains(&(index, at))
                {
                    let value = engine.eval(Origin::new(index, at), formula);
                    results.push((index, at, value));
                }
            }
        }
    }
    store(book, results, options)
}

/// Computes `nodes` and answers what each one worked out, in waves so that a
/// formula comes after everything it reads.
///
/// `stale` is the set of formula cells the pass recomputes; outside it a
/// formula answers with the result stored beside it rather than being
/// computed again. `None` recomputes whatever is read, which is what a full
/// pass wants.
fn pass(
    book: &Spreadsheet,
    deps: &Dependencies,
    nodes: &[usize],
    stale: Option<&CellSet<(usize, CellRef)>>,
    options: &Options<'_>,
) -> Vec<(usize, CellRef, Value)> {
    let (levels, tail) = deps.levels(nodes);
    let limits = iteration(book);
    let threads = workers(nodes.len(), options);
    // Declared before the engine that borrows it, so it is dropped after.
    let shared = Aside((threads > 1).then(|| {
        Shared {
            slots: nodes
                .iter()
                .enumerate()
                .map(|(slot, &i)| ((deps.formulas[i].sheet, deps.formulas[i].at), slot))
                .collect(),
            values: nodes.iter().map(|_| std::sync::OnceLock::new()).collect(),
            claimed: nodes
                .iter()
                .map(|_| std::sync::atomic::AtomicBool::new(false))
                .collect(),
            ranges: std::sync::RwLock::default(),
            first_reader: std::sync::Mutex::default(),
            circular: std::sync::atomic::AtomicBool::new(false),
        }
    }));
    let mut engine = match options.functions() {
        Some(custom) => Engine::with_functions(book, custom),
        None => Engine::new(book),
    };
    engine.stale = stale;
    engine.keep_circular = options.keeps_circular_values();
    let mut results = Vec::with_capacity(nodes.len());
    let total = nodes.len();
    let mut done = 0;
    let mut compute = |engine: &mut Engine<'_>, i: usize, results: &mut Vec<_>| {
        options.report(Stage::Recalculating, done, Some(total), "");
        done += 1;
        let Node { sheet, at, .. } = deps.formulas[i];
        engine.next_formula();
        let value = engine.eval_tree(Origin::new(sheet, at), &tree_at(book, sheet, at));
        engine.remember(sheet, at, &value);
        results.push((sheet, at, value));
    };
    if let Some(shared) = &shared.0 {
        parallel(book, deps, nodes, &levels, shared, stale, threads, options);
        // What is left goes round a cycle, and only one engine can see that
        // happen.
        engine.shared = Some(shared);
        for (slot, &i) in nodes.iter().enumerate() {
            if let Some(value) = shared.values[slot].get() {
                results.push((deps.formulas[i].sheet, deps.formulas[i].at, value.clone()));
            }
        }
    } else {
        for i in levels.into_iter().flatten() {
            compute(&mut engine, i, &mut results);
        }
    }
    let Some(limits) = limits else {
        // Excel leaves the cells of a cycle as they are; what reads them is
        // computed from that.
        let kept: CellSet<usize> = if options.keeps_circular_values() {
            deps.on_cycle(&tail).into_iter().collect()
        } else {
            CellSet::default()
        };
        for &i in &tail {
            let Node { sheet, at, .. } = deps.formulas[i];
            if kept.contains(&i) {
                let value = held(book, sheet, at);
                engine.remember(sheet, at, &value);
                results.push((sheet, at, value));
            }
        }
        for &i in tail.iter().filter(|i| !kept.contains(i)) {
            compute(&mut engine, i, &mut results);
        }
        return results;
    };
    // A cycle met in the waves goes through a reference built at evaluation
    // time, `INDIRECT` of a text put together from pieces, which the index
    // cannot see; what read it has already taken its `#REF!`. Every formula
    // of the pass is stepped then, not only the tail.
    // ponytail: a whole pass per round; stepping only what reads the cycle
    // needs the readers of a reference no index holds.
    let runtime = engine.circular
        || shared
            .0
            .as_ref()
            .is_some_and(|sh| sh.circular.load(std::sync::atomic::Ordering::Relaxed));
    let (stepped, done): (&[usize], &[_]) = if runtime {
        (nodes, &[])
    } else {
        (&tail, &results)
    };
    if stepped.is_empty() {
        return results;
    }
    let cells: Vec<(usize, CellRef)> = stepped
        .iter()
        .map(|&i| (deps.formulas[i].sheet, deps.formulas[i].at))
        .collect();
    let finished = iterate(book, done, &cells, stale, limits, options);
    if runtime {
        return finished;
    }
    results.extend(finished);
    results
}

/// What a parallel pass shares, let go of on a thread of its own: the
/// rectangles it read hold millions of values, and freeing them held the
/// caller for half a second on COIN. If no thread can be started, it is freed
/// here.
struct Aside(Option<Shared>);

impl Drop for Aside {
    fn drop(&mut self) {
        if let Some(shared) = self.0.take() {
            let _ = std::thread::Builder::new().spawn(move || drop(shared));
        }
    }
}

/// Whether the workbook asks for circular references to be iterated
/// (`iterate` of `<calcPr>`), and with what limits: Maximum Iterations and
/// Maximum Change, Excel's defaults (100 and 0.001) where the file names
/// none. `None` when iteration is off, and a cycle computes `#REF!`.
#[must_use]
pub fn iteration(book: &Spreadsheet) -> Option<SeekLimits> {
    // Excel accepts no more than this for Maximum Iterations; a file asking
    // for four billion rounds of a cycle that never settles would hold the
    // pass for hours.
    const MAX_ITERATIONS: u32 = 32_767;
    let on = book
        .calculation_properties
        .iter()
        .any(|(k, v)| k == "iterate" && matches!(v.as_str(), "1" | "true"));
    on.then(|| {
        let limits = SeekLimits::of(book);
        SeekLimits {
            max_iterations: limits.max_iterations.min(MAX_ITERATIONS),
            ..limits
        }
    })
}

/// Turns iteration of circular references on with these limits, or off with
/// `None`: Excel's File - Options - Formulas - Enable iterative calculation.
/// Written to `<calcPr>`, so the setting travels with the workbook.
pub fn set_iteration(book: &mut Spreadsheet, limits: Option<SeekLimits>) {
    let settings = &mut book.calculation_properties;
    settings.retain(|(k, _)| !matches!(k.as_str(), "iterate" | "iterateCount" | "iterateDelta"));
    if let Some(limits) = limits {
        settings.extend([
            ("iterate".to_owned(), "1".to_owned()),
            ("iterateCount".to_owned(), limits.max_iterations.to_string()),
            ("iterateDelta".to_owned(), limits.tolerance.to_string()),
        ]);
    }
}

/// Steps the formulas on a cycle the way Excel does with iteration on: each
/// round computes them all, a cell met again while it is being computed
/// answering what it held after the round before, until no value moves by
/// more than Maximum Change or Maximum Iterations is used up. The first round
/// starts from the results stored in the file, an empty one or an error
/// counting as 0.
///
/// `done` holds the formulas the pass already finished, which every round
/// reads rather than computing them again.
fn iterate(
    book: &Spreadsheet,
    done: &[(usize, CellRef, Value)],
    cells: &[(usize, CellRef)],
    stale: Option<&CellSet<(usize, CellRef)>>,
    limits: SeekLimits,
    options: &Options<'_>,
) -> Vec<(usize, CellRef, Value)> {
    let base: CellMap<(usize, CellRef), Value> = done
        .iter()
        .map(|(sheet, at, value)| ((*sheet, *at), value.clone()))
        .collect();
    let mut previous: CellMap<(usize, CellRef), Value> = cells
        .iter()
        .map(|&(sheet, at)| ((sheet, at), held(book, sheet, at)))
        .collect();
    for _ in 0..limits.max_iterations {
        let current: CellMap<(usize, CellRef), Value> = {
            let mut engine = match options.functions() {
                Some(custom) => Engine::with_functions(book, custom),
                None => Engine::new(book),
            };
            engine.stale = stale;
            engine.cache.clone_from(&base);
            engine.previous = Some(&previous);
            cells
                .iter()
                .map(|&(sheet, at)| ((sheet, at), engine.spilled(sheet, at)))
                .collect()
        };
        let settled = current
            .iter()
            .all(|(cell, value)| settles(&previous[cell], value, limits.tolerance));
        previous = current;
        if settled {
            break;
        }
    }
    cells
        .iter()
        .map(|&(sheet, at)| (sheet, at, previous[&(sheet, at)].clone()))
        .collect()
}

/// What a formula cell on a cycle holds, to start iterating from or to be
/// left with: its stored result, or 0 when it has none.
///
/// An error stored there counts as none: it is most likely the `#REF!` a pass
/// without iteration left on the cycle, where Excel keeps 0, and an error
/// would go round the cycle for good.
fn held(book: &Spreadsheet, sheet: usize, at: CellRef) -> Value {
    match book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value) {
        Some(CellValue::Formula {
            cached: Some(cached),
            ..
        }) if !matches!(**cached, CellValue::Error(_) | CellValue::Empty) => stored_value(cached),
        _ => Value::Number(0.0),
    }
}

/// Whether a cell moved by no more than `tolerance` in a round: numbers by
/// their difference, anything else by not changing at all.
fn settles(before: &Value, after: &Value, tolerance: f64) -> bool {
    match (before, after) {
        (Value::Number(a), Value::Number(b)) => (a - b).abs() <= tolerance,
        // An empty cell reads as 0, so a cell going from nothing to a number
        // moved by that number.
        (Value::Blank, Value::Number(b)) => b.abs() <= tolerance,
        _ => before == after,
    }
}

/// Writes what a pass worked out into the cells' caches, and answers how many
/// there were.
///
/// A dynamic array whose answer changed size covers cells it did not, or
/// leaves cells it covered; the formulas reading those are computed again,
/// round after round until the spills hold still.
fn store(
    book: &mut Spreadsheet,
    results: Vec<(usize, CellRef, Value)>,
    options: &Options<'_>,
) -> usize {
    let mut computed = results.len();
    let mut moved = lay_out(book, results);
    // ponytail: the index is rebuilt each round, which costs what building
    // it costs (a second on the largest book in the corpus); only a spill
    // that changed size pays it. A spill whose size depends on what reads it
    // is a cycle, and the cap ends it where Excel would show it.
    for _ in 0..MAX_SPILL_ROUNDS {
        if moved.is_empty() {
            break;
        }
        let deps = throwaway(book, options);
        let results = deps.compute_from(book, &moved, options);
        computed += results.len();
        moved = lay_out(book, results);
    }
    computed
}

/// How many times a change of spill size is followed through its readers.
const MAX_SPILL_ROUNDS: usize = 16;

/// Puts results into the cells' caches and lays the arrays out over their
/// areas. Answers the cells a dynamic array newly covers or no longer does.
fn lay_out(book: &mut Spreadsheet, results: Vec<(usize, CellRef, Value)>) -> Vec<(usize, CellRef)> {
    let mut moved = Vec::new();
    // The areas of each sheet's array formulas by their top-left cell, made
    // when the sheet's first result comes: a look through the list for every
    // result was most of what storing them cost.
    let mut anchors: HashMap<usize, CellMap<CellRef, Range>> = HashMap::new();
    for (index, at, value) in results {
        let Some(sheet) = book.sheet_mut(index) else {
            continue;
        };
        let areas = anchors.entry(index).or_insert_with(|| {
            let mut areas = CellMap::default();
            for &area in sheet.array_formulas.iter().rev() {
                if area.start != area.end && small_area(area) {
                    areas.insert(area.start, area);
                }
            }
            areas
        });
        if !matches!(
            sheet.get(at).map(|c| &c.value),
            Some(CellValue::Formula { .. })
        ) {
            continue;
        }
        if sheet.dynamic_arrays.contains(&at) {
            let (shown, changed) = spill(sheet, at, &value);
            if let CellValue::Formula { cached, .. } = &mut sheet.entry(at).value {
                *cached = Some(Box::new(stored(&shown)));
            }
            moved.extend(changed.into_iter().map(|cell| (index, cell)));
            continue;
        }
        if let CellValue::Formula { cached, .. } = &mut sheet.entry(at).value {
            *cached = Some(Box::new(stored(&value)));
        }
        // The rest of an array formula's area holds the rest of its answer.
        let Some(&area) = areas.get(&at) else {
            continue;
        };
        for cell in area.cells().skip(1) {
            sheet.entry(cell).value = stored(&area_value(&value, area, cell));
        }
    }
    moved
}

/// Spills a dynamic array's answer from its formula's cell, as Excel 365
/// does: the area is as large as the answer, and an answer that would cover a
/// cell holding something, a merged cell or the sheet's edge is `#SPILL!`
/// with nothing spilled. Answers what the formula's own cell shows and the
/// cells whose part in the spill changed.
fn spill(sheet: &mut crate::model::Worksheet, at: CellRef, value: &Value) -> (Value, Vec<CellRef>) {
    let position = sheet.array_formulas.iter().position(|a| a.start == at);
    let before = position.map_or_else(|| Range::new(at, at), |p| sheet.array_formulas[p]);
    let (height, width) = match value {
        Value::Array(rows) if !rows.is_empty() => (
            rows.len(),
            rows.iter().map(Vec::len).max().unwrap_or(1).max(1),
        ),
        _ => (1, 1),
    };
    let end = u32::try_from(height - 1)
        .ok()
        .and_then(|h| Row::new(at.row.index().checked_add(h)?))
        .zip(
            u32::try_from(width - 1)
                .ok()
                .and_then(|w| Col::new(at.col.index().checked_add(w)?)),
        );
    let after = end
        .filter(|_| height.saturating_mul(width) <= MAX_RANGE_CELLS)
        .map(|(row, col)| Range::new(at, CellRef::new(col, row)))
        .filter(|area| {
            // Cells the spill covered already are its own; anything else that
            // holds a value is in the way.
            let free = area.cells().skip(1).all(|cell| {
                before.contains(cell)
                    || sheet
                        .get(cell)
                        .is_none_or(|c| matches!(c.value, CellValue::Empty))
            });
            free && !sheet.merges.iter().any(|m| m.intersects(area))
        });
    let (area, shown) = match after {
        Some(area) => (area, area_value(value, area, at)),
        None => (Range::new(at, at), Value::Error(CellError::Spill)),
    };
    let mut changed = Vec::new();
    for cell in before.cells().skip(1) {
        if !area.contains(cell) {
            sheet.entry(cell).value = CellValue::Empty;
            changed.push(cell);
        }
    }
    for cell in area.cells().skip(1) {
        if !before.contains(cell) {
            changed.push(cell);
        }
        sheet.entry(cell).value = stored(&area_value(value, area, cell));
    }
    match position {
        Some(p) => sheet.array_formulas[p] = area,
        None => sheet.array_formulas.push(area),
    }
    (shown, changed)
}

/// The areas of the workbook's array formulas wider than one cell, by their
/// top left cell.
fn array_areas(book: &Spreadsheet) -> CellMap<(usize, CellRef), Range> {
    book.sheets()
        .iter()
        .enumerate()
        .flat_map(|(index, ws)| {
            ws.array_formulas
                .iter()
                .filter(|area| area.start != area.end && small_area(**area))
                .map(move |&area| ((index, area.start), area))
        })
        .collect()
}

/// Whether an array formula's area is small enough to lay an answer over: the
/// area comes from the file, and one over a whole sheet is billions of cells.
fn small_area(area: Range) -> bool {
    u64::from(area.width()) * u64::from(area.height()) <= MAX_RANGE_CELLS as u64
}

/// What one cell of an array formula's area shows, the way Excel lays an
/// answer over an area entered with Ctrl+Shift+Enter: a single row or column
/// repeats across the area, a single value fills it, and a cell past the
/// array's edge is `#N/A`.
fn area_value(value: &Value, area: Range, at: CellRef) -> Value {
    let Value::Array(rows) = value else {
        return value.clone();
    };
    let offset = |a: u32, b: u32| usize::try_from(a - b).unwrap_or(usize::MAX);
    let row = offset(at.row.index(), area.start.row.index());
    let col = offset(at.col.index(), area.start.col.index());
    let pick = |len: usize, i: usize| {
        if len == 1 {
            Some(0)
        } else {
            (i < len).then_some(i)
        }
    };
    let width = rows.first().map_or(0, Vec::len);
    match (pick(rows.len(), row), pick(width, col)) {
        (Some(r), Some(c)) => rows[r]
            .get(c)
            .cloned()
            .unwrap_or(Value::Error(CellError::Na)),
        _ => Value::Error(CellError::Na),
    }
}

/// Recomputes one formula and stores the result as that cell's cached value.
/// Returns whether there was a formula there to compute.
///
/// This is not [`recalculate_from`]: that one answers "I changed this cell",
/// and recomputes the formulas *reading* `at` while leaving `at` alone. This
/// one recomputes `at` itself and nothing else - what a cell holding
/// `=NOW()` or a formula whose function the caller just registered needs.
///
/// Whatever the formula reads is computed on the way, but only in the engine's
/// own cache: no other cell of the workbook is written.
pub fn recalculate_cell(book: &mut Spreadsheet, sheet: usize, at: CellRef) -> bool {
    recalculate_cell_with(book, sheet, at, &Options::default())
}

/// The same, told which of the caller's functions to know about.
pub fn recalculate_cell_with(
    book: &mut Spreadsheet,
    sheet: usize,
    at: CellRef,
    options: &Options<'_>,
) -> bool {
    let value = {
        let Some(CellValue::Formula { formula, .. }) =
            book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value)
        else {
            return false;
        };
        let formula = formula.clone();
        let mut engine = match options.functions() {
            Some(custom) => Engine::with_functions(book, custom),
            None => Engine::new(book),
        };
        engine.eval(Origin::new(sheet, at), &formula)
    };
    // Through `store`, so that an array formula lays its answer out too.
    store(book, vec![(sheet, at, value)], options) > 0
}

/// How long an engine waits for another to finish a formula it wants, in
/// turns of the scheduler. Long enough for a formula of a few hundred cells,
/// short enough that a wait on a cycle is over before it is felt.
const WAIT_SPINS: usize = 1024;

/// How many threads a pass over `formulas` formulas should use: one for a
/// small book, for a caller's functions (which need not be safe to share), and
/// in WebAssembly, which has no threads.
fn workers(formulas: usize, options: &Options<'_>) -> usize {
    if options.functions().is_some() {
        return 1;
    }
    // The default budget stops at sixteen, as far as it was measured: on
    // COIN eight threads compute the waves in 1.4 s, twelve in 1.07 s,
    // sixteen (eight cores with two threads each) in 0.96 s, for 35 MB more.
    spread(formulas, options.thread_budget())
}

/// How many of `threads` threads `items` independent pieces of work are
/// worth: one below [`MIN_PARALLEL`], and under WebAssembly.
fn spread(items: usize, threads: usize) -> usize {
    if cfg!(target_arch = "wasm32") || items < MIN_PARALLEL {
        return 1;
    }
    threads
}

/// Below this many formulas a pass is quicker than starting the threads.
const MIN_PARALLEL: usize = 20_000;

/// Computes the waves of formulas on `threads` threads, each with an engine of
/// its own, into `shared`.
///
/// A wave with few formulas is computed by the calling thread alone while the
/// others wait for the next large one: waking eight threads for one formula
/// costs more than the formula.
#[expect(clippy::too_many_arguments, reason = "the parts of one pass, borrowed")]
fn parallel(
    book: &Spreadsheet,
    deps: &Dependencies,
    indexed: &[usize],
    levels: &[Vec<usize>],
    shared: &Shared,
    stale: Option<&CellSet<(usize, CellRef)>>,
    threads: usize,
    options: &Options<'_>,
) {
    use std::sync::Barrier;
    use std::sync::atomic::{AtomicUsize, Ordering};
    const MIN_WAVE: usize = 256;
    let slot_of: CellMap<usize, usize> = indexed
        .iter()
        .enumerate()
        .map(|(slot, &i)| (i, slot))
        .collect();
    let cursors: Vec<AtomicUsize> = levels.iter().map(|_| AtomicUsize::new(0)).collect();
    let done = AtomicUsize::new(0);
    let barrier = Barrier::new(threads);
    let total = indexed.len();
    let keep_circular = options.keeps_circular_values();
    let work = |main: bool, report: &dyn Fn(usize)| {
        let mut engine = Engine::new(book);
        engine.shared = Some(shared);
        engine.stale = stale;
        engine.keep_circular = keep_circular;
        for (level, wave) in levels.iter().enumerate() {
            let large = wave.len() >= MIN_WAVE;
            if !large && !main {
                continue;
            }
            if large {
                barrier.wait();
            }
            loop {
                let k = cursors[level].fetch_add(1, Ordering::Relaxed);
                let Some(&i) = wave.get(k) else { break };
                let Node { sheet, at, .. } = deps.formulas[i];
                engine.next_formula();
                let value = engine.eval_tree(Origin::new(sheet, at), &tree_at(book, sheet, at));
                let _ = shared.values[slot_of[&i]].set(value);
                let finished = done.fetch_add(1, Ordering::Relaxed);
                report(finished);
            }
            if large {
                // Everyone finishes the wave before the next one starts.
                barrier.wait();
            }
        }
    };
    std::thread::scope(|scope| {
        for _ in 1..threads {
            scope.spawn(|| work(false, &|_| {}));
        }
        work(true, &|finished| {
            options.report(Stage::Recalculating, finished, Some(total), "");
        });
    });
}

/// What a value stored in a cell is to a formula reading it.
pub(crate) fn stored_value(cell: &CellValue) -> Value {
    match cell {
        CellValue::Number(n) => Value::Number(*n),
        CellValue::Text(t) => Value::Text(t.to_string()),
        // Formatting inside the cell is presentation; a formula reads the
        // text it spells.
        rich @ CellValue::RichText(_) => Value::Text(rich.plain_text().unwrap_or_default()),
        CellValue::Bool(b) => Value::Bool(*b),
        CellValue::Error(e) => Value::Error(*e),
        // A formula holding a formula is not something a file says.
        CellValue::Empty | CellValue::Formula { .. } => Value::Blank,
    }
}

/// A computed value as a cell holds it: an array shows its top-left value,
/// and a function, which no cell can hold, the error Excel shows instead.
pub(crate) fn stored(value: &Value) -> CellValue {
    match value {
        Value::Blank => CellValue::Empty,
        Value::Number(n) => CellValue::Number(*n),
        Value::Text(t) => CellValue::Text(t.as_str().into()),
        Value::Bool(b) => CellValue::Bool(*b),
        Value::Error(e) => CellValue::Error(*e),
        // A lambda is not something a cell can hold, so what is stored is the
        // error Excel shows in its place.
        Value::Lambda(_) => CellValue::Error(CellError::Calc),
        Value::Array(rows) => rows
            .first()
            .and_then(|r| r.first())
            .map_or(CellValue::Empty, stored),
    }
}

/// The formulas and the rectangles between them, as [`Dependencies::graph`]
/// builds them.
#[derive(Default)]
struct Graph {
    /// Which rectangle each id stands for.
    ranges: Vec<(usize, Range)>,
    /// The formulas inside each rectangle.
    members: Lists,
    /// The formulas reading each rectangle.
    readers: Lists,
    /// The rectangles each formula reads, by formula.
    reads: Lists,
    /// The rectangles each formula sits in, by formula.
    member_of: Lists,
}

/// Lists of ids packed end to end in one vector. A vector apiece cost 24
/// bytes of header and up to as much again of room to grow; on COIN the
/// graph is 360,000 rectangles, 650,000 formulas and 15 million edges.
#[derive(Default)]
struct Lists {
    items: Vec<u32>,
    /// Where each list ends in `items`.
    ends: Vec<usize>,
}

impl Lists {
    fn len(&self) -> usize {
        self.ends.len()
    }

    fn iter(&self) -> impl Iterator<Item = &[u32]> {
        (0..self.len()).map(|i| &self[i])
    }

    /// The other direction, for `n` ids: list `j` holds every list that
    /// holds `j`, in order.
    fn inverted(&self, n: usize) -> Self {
        let mut ends = vec![0; n];
        for &j in &self.items {
            ends[j as usize] += 1;
        }
        let mut total = 0;
        for end in &mut ends {
            total += *end;
            *end = total;
        }
        let mut items = vec![0; total];
        // Filled from the back, so each list comes out in ascending order.
        let mut next = ends.clone();
        for i in (0..self.len()).rev() {
            for &j in self[i].iter().rev() {
                next[j as usize] -= 1;
                items[next[j as usize]] = narrow(i);
            }
        }
        Self { items, ends }
    }
}

impl From<Vec<Vec<u32>>> for Lists {
    fn from(lists: Vec<Vec<u32>>) -> Self {
        let mut items = Vec::with_capacity(lists.iter().map(Vec::len).sum());
        let mut ends = Vec::with_capacity(lists.len());
        for list in lists {
            items.extend(list);
            ends.push(items.len());
        }
        Self { items, ends }
    }
}

impl std::ops::Index<usize> for Lists {
    type Output = [u32];

    fn index(&self, i: usize) -> &[u32] {
        let start = i.checked_sub(1).map_or(0, |before| self.ends[before]);
        &self.items[start..self.ends[i]]
    }
}

// The graph keeps its edges as `u32`: on the largest workbook in the corpus
// they are millions, and `usize` doubled what a kept graph costs. Four
// billion formulas or rectangles is past what a workbook in memory holds.
#[expect(clippy::cast_possible_truncation, reason = "see the note above")]
fn narrow(i: usize) -> u32 {
    i as u32
}

fn wide(list: &[u32]) -> impl Iterator<Item = usize> + '_ {
    list.iter().map(|&i| i as usize)
}

/// One formula of a workbook: where it sits, what it reads, and whether it
/// has to be recomputed whatever else changed.
struct Node {
    sheet: usize,
    at: CellRef,
    reads: Vec<(usize, Range)>,
    always: bool,
    /// The area an array formula lays its answer over, when that is more
    /// than its own cell: a formula reading the area reads this one.
    area: Option<Range>,
}

/// Functions whose answer does not follow from what `reads` holds: the clock
/// and the random generator answer differently on every call, and `OFFSET`,
/// `INDIRECT`, `CELL` and `INFO` build the reference they read at evaluation
/// time, so no static walk of the formula can see it. Excel calls them
/// volatile and recomputes them on every pass; a formula calling one is
/// therefore recomputed on every edit.
const VOLATILE: [&str; 8] = [
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "OFFSET",
    "INDIRECT",
    "CELL",
    "INFO",
];

/// The sheet (by index) and rectangle a structured reference means:
/// `Table[Column]`, `Table[[#Headers],[A]:[C]]`, `[#Totals]`, `[@Column]`
/// and the rest. `origin` is the cell the formula sits in, which an
/// unqualified reference and `[#This Row]` are read against.
///
/// The table is found by name across the workbook, because a table name is
/// unique in it; an unqualified `[Column]` means the table the formula
/// itself sits in, which is how Excel writes a calculated column.
///
/// # Errors
/// [`CellError::Name`] when no table answers to the name or the column is
/// not one of its columns, [`CellError::Ref`] when the part asked for is
/// not there, as `[#Totals]` on a table with no totals row.
pub fn resolve_table(
    book: &Spreadsheet,
    origin: Origin,
    reference: &Structured,
) -> core::result::Result<(usize, Range), CellError> {
    let (sheet, table) = find_table(book, origin, reference)?;
    let header = table.header_row_count.unwrap_or(1);
    let totals = table.totals_row_count.unwrap_or(0);
    let (top, bottom) = (table.range.start.row.index(), table.range.end.row.index());
    let body = (top + header, bottom.saturating_sub(totals));

    let (first, last) = match reference.part {
        TablePart::All => (top, bottom),
        TablePart::Data => body,
        TablePart::Headers => (top, top + header.saturating_sub(1)),
        TablePart::Totals => (bottom.saturating_sub(totals.saturating_sub(1)), bottom),
        TablePart::HeadersData => (top, body.1),
        TablePart::DataTotals => (body.0, bottom),
        // The row the formula sits on, which has to be one of the table's.
        TablePart::ThisRow => {
            let row = origin.at.row.index();
            if row < top || row > bottom {
                return Err(CellError::Value);
            }
            (row, row)
        }
    };
    if first > last || (reference.part == TablePart::Totals && totals == 0) {
        return Err(CellError::Ref);
    }

    // A named column narrows the width; without one the reference is as
    // wide as the table.
    let (left, right) = match &reference.columns {
        None => (table.range.start.col.index(), table.range.end.col.index()),
        Some((first_name, last_name)) => {
            let offset = |name: &String| {
                table
                    .columns
                    .iter()
                    .position(|c| c.name.eq_ignore_ascii_case(name))
                    .and_then(|i| u32::try_from(i).ok())
                    .map(|i| table.range.start.col.index() + i)
                    .ok_or(CellError::Name)
            };
            let start = offset(first_name)?;
            let end = match last_name {
                Some(name) => offset(name)?,
                None => start,
            };
            (start.min(end), start.max(end))
        }
    };

    let corner = |col: u32, row: u32| Some(CellRef::new(Col::new(col)?, Row::new(row)?));
    let (start, end) = (corner(left, first), corner(right, last));
    match (start, end) {
        (Some(start), Some(end)) => Ok((sheet, Range { start, end })),
        _ => Err(CellError::Ref),
    }
}

/// The table a structured reference names, and the sheet it sits on.
fn find_table<'t>(
    book: &'t Spreadsheet,
    origin: Origin,
    reference: &Structured,
) -> core::result::Result<(usize, &'t crate::model::table::Table), CellError> {
    let Some(name) = &reference.table else {
        // No name: the table this very formula is written inside.
        let sheet = book.sheet(origin.sheet).ok_or(CellError::Ref)?;
        let table = sheet
            .tables
            .iter()
            .find(|t| t.range.contains(origin.at))
            .ok_or(CellError::Name)?;
        return Ok((origin.sheet, table));
    };
    book.sheets()
        .iter()
        .enumerate()
        .find_map(|(index, sheet)| {
            let table = sheet
                .tables
                .iter()
                .find(|t| t.display_name.eq_ignore_ascii_case(name))?;
            Some((index, table))
        })
        .ok_or(CellError::Name)
}

/// What every formula of a workbook reads, so that a cell edit can be answered
/// without evaluating - or even parsing - the whole book again.
///
/// Building it parses every formula once, which on a large workbook is most of
/// what a recalculation costs. Keep one across a run of edits; the free
/// [`recalculate_from`] builds a throwaway for a single edit.
///
/// The index describes the formulas as they were when it was built. Editing a
/// cell's *value* leaves it valid; adding, changing or deleting a *formula*
/// does not, so tell it with [`Dependencies::note`]. A table reference is
/// indexed as the cells the table covers when the index is built: after a
/// table is resized, added or removed, build the index again.
pub struct Dependencies {
    formulas: Vec<Node>,
    /// The graph over every formula, built by the first edit and kept for
    /// the next ones: building it cost 0.8 s of each edit to the largest
    /// workbook in the corpus. A full pass does not keep it, so the memory is
    /// paid only by an index someone keeps for edits.
    whole: OnceLock<Graph>,
    /// Whether `whole` is kept; see [`Dependencies::keep_graph`].
    keep: bool,
    /// The threads building the index and its graph may use.
    threads: usize,
}

impl Dependencies {
    /// Reads every formula of the workbook and remembers what it depends on.
    #[must_use]
    pub fn of(book: &Spreadsheet) -> Self {
        Self::of_with(book, &Options::default())
    }

    /// The same, on at most the threads `options` allows
    /// ([`Options::threads`]); the graph an edit builds later keeps to the
    /// same limit. Nothing else in `options` matters here.
    #[must_use]
    pub fn of_with(book: &Spreadsheet, options: &Options<'_>) -> Self {
        let threads = options.thread_budget();
        let cells: Vec<(usize, CellRef, &CellValue)> = book
            .sheets()
            .iter()
            .enumerate()
            .flat_map(|(index, sheet)| {
                sheet
                    .iter()
                    .filter(|(_, cell)| matches!(cell.value, CellValue::Formula { .. }))
                    .map(move |(at, cell)| (index, at, &cell.value))
            })
            .collect();
        // Parsing is most of what building the index costs, and every formula
        // parses on its own, so the cells are split between threads.
        let parse_chunk = |chunk: &[(usize, CellRef, &CellValue)]| {
            let mut refs = Refs::new(book);
            chunk
                .iter()
                .filter_map(|&(index, at, value)| node_of(&mut refs, index, at, value))
                .collect::<Vec<_>>()
        };
        let workers = spread(cells.len(), threads);
        let parts: Vec<Vec<Node>> = if workers > 1 {
            let size = cells.len().div_ceil(workers);
            std::thread::scope(|scope| {
                #[expect(
                    clippy::needless_collect,
                    reason = "every thread must be spawned before the first join"
                )]
                let handles: Vec<_> = cells
                    .chunks(size)
                    .map(|chunk| scope.spawn(move || parse_chunk(chunk)))
                    .collect();
                handles.into_iter().filter_map(|h| h.join().ok()).collect()
            })
        } else {
            vec![parse_chunk(&cells)]
        };
        let areas = array_areas(book);
        let mut formulas: Vec<Node> = parts.into_iter().flatten().collect();
        for node in &mut formulas {
            node.area = areas.get(&(node.sheet, node.at)).copied();
        }
        Self {
            formulas,
            whole: OnceLock::new(),
            keep: true,
            threads,
        }
    }

    /// How many formulas the index holds.
    #[must_use]
    pub fn len(&self) -> usize {
        self.formulas.len()
    }

    /// Whether the workbook holds no formulas at all.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.formulas.is_empty()
    }

    /// The formulas that read a cell directly, by name or through a range
    /// holding it, as (sheet index, cell) in sheet and address order.
    ///
    /// Only what the formulas spell out counts: a reference `INDIRECT` or
    /// `OFFSET` builds at evaluation time is not seen, as in Excel's Trace
    /// Dependents. One look at every formula, no parsing.
    #[must_use]
    pub fn readers(&self, sheet: usize, at: CellRef) -> Vec<(usize, CellRef)> {
        let mut out: Vec<(usize, CellRef)> = self
            .formulas
            .iter()
            .filter(|n| n.reads.iter().any(|&(s, r)| s == sheet && r.contains(at)))
            .map(|n| (n.sheet, n.at))
            .collect();
        out.sort_unstable();
        out
    }

    /// Brings one cell up to date, after its formula was written, changed or
    /// removed. A cell that only changed value needs no call.
    pub fn note(&mut self, book: &Spreadsheet, sheet: usize, at: CellRef) {
        self.formulas
            .retain(|node| node.sheet != sheet || node.at != at);
        if let Some(value) = book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value)
            && let Some(mut node) = node_of(&mut Refs::new(book), sheet, at, value)
        {
            node.area = array_areas(book).get(&(sheet, at)).copied();
            self.formulas.push(node);
        }
        // The graph numbers formulas by position, which has just changed.
        self.whole = OnceLock::new();
    }

    /// Whether to keep the graph of what reads what between edits; on by
    /// default.
    ///
    /// Each edit walks a graph over every formula. Kept, it is built by the
    /// first edit only: on a workbook of 650,000 formulas that saves about a
    /// second per edit and costs about 140 megabytes for as long as the index
    /// lives. Off, every edit builds it and lets it go. Turning it off
    /// drops a graph already built.
    pub fn keep_graph(&mut self, keep: bool) {
        self.keep = keep;
        if !keep {
            self.whole = OnceLock::new();
        }
    }

    /// Orders `nodes` so that a formula comes after every formula it reads.
    ///
    /// A formula is computed when something reads it, which recurses, and a
    /// chain thousands of links long would recurse thousands deep. Computed in
    /// this order every link is already in the engine's cache when the next one
    /// asks for it, so the recursion stays one deep and [`MAX_CHAIN_DEPTH`] is
    /// never in the way of a workbook that merely has a long column.
    ///
    /// Formulas caught in a cycle cannot be ordered; they are left at the end,
    /// where the engine answers them `#REF!` the way it always has.
    fn ordered(&self, nodes: &[usize]) -> Vec<usize> {
        let (levels, tail) = self.levels(nodes);
        levels.into_iter().flatten().chain(tail).collect()
    }

    /// Every formula that has to be computed again after `changed` was
    /// written: the ones reading those cells, the ones reading those, and the
    /// ones that are recomputed whatever moved (a defined name, a volatile
    /// function).
    ///
    /// Walked over the graph, so each formula and each rectangle is looked at
    /// once. Asking every formula whether any dirty cell is inside what it
    /// reads, and asking it again on every round, cost the dirty set times the
    /// reads: one edit in a workbook of 650,000 formulas did not finish.
    fn affected(&self, changed: &[(usize, CellRef)]) -> Vec<usize> {
        let all: Vec<usize> = (0..self.formulas.len()).collect();
        let built;
        let graph = if self.keep {
            self.whole.get_or_init(|| self.graph(&all))
        } else {
            built = self.graph(&all);
            &built
        };
        let mut dirty = vec![false; self.formulas.len()];
        let mut queue: Vec<usize> = Vec::new();
        let mut dirty_range = vec![false; graph.members.len()];
        let mut ranges: Vec<usize> = Vec::new();
        // The edited cells themselves: which rectangles hold them.
        for (id, &(sheet, range)) in graph.ranges.iter().enumerate() {
            if changed
                .iter()
                .any(|&(s, at)| s == sheet && range.contains(at))
            {
                dirty_range[id] = true;
                ranges.push(id);
            }
        }
        for (i, node) in self.formulas.iter().enumerate() {
            if node.always {
                dirty[i] = true;
                queue.push(i);
            }
        }
        while !queue.is_empty() || !ranges.is_empty() {
            while let Some(id) = ranges.pop() {
                for r in wide(&graph.readers[id]) {
                    if !dirty[r] {
                        dirty[r] = true;
                        queue.push(r);
                    }
                }
            }
            while let Some(i) = queue.pop() {
                for id in wide(&graph.member_of[i]) {
                    if !dirty_range[id] {
                        dirty_range[id] = true;
                        ranges.push(id);
                    }
                }
            }
        }
        all.into_iter().filter(|&i| dirty[i]).collect()
    }

    /// The graph a pass walks: the formulas and the rectangles between them.
    ///
    /// Edges run through the ranges rather than straight from formula to
    /// formula: a formula reads each distinct range and a range holds the
    /// formulas inside it. Edges straight between formulas number the reads
    /// times the formulas inside each, and fifty thousand formulas reading one
    /// table of fifty thousand is billions of them; through the range it is
    /// fifty thousand plus fifty thousand.
    fn graph(&self, nodes: &[usize]) -> Graph {
        // Formulas of one sheet in address order, so a range finds the ones
        // inside it without a scan of the whole workbook.
        let mut by_sheet: HashMap<usize, Vec<(CellRef, usize)>> = HashMap::new();
        for &i in nodes {
            by_sheet
                .entry(self.formulas[i].sheet)
                .or_default()
                .push((self.formulas[i].at, i));
        }
        for list in by_sheet.values_mut() {
            list.sort_unstable();
        }
        // Which distinct rectangles are read, and by whom. Kept in vectors
        // indexed by formula rather than in maps: a workbook of 650,000
        // formulas has millions of these edges, and hashing each of them was
        // most of what the walk cost.
        let mut inside = vec![false; self.formulas.len()];
        for &i in nodes {
            inside[i] = true;
        }
        // A formula's reads are distinct already (`node_of`), so are their
        // ids, and each list goes in as it is.
        let mut ids: CellMap<(usize, Range), usize> = CellMap::default();
        let mut ranges: Vec<(usize, Range)> = Vec::new();
        let total = nodes.iter().map(|&i| self.formulas[i].reads.len()).sum();
        let mut reads = Lists {
            items: Vec::with_capacity(total),
            ends: Vec::with_capacity(self.formulas.len()),
        };
        for (node, &inside) in self.formulas.iter().zip(&inside) {
            if inside {
                for &(sheet, range) in &node.reads {
                    let id = *ids.entry((sheet, range)).or_insert_with(|| {
                        ranges.push((sheet, range));
                        ranges.len() - 1
                    });
                    reads.items.push(narrow(id));
                }
            }
            reads.ends.push(reads.items.len());
        }
        drop(ids);
        // What sits inside each rectangle: one lookup per rectangle, and they
        // are independent of each other.
        let mut members = map_chunks(self.threads, &ranges, |&(sheet, range)| {
            formulas_in(&by_sheet, sheet, range)
        });
        // An array formula stands in every rectangle its area touches, so a
        // formula reading a cell of the area waits for it.
        for &i in nodes {
            let Some(area) = self.formulas[i].area else {
                continue;
            };
            let sheet = self.formulas[i].sheet;
            for (id, &(s, range)) in ranges.iter().enumerate() {
                if s == sheet && range.intersects(&area) && !members[id].contains(&narrow(i)) {
                    members[id].push(narrow(i));
                }
            }
        }
        let members = Lists::from(members);
        Graph {
            readers: reads.inverted(ranges.len()),
            member_of: members.inverted(self.formulas.len()),
            ranges,
            members,
            reads,
        }
    }

    /// The formulas among `nodes` in waves, each after the waves it reads,
    /// and the ones no wave could take - the formulas on a cycle - apart.
    fn levels(&self, nodes: &[usize]) -> (Vec<Vec<usize>>, Vec<usize>) {
        // The graph an edit already built answers for any `nodes`: a member
        // outside them is not computed in this pass, so it is not waited for.
        let built;
        let (graph, mut range_left): (&Graph, Vec<usize>) = if let Some(whole) = self.whole.get() {
            let mut inside = vec![false; self.formulas.len()];
            for &i in nodes {
                inside[i] = true;
            }
            let left = whole
                .members
                .iter()
                .map(|m| wide(m).filter(|&j| inside[j]).count())
                .collect();
            (whole, left)
        } else {
            built = self.graph(nodes);
            let left = built.members.iter().map(<[u32]>::len).collect();
            (&built, left)
        };
        let mut waiting: CellMap<usize, usize> =
            nodes.iter().map(|&i| (i, graph.reads[i].len())).collect();
        let (range_readers, member_of) = (&graph.readers, &graph.member_of);

        // Kahn's walk in waves: a wave is every formula whose inputs the waves
        // before it finished, so the formulas of one wave can be computed in
        // any order, or at the same time.
        let mut wave: Vec<usize> = nodes.iter().copied().filter(|i| waiting[i] == 0).collect();
        let mut ready: Vec<usize> = (0..range_left.len())
            .filter(|&id| range_left[id] == 0)
            .collect();
        let mut release = |ready: &mut Vec<usize>, next: &mut Vec<usize>| {
            while let Some(id) = ready.pop() {
                for r in wide(&range_readers[id]) {
                    if let Some(left) = waiting.get_mut(&r) {
                        *left -= 1;
                        if *left == 0 {
                            next.push(r);
                        }
                    }
                }
            }
        };
        release(&mut ready, &mut wave);
        let mut levels: Vec<Vec<usize>> = Vec::new();
        while !wave.is_empty() {
            let mut next = Vec::new();
            for &i in &wave {
                for id in wide(&member_of[i]) {
                    range_left[id] -= 1;
                    if range_left[id] == 0 {
                        ready.push(id);
                    }
                }
            }
            release(&mut ready, &mut next);
            levels.push(std::mem::replace(&mut wave, next));
        }
        let placed: CellSet<usize> = levels.iter().flatten().copied().collect();
        let tail = nodes
            .iter()
            .copied()
            .filter(|i| !placed.contains(i))
            .collect();
        (levels, tail)
    }

    /// The formula cells that sit on a circular reference, as Excel lists them
    /// under Formulas - Error Checking - Circular References: each one reads,
    /// through other formulas, itself. A formula that only reads a cycle is
    /// not on it.
    ///
    /// Only cycles the formulas spell out are seen; one built at evaluation
    /// time, through `INDIRECT` of a text put together from pieces, is not.
    #[must_use]
    pub fn circular(&self) -> Vec<(usize, CellRef)> {
        let all: Vec<usize> = (0..self.formulas.len()).collect();
        let (_, tail) = self.levels(&all);
        let mut cells: Vec<(usize, CellRef)> = self
            .on_cycle(&tail)
            .into_iter()
            .map(|i| (self.formulas[i].sheet, self.formulas[i].at))
            .collect();
        cells.sort_unstable_by_key(|&(sheet, at)| (sheet, at.row, at.col));
        cells
    }

    /// The formulas of a pass's tail - what no wave could take, the cycles
    /// and whatever reads them - that are on a cycle themselves. Peeling off,
    /// again and again, the formulas nothing left reads takes away the
    /// readers and leaves the cycles.
    fn on_cycle(&self, tail: &[usize]) -> Vec<usize> {
        let graph = self.graph(tail);
        let mut read_by: CellMap<usize, usize> = tail
            .iter()
            .map(|&i| {
                let n = wide(&graph.member_of[i])
                    .map(|id| graph.readers[id].len())
                    .sum();
                (i, n)
            })
            .collect();
        let mut free: Vec<usize> = tail.iter().copied().filter(|i| read_by[i] == 0).collect();
        while let Some(r) = free.pop() {
            for id in wide(&graph.reads[r]) {
                for m in wide(&graph.members[id]) {
                    if let Some(n) = read_by.get_mut(&m) {
                        *n -= 1;
                        if *n == 0 {
                            free.push(m);
                        }
                    }
                }
            }
        }
        tail.iter().copied().filter(|i| read_by[i] > 0).collect()
    }

    /// Recomputes every formula that reads one of `changed`, directly or
    /// through other formulas, and stores the results. Returns how many were
    /// computed.
    ///
    /// The whole batch of edits is answered in one pass, so editing a hundred
    /// cells costs one walk of the index rather than a hundred.
    pub fn recalculate_from(&self, book: &mut Spreadsheet, changed: &[(usize, CellRef)]) -> usize {
        self.recalculate_from_with(book, changed, &Options::default())
    }

    /// The same, with the caller's functions and a place to report progress.
    pub fn recalculate_from_with(
        &self,
        book: &mut Spreadsheet,
        changed: &[(usize, CellRef)],
        options: &Options<'_>,
    ) -> usize {
        let results = self.compute_from(book, changed, options);
        store(book, results, options)
    }

    /// What the formulas reading one of `changed` work out to, without
    /// storing it.
    fn compute_from(
        &self,
        book: &Spreadsheet,
        changed: &[(usize, CellRef)],
        options: &Options<'_>,
    ) -> Vec<(usize, CellRef, Value)> {
        let nodes = self.affected(changed);
        let stale: CellSet<(usize, CellRef)> = nodes
            .iter()
            .map(|&i| (self.formulas[i].sheet, self.formulas[i].at))
            .collect();
        let lost = nodes.iter().any(|&i| {
            let Node { sheet, at, .. } = self.formulas[i];
            !matches!(
                book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value),
                Some(CellValue::Formula { .. })
            )
        });
        if lost {
            // A cell that lost its formula since the index was built; the
            // slow path answers correctly whatever happened to the book.
            return self.recompute_one_by_one(book, &nodes, options);
        }
        pass(book, self, &nodes, Some(&stale), options)
    }

    /// The pass as it was before the waves: one formula at a time, in an order
    /// that puts each after what it reads. Kept for a workbook that changed
    /// under the index.
    fn recompute_one_by_one(
        &self,
        book: &Spreadsheet,
        nodes: &[usize],
        options: &Options<'_>,
    ) -> Vec<(usize, CellRef, Value)> {
        let order = self.ordered(nodes);
        let mut results = Vec::new();
        {
            let mut engine = match options.functions() {
                Some(custom) => Engine::with_functions(book, custom),
                None => Engine::new(book),
            };
            let total = order.len();
            for (step, &i) in order.iter().enumerate() {
                options.report(Stage::Recalculating, step, Some(total), "");
                let Node { sheet, at, .. } = self.formulas[i];
                let Some(CellValue::Formula { formula, .. }) =
                    book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value)
                else {
                    continue;
                };
                let value = engine.eval(Origin::new(sheet, at), formula);
                engine.remember(sheet, at, &value);
                results.push((sheet, at, value));
            }
        }
        results
    }
}

/// The formulas of `sheet` that sit inside `range`.
///
/// The sheet's formulas are in address order, so the rows the range covers are
/// a slice of that list rather than a scan of it: a workbook where every
/// formula reads `A:A` would otherwise cost a pass over all of them each time.
fn formulas_in(
    by_sheet: &HashMap<usize, Vec<(CellRef, usize)>>,
    sheet: usize,
    range: Range,
) -> Vec<u32> {
    let Some(list) = by_sheet.get(&sheet) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    // The list is ordered by column, then row, so each column of the range is
    // a run inside it that binary search finds: `A1:A1` on a sheet whose whole
    // column A is formulas must not cost a walk of that column.
    for col in range.start.col.index()..=range.end.col.index() {
        let Some(col) = Col::new(col) else { continue };
        let first = CellRef::new(col, range.start.row);
        let from = list.partition_point(|(at, _)| *at < first);
        out.extend(
            list[from..]
                .iter()
                .take_while(|(at, _)| at.col == col && at.row <= range.end.row)
                .map(|(_, i)| narrow(*i)),
        );
    }
    out
}

/// The index entry for a cell, if it holds a formula that parses.
/// The files the book's formulas name and no link holds, as Excel would ask
/// for them: `prices.xlsx` from `[prices.xlsx]Sheet1!A1`,
/// `C:\work\prices.xlsx` from `'C:\work\[prices.xlsx]Sheet1'!A1`, each
/// once, in order of first use. Cells and defined names are read, and a
/// cell whose formula calls `INDIRECT` is computed - on the results stored
/// beside the cells it reads - to see the reference it builds.
///
/// Such a formula is `#REF!` until a link answers it: push an
/// [`ExternalBook`](crate::model::ExternalBook) whose `path` is the file as
/// listed here (case does not matter) with the file's values, and recalculate.
#[must_use]
pub fn missing_files(book: &Spreadsheet) -> Vec<String> {
    fn walk(expr: &Expr, book: &Spreadsheet, out: &mut Vec<String>) {
        match expr {
            Expr::Range {
                sheet: Some(sheet), ..
            } => {
                if let Some(file) = named_file(sheet)
                    && link_for(book, &file).is_none()
                    && !out.iter().any(|f| f.eq_ignore_ascii_case(&file))
                {
                    out.push(file);
                }
            }
            Expr::Unary(_, a) => walk(a, book, out),
            Expr::Binary(_, a, b) => {
                walk(a, book, out);
                walk(b, book, out);
            }
            Expr::Call { args, .. } => args.iter().for_each(|a| walk(a, book, out)),
            Expr::Apply { callee, args } => {
                walk(callee, book, out);
                for arg in args {
                    walk(arg, book, out);
                }
            }
            Expr::Array(rows) => rows.iter().flatten().for_each(|a| walk(a, book, out)),
            _ => {}
        }
    }
    let cells = book.sheets().iter().flat_map(|sheet| {
        sheet.iter().filter_map(|(_, cell)| match &cell.value {
            CellValue::Formula { formula, .. } => Some(formula.as_str()),
            _ => None,
        })
    });
    let names = book.defined_names.iter().map(|n| n.formula.as_str());
    let mut out = Vec::new();
    for text in cells.chain(names) {
        if text.contains('[')
            && let Ok(expr) = parse(text)
        {
            walk(&expr, book, &mut out);
        }
    }
    let mut engine = Engine::new(book).on_stored_results();
    for (index, sheet) in book.sheets().iter().enumerate() {
        for (at, cell) in sheet.iter() {
            if let CellValue::Formula { formula, .. } = &cell.value
                && formula.to_ascii_uppercase().contains("INDIRECT")
            {
                engine.eval(Origin::new(index, at), formula);
            }
        }
    }
    for file in engine.missing {
        if !out.iter().any(|f| f.eq_ignore_ascii_case(&file)) {
            out.push(file);
        }
    }
    out
}

/// The file a qualifier spells by name, folder included: `prices.xlsx` from
/// `[prices.xlsx]Sheet1`. `None` for `[1]Sheet1` and a plain sheet.
fn named_file(sheet: &str) -> Option<String> {
    let (folder, rest) = sheet.split_once('[')?;
    let (file, _) = rest.split_once(']')?;
    (!folder.is_empty() || file.parse::<usize>().is_err()).then(|| format!("{folder}{file}"))
}

/// The link whose path is `file`, compared without case.
fn link_for(book: &Spreadsheet, file: &str) -> Option<usize> {
    book.external.iter().position(|link| {
        link.path
            .as_deref()
            .is_some_and(|p| p.to_lowercase() == file.to_lowercase())
    })
}

/// The cells a formula reads, as Excel's Trace Precedents draws them: one
/// (sheet index, rectangle) per reference, in sheet and address order and
/// without repeats. A defined name counts as the ranges it stands for, a table
/// reference as the cells the table covers now. Empty when the cell holds no
/// formula.
///
/// Only what the formula spells out is seen: a reference `OFFSET` or
/// `INDIRECT` builds at evaluation time is not, except where its text can be
/// told before the pass: a literal, a cell's stored text, or an expression
/// over stored values such as `"Data"&B1`. A reference to
/// another workbook is left out. The other direction, the formulas reading a
/// cell, is [`Dependencies::readers`].
#[must_use]
pub fn precedents(book: &Spreadsheet, sheet: usize, at: CellRef) -> Vec<(usize, Range)> {
    let Some(value) = book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value) else {
        return Vec::new();
    };
    let Some(node) = node_of(&mut Refs::new(book), sheet, at, value) else {
        return Vec::new();
    };
    node.reads
}

/// The parsed formula of a cell, parsed where a pass computes it and let go
/// after: the trees of every formula of a large workbook, held for the whole
/// pass, were half its memory. A formula that does not parse is `#NAME?`.
fn tree_at(book: &Spreadsheet, sheet: usize, at: CellRef) -> Expr {
    match book.sheet(sheet).and_then(|s| s.get(at)).map(|c| &c.value) {
        Some(CellValue::Formula { formula, .. }) => {
            parse(formula).unwrap_or(Expr::Error(CellError::Name))
        }
        _ => Expr::Missing,
    }
}

fn node_of(refs: &mut Refs<'_>, sheet: usize, at: CellRef, value: &CellValue) -> Option<Node> {
    let CellValue::Formula { formula, .. } = value else {
        return None;
    };
    let expr = parse(formula).ok()?;
    let (mut reads, mut always) = (Vec::new(), false);
    refs.at = Some(at);
    collect_refs(&expr, sheet, refs, &mut reads, &mut always);
    // In order and once each, with no room to spare: the index holds this
    // for every formula of the book, and on COIN repeats and the room a
    // growing vector keeps were 100 MB of its 160.
    reads.sort_unstable_by_key(|&(sheet, range)| (sheet, range.start, range.end));
    reads.dedup();
    reads.shrink_to_fit();
    Some(Node {
        sheet,
        at,
        reads,
        always,
        area: None,
    })
}

/// Maps `items` in chunks, on several threads when there are enough of them.
pub(crate) fn map_chunks<T: Sync, R: Send>(
    threads: usize,
    items: &[T],
    f: impl Fn(&T) -> R + Sync,
) -> Vec<R> {
    let threads = spread(items.len(), threads);
    if threads <= 1 {
        return items.iter().map(&f).collect();
    }
    let size = items.len().div_ceil(threads);
    std::thread::scope(|scope| {
        let handles: Vec<_> = items
            .chunks(size)
            .map(|chunk| {
                let f = &f;
                scope.spawn(move || chunk.iter().map(f).collect::<Vec<_>>())
            })
            .collect();
        handles
            .into_iter()
            .filter_map(|h| h.join().ok())
            .flatten()
            .collect()
    })
}

/// Recomputes only the formulas that depend on `changed`, directly or through
/// other formulas, and stores their results. Returns how many were computed.
///
/// This is what a cell edit needs: [`recalculate`] answers the same, but pays
/// for every formula in the workbook, and a workbook has tens of thousands.
///
/// The index of what reads what is built here and thrown away. For a run of
/// edits, build a [`Dependencies`] once and keep it.
pub fn recalculate_from(book: &mut Spreadsheet, changed: &[(usize, CellRef)]) -> usize {
    throwaway(book, &Options::default()).recalculate_from(book, changed)
}

/// An index for one edit: keeping its graph would only hold the memory
/// through the pass.
fn throwaway(book: &Spreadsheet, options: &Options<'_>) -> Dependencies {
    let mut deps = Dependencies::of_with(book, options);
    deps.keep_graph(false);
    deps
}

/// The same, with the caller's functions and a place to report progress.
pub fn recalculate_from_with(
    book: &mut Spreadsheet,
    changed: &[(usize, CellRef)],
    options: &Options<'_>,
) -> usize {
    throwaway(book, options).recalculate_from_with(book, changed, options)
}

/// Every cell range an expression reads, with the sheet each one lives on;
/// a structured reference counts as the cells its table covers.
/// `always` is set if the formula calls a volatile function, or reads a name
/// or a table reference this walk cannot resolve: then `reads` may not
/// describe it.
///
/// A name that stands for ranges is read like those ranges. `INDIRECT` handed
/// a text known before the pass (see [`Refs::text_of`]) adds what it points
/// at as well: the formula stays `always`
/// (the function is volatile), but the order of a pass knows to compute those
/// cells first; without it every engine of a parallel pass computed them
/// again for itself.
fn collect_refs(
    expr: &Expr,
    own_sheet: usize,
    refs: &mut Refs<'_>,
    out: &mut Vec<(usize, Range)>,
    always: &mut bool,
) {
    match expr {
        Expr::Range { sheet, range, .. } => {
            let index = match sheet {
                None => Some(own_sheet),
                Some(name) => refs
                    .book
                    .sheets()
                    .iter()
                    .position(|s| same_name(s.title(), name)),
            };
            if let Some(index) = index {
                out.push((index, *range));
            }
        }
        Expr::Name(name) => {
            // A name whose ranges are known is a reference like any other. One
            // that stands for something built at evaluation time, or for
            // nothing this walk can see, keeps the formula in every pass.
            let (ranges, dynamic) = refs.name(own_sheet, name);
            if ranges.is_empty() || dynamic {
                *always = true;
            }
            out.extend(ranges);
        }
        // A table reference reads the cells the table has now. `[#This Row]`
        // in a name has no row to read against, and one the tables do not
        // answer keeps the formula in every pass.
        Expr::Structured(reference) => {
            let found = refs.at.filter(|_| refs.depth == 0).and_then(|at| {
                resolve_table(refs.book, Origin::new(own_sheet, at), reference).ok()
            });
            match found {
                Some(area) => out.push(area),
                None => *always = true,
            }
        }
        Expr::Unary(_, inner) => collect_refs(inner, own_sheet, refs, out, always),
        Expr::Binary(_, a, b) => {
            collect_refs(a, own_sheet, refs, out, always);
            collect_refs(b, own_sheet, refs, out, always);
        }
        Expr::Call { name, args } => {
            let upper = name.to_ascii_uppercase();
            if VOLATILE.contains(&upper.as_str()) {
                *always = true;
            }
            if upper == "INDIRECT"
                && args.len() == 1
                && let Some(text) = refs.text_of(own_sheet, &args[0])
                && let Ok(target) = parse(&text)
                && matches!(target, Expr::Range { .. } | Expr::Name(_))
            {
                collect_refs(&target, own_sheet, refs, out, always);
            }
            for arg in args {
                collect_refs(arg, own_sheet, refs, out, always);
            }
        }
        Expr::Apply { callee, args } => {
            collect_refs(callee, own_sheet, refs, out, always);
            for arg in args {
                collect_refs(arg, own_sheet, refs, out, always);
            }
        }
        Expr::Array(rows) => {
            for cell in rows.iter().flatten() {
                collect_refs(cell, own_sheet, refs, out, always);
            }
        }
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) | Expr::Missing => {}
    }
}

/// What a defined name was found to stand for: the rectangles, and whether
/// any part of it is built at evaluation time.
type NameReads = (Vec<(usize, Range)>, bool);

/// The workbook a dependency walk reads, and what its names were found to
/// point at, so seven hundred names are not parsed again for every formula.
pub(crate) struct Refs<'b> {
    book: &'b Spreadsheet,
    /// The cell whose formula is walked, which `[@Column]` reads against.
    at: Option<CellRef>,
    names: HashMap<(usize, String), NameReads>,
    depth: usize,
    /// Computes an `INDIRECT` argument put together from pieces, on the
    /// results stored in the book; made on first need.
    engine: Option<Engine<'b>>,
}

impl<'b> Refs<'b> {
    fn new(book: &'b Spreadsheet) -> Self {
        Self {
            book,
            at: None,
            names: HashMap::new(),
            depth: 0,
            engine: None,
        }
    }

    /// The text an argument spells before anything is computed: a literal,
    /// what a single cell holds - its cached result, if it is a formula - or
    /// an expression worked out on those stored results. Only the order of a
    /// pass rests on it, so a stale cache costs work, never a wrong answer.
    fn text_of(&mut self, own_sheet: usize, arg: &Expr) -> Option<String> {
        match arg {
            Expr::Text(text) => Some(text.clone()),
            Expr::Range { sheet, range, .. } if range.start == range.end => {
                let index = match sheet {
                    None => own_sheet,
                    Some(name) => self
                        .book
                        .sheets()
                        .iter()
                        .position(|s| same_name(s.title(), name))?,
                };
                match &self.book.sheet(index)?.get(range.start)?.value {
                    CellValue::Text(text) => Some(text.to_string()),
                    CellValue::Formula { cached, .. } => match cached.as_deref()? {
                        CellValue::Text(text) => Some(text.to_string()),
                        _ => None,
                    },
                    _ => None,
                }
            }
            // `"aws."&B12`: computed the way the cell itself is computed, but
            // reading the stored results of other formulas rather than
            // recomputing them.
            Expr::Binary(..) | Expr::Call { .. } => {
                let at = self.at?;
                let book = self.book;
                let engine = self
                    .engine
                    .get_or_insert_with(|| Engine::new(book).on_stored_results());
                match engine.eval_tree(Origin::new(own_sheet, at), arg) {
                    Value::Text(text) => Some(text),
                    _ => None,
                }
            }
            _ => None,
        }
    }

    /// The ranges a defined name stands for, read from the sheet `sheet`, and
    /// whether what it stands for is built at evaluation time.
    fn name(&mut self, sheet: usize, name: &str) -> NameReads {
        // A name that names a name is followed a few steps, not forever.
        const MAX_NAME_DEPTH: usize = 8;
        let key = (sheet, name.to_lowercase());
        if let Some(found) = self.names.get(&key) {
            return found.clone();
        }
        if self.depth >= MAX_NAME_DEPTH {
            return (Vec::new(), true);
        }
        let defined = self
            .book
            .defined_names
            .iter()
            .filter(|n| n.sheet.is_none_or(|own| own == sheet))
            .filter(|n| n.name.eq_ignore_ascii_case(name) || n.name.to_lowercase() == key.1)
            .min_by_key(|n| n.sheet.is_none());
        let mut out = Vec::new();
        let mut dynamic = defined.is_none();
        if let Some(expr) = defined.and_then(|n| parse(&n.formula).ok()) {
            self.depth += 1;
            collect_refs(&expr, sheet, self, &mut out, &mut dynamic);
            self.depth -= 1;
        }
        self.names.insert(key, (out.clone(), dynamic));
        (out, dynamic)
    }
}

/// The link and the sheet a qualifier like `[1]Sheet1` names: `[N]` is the
/// N-th link. A link spelled by its file, `[prices.xlsx]Sheet1` or
/// `C:\work\[prices.xlsx]Sheet1`, is a reference Excel answers by reading
/// that file - it asks for it when it is not there, and gives `#REF!` when
/// the user cancels. Nothing here reads files: such a qualifier reads the
/// link whose path is that file exactly, put there by the caller (see
/// [`missing_files`]), and is `#REF!` without one.
fn external_ref<'s>(book: &Spreadsheet, sheet: &'s str) -> Option<(usize, &'s str)> {
    let (_, rest) = sheet.split_once('[')?;
    let (_, name) = rest.split_once(']')?;
    let index = match named_file(sheet) {
        None => rest
            .split_once(']')?
            .0
            .parse::<usize>()
            .ok()?
            .checked_sub(1)?,
        Some(file) => link_for(book, &file).unwrap_or(usize::MAX),
    };
    Some((index, name))
}

#[cfg(test)]
mod tests {
    use super::{Options, workers};

    /// A pass takes the threads the caller allows, and one below the size
    /// that pays for more.
    #[test]
    fn a_pass_keeps_to_the_thread_limit() {
        assert_eq!(workers(30_000, &Options::new().threads(1)), 1);
        assert_eq!(workers(30_000, &Options::new().threads(3)), 3);
        assert_eq!(
            workers(30_000, &Options::new().threads(0)),
            1,
            "zero is one"
        );
        assert_eq!(workers(100, &Options::new().threads(3)), 1);
        assert_eq!(Options::new().threads(0).given_threads(), Some(1));
        assert_eq!(Options::new().given_threads(), None);
    }
}
