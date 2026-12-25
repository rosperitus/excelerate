//! Watching a long operation, and lending it functions of your own.
//!
//! Reading a hundred-megabyte package, writing one back and recalculating
//! twenty thousand formulas all take long enough that a caller wants to draw a
//! bar, and a workbook may call a function this crate does not define. Both
//! arrive the same way: through [`Options`], which every `*_with` function
//! takes.

#[cfg(feature = "formulas")]
use crate::formula::CustomFunctions;

/// Which part of the work is being reported.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Stage {
    /// Reading a workbook: `done` counts sheets.
    Reading,
    /// Writing one: `done` counts the parts written.
    Writing,
    /// Recalculating: `done` counts formulas.
    Recalculating,
}

/// How far along an operation is.
#[derive(Debug, Clone, Copy)]
pub struct Progress<'a> {
    /// What is being done.
    pub stage: Stage,
    /// How many units are finished.
    pub done: usize,
    /// How many there are in total, where that is known before starting.
    ///
    /// Reading does not know how many sheets a package holds until it has
    /// read the workbook part, so the first few reports carry `None`.
    pub total: Option<usize>,
    /// What is being worked on right now: a sheet name, a part path, or the
    /// empty string where the stage has nothing to name.
    pub what: &'a str,
}

impl Progress<'_> {
    /// The fraction finished, where the total is known.
    #[must_use]
    pub fn fraction(&self) -> Option<f64> {
        let total = self.total?;
        if total == 0 {
            return Some(1.0);
        }
        #[expect(
            clippy::cast_precision_loss,
            reason = "counts of sheets, parts and formulas are far below 2^53"
        )]
        Some((self.done as f64) / (total as f64))
    }
}

/// One row of a sheet, handed over as it is read.
///
/// A streaming read never holds more than this: the row is given to the sink
/// and then dropped, so a sheet of half a million rows costs what one row
/// costs. The styles and the epoch come along because a cell alone says
/// nothing about how it is shown.
#[non_exhaustive]
pub struct RowBatch<'a> {
    /// Which row this is.
    pub row: crate::coordinate::Row,
    /// The position of the sheet in the workbook, from 0. With
    /// [`Options::streaming_every_sheet`] this is how rows of different
    /// sheets are told apart.
    pub index: usize,
    /// The sheet being read. Its cells are this row's and no others; the rest
    /// of it - merges, column runs, row properties - is whatever the part has
    /// said so far.
    pub sheet: &'a crate::model::Worksheet,
    /// The workbook's styles, which is where a cell's `StyleId` points.
    pub styles: &'a crate::style::StyleTable,
    /// The date the workbook counts its serial numbers from.
    pub epoch: crate::shared::date::Epoch,
}

/// Where the rows of a streamed sheet go.
pub type RowSink<'a> = &'a dyn Fn(&RowBatch<'_>);

/// What a caller lends to a long operation: somewhere to report, and functions
/// the workbook may call.
///
/// The callback is `Fn`, not `FnMut`, so that one `Options` can be shared with
/// an engine that is borrowing it at the same time. A callback that has to
/// accumulate - count what it saw, remember the last stage - does it through a
/// `Cell` or an `AtomicUsize` it captures, which is the usual shape for a
/// progress callback anyway.
///
/// ```
/// # #[cfg(feature = "formulas")] {
/// use std::cell::Cell;
/// use excelerate::progress::Options;
///
/// let seen = Cell::new(0usize);
/// let report = |_: excelerate::progress::Progress<'_>| seen.set(seen.get() + 1);
/// let options = Options::new().reporting(&report);
/// let mut book = excelerate::model::Spreadsheet::empty();
/// excelerate::formula::eval::recalculate(&mut book, None, &options);
/// # }
/// ```
#[derive(Default, Clone, Copy)]
pub struct Options<'a> {
    /// Where to report progress, if anywhere.
    progress: Option<&'a dyn Fn(Progress<'_>)>,
    /// Which sheet to stream row by row, `None` for every sheet, and where
    /// the rows go.
    rows: Option<(Option<usize>, RowSink<'a>)>,
    /// The password to open an encrypted workbook with.
    password: Option<&'a str>,
    /// The code page of BIFF5 text when the workbook does not name one.
    codepage: Option<u16>,
    /// The most threads the operation may use, if the caller set a limit.
    threads: Option<usize>,
    /// The caller's own functions, if any. Only a build with the formula
    /// engine has anywhere to put them.
    #[cfg(feature = "formulas")]
    functions: Option<&'a CustomFunctions>,
    /// Whether a formula on a circular reference keeps the value it holds,
    /// as Excel leaves it, rather than computing `#REF!`.
    #[cfg(feature = "formulas")]
    keep_circular: bool,
    /// Ties the lifetime to the struct in a build without the engine, where
    /// the field above is not there to do it.
    #[cfg(not(feature = "formulas"))]
    lifetime: std::marker::PhantomData<&'a ()>,
}

impl<'a> Options<'a> {
    /// Options that report nowhere and add no functions.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Reports progress to `report`.
    #[must_use]
    pub fn reporting(self, report: &'a dyn Fn(Progress<'_>)) -> Self {
        Self {
            progress: Some(report),
            ..self
        }
    }

    /// Streams sheet `sheet` to `sink` instead of building its grid.
    ///
    /// The sink is called once per row, and the row is dropped after it
    /// returns, so what a read costs stops depending on how many rows the
    /// sheet has. The sheet still comes back in the workbook with everything
    /// but its cells; the other sheets are read whole. Only xlsx streams: the
    /// other formats are read whole and their rows are then handed over the
    /// same way, so the sink sees the same thing and only the saving is lost.
    #[must_use]
    pub fn streaming(self, sheet: usize, sink: RowSink<'a>) -> Self {
        Self {
            rows: Some((Some(sheet), sink)),
            ..self
        }
    }

    /// Streams every sheet to `sink`, one after another, and builds no grid
    /// at all: [`RowBatch::index`] says which sheet a row is from. This is
    /// the read for a workbook whose sheets together do not fit in memory,
    /// where [`Options::streaming`] still holds every sheet but one. The
    /// workbook comes back with its sheets and their settings, and no cells.
    #[must_use]
    pub fn streaming_every_sheet(self, sink: RowSink<'a>) -> Self {
        Self {
            rows: Some((None, sink)),
            ..self
        }
    }

    /// Opens an encrypted workbook with `password`. Without one a read tries
    /// the password Excel uses for a workbook encrypted only to be opened
    /// read-only, and fails with [`crate::Error::WrongPassword`] otherwise.
    #[must_use]
    pub fn password(self, password: &'a str) -> Self {
        Self {
            password: Some(password),
            ..self
        }
    }

    /// The password given, if any.
    #[must_use]
    pub const fn given_password(&self) -> Option<&'a str> {
        self.password
    }

    /// Reads the text of a BIFF5 workbook (Excel 5 and 95) in `page` when the
    /// workbook has no `CODEPAGE` record of its own. Excel reads such a file
    /// in the code page of the system it runs on, which the bytes do not
    /// record; without this the reader assumes 1252, and Cyrillic comes back
    /// as `Ðàñ÷åò`. A record in the file still wins: a workbook that says
    /// Mac Roman is read in Mac Roman. To override the record too, see
    /// [`crate::reader::xls::read_xls_from_in`]. Other formats ignore it.
    #[must_use]
    pub fn codepage(self, page: u16) -> Self {
        Self {
            codepage: Some(page),
            ..self
        }
    }

    /// The code page given for BIFF5 text, if any.
    #[must_use]
    pub const fn given_codepage(&self) -> Option<u16> {
        self.codepage
    }

    /// Uses at most `threads` threads, the calling one included; `1` keeps
    /// all the work on the calling thread, and `0` is taken as `1`.
    ///
    /// Without a limit an operation uses as many threads as there are cores,
    /// up to sixteen, where the work is large enough to pay for them:
    /// reading xlsx (a sheet part or a shared string table past 8 MB, or two
    /// sheets of a megabyte or more), writing (a part past 4 MB, and the
    /// formulas of an xlsb), and recalculating 20,000 formulas or more. A
    /// limit above the number of cores is kept as given. WebAssembly uses one
    /// thread whatever the limit.
    #[must_use]
    pub fn threads(self, threads: usize) -> Self {
        Self {
            threads: Some(threads.max(1)),
            ..self
        }
    }

    /// The thread limit given, if any.
    #[must_use]
    pub const fn given_threads(&self) -> Option<usize> {
        self.threads
    }

    /// The threads an operation may use: the limit given, or else the cores
    /// up to sixteen. Sixteen is as far as recalculation was measured, and
    /// past it reading and writing gained nothing on the corpus.
    pub(crate) fn thread_budget(&self) -> usize {
        if cfg!(target_arch = "wasm32") {
            return 1;
        }
        self.threads
            .unwrap_or_else(|| std::thread::available_parallelism().map_or(1, |n| n.get().min(16)))
    }

    /// The sheet being streamed and its sink, if one sheet is. `None` when
    /// every sheet is: see [`Options::streams_every_sheet`].
    #[must_use]
    pub fn streamed(&self) -> Option<(usize, RowSink<'a>)> {
        self.rows
            .and_then(|(sheet, sink)| sheet.map(|sheet| (sheet, sink)))
    }

    /// The sink, if every sheet is being streamed to it.
    #[must_use]
    pub fn streams_every_sheet(&self) -> Option<RowSink<'a>> {
        self.rows
            .and_then(|(sheet, sink)| sheet.is_none().then_some(sink))
    }

    /// The sink for `sheet`, when that sheet is being streamed.
    #[must_use]
    pub fn row_sink(&self, sheet: usize) -> Option<RowSink<'a>> {
        self.rows
            .and_then(|(wanted, sink)| wanted.is_none_or(|wanted| wanted == sheet).then_some(sink))
    }

    /// Lends the operation these functions.
    #[cfg(feature = "formulas")]
    #[must_use]
    pub fn with_functions(self, functions: &'a CustomFunctions) -> Self {
        Self {
            functions: Some(functions),
            ..self
        }
    }

    /// The functions lent, if any.
    #[cfg(feature = "formulas")]
    #[must_use]
    pub const fn functions(&self) -> Option<&'a CustomFunctions> {
        self.functions
    }

    /// Leaves the formulas on a circular reference with the value they hold,
    /// 0 when they hold none or hold an error, the way Excel leaves them when
    /// iteration is off; formulas reading the cycle are computed from those.
    /// Without this a recalculation answers them `#REF!`, which shows the
    /// cycle where a 0 would pass for a result. A workbook that iterates
    /// (`eval::set_iteration`) steps its cycles either way.
    #[cfg(feature = "formulas")]
    #[must_use]
    pub fn keeping_circular_values(self) -> Self {
        Self {
            keep_circular: true,
            ..self
        }
    }

    /// Whether [`Options::keeping_circular_values`] was asked for.
    #[cfg(feature = "formulas")]
    #[must_use]
    pub const fn keeps_circular_values(&self) -> bool {
        self.keep_circular
    }

    /// Reports one step. Costs nothing when no callback was given.
    pub fn report(&self, stage: Stage, done: usize, total: Option<usize>, what: &str) {
        if let Some(report) = self.progress {
            report(Progress {
                stage,
                done,
                total,
                what,
            });
        }
    }
}

impl std::fmt::Debug for Options<'_> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("Options")
            .field("reporting", &self.progress.is_some())
            .field("streaming", &self.rows.map(|(sheet, _)| sheet))
            .field("threads", &self.threads)
            .finish()
    }
}
