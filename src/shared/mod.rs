//! Shared helper subsystems.

// The writers and the formula engine are what use most of these; a build
// with neither leaves part of them idle, and that is not dead code to delete.
#[cfg_attr(not(any(feature = "write", feature = "formulas")), allow(dead_code))]
pub(crate) mod biff_functions;
pub mod codepage;
pub mod date;
pub(crate) mod date_parse;
// The writer half (headers, blip encoding) idles in a read-only build.
#[cfg_attr(not(feature = "write"), allow(dead_code))]
pub(crate) mod escher;
pub(crate) mod future;
pub(crate) mod matrix;
#[cfg_attr(not(any(feature = "write", feature = "formulas")), allow(dead_code))]
pub(crate) mod odf_formula;
#[cfg_attr(not(any(feature = "write", feature = "formulas")), allow(dead_code))]
pub(crate) mod palette;
#[cfg_attr(not(any(feature = "write", feature = "formulas")), allow(dead_code))]
pub(crate) mod special;

/// Seconds since the Unix epoch, as the clock of whatever platform this runs
/// on reports them.
///
/// `SystemTime::now` panics on `wasm32-unknown-unknown` - that target has no
/// clock of its own - so there the host's `Date.now()` answers instead. Every
/// caller (`TODAY`, `NOW`, `RAND`, a date written without a year) only needs
/// the wall clock, not monotonicity.
#[must_use]
pub(crate) fn unix_seconds() -> f64 {
    #[cfg(target_arch = "wasm32")]
    {
        js_sys::Date::now() / 1000.0
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map_or(0.0, |d| d.as_secs_f64())
    }
}

/// Local time's offset from UTC in minutes; see [`set_utc_offset_minutes`].
static UTC_OFFSET_MINUTES: core::sync::atomic::AtomicI32 = core::sync::atomic::AtomicI32::new(0);

/// Sets how far local time is from UTC, in minutes (`180` for UTC+3,
/// `-300` for UTC-5), for `TODAY` and `NOW` and for the year a date
/// written without one is given. The setting belongs to the process and is
/// 0, UTC, until set.
///
/// The crate knows no time zones: the application finds the offset in
/// force and sets it again when daylight saving moves it.
pub fn set_utc_offset_minutes(minutes: i32) {
    UTC_OFFSET_MINUTES.store(minutes, core::sync::atomic::Ordering::Relaxed);
}

/// [`unix_seconds`] moved by the offset [`set_utc_offset_minutes`] set:
/// the wall clock of the place the book is read in.
#[must_use]
pub(crate) fn local_seconds() -> f64 {
    let minutes = UTC_OFFSET_MINUTES.load(core::sync::atomic::Ordering::Relaxed);
    unix_seconds() + f64::from(minutes) * 60.0
}

/// Matches text against a pattern holding `*` and `?`, with `~` escaping one.
pub(crate) fn wildcard_match(pattern: &str, text: &str) -> bool {
    let p: Vec<char> = pattern.chars().collect();
    let t: Vec<char> = text.chars().collect();
    // The usual two-cursor walk with a remembered star, so it stays linear.
    let (mut pi, mut ti) = (0, 0);
    let (mut star, mut retry) = (None, 0);
    while ti < t.len() {
        let literal = match p.get(pi) {
            Some('~') => p.get(pi + 1).copied().map(|c| (c, 2)),
            Some('?') => {
                pi += 1;
                ti += 1;
                continue;
            }
            Some('*') => {
                star = Some(pi);
                pi += 1;
                retry = ti;
                continue;
            }
            Some(c) => Some((*c, 1)),
            None => None,
        };
        match literal {
            Some((c, width)) if c == t[ti] => {
                pi += width;
                ti += 1;
            }
            _ => match star {
                Some(at) => {
                    pi = at + 1;
                    retry += 1;
                    ti = retry;
                }
                None => return false,
            },
        }
    }
    p[pi..].iter().all(|c| *c == '*')
}
