//! Rendering values through Excel number-format strings.
//!
//!
//! A format string is up to four sections separated by `;`, applied by the
//! value's sign: positive, negative, zero, text, or by a condition the first
//! two state, as `[>100]`. With fewer sections Excel falls back in a specific
//! way - see `Sections::pick`, which is where most of the subtlety of this
//! module lives. [`color`] answers the colour the chosen section names.
//!
//! Within a section, the characters that matter are the digit placeholders
//! (`0`, `#`, `?`), the decimal point, the thousands separator, the date and
//! time codes, and the quoting forms (`"..."`, `\x`, `_x`, `*x`). Anything else
//! is a literal.

use crate::shared::date::{Epoch, from_serial};
use crate::style::NumberFormat;
use std::fmt::Write as _;

/// A format string with the Cyrillic date codes turned into the Latin ones
/// the rest of this module reads.
///
/// A format string is typed by a person, so Excel reads it in the language it
/// runs in: a Russian Excel wants `ДД.ММ.ГГГГ` where an English one wants
/// `dd.mm.yyyy`, and `ТЕКСТ(A1;"ДД.ММ.ГГГГ")` is what a Russian workbook
/// holds. Quoted text, escapes and `[...]` tags are left alone, so `"г."`
/// after a year stays the letter it is.
pub(crate) fn latin_codes(code: &str) -> std::borrow::Cow<'_, str> {
    const CODES: [(char, char); 10] = [
        ('Д', 'd'),
        ('д', 'd'),
        ('М', 'm'),
        ('м', 'm'),
        ('Г', 'y'),
        ('г', 'y'),
        ('Ч', 'h'),
        ('ч', 'h'),
        ('С', 's'),
        ('с', 's'),
    ];
    let translate = |c: char| CODES.iter().find(|(from, _)| *from == c).map(|(_, to)| *to);
    if !code.chars().any(|c| translate(c).is_some()) {
        return std::borrow::Cow::Borrowed(code);
    }
    let mut out = String::with_capacity(code.len());
    let mut chars = code.chars();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                out.push(c);
                for q in chars.by_ref() {
                    out.push(q);
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' | '*' => {
                out.push(c);
                if let Some(next) = chars.next() {
                    out.push(next);
                }
            }
            '[' => {
                out.push(c);
                for b in chars.by_ref() {
                    out.push(b);
                    if b == ']' {
                        break;
                    }
                }
            }
            c => out.push(translate(c).unwrap_or(c)),
        }
    }
    std::borrow::Cow::Owned(out)
}

/// The format code Excel uses when a cell has no explicit format.
pub const GENERAL: &str = "General";

impl NumberFormat {
    /// The format string this format stands for.
    #[must_use]
    pub fn code(&self) -> &str {
        match self {
            Self::General => GENERAL,
            Self::Builtin(id) => builtin_code(*id),
            Self::Custom(code) => code,
        }
    }
}

/// The format string of a built-in format id, or `General` if unknown.
///
#[must_use]
pub fn builtin_code(id: u16) -> &'static str {
    match id {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 | 50..=54 | 57 | 58 => "m/d/yyyy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 | 55 | 56 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yyyy h:mm",
        // 50..=58 are the second block of locale-dependent slots, the way
        // 27..=36 are the first, and they share the arms of the plain date and
        // time above. What they stand for is whatever the locale says, and a
        // file carrying one names no locale; what it does say is that the cell
        // holds a date or a time, so a short date beats showing 693597.
        //
        // ponytail: the workbook's locale would pick a better code, and it is
        // not read anywhere yet; when it is, these become its own short date
        // and time rather than the American ones.
        5 => "$#,##0_);($#,##0)",
        6 => "$#,##0_);[Red]($#,##0)",
        7 => "$#,##0.00_);($#,##0.00)",
        8 => "$#,##0.00_);[Red]($#,##0.00)",
        27 | 36 => "[$-404]e/m/d",
        28 | 29 => r#"[$-411]ggge"年"m"月"d"日""#,
        30 => "m/d/yy",
        31 => r#"yyyy"年"m"月"d"日""#,
        32 => r#"h"時"mm"分""#,
        33 => r#"h"時"mm"分"ss"秒""#,
        34 => r#"yyyy"年"m"月""#,
        35 => r#"m"月"d"日""#,
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        41 => r#"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"#,
        42 => r#"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)"#,
        43 => r#"_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)"#,
        44 => r#"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"#,
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => GENERAL,
    }
}

/// A value to render.
#[derive(Debug, Clone, Copy)]
pub enum Value<'a> {
    /// A number, which a date format reads as a serial date.
    Number(f64),
    /// Text, which only the fourth section of a format applies to.
    Text(&'a str),
}

/// Renders a value through a format string.
///
/// The epoch matters only for date formats; pass the workbook's.
#[must_use]
pub fn format(value: Value<'_>, code: &str, epoch: Epoch) -> String {
    let code = latin_codes(code);
    let sections = Sections::split(&code);
    let (section, negate) = sections.pick(value);

    match value {
        Value::Text(t) => render_text(section, t),
        Value::Number(n) => {
            if section.trim().is_empty() && !sections.only_one {
                // An empty section means "render nothing for this sign".
                return String::new();
            }
            render_number(section, if negate { -n } else { n }, epoch)
        }
    }
}

/// The repeat code of a format: `*x` fills the cell with `x`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Repeat {
    /// The character to repeat.
    pub ch: char,
    /// The byte offset in the rendered text where the repeats go.
    pub at: usize,
}

/// Renders a value like [`format()`], but leaves the repeat code out of the
/// text and answers where it stands, so the caller can repeat it to the width
/// of the cell: `_($* #,##0_)` gives `$` at the left edge and the number at
/// the right. Without a repeat code the text is what [`format()`] gives.
///
/// Excel honours one repeat per section; any later one comes out as a space,
/// as in [`format()`].
#[must_use]
pub fn format_with_fill(value: Value<'_>, code: &str, epoch: Epoch) -> (String, Option<Repeat>) {
    // Each `*x` becomes the escaped marker followed by the escaped `x`, which
    // every renderer copies through as literals; the marker then tells where
    // the fill stood and which character it repeats.
    const MARK: char = '\u{F8FE}';
    if code.contains(MARK) {
        return (format(value, code, epoch), None);
    }
    let mut marked = String::with_capacity(code.len() + 8);
    let mut chars = code.chars();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                marked.push(c);
                for q in chars.by_ref() {
                    marked.push(q);
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' => {
                marked.push(c);
                marked.extend(chars.next());
            }
            '[' => {
                marked.push(c);
                for b in chars.by_ref() {
                    marked.push(b);
                    if b == ']' {
                        break;
                    }
                }
            }
            '*' => match chars.next() {
                Some(x) => {
                    marked.push('\\');
                    marked.push(MARK);
                    marked.push('\\');
                    marked.push(x);
                }
                None => marked.push(c),
            },
            c => marked.push(c),
        }
    }
    let rendered = format(value, &marked, epoch);
    let mut out = String::with_capacity(rendered.len());
    let mut fill = None;
    let mut chars = rendered.chars();
    while let Some(c) = chars.next() {
        if c != MARK {
            out.push(c);
            continue;
        }
        let Some(ch) = chars.next() else { break };
        if fill.is_none() {
            fill = Some(Repeat { ch, at: out.len() });
        } else {
            out.push(' ');
        }
    }
    (out, fill)
}

/// The sections of a format string.
struct Sections<'a> {
    parts: Vec<&'a str>,
    only_one: bool,
}

impl<'a> Sections<'a> {
    /// Splits on `;`, respecting quoting so a separator inside `"..."` or after
    /// a backslash stays part of the literal.
    fn split(code: &'a str) -> Self {
        let mut parts = Vec::new();
        let (mut start, mut in_quotes) = (0, false);
        let mut chars = code.char_indices();
        while let Some((i, c)) = chars.next() {
            match c {
                '"' => in_quotes = !in_quotes,
                '\\' => {
                    chars.next();
                }
                ';' if !in_quotes => {
                    parts.push(&code[start..i]);
                    start = i + 1;
                }
                _ => {}
            }
        }
        parts.push(&code[start..]);
        let only_one = parts.len() == 1;
        Self { parts, only_one }
    }

    /// Chooses the section for a value, and whether the number must be negated.
    ///
    /// Excel's rules: with one section it applies to everything and negatives
    /// keep their sign; with two, the second covers negatives and the minus is
    /// dropped because the section is expected to supply its own; with three or
    /// four the third covers zero and the fourth covers text.
    fn pick(&self, value: Value<'_>) -> (&'a str, bool) {
        let n = match value {
            Value::Text(_) => {
                // The fourth section is the text section, and it applies
                // whether or not it spells out `@`. A single section applies to
                // text only when it says where the text goes: `#,##0` is a
                // number format, and text in a cell carrying one shows as it
                // was typed rather than as the digits of the format. With two
                // or three sections text passes through unformatted.
                return match self.parts.len() {
                    1 if self.parts[0].contains('@') => (self.parts[0], false),
                    n if n >= 4 => (self.parts[3], false),
                    _ => ("@", false),
                };
            }
            Value::Number(n) => n,
        };
        let first = self.parts.first().and_then(|s| Condition::of(s));
        let second = self.parts.get(1).and_then(|s| Condition::of(s));
        if first.is_some() || second.is_some() {
            return self.pick_by_condition(n, first, second);
        }
        match self.parts.len() {
            0 | 1 => (self.parts.first().copied().unwrap_or(GENERAL), false),
            2 if n < 0.0 => (self.parts[1], true),
            2 => (self.parts[0], false),
            _ if n > 0.0 => (self.parts[0], false),
            _ if n < 0.0 => (self.parts[1], true),
            _ => (self.parts[2], false),
        }
    }

    /// Chooses the section when the first or second states a condition, as
    /// `[>100]` or `[<=0]`: the first takes the values its condition holds
    /// for, then the second; the rest go to the third when both state one,
    /// else to the section without one. A section whose values can only be
    /// zero or negative, as `[<0]`, supplies its own minus, the way the plain
    /// negative section does; one like `[<=100]` keeps the value's.
    fn pick_by_condition(
        &self,
        n: f64,
        first: Option<Condition>,
        second: Option<Condition>,
    ) -> (&'a str, bool) {
        let (index, range) = match (first, second) {
            (Some(c), _) if c.holds(n) => (0, first),
            (_, Some(c)) if c.holds(n) => (1, second),
            (Some(_), Some(_)) => (2, None),
            (Some(c), None) => (1, Some(c.negated())),
            (None, _) => (0, second.map(Condition::negated)),
        };
        // Two sections that both state a condition neither holds for fall
        // back to the first, as there is no third.
        let section = self
            .parts
            .get(index)
            .or_else(|| self.parts.first())
            .copied()
            .unwrap_or(GENERAL);
        let negate = n < 0.0 && range.is_some_and(Condition::non_positive);
        (section, negate)
    }
}

/// The `[...]` tags of a section, outside quotes and escapes, without
/// their brackets.
fn tags(section: &str) -> Vec<&str> {
    let mut out = Vec::new();
    let mut chars = section.char_indices();
    while let Some((i, c)) = chars.next() {
        match c {
            '"' => {
                for (_, q) in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            '[' => {
                for (j, b) in chars.by_ref() {
                    if b == ']' {
                        out.push(&section[i + 1..j]);
                        break;
                    }
                }
            }
            _ => {}
        }
    }
    out
}

/// A comparison a section states in brackets: `[>100]`, `[<=0]`, `[<>5]`.
#[derive(Debug, Clone, Copy)]
struct Condition {
    op: Comparison,
    limit: f64,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Comparison {
    Lt,
    Le,
    Gt,
    Ge,
    Eq,
    Ne,
}

impl Condition {
    /// The first condition among a section's tags.
    fn of(section: &str) -> Option<Self> {
        tags(section).into_iter().find_map(|tag| {
            let (op, limit) = [
                ("<=", Comparison::Le),
                (">=", Comparison::Ge),
                ("<>", Comparison::Ne),
                ("<", Comparison::Lt),
                (">", Comparison::Gt),
                ("=", Comparison::Eq),
            ]
            .into_iter()
            .find_map(|(prefix, op)| Some((op, tag.strip_prefix(prefix)?)))?;
            let limit = limit.trim().parse().ok()?;
            Some(Self { op, limit })
        })
    }

    fn holds(self, n: f64) -> bool {
        match self.op {
            Comparison::Lt => n < self.limit,
            Comparison::Le => n <= self.limit,
            Comparison::Gt => n > self.limit,
            Comparison::Ge => n >= self.limit,
            Comparison::Eq => (n - self.limit).abs() < f64::EPSILON,
            Comparison::Ne => (n - self.limit).abs() >= f64::EPSILON,
        }
    }

    /// The values this one does not hold for.
    fn negated(self) -> Self {
        let op = match self.op {
            Comparison::Lt => Comparison::Ge,
            Comparison::Le => Comparison::Gt,
            Comparison::Gt => Comparison::Le,
            Comparison::Ge => Comparison::Lt,
            Comparison::Eq => Comparison::Ne,
            Comparison::Ne => Comparison::Eq,
        };
        Self { op, ..self }
    }

    /// Whether it holds for no positive value.
    fn non_positive(self) -> bool {
        matches!(self.op, Comparison::Lt | Comparison::Le) && self.limit <= 0.0
    }
}

/// A colour a format section names, as `[Red]` or `[Color10]`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SectionColor {
    /// `[Black]`.
    Black,
    /// `[Blue]`.
    Blue,
    /// `[Cyan]`.
    Cyan,
    /// `[Green]`.
    Green,
    /// `[Magenta]`.
    Magenta,
    /// `[Red]`.
    Red,
    /// `[White]`.
    White,
    /// `[Yellow]`.
    Yellow,
    /// `[ColorN]`: an index into the workbook's palette, 1 to 56.
    Index(u8),
}

/// The colour of the section a value is shown through, chosen as
/// [`format()`] chooses it, conditions such as `[>100]` included; `None`
/// when that section names none. The names are read in any case, and text
/// takes the fourth section (or a lone one with `@`), as in [`format()`].
///
/// ```
/// use excelerate::style::format::{SectionColor, Value, color};
/// let code = "[Blue][>100]0;[Red][<=0]0;0";
/// assert_eq!(color(Value::Number(150.0), code), Some(SectionColor::Blue));
/// assert_eq!(color(Value::Number(-1.0), code), Some(SectionColor::Red));
/// assert_eq!(color(Value::Number(50.0), code), None);
/// ```
#[must_use]
pub fn color(value: Value<'_>, code: &str) -> Option<SectionColor> {
    let code = latin_codes(code);
    let (section, _) = Sections::split(&code).pick(value);
    tags(section).into_iter().find_map(|tag| {
        let tag = tag.to_ascii_lowercase();
        Some(match tag.as_str() {
            "black" => SectionColor::Black,
            "blue" => SectionColor::Blue,
            "cyan" => SectionColor::Cyan,
            "green" => SectionColor::Green,
            "magenta" => SectionColor::Magenta,
            "red" => SectionColor::Red,
            "white" => SectionColor::White,
            "yellow" => SectionColor::Yellow,
            _ => {
                let n: u8 = tag.strip_prefix("color")?.parse().ok()?;
                (1..=56).contains(&n).then_some(SectionColor::Index(n))?
            }
        })
    })
}

/// Applies a text section: `@` stands for the value, everything else is literal.
fn render_text(section: &str, text: &str) -> String {
    if section.trim().is_empty() || section.trim() == GENERAL {
        return text.to_owned();
    }
    let mut out = String::new();
    let mut chars = section.chars();
    while let Some(c) = chars.next() {
        match c {
            '@' => out.push_str(text),
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                    out.push(q);
                }
            }
            '\\' => {
                if let Some(next) = chars.next() {
                    out.push(next);
                }
            }
            // `_x` reserves the width of x and `*x` pads with it; in plain
            // text both come out as a single space.
            '_' | '*' => {
                chars.next();
                out.push(' ');
            }
            '[' => {
                let inner: String = chars.by_ref().take_while(|b| *b != ']').collect();
                out.push_str(currency(&inner));
            }
            c => out.push(c),
        }
    }
    out
}

/// The symbol a `[$...]` tag shows: `[$₽-419]` is a rouble sign under the
/// Russian locale, `[$-419]` the locale alone. Colours and conditions show
/// nothing.
fn currency(inner: &str) -> &str {
    inner
        .strip_prefix('$')
        .map_or("", |rest| rest.split('-').next().unwrap_or_default())
}

/// The language a section's locale tag names, for month and weekday names.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Language {
    English,
    Russian,
}

impl Language {
    /// Reads `[$-419]`, `[$₽-419]` or `[$-ru-RU]` wherever it stands.
    ///
    /// ponytail: English and Russian only; another language's names come
    /// out in English until a table for it is added.
    fn of(section: &str) -> Self {
        let mut rest = section;
        while let Some(open) = rest.find("[$") {
            let tail = &rest[open + 2..];
            let Some(close) = tail.find(']') else {
                break;
            };
            let tag = tail[..close].split_once('-').map_or("", |(_, t)| t);
            // The low bits of the id are the language: 0x19 is Russian,
            // whatever the country and calendar bits above it say.
            let russian = u32::from_str_radix(tag, 16).map_or_else(
                |_| tag.to_ascii_lowercase().starts_with("ru"),
                |id| id & 0x3FF == 0x19,
            );
            if russian {
                return Self::Russian;
            }
            rest = &tail[close..];
        }
        Self::English
    }
}

/// What a section asks for.
#[derive(Debug, Default)]
struct Spec {
    /// The placeholders before the decimal point, in order: `0` shows a
    /// digit always, `?` a space where there is none, `#` nothing.
    integer: Vec<char>,
    /// The placeholders after it, the same three kinds.
    fraction: Vec<char>,
    /// Whether the integer part is grouped in thousands.
    thousands: bool,
    /// Scaling: each trailing comma divides by a thousand.
    scale: f64,
    /// Percent signs multiply by a hundred, once each.
    percent: u32,
    /// Scientific notation: the placeholders of the exponent, and whether
    /// its sign shows when positive (`E+`, not `E-`).
    exponent: Option<(Vec<char>, bool)>,
    /// Whether the section holds a real digit placeholder (`0`, `#` or `?`).
    ///
    /// Without one there is no number to shape, and a `.` or `,` in the
    /// section is a character like any other.
    placeholders: bool,
}

/// Renders a number through one section.
fn render_number(section: &str, value: f64, epoch: Epoch) -> String {
    if section.trim() == GENERAL || section.trim().is_empty() {
        return general(value);
    }
    if is_date_format(section) {
        return render_datetime(section, value, epoch);
    }

    if let Some(text) = render_fraction(section, value) {
        return text;
    }
    let russian = russian_numbers(section);
    let section = russian.as_deref().unwrap_or(section);
    let spec = scan(section);
    let (n, digits, exponent) = digits_of(value, &spec);

    let mut out = String::new();
    let negative = n < 0.0 && !digits.chars().all(|c| "0., ".contains(c));
    let digits = if russian.is_some() {
        digits
            .chars()
            .map(|c| match c {
                '.' => ',',
                ',' => RUSSIAN_GROUP,
                c => c,
            })
            .collect()
    } else {
        digits
    };
    let mut placed = false;
    // Whether the digits went out and want the minus in front of the text.
    let mut signed = false;
    // Whether the previous character belonged to the run of placeholders that
    // the number was rendered from.
    let mut in_run = false;
    // Past `E+`: the placeholders there take the exponent, once.
    let mut in_exponent = false;
    let mut chars = section.chars().peekable();
    while let Some(c) = chars.next() {
        let run_char = matches!(c, '0' | '#' | '?' | '.' | ',');
        match c {
            'E' | 'e'
                if exponent.is_some()
                    && !in_exponent
                    && chars.peek().is_some_and(|n| *n == '+' || *n == '-') =>
            {
                chars.next();
                out.push(c);
                in_exponent = true;
            }
            '0' | '#' | '?' | '.' | ',' if in_exponent => {
                out.push_str(exponent.as_deref().unwrap_or_default());
                in_exponent = false;
                // The rest of the exponent's placeholders are spent.
                while chars.next_if(|n| "0#?,".contains(*n)).is_some() {}
            }
            '0' | '#' | '?' | '.' | ',' => {
                if !placed {
                    out.push_str(&digits);
                    signed = negative;
                    placed = true;
                    // With no placeholder anywhere the separator shapes
                    // nothing, so it survives beside the number.
                    if !spec.placeholders {
                        out.push(c);
                    }
                } else if !in_run || !spec.placeholders {
                    // A separator standing on its own, after the number is
                    // already written, is just a character: `дд.мм.гггг` typed
                    // in a language Excel does not know keeps all of its dots.
                    out.push(c);
                }
                // Otherwise it is the rest of the run `digits` came from.
            }
            '%' => out.push('%'),
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                    out.push(q);
                }
            }
            '\\' => {
                if let Some(next) = chars.next() {
                    out.push(next);
                }
            }
            '_' | '*' => {
                chars.next();
                out.push(' ');
            }
            '[' => {
                let inner: String = chars.by_ref().take_while(|b| *b != ']').collect();
                out.push_str(currency(&inner));
            }
            // `@` in a section applied to a number renders the number as it
            // would appear under General.
            '@' => {
                if !placed {
                    out.push_str(&general(value));
                    placed = true;
                }
            }
            c => out.push(c),
        }
        in_run = run_char;
    }
    // The minus leads the whole text, ahead of any literal: `"$"0` shows -5
    // as `-$5`.
    if signed {
        out.insert(0, '-');
    }
    out
}

/// The number as the section scales it, its digits laid into the
/// placeholders, and the exponent text of scientific notation.
fn digits_of(value: f64, spec: &Spec) -> (f64, String, Option<String>) {
    // In scientific notation a percent sign or a trailing comma is only a
    // character: the exponent does the scaling.
    if let Some((places, plus)) = &spec.exponent {
        let (mantissa, exponent) = scientific(value.abs(), spec, places, *plus);
        return (value, mantissa, Some(exponent));
    }
    let mut n = value;
    for _ in 0..spec.percent {
        n *= 100.0;
    }
    n /= spec.scale;
    let digits = format_fixed(n.abs(), &spec.integer, &spec.fraction, spec.thousands);
    (n, digits, None)
}

/// The digit group separator a Russian Windows uses, which Excel prints.
const RUSSIAN_GROUP: char = '\u{a0}';

/// A number section written the Russian way, `# ##0,00`, turned into the one
/// this module reads, `#,##0.00`; `None` for any other section.
///
/// Excel reads a `TEXT` format in the language it runs in, so a Russian
/// workbook holds a space where English puts the group comma and a comma for
/// the decimal point. Russian it is when a space stands between placeholders,
/// or when a comma stands before a run of placeholders that is not three long
/// and the section has no point.
///
/// ponytail: guesses from the section, because nothing records the language
/// the workbook was typed in. `0,000` reads as English grouping, and a
/// scientific mantissa keeps its point; a locale on the workbook would settle
/// both.
fn russian_numbers(section: &str) -> Option<String> {
    let chars: Vec<char> = section.chars().collect();
    let code = code_mask(&chars);
    let placeholder = |i: usize| code[i] && matches!(chars[i], '0' | '#' | '?');
    let between =
        |i: usize| i > 0 && placeholder(i - 1) && i + 1 < chars.len() && placeholder(i + 1);
    if (0..chars.len()).any(|i| code[i] && chars[i] == '.') {
        return None;
    }
    let spaces = (0..chars.len()).any(|i| code[i] && chars[i] == ' ' && between(i));
    let decimal = (0..chars.len()).find(|&i| code[i] && chars[i] == ',' && between(i));
    let short_run =
        decimal.is_some_and(|i| (i + 1..chars.len()).take_while(|&j| placeholder(j)).count() != 3);
    if !spaces && !short_run {
        return None;
    }
    Some(
        chars
            .iter()
            .enumerate()
            .map(|(i, &c)| match c {
                ',' if Some(i) == decimal => '.',
                ' ' if code[i] && between(i) => ',',
                c => c,
            })
            .collect(),
    )
}

/// Renders a fraction format: `# ?/?`, `# ??/100`, `?/???`.
///
/// `None` when the section has no fraction in it. With an integer part the
/// whole number goes there and the rest into the fraction; without one the
/// fraction holds it all. A `?` pads with a space, `0` with a zero and `#`
/// with nothing: the numerator is aligned right, the denominator left, so
/// fractions in a column line up on the slash. A fraction that comes out
/// zero is blanked to spaces as wide as it would have been.
fn render_fraction(section: &str, value: f64) -> Option<String> {
    let chars: Vec<char> = section.chars().collect();
    let code = code_mask(&chars);
    let is = |i: usize, set: &str| code[i] && set.contains(chars[i]);
    let slash = (0..chars.len()).find(|&i| is(i, "/"))?;
    let mut num_start = slash;
    while num_start > 0 && is(num_start - 1, "0#?") {
        num_start -= 1;
    }
    let mut den_end = slash + 1;
    while den_end < chars.len() && is(den_end, "0123456789#?") {
        den_end += 1;
    }
    if num_start == slash || den_end == slash + 1 {
        return None;
    }
    let numerator = &chars[num_start..slash];
    let denominator = &chars[slash + 1..den_end];
    // An integer part is the nearest run of placeholders before, past the
    // literal text between them.
    let mut int_end = num_start;
    while int_end > 0 && !is(int_end - 1, "0#?") {
        int_end -= 1;
    }
    let mut int_start = int_end;
    while int_start > 0 && is(int_start - 1, "0#?,") {
        int_start -= 1;
    }
    let integer = (int_start < int_end).then(|| &chars[int_start..int_end]);

    let abs = value.abs();
    let (mut whole, frac) = if integer.is_some() {
        (abs.floor(), abs - abs.floor())
    } else {
        (0.0, abs)
    };
    let fixed: Option<f64> = denominator
        .iter()
        .collect::<String>()
        .parse::<u32>()
        .ok()
        .filter(|d| *d > 0)
        .map(f64::from);
    let (mut n, d) = fixed.map_or_else(
        || closest_fraction(frac, denominator.len()),
        |d| ((frac * d).round(), d),
    );
    if integer.is_some() && n >= d {
        whole += 1.0;
        n = 0.0;
    }
    let blank = integer.is_some() && n == 0.0;
    let whole_text = if whole == 0.0 && !blank {
        String::new()
    } else {
        format!("{whole:.0}")
    };

    let mut out = String::new();
    let negative = value < 0.0 && (whole > 0.0 || n > 0.0);
    let mut signed = false;
    let mut i = 0;
    while i < chars.len() {
        if integer.is_some() && i == int_start {
            if negative {
                out.push('-');
                signed = true;
            }
            let run: Vec<char> = chars[int_start..int_end]
                .iter()
                .copied()
                .filter(|c| *c != ',')
                .collect();
            out.push_str(&fill(&whole_text, &run, true));
            i = int_end;
        } else if i == num_start {
            if negative && !signed {
                out.push('-');
            }
            if blank {
                out.push_str(&" ".repeat(den_end - num_start));
            } else {
                out.push_str(&fill(&format!("{n:.0}"), numerator, true));
                out.push('/');
                let den = format!("{d:.0}");
                if fixed.is_some() {
                    out.push_str(&den);
                } else {
                    out.push_str(&fill(&den, denominator, false));
                }
            }
            i = den_end;
        } else {
            i = push_literal(&mut out, &chars, i);
        }
    }
    Some(out)
}

/// The fraction closest to `frac` whose denominator has at most `digits`
/// digits: numerator and denominator.
fn closest_fraction(frac: f64, digits: usize) -> (f64, f64) {
    let digits = u32::try_from(digits.min(5)).unwrap_or(5);
    let most = 10_u32.pow(digits) - 1;
    let mut best = (frac.round(), 1.0, (frac - frac.round()).abs());
    for d in 2..=most {
        let d = f64::from(d);
        let n = (frac * d).round();
        let error = (frac - n / d).abs();
        if error < best.2 {
            best = (n, d, error);
        }
    }
    (best.0, best.1)
}

/// Which characters of a section are format codes rather than quoted,
/// escaped or inside a `[...]` tag.
fn code_mask(chars: &[char]) -> Vec<bool> {
    let mut code = vec![false; chars.len()];
    let mut i = 0;
    while i < chars.len() {
        match chars[i] {
            '"' => {
                i += 1;
                while i < chars.len() && chars[i] != '"' {
                    i += 1;
                }
            }
            '\\' | '_' | '*' => i += 1,
            '[' => {
                while i < chars.len() && chars[i] != ']' {
                    i += 1;
                }
            }
            _ => code[i] = true,
        }
        i += 1;
    }
    code
}

/// Writes the literal at `i` - quoted text, an escaped character, padding or
/// a tag - and answers where the next character is.
fn push_literal(out: &mut String, chars: &[char], mut i: usize) -> usize {
    match chars[i] {
        '"' => {
            i += 1;
            while i < chars.len() && chars[i] != '"' {
                out.push(chars[i]);
                i += 1;
            }
        }
        '\\' => {
            if let Some(c) = chars.get(i + 1) {
                out.push(*c);
            }
            i += 1;
        }
        '_' | '*' => {
            out.push(' ');
            i += 1;
        }
        '[' => {
            let start = i + 1;
            while i < chars.len() && chars[i] != ']' {
                i += 1;
            }
            let inner: String = chars[start..i.min(chars.len())].iter().collect();
            out.push_str(currency(&inner));
        }
        c => out.push(c),
    }
    i + 1
}

/// Digits placed into a run of placeholders: the ones the digits do not
/// cover pad with a space (`?`), a zero (`0`) or nothing (`#`), on the left
/// when the digits align right and on the right otherwise.
fn fill(digits: &str, run: &[char], right: bool) -> String {
    let missing = run.len().saturating_sub(digits.len());
    let pads: &[char] = if right {
        &run[..missing]
    } else {
        &run[run.len() - missing..]
    };
    let pad: String = pads
        .iter()
        .filter_map(|c| match c {
            '?' => Some(' '),
            '0' => Some('0'),
            _ => None,
        })
        .collect();
    if right {
        pad + digits
    } else {
        format!("{digits}{pad}")
    }
}

/// Reads what a numeric section asks for.
fn scan(section: &str) -> Spec {
    let mut spec = Spec {
        scale: 1.0,
        ..Spec::default()
    };
    let mut seen_point = false;
    let mut in_digits = false;
    let mut chars = section.chars().peekable();

    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            '[' => {
                for b in chars.by_ref() {
                    if b == ']' {
                        break;
                    }
                }
            }
            '0' | '#' | '?' => {
                in_digits = true;
                spec.placeholders = true;
                if seen_point {
                    spec.fraction.push(c);
                } else {
                    spec.integer.push(c);
                }
            }
            '.' => {
                seen_point = true;
                in_digits = true;
            }
            ',' if in_digits => {
                // A comma between placeholders groups thousands; one that
                // trails the number scales it down instead.
                if chars.peek().is_some_and(|n| "0#?.".contains(*n)) {
                    spec.thousands = true;
                } else {
                    spec.scale *= 1000.0;
                }
            }
            '%' => spec.percent += 1,
            'E' | 'e' if chars.peek().is_some_and(|n| *n == '+' || *n == '-') => {
                let plus = chars.next() == Some('+');
                // Every placeholder after the sign is the exponent's, even
                // with characters between: `E+|00|`.
                let places = chars.by_ref().filter(|n| "0#?".contains(*n)).collect();
                spec.exponent = Some((places, plus));
            }
            _ => {}
        }
    }
    spec
}

/// Rounds half away from zero, the way Excel does.
///
/// Rust's formatting rounds half to even, so `{:.0}` renders 0.5 as "0" and
/// 0.125 at two places as "0.12". Excel gives "1" and "0.13"; a spreadsheet
/// that disagrees with itself about 0.5 is not much use.
fn round_half_up(value: f64, decimals: usize) -> f64 {
    let factor = 10f64.powi(i32::try_from(decimals).unwrap_or(0));
    let scaled = value * factor;
    // Nudge by one ulp before rounding: 1.005 * 100 lands just below 100.5 in
    // binary, and Excel still rounds it up.
    let nudged = if scaled >= 0.0 {
        scaled + f64::EPSILON * scaled.abs().max(1.0)
    } else {
        scaled - f64::EPSILON * scaled.abs().max(1.0)
    };
    if nudged >= 0.0 {
        (nudged + 0.5).floor() / factor
    } else {
        (nudged - 0.5).ceil() / factor
    }
}

/// Renders a number into its placeholders, optionally grouped: rounded to
/// as many decimals as there are placeholders after the point.
fn format_fixed(value: f64, integer: &[char], fraction: &[char], thousands: bool) -> String {
    let decimals = fraction.len();
    let rendered = format!("{:.decimals$}", round_half_up(value, decimals));
    let (int_part, frac) = rendered.split_once('.').unwrap_or((rendered.as_str(), ""));
    lay_out(int_part, frac, (integer, fraction), thousands, false)
}

/// Lays the digits of a number into placeholders, the integer part from the
/// right and the fraction from the left. Where a digit is missing, or the
/// fraction's is a trailing zero, `0` shows a zero, `?` a space and `#`
/// nothing; an integer part with more digits than placeholders shows them all.
/// A lone zero before the point is no digit (`#.##` renders 0.5 as `.5`)
/// unless `keep_zero` says it is.
fn lay_out(
    int_part: &str,
    frac: &str,
    (integer, fraction): (&[char], &[char]),
    thousands: bool,
    keep_zero: bool,
) -> String {
    let digits = if int_part == "0" && !keep_zero {
        ""
    } else {
        int_part
    };
    let missing = integer.len().saturating_sub(digits.len());
    let mut spaces = 0;
    let mut padded = String::with_capacity(missing + digits.len());
    for place in &integer[..missing] {
        match place {
            '0' => padded.push('0'),
            '?' => spaces += 1,
            _ => {}
        }
    }
    padded.push_str(digits);
    let mut out = " ".repeat(spaces);
    if thousands {
        // A group separator among the spaces of `?` is a space too.
        let grouped = group(
            &out.split_off(0)
                .chars()
                .chain(padded.chars())
                .collect::<String>(),
        );
        let blank = grouped.len() - grouped.trim_start_matches([' ', ',']).len();
        out = " ".repeat(blank);
        out.push_str(&grouped[blank..]);
    } else {
        out.push_str(&padded);
    }

    if !fraction.is_empty() {
        let frac: Vec<char> = frac.chars().collect();
        // Trailing zeros under `#` and `?` are not shown.
        let mut shown = frac.len();
        while shown > 0 && frac[shown - 1] == '0' && fraction[shown - 1] != '0' {
            shown -= 1;
        }
        out.push('.');
        out.extend(&frac[..shown]);
        out.extend(fraction[shown..].iter().filter(|p| **p == '?').map(|_| ' '));
    }
    out
}

/// Inserts thousands separators.
fn group(digits: &str) -> String {
    let mut out = String::with_capacity(digits.len() + digits.len() / 3);
    for (i, c) in digits.chars().enumerate() {
        if i > 0 && (digits.len() - i).is_multiple_of(3) {
            out.push(',');
        }
        out.push(c);
    }
    out
}

/// Scientific notation, as `0.00E+00` asks for: the mantissa, and the
/// exponent with its sign, each laid into its own placeholders.
///
/// The exponent is a multiple of the number of integer placeholders, so
/// `##0.0E+0` is engineering notation and `0000.0E+0` moves in fours.
fn scientific(value: f64, spec: &Spec, places: &[char], plus: bool) -> (String, String) {
    let decimals = spec.fraction.len();
    let step = i32::try_from(spec.integer.len().max(1)).unwrap_or(1);
    let mut exp = 0;
    let mut mantissa = 0.0;
    if value != 0.0 && value.is_finite() {
        #[expect(
            clippy::cast_possible_truncation,
            reason = "log10 of a finite f64 fits in i32"
        )]
        let magnitude = value.log10().floor() as i32;
        exp = magnitude - magnitude.rem_euclid(step);
        mantissa = round_half_up(value / 10f64.powi(exp), decimals);
        // Rounding can carry into the next step: 9.99 at one decimal is 10.0.
        if mantissa >= 10f64.powi(step) {
            exp += step;
            mantissa = round_half_up(value / 10f64.powi(exp), decimals);
        }
    }
    let rendered = format!("{mantissa:.decimals$}");
    let (int_part, frac) = rendered.split_once('.').unwrap_or((rendered.as_str(), ""));
    // The mantissa always shows its integer digit: zero is `0.`, not `.`.
    // A zero mantissa fills every integer placeholder with a zero, `#` and
    // `?` too: Excel shows 0 under `##0.0E+0` as `000.0E+0`.
    let zeros = vec!['0'; spec.integer.len()];
    let integer = if mantissa == 0.0 {
        &zeros
    } else {
        &spec.integer
    };
    let text = lay_out(
        int_part,
        frac,
        (integer, &spec.fraction),
        spec.thousands,
        true,
    );
    let sign = match (exp < 0, plus) {
        (true, _) => "-",
        (false, true) => "+",
        (false, false) => "",
    };
    let laid = lay_out(
        &exp.unsigned_abs().to_string(),
        "",
        (places, &[]),
        false,
        true,
    );
    (text, format!("{sign}{laid}"))
}

/// Excel's `General` format.
///
/// Excel shows at most eleven significant digits and falls back to scientific
/// notation when a number does not fit. It does *not* print the full binary
/// expansion of a double: 1234.5678 shows as `1234.5678`, not as
/// `1234.56780000000003`.
const GENERAL_SIGNIFICANT_DIGITS: usize = 11;

fn general(value: f64) -> String {
    if value == 0.0 {
        return "0".to_owned();
    }
    if !value.is_finite() {
        return value.to_string();
    }
    let abs = value.abs();
    if !(1e-4..1e11).contains(&abs) {
        // `{:E}` gives one digit before the point, which is what Excel shows.
        let s = format!("{value:E}");
        let (mantissa, exp) = s.split_once('E').unwrap_or((s.as_str(), "0"));
        let mantissa = trim_trailing_zeros(mantissa);
        let exp: i32 = exp.parse().unwrap_or(0);
        return format!(
            "{mantissa}E{}{:02}",
            if exp < 0 { '-' } else { '+' },
            exp.abs()
        );
    }
    // Round to eleven significant digits, then drop the zeros that adds.
    #[expect(
        clippy::cast_possible_truncation,
        reason = "magnitude is within 1e-4..1e11"
    )]
    let magnitude = abs.log10().floor() as i32;
    let significant = i32::try_from(GENERAL_SIGNIFICANT_DIGITS).unwrap_or(11);
    let decimals = usize::try_from((significant - 1 - magnitude).max(0)).unwrap_or(0);
    let rendered = format!("{value:.decimals$}");
    trim_trailing_zeros(&rendered)
}

/// Drops trailing zeros of a decimal fraction, and a bare trailing point.
fn trim_trailing_zeros(s: &str) -> String {
    if !s.contains('.') {
        return s.to_owned();
    }
    s.trim_end_matches('0').trim_end_matches('.').to_owned()
}

/// Whether a section is a date or time format rather than a numeric one.
#[must_use]
pub fn is_date_format(section: &str) -> bool {
    // `General` is not a format of codes at all, and its `e` is not the era
    // code: without this every plain number counted as a date, and the
    // `OpenDocument` writer stated `10` as the tenth of January 1900.
    if section.trim().eq_ignore_ascii_case(GENERAL) || section.trim().is_empty() {
        return false;
    }
    let section = latin_codes(section);
    let mut chars = section.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            '[' => {
                // `[h]`, `[m]` and `[s]` are elapsed-time codes, which do make a
                // format a time format; `[Red]` and `[$-409]` do not.
                let inner: String = chars.by_ref().take_while(|b| *b != ']').collect();
                if matches!(
                    inner.to_ascii_lowercase().as_str(),
                    "h" | "hh" | "m" | "mm" | "s" | "ss"
                ) {
                    return true;
                }
            }
            // `E+` / `E-` is scientific notation; a bare `e` is the Japanese
            // era code, which does make this a date format.
            'e' | 'E' => {
                if !chars.peek().is_some_and(|n| *n == '+' || *n == '-') {
                    return true;
                }
                chars.next();
            }
            'y' | 'd' | 'h' | 's' | 'Y' | 'D' | 'H' | 'S' | 'm' | 'M' => return true,
            _ => {}
        }
    }
    false
}

/// Renders a serial number through a date or time format.
fn render_datetime(section: &str, serial: f64, epoch: Epoch) -> String {
    let Ok(dt) = from_serial(serial, epoch) else {
        return general(serial);
    };
    // Seconds are rounded, not truncated, unless the format shows a fraction:
    // 13:37:37.92 displays as 13:37:38.
    let (dt, whole_seconds) = rounded_seconds(dt, section.contains(".0"));

    // Whether an `h` came before decides if `m` means month or minute.
    let mut out = String::new();
    let lower = section.to_ascii_lowercase();
    let bytes: Vec<char> = section.chars().collect();
    let lower: Vec<char> = lower.chars().collect();
    let has_ampm =
        lower.windows(2).any(|w| w == ['a', 'm']) && lower.windows(2).any(|w| w == ['p', 'm']);

    let language = Language::of(section);
    let mut i = 0;
    let mut after_hour = false;
    while i < bytes.len() {
        let c = lower[i];
        match c {
            '"' | '\\' | '_' | '*' | '[' => {
                i += write_non_code(&mut out, &bytes, &lower, i, serial);
            }
            'a' if lower[i..].starts_with(&['a', 'm', '/', 'p', 'm']) => {
                out.push_str(if dt.hour < 12 { "AM" } else { "PM" });
                i += 5;
            }
            'y' => {
                let n = run_length(&lower, i, 'y');
                if n <= 2 {
                    let _ = write!(out, "{:02}", dt.year % 100);
                } else {
                    let _ = write!(out, "{:04}", dt.year);
                }
                i += n;
            }
            'm' => {
                let n = run_length(&lower, i, 'm');
                // `m` right after an hour code, or right before seconds, is
                // minutes; otherwise it is a month.
                let is_minute = after_hour || next_code(&lower, i + n) == Some('s');
                if is_minute {
                    let _ = write!(out, "{:0width$}", dt.minute, width = n.min(2));
                } else {
                    out.push_str(&month(dt.month, n, language));
                }
                i += n;
                after_hour = false;
            }
            'd' => {
                let n = run_length(&lower, i, 'd');
                out.push_str(&day(dt, n, epoch, language));
                i += n;
            }
            'h' => {
                let n = run_length(&lower, i, 'h');
                let hour = if has_ampm {
                    match dt.hour % 12 {
                        0 => 12,
                        h => h,
                    }
                } else {
                    dt.hour
                };
                let _ = write!(out, "{hour:0width$}", width = n.min(2));
                i += n;
                after_hour = true;
            }
            's' => {
                let n = run_length(&lower, i, 's');
                let _ = write!(out, "{whole_seconds:0width$}", width = n.min(2));
                i += n;
                i += write_second_fraction(
                    &mut out,
                    &lower,
                    i,
                    dt.second - f64::from(whole_seconds),
                );
                after_hour = false;
            }
            _ => {
                out.push(bytes[i]);
                i += 1;
            }
        }
    }
    out
}

/// Everything in a date section that is not a date code: quoted text, an
/// escaped character, a padding or repeat code, and a `[...]` tag. Answers how
/// many characters of the format it consumed.
fn write_non_code(
    out: &mut String,
    bytes: &[char],
    lower: &[char],
    start: usize,
    serial: f64,
) -> usize {
    match bytes[start] {
        '"' => {
            let mut i = start + 1;
            while i < bytes.len() && bytes[i] != '"' {
                out.push(bytes[i]);
                i += 1;
            }
            (i + 1 - start).min(bytes.len() - start)
        }
        '\\' => {
            if let Some(&c) = bytes.get(start + 1) {
                out.push(c);
                2
            } else {
                1
            }
        }
        // `_x` reserves the width of `x`, `*x` repeats it to fill; neither has
        // a width to work with here, so both just swallow their argument.
        '_' | '*' => 2,
        _ => {
            let inner_start = start + 1;
            let mut end = inner_start;
            // Find the closing bracket.
            while end < bytes.len() && bytes[end] != ']' {
                end += 1;
            }
            let inner: String = lower[inner_start..end.min(lower.len())].iter().collect();
            let written: String = bytes[inner_start..end.min(bytes.len())].iter().collect();
            out.push_str(currency(&written));
            write_elapsed(out, &inner, serial);
            end + 1 - start
        }
    }
}

/// A fraction of a second, written as `.0` after the seconds code. Answers how
/// many characters of the format it consumed, zero where no fraction follows.
fn write_second_fraction(out: &mut String, lower: &[char], i: usize, frac: f64) -> usize {
    if lower.get(i) != Some(&'.') || lower.get(i + 1) != Some(&'0') {
        return 0; // No fraction here; move on.
    }
    let n = run_length(lower, i + 1, '0');
    let r = format!("{frac:.n$}");
    // `trim_start_matches`, not `[1..]`: the format may ask for zero digits.
    out.push_str(r.trim_start_matches('0'));
    1 + n
}

/// Rounds the seconds of a time to whole ones, unless the format shows a
/// fraction of a second. Rounding 59.6 up carries into the minute, and possibly
/// into the hour.
fn rounded_seconds(
    dt: crate::shared::date::DateTime,
    shows_fraction: bool,
) -> (crate::shared::date::DateTime, u32) {
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "second is in 0.0..60.0"
    )]
    let s = if shows_fraction {
        dt.second as u32
    } else {
        dt.second.round() as u32
    };
    if s < 60 {
        return (dt, s);
    }
    let mut d = dt;
    d.second = 0.0;
    d.minute += 1;
    if d.minute >= 60 {
        d.minute = 0;
        d.hour = (d.hour + 1) % 24;
    }
    // The day is not carried: it has been worked out already, and a format
    // without `d` would not show it anyway.
    (d, 0)
}

/// The contents of a `[...]` code. `[h]`, `[m]` and `[s]` are elapsed time,
/// which runs past the end of a day rather than wrapping; anything else in
/// brackets is a colour or a locale tag and renders nothing.
fn write_elapsed(out: &mut String, inner: &str, serial: f64) {
    // Hours and minutes truncate, seconds round.
    let v = match inner {
        "h" | "hh" => (serial * 24.0).floor(),
        "m" | "mm" => (serial * 1440.0).floor(),
        "s" | "ss" => (serial * 86_400.0).round(),
        _ => return,
    };
    let _ = write_padded(out, v, inner.len());
}

/// Writes a whole number padded to at least `width` digits.
fn write_padded(out: &mut String, value: f64, width: usize) -> std::fmt::Result {
    use std::fmt::Write as _;
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "elapsed values come from a bounded serial"
    )]
    let v = value.max(0.0) as u64;
    write!(out, "{v:0width$}")
}

/// How many times a character repeats from `start`.
fn run_length(chars: &[char], start: usize, c: char) -> usize {
    chars[start..].iter().take_while(|x| **x == c).count()
}

/// The next date code after `from`, skipping separators.
fn next_code(chars: &[char], from: usize) -> Option<char> {
    chars[from..]
        .iter()
        .find(|c| "ymdhs".contains(**c))
        .copied()
}

/// Month names for the `m` codes.
fn month(month: u32, width: usize, language: Language) -> String {
    const NAMES: [&str; 12] = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ];
    // As Excel 2019 shows them: the full name in the nominative and
    // capitalised, the short one lower case and without a dot.
    const RUSSIAN: [&str; 12] = [
        "Январь",
        "Февраль",
        "Март",
        "Апрель",
        "Май",
        "Июнь",
        "Июль",
        "Август",
        "Сентябрь",
        "Октябрь",
        "Ноябрь",
        "Декабрь",
    ];
    const RUSSIAN_SHORT: [&str; 12] = [
        "янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек",
    ];
    let index = (month.max(1) - 1) as usize % 12;
    let (name, short) = match language {
        Language::English => (NAMES[index], &NAMES[index][..3]),
        Language::Russian => (RUSSIAN[index], RUSSIAN_SHORT[index]),
    };
    match width {
        1 => month.to_string(),
        2 => format!("{month:02}"),
        3 => short.to_owned(),
        4 => name.to_owned(),
        // `mmmmm` is the single-letter form.
        _ => name.chars().take(1).collect(),
    }
}

/// Day of month, or weekday name for `ddd` and `dddd`.
fn day(
    dt: crate::shared::date::DateTime,
    width: usize,
    epoch: Epoch,
    language: Language,
) -> String {
    const NAMES: [&str; 7] = [
        "Sunday",
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
    ];
    const RUSSIAN: [&str; 7] = [
        "воскресенье",
        "понедельник",
        "вторник",
        "среда",
        "четверг",
        "пятница",
        "суббота",
    ];
    const RUSSIAN_SHORT: [&str; 7] = ["Вс", "Пн", "Вт", "Ср", "Чт", "Пт", "Сб"];
    match width {
        1 => dt.day.to_string(),
        2 => format!("{:02}", dt.day),
        _ => {
            // Serial 1 is 1 January 1900, a Sunday, so the weekday index is
            // (serial - 1) mod 7. In the 1904 epoch serial 1 is 2 January 1904,
            // a Saturday.
            let serial = crate::shared::date::to_serial(dt, epoch).unwrap_or(0.0);
            #[expect(
                clippy::cast_possible_truncation,
                clippy::cast_sign_loss,
                reason = "serial is bounded and non-negative"
            )]
            let index = match epoch {
                Epoch::Windows1900 => (serial as u64 + 6) % 7,
                Epoch::Mac1904 => (serial as u64 + 5) % 7,
            };
            let index = usize::try_from(index).unwrap_or(0);
            match (language, width) {
                (Language::English, 3) => NAMES[index][..3].to_owned(),
                (Language::English, _) => NAMES[index].to_owned(),
                (Language::Russian, 3) => RUSSIAN_SHORT[index].to_owned(),
                (Language::Russian, _) => RUSSIAN[index].to_owned(),
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::{Value, builtin_code, format, general, round_half_up};
    use crate::shared::date::Epoch;

    fn render(value: f64, code: &str) -> String {
        format(Value::Number(value), code, Epoch::Windows1900)
    }

    /// `#` and `?` after the point are optional digits: a trailing zero
    /// under `#` is dropped and under `?` becomes a space, as `0` keeps it.
    #[test]
    fn optional_decimals_drop_or_blank_their_trailing_zeros() {
        assert_eq!(render(1.5, "0.##"), "1.5");
        assert_eq!(render(1.5, "0.??"), "1.5 ");
        assert_eq!(render(1.5, "0.0#"), "1.5");
        assert_eq!(render(1.0, "0.0#"), "1.0");
        assert_eq!(render(2.0, "#,##0.##"), "2.");
        assert_eq!(render(12.5, "???.?"), " 12.5");
        assert_eq!(render(1234.5, "#,##0.##"), "1,234.5");
    }

    /// Compares two floats within a tolerance finer than any value under test.
    fn close(a: f64, b: f64) -> bool {
        (a - b).abs() < 1e-9
    }

    #[test]
    fn the_repeat_code_is_answered_apart_from_the_text() {
        use super::{Repeat, format_with_fill};
        let accounting = r#"_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)"#;
        let (text, fill) = format_with_fill(Value::Number(1234.0), accounting, Epoch::Windows1900);
        assert_eq!(text, " $1,234 ");
        assert_eq!(fill, Some(Repeat { ch: ' ', at: 2 }));
        assert_eq!(render(1234.0, accounting), " $ 1,234 ");
        let (text, fill) = format_with_fill(Value::Number(-5.0), "0*-\"x\"", Epoch::Windows1900);
        assert_eq!(
            (text.as_str(), fill),
            ("-5x", Some(Repeat { ch: '-', at: 2 }))
        );
        let (text, fill) = format_with_fill(Value::Number(5.0), "0", Epoch::Windows1900);
        assert_eq!((text.as_str(), fill), ("5", None));
        let (text, fill) = format_with_fill(Value::Text("ab"), "@*.", Epoch::Windows1900);
        assert_eq!(
            (text.as_str(), fill),
            ("ab", Some(Repeat { ch: '.', at: 2 }))
        );
    }

    #[test]
    fn rounds_half_away_from_zero() {
        // Rust rounds half to even, Excel away from zero.
        assert!(close(round_half_up(0.5, 0), 1.0));
        assert!(close(round_half_up(1.5, 0), 2.0));
        assert!(close(round_half_up(2.5, 0), 3.0));
        assert!(close(round_half_up(-0.5, 0), -1.0));
        assert!(close(round_half_up(0.125, 2), 0.13));
        assert_eq!(render(0.5, "0"), "1");
        assert_eq!(render(2.5, "0"), "3");
        assert_eq!(render(-2.5, "0"), "-3");
    }

    #[test]
    fn a_russian_number_format_groups_with_spaces_and_a_decimal_comma() {
        // What a Russian workbook holds in `TEXT(A1;"# ##0,00")`.
        assert_eq!(render(1_234_567.891, "# ##0,00"), "1\u{a0}234\u{a0}567,89");
        assert_eq!(render(-0.5, "0,0"), "-0,5");
        assert_eq!(render(1234.5, r#"# ##0,00" руб.""#), "1\u{a0}234,50 руб.");
        // English codes keep their meaning.
        assert_eq!(render(1234.5, "#,##0"), "1,235");
        assert_eq!(render(1234.5, "#,##0.00"), "1,234.50");
        assert_eq!(render(1_234_567.0, "#,##0,"), "1,235");
    }

    #[test]
    fn sections_are_chosen_by_sign() {
        // Two sections: the second covers negatives and supplies its own sign.
        assert_eq!(render(5.0, "0;(0)"), "5");
        assert_eq!(render(-5.0, "0;(0)"), "(5)");
        // Three: the third covers zero.
        assert_eq!(render(0.0, r#"0;-0;"zero""#), "zero");
        assert_eq!(render(-5.0, r#"0;-0;"zero""#), "-5");
        // A single section covers everything, negatives included.
        assert_eq!(render(-5.0, "0"), "-5");
        // An empty section renders nothing for that sign.
        assert_eq!(render(-5.0, "0;"), "");
    }

    #[test]
    fn separators_inside_literals_do_not_split_sections() {
        assert_eq!(render(1.0, r#""a;b"0"#), "a;b1");
        assert_eq!(render(1.0, r"\;0"), ";1");
    }

    #[test]
    fn text_uses_the_fourth_section_or_a_lone_one() {
        let text = |t: &str, code: &str| format(Value::Text(t), code, Epoch::Windows1900);
        assert_eq!(text("hi", "@"), "hi");
        assert_eq!(text("hi", r#""pre"@"post""#), "prehipost");
        // With two or three sections text passes through untouched.
        assert_eq!(text("hi", "0;-0"), "hi");
        assert_eq!(text("hi", r#"0;-0;"zero""#), "hi");
        // The fourth section is the text one.
        assert_eq!(text("hi", r#"0;-0;"zero";"[" @ "]""#), "[ hi ]");
    }

    #[test]
    fn thousands_and_scaling() {
        assert_eq!(render(1_234_567.0, "#,##0"), "1,234,567");
        assert_eq!(render(1234.5, "#,##0.00"), "1,234.50");
        // A trailing comma scales the number down by a thousand.
        assert_eq!(render(1_234_567.0, "0,"), "1235");
        assert_eq!(render(1_234_567.0, "0,,"), "1");
    }

    #[test]
    fn percent_multiplies() {
        assert_eq!(render(0.125, "0%"), "13%");
        assert_eq!(render(0.125, "0.0%"), "12.5%");
    }

    #[test]
    fn general_matches_excel_not_the_double() {
        assert_eq!(general(0.0), "0");
        assert_eq!(general(1234.5678), "1234.5678");
        assert_eq!(general(-1234.5678), "-1234.5678");
        assert_eq!(general(1e-7), "1E-07");
        assert_eq!(general(1e12), "1E+12");
        assert_eq!(general(0.1), "0.1");
    }

    #[test]
    fn general_is_not_a_date_format() {
        use super::is_date_format;
        assert!(!is_date_format("General"));
        assert!(!is_date_format("general"));
        assert!(!is_date_format(""));
        assert!(!is_date_format("0.00"));
        // The era code still counts, and so do the ordinary date codes.
        assert!(is_date_format("ge"));
        assert!(is_date_format("yyyy-mm-dd"));
        assert!(!is_date_format("0.00E+00"));
    }

    #[test]
    fn dates_and_times() {
        assert_eq!(render(45_658.0, "yyyy-mm-dd"), "2025-01-01");
        assert_eq!(render(45_658.0, "d-mmm-yy"), "1-Jan-25");
        assert_eq!(render(45_658.0, "dddd"), "Wednesday");
        assert_eq!(render(45_658.5, "h:mm"), "12:00");
        assert_eq!(render(45_658.5, "h:mm AM/PM"), "12:00 PM");
        assert_eq!(render(45_658.25, "h:mm AM/PM"), "6:00 AM");
        // Midnight is 12 AM, not 0 AM.
        assert_eq!(render(45_658.0, "h:mm AM/PM"), "12:00 AM");
        // `m` means minutes next to an hour and months otherwise.
        assert_eq!(
            render(45_658.5, "yyyy-mm-dd h:mm:ss"),
            "2025-01-01 12:00:00"
        );
        // Elapsed time keeps counting past 24 hours.
        assert_eq!(render(1.5, "[h]:mm:ss"), "36:00:00");
    }

    #[test]
    fn seconds_are_rounded_and_carry() {
        // 13:37:37.92 shows as ...38.
        assert_eq!(
            render(1234.5678, "yyyy-mm-dd h:mm:ss"),
            "1903-05-18 13:37:38"
        );
        // Rounding 59.6 up carries into the next minute.
        let almost = 45_658.0 + (11.0 * 3600.0 + 59.0 * 60.0 + 59.6) / 86_400.0;
        assert_eq!(render(almost, "h:mm:ss"), "12:00:00");
    }

    /// Text in a cell whose format is a number format shows as it was typed:
    /// a single section applies to text only when it says where the text goes.
    #[test]
    fn a_number_format_leaves_text_alone() {
        use super::{Value, format};
        let plain = |code: &str| format(Value::Text("-"), code, Epoch::Windows1900);
        assert_eq!(plain("#,##0"), "-");
        assert_eq!(plain("0.00%"), "-");
        // `@` is where the text goes, so a section holding one does apply.
        assert_eq!(plain("\"[\"@\"]\""), "[-]");
        // And the fourth section applies whether or not it spells out `@`.
        assert_eq!(plain("#,##0;-#,##0;0;\"нет\""), "нет");
    }

    /// Serial zero is the day Excel invented to sit before the calendar
    /// starts, and it shows as the zeroth of January 1900.
    #[test]
    fn serial_zero_is_the_day_before_the_calendar() {
        use super::{Value, format};
        let shown = |code: &str| format(Value::Number(0.0), code, Epoch::Windows1900);
        assert_eq!(shown("mmm-yy"), "Jan-00");
        assert_eq!(shown("DD.MM.YYYY"), "00.01.1900");
        // The day after it is the first real one.
        assert_eq!(
            format(Value::Number(1.0), "DD.MM.YYYY", Epoch::Windows1900),
            "01.01.1900"
        );
    }

    #[test]
    fn builtin_codes_cover_the_known_ids() {
        assert_eq!(builtin_code(0), "General");
        assert_eq!(builtin_code(4), "#,##0.00");
        assert_eq!(builtin_code(14), "m/d/yyyy");
        assert_eq!(builtin_code(49), "@");
        // The currency and accounting ids the format spells out.
        assert_eq!(builtin_code(5), "$#,##0_);($#,##0)");
        assert_eq!(
            builtin_code(41),
            r#"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"#
        );
        // The locale-dependent slots are dates and times rather than General:
        // a cell carrying one shows a date, and General would show 693597.
        assert_eq!(builtin_code(58), "m/d/yyyy");
        assert_eq!(builtin_code(55), "h:mm AM/PM");
        // An id the format does not define at all.
        assert_eq!(builtin_code(999), "General");
        assert_eq!(builtin_code(23), "General");
    }

    #[test]
    fn fractions_line_up_on_the_slash() {
        assert_eq!(render(1.25, "# ?/?"), "1 1/4");
        assert_eq!(render(0.5, "# ?/?"), " 1/2");
        assert_eq!(render(-1.75, "# ?/?"), "-1 3/4");
        // A whole number blanks the fraction, and so does one that rounds up.
        assert_eq!(render(2.0, "# ?/?"), "2    ");
        assert_eq!(render(0.99, "# ?/?"), "1    ");
        assert_eq!(render(0.0, "# ?/?"), "0    ");
        assert_eq!(render(5.25, "# ???/???"), "5   1/4  ");
        // The closest fraction with that many digits, not the first near one.
        assert_eq!(render(10.0 / 7.0, "?/???"), "10/7  ");
        assert_eq!(render(5.2381, "# ?/???"), "5 5/21 ");
        assert_eq!(render(1.3, "# ?/8"), "1 2/8");
        assert_eq!(render(0.37, "0 ??/100"), "0 37/100");
    }

    #[test]
    fn locale_tags_show_their_symbol_and_language() {
        assert_eq!(render(1234.5, "#,##0.00 [$₽-419]"), "1,234.50 ₽");
        assert_eq!(render(5.0, "[$€-407] 0.00"), "€ 5.00");
        assert_eq!(render(45_658.0, "[$-409]mmmm"), "January");
        // As Excel 2019 answers them: 1 January 2025 was a Wednesday.
        assert_eq!(render(45_658.0, "[$-419]d mmmm yyyy"), "1 Январь 2025");
        assert_eq!(render(45_658.0, "[$-419]mmm dddd ddd"), "янв среда Ср");
        assert_eq!(render(45_658.0, "[$-ru-RU]mmmmm"), "Я");
        // And the same written in the codes a Russian Excel is typed in.
        assert_eq!(render(45_658.0, "ДД.ММ.ГГГГ"), "01.01.2025");
        assert_eq!(render(45_658.0, "[$-419]Д ММММ ГГГГ"), "1 Январь 2025");
        assert_eq!(render(45_658.5, "Ч:ММ:СС"), "12:00:00");
    }

    #[test]
    fn a_separator_outside_the_number_stays_a_character() {
        // A format typed in a language this module does not know is mostly
        // literal. The first run of placeholders - here a lone `.` - is where
        // the number goes; the dots after it are just dots.
        assert_eq!(
            format(Value::Number(693_597.0), "ТТ.ЩЩ.ЩЩЩЩ", Epoch::Windows1900),
            "ТТ693597.ЩЩ.ЩЩЩЩ"
        );
        // Inside one run they still belong to the number.
        assert_eq!(
            format(Value::Number(1234.5), "#,##0.00", Epoch::Windows1900),
            "1,234.50"
        );
        assert_eq!(
            format(Value::Number(2.0), "0 шт.", Epoch::Windows1900),
            "2 шт."
        );
    }

    /// A section with a condition takes the values it names, whatever their
    /// sign; the rest go to the section after, as Excel picks them.
    #[test]
    fn conditions_choose_the_section() {
        let code = r#"[>100]"big "0;[<=0]"low "0;"mid "0"#;
        assert_eq!(render(150.0, code), "big 150");
        assert_eq!(render(50.0, code), "mid 50");
        // `<=0` covers only negatives and zero: its minus is the section's.
        assert_eq!(render(-5.0, code), "low 5");
        assert_eq!(render(0.0, code), "low 0");
        // One condition: everything else goes to the second section, and a
        // negative keeps its minus, since that section holds positives too.
        assert_eq!(render(150.0, "[>100]0.0;0"), "150.0");
        assert_eq!(render(-7.0, "[>100]0.0;0"), "-7");
        assert_eq!(render(5.0, "[<=100]0"), "5");
    }

    /// The colour of the section a value is shown through, chosen the way
    /// [`format`] chooses it.
    #[test]
    fn section_colour_follows_the_section() {
        use super::{SectionColor, color};
        let n = |v: f64, code: &str| color(Value::Number(v), code);
        assert_eq!(n(-1.0, "0;[Red]-0"), Some(SectionColor::Red));
        assert_eq!(n(1.0, "0;[Red]-0"), None);
        assert_eq!(n(0.0, "[blue]0;[RED]0;[Green]0"), Some(SectionColor::Green));
        assert_eq!(n(-1.0, "[Color10]0"), Some(SectionColor::Index(10)));
        assert_eq!(n(1.0, "[Color57]0"), None);
        assert_eq!(n(1.0, "[$-409][Magenta]0"), Some(SectionColor::Magenta));
        assert_eq!(n(1.0, r#""[Red]"0"#), None);
        let code = "[Red][>100]0;[Blue][<=0]0;[Yellow]0";
        assert_eq!(n(150.0, code), Some(SectionColor::Red));
        assert_eq!(n(-3.0, code), Some(SectionColor::Blue));
        assert_eq!(n(50.0, code), Some(SectionColor::Yellow));
        let t = |code: &str| color(Value::Text("x"), code);
        assert_eq!(t("0;0;0;[Cyan]@"), Some(SectionColor::Cyan));
        assert_eq!(t("[White]@"), Some(SectionColor::White));
        assert_eq!(t("[Red]0"), None);
        assert_eq!(t("[Red]0;0;0"), None);
    }
}
