//! `ALLOCATE`, `DATEPARSE` and `UNPIVOT`: a sum shared out to the last cent,
//! a date read by a stated format, and a wide table turned long.
//!
//! None of them is an Excel function: Excel shows `#NAME?` once it
//! recalculates a formula calling one.

use super::data::{flag, given, grid};
use super::lookup::index_within;
use super::pattern::each;
use super::{Arg, cells};
use crate::error::CellError;
use crate::formula::eval::MAX_RANGE_CELLS;
use crate::formula::value::Value;
use crate::shared::date::{DateTime, Epoch, to_serial};
use crate::shared::date_parse::{month_of, year_of};
use crate::style::format::latin_codes;

/// The largest count of units a double still holds exactly, with room for
/// the arithmetic on it.
const MAX_UNITS: f64 = 9.0e15;

/// `n * factor` rounded to a whole number, half away from zero, as the
/// decimal the user sees: `1.005 * 100` is a hair under 100.5 in binary, and
/// rounds to 101 here. `None` past what a double counts exactly.
pub(super) fn units(n: f64, factor: f64) -> Option<f64> {
    let scaled: f64 = format!("{:.14e}", n * factor).parse().ok()?;
    let whole = scaled.round();
    (whole.abs() <= MAX_UNITS).then_some(whole)
}

/// `ALLOCATE(total, weights, [digits])` - `total` shared out in proportion to
/// `weights`, each share rounded to `digits` places (2 by default) and all of
/// them adding up to the rounded total.
///
/// The units rounding leaves over go one each to the shares that lost the
/// most by it (the largest remainder method), the first of equals winning. A
/// blank weight is zero, and a zero weight gets nothing.
pub fn allocate(args: &[Arg]) -> Value {
    let ([total, weights] | [total, weights, _]) = args else {
        return Value::Error(CellError::Value);
    };
    match shares(total, weights, given(args, 2)) {
        Ok(v) => v,
        Err(e) => Value::Error(e),
    }
}

fn shares(total: &Arg, weights: &Arg, digits: Option<&Arg>) -> Result<Value, CellError> {
    let total = total.number()?;
    let digits = digits.map_or(Ok(2.0), Arg::number)?.trunc();
    if !(-10.0..=10.0).contains(&digits) {
        return Err(CellError::Num);
    }
    let parts = cells(weights)
        .into_iter()
        .map(|v| match v {
            Value::Number(n) if *n < 0.0 => Err(CellError::Num),
            Value::Number(n) => Ok(*n),
            Value::Blank => Ok(0.0),
            Value::Error(e) => Err(*e),
            _ => Err(CellError::Value),
        })
        .collect::<Result<Vec<f64>, _>>()?;
    let sum: f64 = parts.iter().sum();
    if sum <= 0.0 {
        return Err(CellError::Div0);
    }
    // Negative digits divide by a whole power of ten rather than multiply by
    // a fraction no double holds.
    let power = 10f64.powf(digits.abs());
    let whole = if digits < 0.0 {
        units(total / power, 1.0)
    } else {
        units(total, power)
    }
    .ok_or(CellError::Num)?;
    if !(sum * whole).is_finite() {
        return Err(CellError::Num);
    }

    let exact: Vec<f64> = parts.iter().map(|w| whole.abs() * w / sum).collect();
    let mut out: Vec<f64> = exact.iter().map(|x| x.floor()).collect();
    let mut order: Vec<usize> = (0..parts.len()).filter(|&i| parts[i] > 0.0).collect();
    order.sort_by(|&a, &b| (exact[b] - out[b]).total_cmp(&(exact[a] - out[a])));
    let mut left = whole.abs() - out.iter().sum::<f64>();
    for &i in order.iter().cycle() {
        if left < 1.0 {
            break;
        }
        out[i] += 1.0;
        left -= 1.0;
    }
    // A share a hair under a whole number may have rounded up to it, and then
    // too much is handed out; it is taken back from where the least was lost.
    for &i in order.iter().rev().cycle() {
        if left > -1.0 {
            break;
        }
        if out[i] >= 1.0 {
            out[i] -= 1.0;
            left += 1.0;
        }
    }

    let mut results = out.into_iter().map(|n| {
        let n = if digits < 0.0 { n * power } else { n / power };
        // `+ 0.0` keeps a share of nothing from being a negative zero.
        Value::Number(if whole < 0.0 { -n + 0.0 } else { n })
    });
    // The shares stand where their weights stood.
    Ok(match &weights.value {
        Value::Array(rows) => Value::array(
            rows.iter()
                .map(|row| results.by_ref().take(row.len()).collect())
                .collect(),
        ),
        _ => results.next().unwrap_or(Value::Error(CellError::Value)),
    })
}

/// `UNPIVOT(table, key_columns, [name_header], [value_header], [keep_blanks])`:
/// a wide table as a long one, with a row per value holding the keys, the
/// header the value stood under, and the value.
///
/// `key_columns` is how many columns on the left are repeated as they are.
/// The new headers are `Attribute` and `Value` unless given. Empty cells make
/// no row unless `keep_blanks`.
pub fn unpivot(args: &[Arg]) -> Value {
    if !(2..=5).contains(&args.len()) {
        return Value::Error(CellError::Value);
    }
    match long(args) {
        Ok(rows) => Value::array(rows),
        Err(e) => Value::Error(e),
    }
}

fn long(args: &[Arg]) -> Result<Vec<Vec<Value>>, CellError> {
    let table = grid(&args[0].value);
    let (head, body) = table.split_first().ok_or(CellError::Value)?;
    // At least one column has to be left to unfold.
    let keys = index_within(args[1].number()? + 1.0, head.len()).ok_or(CellError::Value)?;
    let header = |at: usize, default: &str| {
        given(args, at)
            .map_or_else(|| Ok(default.to_owned()), Arg::text)
            .map(Value::Text)
    };
    let mut first = head[..keys].to_vec();
    first.push(header(2, "Attribute")?);
    first.push(header(3, "Value")?);
    let keep = flag(args, 4)?;
    let empty = |v: &Value| match v {
        Value::Blank => true,
        Value::Text(t) => t.is_empty(),
        _ => false,
    };

    let width = first.len();
    let mut out = vec![first];
    for row in body {
        for (name, value) in head.iter().zip(row).skip(keys) {
            if !keep && empty(value) {
                continue;
            }
            if (out.len() + 1).saturating_mul(width) > MAX_RANGE_CELLS {
                return Err(CellError::Num);
            }
            let mut line = row[..keys].to_vec();
            line.push(name.clone());
            line.push(value.clone());
            out.push(line);
        }
    }
    Ok(out)
}

/// `DATEPARSE(text, format)` - the date `text` spells, read by `format` and
/// nothing else; text that does not fit it is `#VALUE!`.
///
/// The codes are those of a number format, Latin or Russian (`dd.mm.yyyy`,
/// `ДД.ММ.ГГГГ`): `d`, `m`, `h` and `s` take one or two digits, `yy` two,
/// `yyyy` four, `mmm` a month's name, English or Russian, and `AM/PM` the half
/// of the day. An `m` after hours or before seconds is minutes. Quotes and a
/// backslash make the text after them literal. A date with no day is the first
/// of its month, a format with no date gives the time alone.
pub fn dateparse(epoch: Epoch, args: &[Arg]) -> Value {
    let [text, format] = args else {
        return Value::Error(CellError::Value);
    };
    let parts = match format.text() {
        Ok(format) => compile(&format),
        Err(e) => return Value::Error(e),
    };
    let Some(parts) = parts else {
        return Value::Error(CellError::Value);
    };
    each(&text.value, &|t| {
        read(t.trim(), &parts, epoch).map_or(Value::Error(CellError::Value), Value::Number)
    })
}

/// One thing a date format asks for.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Part {
    /// So many digits.
    Year(usize),
    Month,
    MonthName,
    Day,
    Hour,
    Minute,
    Second,
    Meridiem,
    Literal(char),
}

/// A format as its parts; `None` for one with a code that cannot be read back
/// (a weekday), with the same field twice, or with no field.
fn compile(format: &str) -> Option<Vec<Part>> {
    let format = latin_codes(format.trim());
    let mut parts = Vec::new();
    let mut rest = format.as_ref();
    while let Some(c) = rest.chars().next() {
        if rest
            .get(..5)
            .is_some_and(|s| s.eq_ignore_ascii_case("am/pm"))
        {
            parts.push(Part::Meridiem);
            rest = &rest[5..];
            continue;
        }
        let code = c.to_ascii_lowercase();
        if matches!(code, 'y' | 'm' | 'd' | 'h' | 's') {
            let after = rest.trim_start_matches([code, code.to_ascii_uppercase()]);
            parts.push(match (code, rest.len() - after.len()) {
                ('y', n @ (2 | 4)) => Part::Year(n),
                ('m', 1 | 2) => Part::Month,
                ('m', 3 | 4) => Part::MonthName,
                ('d', 1 | 2) => Part::Day,
                ('h', 1 | 2) => Part::Hour,
                ('s', 1 | 2) => Part::Second,
                _ => return None,
            });
            rest = after;
            continue;
        }
        rest = &rest[c.len_utf8()..];
        match c {
            '"' => {
                let (quoted, after) = rest.split_once('"')?;
                parts.extend(quoted.chars().map(Part::Literal));
                rest = after;
            }
            '\\' => {
                let escaped = rest.chars().next()?;
                parts.push(Part::Literal(escaped));
                rest = &rest[escaped.len_utf8()..];
            }
            _ => parts.push(Part::Literal(c)),
        }
    }

    // Minutes and months share a letter; the neighbouring field tells.
    let fields: Vec<usize> = (0..parts.len())
        .filter(|&i| !matches!(parts[i], Part::Literal(_)))
        .collect();
    for (n, &i) in fields.iter().enumerate() {
        let after_hour = n > 0 && parts[fields[n - 1]] == Part::Hour;
        let before_second = fields
            .get(n + 1)
            .is_some_and(|&next| parts[next] == Part::Second);
        if parts[i] == Part::Month && (after_hour || before_second) {
            parts[i] = Part::Minute;
        }
    }
    let kind = |i: usize| match parts[i] {
        Part::MonthName => std::mem::discriminant(&Part::Month),
        part => std::mem::discriminant(&part),
    };
    let twice = (1..fields.len()).any(|n| fields[..n].iter().any(|&i| kind(i) == kind(fields[n])));
    (!fields.is_empty() && !twice).then_some(parts)
}

/// Reads `text` by the parts of a format, all of it.
fn read(text: &str, parts: &[Part], epoch: Epoch) -> Option<f64> {
    let (mut year, mut month, mut day) = (None, None, None);
    let (mut hour, mut minute, mut second, mut afternoon) = (None, None, None, None);
    let mut rest = text;
    for part in parts {
        match *part {
            Part::Year(digits) => {
                let n = number(&mut rest, digits, digits)?;
                year = Some(year_of(n, digits));
            }
            Part::Month => month = Some(number(&mut rest, 1, 2)?),
            Part::MonthName => {
                let after = rest.trim_start_matches(char::is_alphabetic);
                month = Some(month_named(&rest[..rest.len() - after.len()])?);
                rest = after;
            }
            Part::Day => day = Some(number(&mut rest, 1, 2)?),
            Part::Hour => hour = Some(number(&mut rest, 1, 2)?),
            Part::Minute => minute = Some(number(&mut rest, 1, 2)?),
            Part::Second => second = Some(number(&mut rest, 1, 2)?),
            Part::Meridiem => {
                let word = rest.get(..2)?;
                afternoon = Some(word.eq_ignore_ascii_case("pm"));
                if afternoon == Some(false) && !word.eq_ignore_ascii_case("am") {
                    return None;
                }
                rest = &rest[2..];
            }
            // Any run of spaces, the unbreakable kind included.
            Part::Literal(c) if c.is_whitespace() => {
                let after = rest.trim_start();
                if after.len() == rest.len() {
                    return None;
                }
                rest = after;
            }
            Part::Literal(c) => rest = rest.strip_prefix(c)?,
        }
    }
    if !rest.is_empty() {
        return None;
    }

    let date = match (year, month, day) {
        (None, None, None) => 0.0,
        (Some(y), Some(m), d) => to_serial(DateTime::date(y, m, d.unwrap_or(1)), epoch).ok()?,
        (Some(y), None, None) => to_serial(DateTime::date(y, 1, 1), epoch).ok()?,
        _ => return None,
    };
    let hour = match (hour, afternoon) {
        (Some(h @ 1..=12), Some(pm)) => h % 12 + if pm { 12 } else { 0 },
        (_, Some(_)) => return None,
        (h, None) => h.unwrap_or(0),
    };
    let (minute, second) = (minute.unwrap_or(0), second.unwrap_or(0));
    if hour > 23 || minute > 59 || second > 59 {
        return None;
    }
    Some(date + f64::from(hour * 3600 + minute * 60 + second) / 86_400.0)
}

/// Takes a number of `min` to `max` digits off the front of `rest`.
fn number(rest: &mut &str, min: usize, max: usize) -> Option<u32> {
    let len = rest
        .bytes()
        .take(max)
        .take_while(u8::is_ascii_digit)
        .count();
    if len < min {
        return None;
    }
    let (digits, after) = rest.split_at(len);
    *rest = after;
    digits.parse().ok()
}

/// The month a name stands for: English or Russian, whole or its first three
/// letters, in the nominative (`апрель`) or as a date says it (`апреля`).
fn month_named(name: &str) -> Option<u32> {
    // What stays the same in every form, and the endings that may follow.
    const RUSSIAN: [(&str, &[&str]); 12] = [
        ("янв", &["", "арь", "аря"]),
        ("фев", &["", "раль", "раля"]),
        ("мар", &["", "т", "та"]),
        ("апр", &["", "ель", "еля"]),
        ("ма", &["й", "я"]),
        ("июн", &["", "ь", "я"]),
        ("июл", &["", "ь", "я"]),
        ("авг", &["", "уст", "уста"]),
        ("сен", &["", "тябрь", "тября"]),
        ("окт", &["", "ябрь", "ября"]),
        ("ноя", &["", "брь", "бря"]),
        ("дек", &["", "абрь", "абря"]),
    ];
    month_of(name).or_else(|| {
        let name = name.to_lowercase();
        (1..).zip(RUSSIAN).find_map(|(n, (stem, endings))| {
            let ending = name.strip_prefix(stem)?;
            endings.contains(&ending).then_some(n)
        })
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shares_always_add_up_to_the_total() {
        // A small linear congruential generator: the same cases every run.
        let mut seed = 1_u32;
        let mut next = |limit: u32| {
            seed = seed.wrapping_mul(1_103_515_245).wrapping_add(12_345);
            f64::from((seed >> 8) % limit)
        };
        let arg = |value| Arg {
            value,
            reference: false,
        };
        for round in 0..2_000 {
            let cents = next(10_000_000) - 5_000_000.0;
            let count = 1 + round % 40;
            let weights: Vec<f64> = (0..count).map(|_| next(1000) / 7.0 + 0.01).collect();
            let sum: f64 = weights.iter().sum();
            let row = weights.iter().map(|w| Value::Number(*w)).collect();
            let got = allocate(&[
                arg(Value::Number(cents / 100.0)),
                arg(Value::array(vec![row])),
            ]);
            let mut flat = Vec::new();
            got.flatten(&mut flat);
            let mut total = 0.0;
            for (share, weight) in flat.iter().zip(&weights) {
                let share = share.number().unwrap_or(f64::NAN) * 100.0;
                // No share is a whole unit away from its exact value.
                assert!((share - cents * weight / sum).abs() < 1.0 + 1e-6);
                total += share.round();
            }
            assert!((total - cents).abs() < 0.5, "{total} is not {cents}");
        }
    }
}
