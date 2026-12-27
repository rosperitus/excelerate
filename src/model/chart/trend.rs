//! Working a trend line out: the fit, the points to draw it through, and the
//! text of its label. And where error bars end, which takes the same kind of
//! statistics over a series.
//!
//! The fit is least squares, as Excel's: a linear, polynomial or logarithmic
//! line straight over the points; an exponential or a power curve over the
//! logarithms, so its R squared is the one of the straightened line, the same
//! number `LOGEST` reports. A pinned intercept fits through it, and R squared
//! is then taken about zero rather than about the mean, as `LINEST` does
//! with `const` false.

use super::{DataSource, ErrorBarType, ErrorBars, ErrorValueType, Trendline, TrendlineKind};
use crate::shared::matrix::invert_matrix;

/// How many stretches a curve is drawn in; a straight line needs one.
const SAMPLES: u32 = 100;

/// A trend line worked out from the points of its series, ready to draw.
#[derive(Debug, Clone, PartialEq)]
pub struct TrendFit {
    /// The curve that was fitted.
    pub kind: TrendlineKind,
    /// The coefficients, the constant term first:
    ///
    /// - linear `[b, m]` for `y = m*x + b`;
    /// - polynomial `[c0, c1, ..., cn]` for `y = c0 + c1*x + ... + cn*x^n`;
    /// - exponential `[a, b]` for `y = a*e^(b*x)`;
    /// - logarithmic `[b, a]` for `y = a*ln(x) + b`;
    /// - power `[a, b]` for `y = a*x^b`;
    /// - empty for a moving average.
    pub coefficients: Vec<f64>,
    /// R squared; `None` for a moving average, which has none.
    pub r_squared: Option<f64>,
    /// The line as points `(x, y)` in the series' own units: from the first
    /// x less `backward` to the last plus `forward` for a fitted curve, one
    /// point per window for a moving average.
    pub points: Vec<(f64, f64)>,
}

/// A stretch of a label's text, raised or not: Excel writes the powers of an
/// equation as superscript.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EquationRun {
    /// The text.
    pub text: String,
    /// Whether it is set as superscript.
    pub superscript: bool,
}

impl Trendline {
    /// Fits the line to a series' points `(x, y)`.
    ///
    /// On a scatter or bubble chart x is the point's x value; on the others
    /// it is the category number, 1 for the first. Points that are not finite
    /// are left out. `None` when the curve cannot be fitted: too few points,
    /// a logarithm of zero or less (a logarithmic or power line needs x above
    /// zero, an exponential or power one y above zero), or a moving average
    /// longer than the series.
    #[must_use]
    pub fn fit(&self, points: &[(f64, f64)]) -> Option<TrendFit> {
        let points: Vec<(f64, f64)> = points
            .iter()
            .copied()
            .filter(|(x, y)| x.is_finite() && y.is_finite())
            .collect();
        if let TrendlineKind::MovingAverage(period) = self.kind {
            return moving_average(&points, period);
        }
        let (coefficients, r_squared) = regression(self.kind, &points, self.intercept)?;
        let mut fit = TrendFit {
            kind: self.kind,
            coefficients,
            r_squared: Some(r_squared),
            points: Vec::new(),
        };
        let low = points.iter().map(|p| p.0).fold(f64::INFINITY, f64::min);
        let high = points.iter().map(|p| p.0).fold(f64::NEG_INFINITY, f64::max);
        let reach = |v: Option<f64>| v.filter(|v| v.is_finite()).unwrap_or(0.0).max(0.0);
        let mut from = low - reach(self.backward);
        let to = high + reach(self.forward);
        // A logarithm has nothing to show at zero or below.
        if matches!(self.kind, TrendlineKind::Logarithmic | TrendlineKind::Power) && from <= 0.0 {
            from = low;
        }
        let steps = if self.kind == TrendlineKind::Linear {
            1
        } else {
            SAMPLES
        };
        fit.points = (0..=steps)
            .filter_map(|i| {
                let x = from + (to - from) * f64::from(i) / f64::from(steps);
                Some((x, fit.value_at(x)?))
            })
            .collect();
        Some(fit)
    }
}

impl TrendFit {
    /// The fitted curve at `x`; `None` for a moving average, and where the
    /// curve has no finite value.
    #[must_use]
    pub fn value_at(&self, x: f64) -> Option<f64> {
        let c = &self.coefficients;
        let y = match self.kind {
            TrendlineKind::Linear | TrendlineKind::Polynomial(_) => {
                c.iter().rev().fold(0.0, |total, k| total * x + k)
            }
            TrendlineKind::Exponential => c.first()? * (c.get(1)? * x).exp(),
            TrendlineKind::Logarithmic => c.first()? + c.get(1)? * x.ln(),
            TrendlineKind::Power => c.first()? * x.powf(*c.get(1)?),
            TrendlineKind::MovingAverage(_) => return None,
        };
        y.is_finite().then_some(y)
    }

    /// The equation as the label shows it, `y = 2.5x + 1`, in runs that say
    /// which part is raised; empty for a moving average.
    ///
    /// Numbers are shown as Excel's label shows them in its default format:
    /// in six characters at most, `17.871`, `0.0743`, `3E-05`.
    #[must_use]
    pub fn equation(&self) -> Vec<EquationRun> {
        // ponytail: the label's own number format (`c:trendlineLbl/c:numFmt`)
        // is not applied; read it from `Trendline::source` if it matters.
        let mut out = Equation::default();
        let c = &self.coefficients;
        let at = |i: usize| c.get(i).copied().unwrap_or(0.0);
        match self.kind {
            TrendlineKind::MovingAverage(_) => return Vec::new(),
            TrendlineKind::Linear => {
                out.terms(&[(at(1), &[("x", false)]), (at(0), &[])]);
            }
            TrendlineKind::Polynomial(_) => {
                let powers: Vec<String> = (0..c.len()).map(|k| k.to_string()).collect();
                let terms: Vec<(f64, Vec<(&str, bool)>)> = (0..c.len())
                    .rev()
                    .map(|k| {
                        let body = match k {
                            0 => Vec::new(),
                            1 => vec![("x", false)],
                            _ => vec![("x", false), (powers[k].as_str(), true)],
                        };
                        (at(k), body)
                    })
                    .collect();
                let terms: Vec<(f64, &[(&str, bool)])> =
                    terms.iter().map(|(k, b)| (*k, b.as_slice())).collect();
                out.terms(&terms);
            }
            TrendlineKind::Logarithmic => {
                out.terms(&[(at(1), &[("ln(x)", false)]), (at(0), &[])]);
            }
            TrendlineKind::Exponential => {
                let power = format!("{}x", short(at(1)));
                out.terms(&[(at(0), &[("e", false), (&power, true)])]);
            }
            TrendlineKind::Power => {
                let power = short(at(1));
                out.terms(&[(at(0), &[("x", false), (&power, true)])]);
            }
        }
        out.0
    }

    /// The R squared line of the label, `R² = 0.9898`; `None` for a moving
    /// average.
    #[must_use]
    pub fn r_squared_text(&self) -> Option<String> {
        self.r_squared.map(|r| format!("R\u{b2} = {}", short(r)))
    }
}

/// The runs of an equation as it is built.
#[derive(Default)]
struct Equation(Vec<EquationRun>);

impl Equation {
    fn push(&mut self, text: &str, superscript: bool) {
        match self.0.last_mut() {
            Some(last) if last.superscript == superscript => last.text.push_str(text),
            _ => self.0.push(EquationRun {
                text: text.to_owned(),
                superscript,
            }),
        }
    }

    /// `y = ` and the terms joined by their signs; a term whose coefficient
    /// is zero is left out, as Excel leaves out a pinned zero intercept.
    fn terms(&mut self, terms: &[(f64, &[(&str, bool)])]) {
        self.push("y = ", false);
        let mut first = true;
        for (coefficient, body) in terms {
            if *coefficient == 0.0 {
                continue;
            }
            let sign = match (first, *coefficient < 0.0) {
                (true, true) => "-",
                (true, false) => "",
                (false, true) => " - ",
                (false, false) => " + ",
            };
            self.push(sign, false);
            self.push(&short(coefficient.abs()), false);
            for (text, raised) in *body {
                self.push(text, *raised);
            }
            first = false;
        }
        if first {
            self.push("0", false);
        }
    }
}

/// A number in Excel's General format squeezed into six characters, the sign
/// aside: as many decimals as fit, then scientific with a whole mantissa.
fn short(value: f64) -> String {
    const WIDTH: usize = 6;
    if value == 0.0 || !value.is_finite() {
        return "0".to_owned();
    }
    let sign = if value < 0.0 { "-" } else { "" };
    let a = value.abs();
    let whole = if a >= 1.0 {
        format!("{:.0}", a.trunc()).len()
    } else {
        1
    };
    if whole <= WIDTH {
        let decimals = WIDTH.saturating_sub(whole + 1);
        let mut text = format!("{a:.decimals$}");
        if text.contains('.') {
            text = text.trim_end_matches('0').trim_end_matches('.').to_owned();
        }
        // Rounded to nothing, or up past the width: scientific instead.
        if text != "0" && text.len() <= WIDTH {
            return format!("{sign}{text}");
        }
    }
    let text = format!("{a:.0e}");
    let (mantissa, exponent) = text.split_once('e').unwrap_or((&text, "0"));
    let exponent: i32 = exponent.parse().unwrap_or(0);
    let mark = if exponent < 0 { '-' } else { '+' };
    format!("{sign}{mantissa}E{mark}{:02}", exponent.unsigned_abs())
}

/// Where one error bar starts and stops, in the units of the values it
/// stands on.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ErrorBarEnds {
    /// The point's index in the series.
    pub index: u32,
    /// The low end: below or left of the point.
    pub low: f64,
    /// The high end: above or right of it.
    pub high: f64,
}

impl ErrorBars {
    /// Where the bar of each point ends, for the series' values in the bars'
    /// direction: `(index, value)` as [`DataSource::Numbers`] holds them, the
    /// y values or, for bars along x, the x values.
    ///
    /// As Excel draws them: a fixed value or a percentage of the point's
    /// value either side of the point; the standard error of the series
    /// (its sample standard deviation over the square root of the count)
    /// either side of each point; `value` standard deviations either side of
    /// the series' mean, so every bar of the series stands at the same
    /// place; custom amounts from [`ErrorBars::plus`] and
    /// [`ErrorBars::minus`] by point, one amount for all when the source
    /// holds one value, and none where it holds nothing. A one-sided bar
    /// has its other end at the point (or the mean).
    #[must_use]
    pub fn ends(&self, values: &[(u32, f64)]) -> Vec<ErrorBarEnds> {
        // ponytail: the standard error follows the statistics, SD/sqrt(n);
        // Microsoft's page prints a sum of squares instead, and no Excel
        // file has settled which one Excel draws.
        let values: Vec<(u32, f64)> = values
            .iter()
            .copied()
            .filter(|(_, v)| v.is_finite())
            .collect();
        #[expect(
            clippy::cast_precision_loss,
            reason = "a point count a chart could hold"
        )]
        let count = values.len() as f64;
        let mean = values.iter().map(|p| p.1).sum::<f64>() / count;
        let deviation = if values.len() > 1 {
            (values.iter().map(|p| (p.1 - mean).powi(2)).sum::<f64>() / (count - 1.0)).sqrt()
        } else {
            0.0
        };
        let amount = |default: f64| self.value.unwrap_or(default).abs();
        values
            .iter()
            .map(|&(index, value)| {
                let (center, minus, plus) = match self.value_type {
                    ErrorValueType::FixedValue => (value, amount(1.0), amount(1.0)),
                    ErrorValueType::Percentage => {
                        let a = value.abs() * amount(5.0) / 100.0;
                        (value, a, a)
                    }
                    ErrorValueType::StandardDeviation => {
                        let a = deviation * amount(1.0);
                        (mean, a, a)
                    }
                    ErrorValueType::StandardError => {
                        let a = deviation / count.sqrt();
                        (value, a, a)
                    }
                    ErrorValueType::Custom => (
                        value,
                        custom(self.minus.as_ref(), index),
                        custom(self.plus.as_ref(), index),
                    ),
                };
                let minus = if self.bar_type == ErrorBarType::Plus {
                    0.0
                } else {
                    minus
                };
                let plus = if self.bar_type == ErrorBarType::Minus {
                    0.0
                } else {
                    plus
                };
                ErrorBarEnds {
                    index,
                    low: center - minus,
                    high: center + plus,
                }
            })
            .collect()
    }
}

/// A custom error amount for a point: the source's value at its index, or
/// its one value for every point. A negative amount is taken as its size.
fn custom(source: Option<&DataSource>, index: u32) -> f64 {
    let Some(DataSource::Numbers { points, count, .. }) = source else {
        return 0.0;
    };
    let one = points.len() == 1 && count.is_none_or(|c| c <= 1);
    points
        .iter()
        .find(|p| p.0 == index || one)
        .map_or(0.0, |p| p.1.abs())
}

/// The coefficients (constant first, as [`TrendFit::coefficients`] holds
/// them) and R squared of a fitted curve.
fn regression(
    kind: TrendlineKind,
    points: &[(f64, f64)],
    intercept: Option<f64>,
) -> Option<(Vec<f64>, f64)> {
    let ln = |v: f64| (v > 0.0).then(|| v.ln());
    // Each curve straightened: the predictors of a point and its target.
    let mut rows = Vec::with_capacity(points.len());
    let mut ys = Vec::with_capacity(points.len());
    for &(x, y) in points {
        let (row, target) = match kind {
            TrendlineKind::Linear => (vec![x], y),
            TrendlineKind::Polynomial(order) => {
                let order = i32::from(order.clamp(2, 6));
                ((1..=order).map(|k| x.powi(k)).collect(), y)
            }
            TrendlineKind::Exponential => (vec![x], ln(y)?),
            TrendlineKind::Logarithmic => (vec![ln(x)?], y),
            TrendlineKind::Power => (vec![ln(x)?], ln(y)?),
            TrendlineKind::MovingAverage(_) => return None,
        };
        rows.push(row);
        ys.push(target);
    }
    // Only these three let the intercept be set; it is the value at x = 0,
    // which for the exponential is `a`, so its logarithm on the straight line.
    let pinned = match kind {
        TrendlineKind::Linear | TrendlineKind::Polynomial(_) => intercept,
        TrendlineKind::Exponential => match intercept {
            Some(a) => Some(ln(a)?),
            None => None,
        },
        _ => None,
    }
    .filter(|v| v.is_finite());
    let (constant, slopes, r_squared) = least_squares(&rows, &ys, pinned)?;
    let mut coefficients = vec![constant];
    coefficients.extend(slopes);
    if matches!(kind, TrendlineKind::Exponential | TrendlineKind::Power) {
        coefficients[0] = coefficients[0].exp();
    }
    coefficients
        .iter()
        .all(|c| c.is_finite())
        .then_some((coefficients, r_squared))
}

/// Fits `y` over the predictor rows, with the constant fitted or pinned:
/// the constant, the slopes and R squared.
fn least_squares(
    rows: &[Vec<f64>],
    ys: &[f64],
    pinned: Option<f64>,
) -> Option<(f64, Vec<f64>, f64)> {
    let predictors = rows.first()?.len();
    let fitted = pinned.is_none();
    let width = predictors + usize::from(fitted);
    // Fewer points than coefficients leave a singular system, which rounding
    // can hide from the pivot test.
    if rows.len() < width {
        return None;
    }
    let shift = pinned.unwrap_or(0.0);
    let design = |row: &[f64]| -> Vec<f64> {
        let mut line = Vec::with_capacity(width);
        if fitted {
            line.push(1.0);
        }
        line.extend_from_slice(row);
        line
    };
    let mut normal = vec![vec![0.0; width]; width];
    let mut right = vec![0.0; width];
    for (row, y) in rows.iter().zip(ys) {
        let line = design(row);
        for i in 0..width {
            right[i] += line[i] * (y - shift);
            for j in 0..width {
                normal[i][j] += line[i] * line[j];
            }
        }
    }
    let inverse = invert_matrix(&normal)?;
    let solved: Vec<f64> = inverse
        .iter()
        .map(|row| row.iter().zip(&right).map(|(a, b)| a * b).sum())
        .collect();
    let predict = |row: &[f64]| -> f64 {
        shift
            + design(row)
                .iter()
                .zip(&solved)
                .map(|(v, c)| v * c)
                .sum::<f64>()
    };
    let residual: f64 = rows
        .iter()
        .zip(ys)
        .map(|(row, y)| (y - predict(row)).powi(2))
        .sum();
    #[expect(
        clippy::cast_precision_loss,
        reason = "a point count a chart could hold"
    )]
    let mean = ys.iter().sum::<f64>() / ys.len() as f64;
    let total: f64 = ys
        .iter()
        .map(|y| if fitted { y - mean } else { y - shift })
        .map(|d| d * d)
        .sum();
    let r_squared = if total == 0.0 {
        1.0
    } else {
        1.0 - residual / total
    };
    let (constant, slopes) = if fitted {
        (solved[0], solved[1..].to_vec())
    } else {
        (shift, solved)
    };
    Some((constant, slopes, r_squared))
}

/// The mean of each `period` points in a row, at the x of the last of them.
fn moving_average(points: &[(f64, f64)], period: u32) -> Option<TrendFit> {
    let period = usize::try_from(period.max(2)).ok()?;
    if points.len() < period {
        return None;
    }
    #[expect(
        clippy::cast_precision_loss,
        reason = "a period no longer than the series"
    )]
    let size = period as f64;
    let points = points
        .windows(period)
        .filter_map(|w| Some((w.last()?.0, w.iter().map(|p| p.1).sum::<f64>() / size)))
        .collect();
    Some(TrendFit {
        kind: TrendlineKind::MovingAverage(u32::try_from(period).ok()?),
        coefficients: Vec::new(),
        r_squared: None,
        points,
    })
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]

    use super::{EquationRun, ErrorBarEnds, TrendFit, short};
    use crate::model::chart::{
        DataSource, ErrorBarType, ErrorBars, ErrorValueType, Trendline, TrendlineKind,
    };

    fn line(kind: TrendlineKind) -> Trendline {
        Trendline {
            kind,
            ..Trendline::default()
        }
    }

    fn fit(kind: TrendlineKind, points: &[(f64, f64)]) -> TrendFit {
        line(kind).fit(points).unwrap()
    }

    fn close(a: f64, b: f64) -> bool {
        (a - b).abs() <= 1e-9 * b.abs().max(1.0)
    }

    #[track_caller]
    fn assert_close(got: &[f64], want: &[f64]) {
        assert_eq!(got.len(), want.len(), "{got:?} against {want:?}");
        for (g, w) in got.iter().zip(want) {
            assert!(close(*g, *w), "{got:?} against {want:?}");
        }
    }

    fn text(runs: &[EquationRun]) -> String {
        runs.iter()
            .map(|r| {
                if r.superscript {
                    format!("^{}", r.text)
                } else {
                    r.text.clone()
                }
            })
            .collect()
    }

    type Case = (TrendlineKind, fn(f64) -> f64, &'static [f64]);

    #[test]
    fn exact_curves_come_back_with_their_coefficients() {
        let xs = [1.0, 2.0, 3.0, 4.0];
        let on = |f: fn(f64) -> f64| xs.iter().map(|&x| (x, f(x))).collect::<Vec<_>>();
        let cases: [Case; 5] = [
            (TrendlineKind::Linear, |x| 2.0 * x + 1.0, &[1.0, 2.0]),
            (
                TrendlineKind::Polynomial(2),
                |x| 0.5 * x * x - 2.0 * x + 3.0,
                &[3.0, -2.0, 0.5],
            ),
            (
                TrendlineKind::Exponential,
                |x| 1.5 * (0.3 * x).exp(),
                &[1.5, 0.3],
            ),
            (
                TrendlineKind::Logarithmic,
                |x| 3.0 * x.ln() + 1.0,
                &[1.0, 3.0],
            ),
            (TrendlineKind::Power, |x| 2.0 * x.powf(1.5), &[2.0, 1.5]),
        ];
        for (kind, curve, want) in cases {
            let got = fit(kind, &on(curve));
            assert_close(&got.coefficients, want);
            assert!(close(got.r_squared.unwrap(), 1.0), "{kind:?}");
            for &(x, y) in &got.points {
                assert!(close(y, curve(x)), "{kind:?} at {x}");
            }
        }
    }

    #[test]
    fn the_line_reaches_forward_and_back() {
        let mut trend = line(TrendlineKind::Linear);
        trend.forward = Some(2.0);
        trend.backward = Some(0.5);
        let got = trend.fit(&[(1.0, 3.0), (2.0, 5.0), (3.0, 7.0)]).unwrap();
        let ends: Vec<f64> = got.points.iter().flat_map(|&(x, y)| [x, y]).collect();
        assert_close(&ends, &[0.5, 2.0, 5.0, 11.0]);
        // A logarithm stops at the first point rather than run below zero.
        let mut trend = line(TrendlineKind::Logarithmic);
        trend.backward = Some(5.0);
        let got = trend.fit(&[(1.0, 1.0), (2.0, 2.0), (4.0, 3.0)]).unwrap();
        assert!(close(got.points[0].0, 1.0));
        assert_eq!(got.points.len(), 101);
    }

    #[test]
    fn curves_that_cannot_be_fitted_are_refused() {
        let trend = |kind| line(kind).fit(&[(1.0, 1.0), (2.0, -1.0), (3.0, 2.0)]);
        assert_eq!(trend(TrendlineKind::Exponential), None);
        assert_eq!(trend(TrendlineKind::Power), None);
        assert_eq!(
            line(TrendlineKind::Logarithmic).fit(&[(0.0, 1.0), (1.0, 2.0)]),
            None
        );
        // Three coefficients need three points.
        assert_eq!(
            line(TrendlineKind::Polynomial(2)).fit(&[(1.0, 1.0), (2.0, 2.0)]),
            None
        );
        assert_eq!(line(TrendlineKind::Linear).fit(&[]), None);
        assert_eq!(
            line(TrendlineKind::MovingAverage(3)).fit(&[(1.0, 1.0)]),
            None
        );
    }

    #[test]
    fn a_moving_average_is_the_mean_of_its_window() {
        let points = [(1.0, 1.0), (2.0, 3.0), (3.0, 5.0), (4.0, 10.0)];
        let got = fit(TrendlineKind::MovingAverage(2), &points);
        assert_eq!(got.points, [(2.0, 2.0), (3.0, 4.0), (4.0, 7.5)]);
        assert_eq!(got.r_squared, None);
        assert_eq!(got.equation(), []);
        assert_eq!(got.r_squared_text(), None);
    }

    #[test]
    fn numbers_are_squeezed_as_the_label_shows_them() {
        let cases = [
            (17.871_234, "17.871"),
            (0.074_31, "0.0743"),
            (2.054_51, "2.0545"),
            (0.000_03, "3E-05"),
            (0.000_024, "2E-05"),
            (123_456.7, "123457"),
            (1_234_567.0, "1E+06"),
            (-0.5, "-0.5"),
            (9.999_99, "10"),
            (2.0, "2"),
        ];
        for (value, want) in cases {
            assert_eq!(short(value), want, "{value}");
        }
    }

    #[test]
    fn equations_read_as_excel_writes_them() {
        let poly = TrendFit {
            kind: TrendlineKind::Polynomial(3),
            coefficients: vec![1.0, -2.0, 0.0, 0.5],
            r_squared: Some(0.989_77),
            points: Vec::new(),
        };
        assert_eq!(text(&poly.equation()), "y = 0.5x^3 - 2x + 1");
        assert_eq!(poly.r_squared_text().unwrap(), "R\u{b2} = 0.9898");
        let exp = TrendFit {
            kind: TrendlineKind::Exponential,
            coefficients: vec![1.5, -0.3],
            ..poly.clone()
        };
        assert_eq!(text(&exp.equation()), "y = 1.5e^-0.3x");
        let power = TrendFit {
            kind: TrendlineKind::Power,
            coefficients: vec![-2.0, 1.5],
            ..poly.clone()
        };
        assert_eq!(text(&power.equation()), "y = -2x^1.5");
        let log = TrendFit {
            kind: TrendlineKind::Logarithmic,
            coefficients: vec![-1.0, 3.0],
            ..poly
        };
        assert_eq!(text(&log.equation()), "y = 3ln(x) - 1");
        // Through the origin the intercept is left out.
        let pinned = line(TrendlineKind::Linear).fit(&[(1.0, 2.0), (2.0, 4.0)]);
        let mut through = line(TrendlineKind::Linear);
        through.intercept = Some(0.0);
        let through = through.fit(&[(1.0, 2.0), (2.0, 4.0)]).unwrap();
        assert_eq!(text(&through.equation()), "y = 2x");
        assert!(pinned.is_some());
    }

    fn bars(value_type: ErrorValueType, value: Option<f64>) -> ErrorBars {
        ErrorBars {
            value_type,
            value,
            ..ErrorBars::default()
        }
    }

    fn spans(bars: &ErrorBars, values: &[(u32, f64)]) -> Vec<(f64, f64)> {
        bars.ends(values).iter().map(|e| (e.low, e.high)).collect()
    }

    #[test]
    fn error_bars_end_where_excel_draws_them() {
        let values = [(0, 2.0), (1, 4.0), (2, -6.0)];
        let fixed = bars(ErrorValueType::FixedValue, Some(1.5));
        assert_eq!(
            spans(&fixed, &values),
            [(0.5, 3.5), (2.5, 5.5), (-7.5, -4.5)]
        );
        let percent = bars(ErrorValueType::Percentage, Some(50.0));
        assert_eq!(
            spans(&percent, &values),
            [(1.0, 3.0), (2.0, 6.0), (-9.0, -3.0)]
        );
        // The sample deviation of 2, 4, 9 is sqrt(13); the bars stand at the
        // mean, 5.
        let values = [(0, 2.0), (1, 4.0), (2, 9.0)];
        let sd = 13.0_f64.sqrt();
        let deviation = bars(ErrorValueType::StandardDeviation, Some(2.0));
        for e in deviation.ends(&values) {
            assert!((e.low - (5.0 - 2.0 * sd)).abs() < 1e-12);
            assert!((e.high - (5.0 + 2.0 * sd)).abs() < 1e-12);
        }
        let error = bars(ErrorValueType::StandardError, None);
        let se = sd / 3.0_f64.sqrt();
        let got = error.ends(&values);
        assert!((got[2].low - (9.0 - se)).abs() < 1e-12);
        assert!((got[2].high - (9.0 + se)).abs() < 1e-12);
        // One-sided bars keep their other end at the point.
        let mut up = bars(ErrorValueType::FixedValue, None);
        up.bar_type = ErrorBarType::Plus;
        assert_eq!(spans(&up, &[(0, 2.0)]), [(2.0, 3.0)]);
    }

    #[test]
    fn custom_error_bars_read_their_points() {
        let mut custom = bars(ErrorValueType::Custom, None);
        // One value for every point above; below, by index with gaps.
        custom.plus = Some(DataSource::Numbers {
            formula: None,
            format_code: None,
            count: Some(1),
            points: vec![(0, 1.0)],
        });
        custom.minus = Some(DataSource::Numbers {
            formula: Some("S!$G$2:$G$4".into()),
            format_code: None,
            count: Some(3),
            points: vec![(1, -2.0)],
        });
        let got = custom.ends(&[(0, 10.0), (1, 20.0), (2, f64::NAN), (3, 30.0)]);
        assert_eq!(
            got,
            [
                ErrorBarEnds {
                    index: 0,
                    low: 10.0,
                    high: 11.0
                },
                ErrorBarEnds {
                    index: 1,
                    low: 18.0,
                    high: 21.0
                },
                ErrorBarEnds {
                    index: 3,
                    low: 30.0,
                    high: 31.0
                },
            ]
        );
    }

    /// The same fits through the engine's `LINEST` and `LOGEST`.
    #[cfg(feature = "formulas")]
    #[test]
    fn fits_agree_with_the_regression_functions() {
        use crate::coordinate::CellRef;
        use crate::formula::eval::{Engine, Origin};
        use crate::formula::value::Value;
        use crate::model::{Spreadsheet, Worksheet};

        let mut book = Spreadsheet::empty();
        book.add_sheet(Worksheet::new("S").unwrap()).unwrap();
        let mut engine = Engine::new(&book);
        let origin = Origin::new(0, CellRef::parse("Z1").unwrap());
        let mut number = |formula: &str| match engine.eval(origin, formula) {
            Value::Number(n) => n,
            other => panic!("{formula}: {other:?}"),
        };

        let xs = [2.0, 4.0, 7.0, 8.0];
        let ys = [1.0, 2.0, 3.0, 5.0];
        let points: Vec<(f64, f64)> = xs.iter().copied().zip(ys).collect();

        let linear = fit(TrendlineKind::Linear, &points);
        let stats = "LINEST({1;2;3;5},{2;4;7;8},TRUE,TRUE)";
        assert_close(
            &[
                linear.coefficients[0],
                linear.coefficients[1],
                linear.r_squared.unwrap(),
            ],
            &[
                number(&format!("INDEX({stats},1,2)")),
                number(&format!("INDEX({stats},1,1)")),
                number(&format!("INDEX({stats},3,1)")),
            ],
        );

        let mut pinned = line(TrendlineKind::Linear);
        pinned.intercept = Some(0.0);
        let pinned = pinned.fit(&points).unwrap();
        let stats = "LINEST({1;2;3;5},{2;4;7;8},FALSE,TRUE)";
        assert_close(
            &[pinned.coefficients[1], pinned.r_squared.unwrap()],
            &[
                number(&format!("INDEX({stats},1,1)")),
                number(&format!("INDEX({stats},3,1)")),
            ],
        );

        let poly = fit(TrendlineKind::Polynomial(2), &points);
        let stats = "LINEST({1;2;3;5},{2,4;4,16;7,49;8,64},TRUE,TRUE)";
        assert_close(
            &[
                poly.coefficients[0],
                poly.coefficients[1],
                poly.coefficients[2],
                poly.r_squared.unwrap(),
            ],
            &[
                number(&format!("INDEX({stats},1,3)")),
                number(&format!("INDEX({stats},1,2)")),
                number(&format!("INDEX({stats},1,1)")),
                number(&format!("INDEX({stats},3,1)")),
            ],
        );

        // LOGEST fits y = b*m^x, which is a*e^(k*x) with a = b and k = ln(m).
        let exp = fit(TrendlineKind::Exponential, &points);
        let stats = "LOGEST({1;2;3;5},{2;4;7;8},TRUE,TRUE)";
        assert_close(
            &[
                exp.coefficients[0],
                exp.coefficients[1],
                exp.r_squared.unwrap(),
            ],
            &[
                number(&format!("INDEX({stats},1,2)")),
                number(&format!("LN(INDEX({stats},1,1))")),
                number(&format!("INDEX({stats},3,1)")),
            ],
        );
        // TREND and GROWTH predict what the line and the curve draw.
        assert!(close(
            linear.value_at(10.0).unwrap(),
            number("INDEX(TREND({1;2;3;5},{2;4;7;8},{10}),1,1)")
        ));
        assert!(close(
            exp.value_at(10.0).unwrap(),
            number("INDEX(GROWTH({1;2;3;5},{2;4;7;8},{10}),1,1)")
        ));
    }
}
