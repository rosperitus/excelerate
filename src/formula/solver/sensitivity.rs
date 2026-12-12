//! The Sensitivity report of a linear model: what Excel's Solver prints when
//! Simplex LP finds an optimum, read off the final simplex tableau.
//!
//! For each variable cell: its reduced cost and how far its objective
//! coefficient may move before the solution changes. For each constraint:
//! its shadow price, the change in the objective per unit added to its right
//! side, and how far that side may move before the shadow price stops
//! holding. A model with integer constraints has none, as in Excel: the
//! numbers describe a vertex of the relaxation, not of the integer model.

use crate::coordinate::CellRef;

/// Excel's Sensitivity report: one line per variable cell and one per
/// constraint that is not a constant bound on a variable cell.
///
/// A limit that does not exist is `f64::INFINITY` (Excel prints `1E+30`).
#[derive(Debug, Clone, PartialEq)]
pub struct Sensitivity {
    /// The variable cells, in the order the model names them.
    pub variables: Vec<VariableSensitivity>,
    /// The constraints, one per cell of a constraint's left side. A constant
    /// bound on a variable cell (`B2 <= 10`) is not here: its price shows as
    /// the variable's reduced cost, as in Excel.
    pub constraints: Vec<ConstraintSensitivity>,
}

/// One variable cell of a [`Sensitivity`] report.
#[derive(Debug, Clone, PartialEq)]
pub struct VariableSensitivity {
    /// The cell.
    pub cell: CellRef,
    /// Its value at the solution.
    pub value: f64,
    /// How the objective moves per unit the variable is pushed off its value:
    /// zero for a variable strictly between its bounds.
    pub reduced_cost: f64,
    /// Its coefficient in the objective.
    pub coefficient: f64,
    /// How much the coefficient may rise with the solution unchanged.
    pub allowable_increase: f64,
    /// How much it may fall.
    pub allowable_decrease: f64,
}

/// One constraint cell of a [`Sensitivity`] report.
#[derive(Debug, Clone, PartialEq)]
pub struct ConstraintSensitivity {
    /// The left side's cell.
    pub cell: CellRef,
    /// Its value at the solution.
    pub value: f64,
    /// How the objective moves per unit added to the right side.
    pub shadow_price: f64,
    /// The right side's value.
    pub right_side: f64,
    /// How much the right side may rise with the shadow price holding.
    pub allowable_increase: f64,
    /// How much it may fall.
    pub allowable_decrease: f64,
}

/// The duals of a minimisation `c . x` over `rows`, as the final tableau
/// gives them, each for the problem in the form it was handed to the simplex.
#[derive(Debug, Clone)]
pub(super) struct LpDuals {
    /// Per row: the change in the minimum per unit added to its right side.
    pub row_dual: Vec<f64>,
    /// Per row: how far its right side may rise and fall, basis unchanged.
    pub rhs_range: Vec<(f64, f64)>,
    /// Per variable: how far its cost may rise and fall, basis unchanged.
    pub cost_range: Vec<(f64, f64)>,
}

/// The final tableau of [`super::solve_lp`] and how its columns map back.
pub(super) struct Tableau<'a> {
    pub t: &'a [Vec<f64>],
    pub basis: &'a [usize],
    /// Reduced costs of the minimisation; the last entry is the objective.
    pub obj: &'a [f64],
    /// Per column of the structural part: the variable and the sign it
    /// enters with (`x = offset + sign * y`).
    pub cols: &'a [(usize, f64)],
    /// Per row given to the simplex: the column holding `+e_i` at the start
    /// (a slack for `<=`, an artificial otherwise), and whether the row was
    /// negated to make its right side non-negative.
    pub unit: &'a [usize],
    pub negated: &'a [bool],
    /// Where the artificial columns start; they end at the right side.
    pub first_artificial: usize,
}

const EPS: f64 = 1e-9;

impl Tableau<'_> {
    /// The duals of the first `rows` rows, and the ranges of the `vars`
    /// variables' costs.
    pub(super) fn duals(&self, rows: usize, vars: usize) -> LpDuals {
        let width = self.obj.len() - 1;
        let is_art = |j: usize| j >= self.first_artificial && j < width;
        let row_dual = (0..rows)
            .map(|i| {
                // obj_j = c_j - pi . A_j, and the unit column has c = 0.
                let pi = -self.obj[self.unit[i]];
                if self.negated[i] { -pi } else { pi }
            })
            .collect();

        // b moves by delta: the basic values by delta * (B^-1 e_i), which is
        // the unit column as the tableau holds it now.
        let rhs_range = (0..rows)
            .map(|i| {
                let sign = if self.negated[i] { -1.0 } else { 1.0 };
                let steps = self
                    .t
                    .iter()
                    .zip(self.basis)
                    .filter(|&(_, &b)| !is_art(b))
                    .map(|(row, _)| (row[width].max(0.0), sign * row[self.unit[i]]));
                limits(steps)
            })
            .collect();

        let basic_row: Vec<Option<usize>> = {
            let mut at = vec![None; width];
            for (r, &b) in self.basis.iter().enumerate() {
                at[b] = Some(r);
            }
            at
        };
        let cost_range = (0..vars)
            .map(|var| {
                let own: Vec<(usize, f64)> = self
                    .cols
                    .iter()
                    .enumerate()
                    .filter(|(_, (v, _))| *v == var)
                    .map(|(k, (_, sign))| (k, *sign))
                    .collect();
                // The cost of x moving by delta moves every reduced cost of a
                // nonbasic column j by delta * g_j; optimality wants them all
                // to stay non-negative.
                let steps = (0..width)
                    .filter(|&j| !is_art(j) && basic_row[j].is_none())
                    .map(|j| {
                        let own_cost = own.iter().find(|(k, _)| *k == j).map_or(0.0, |(_, s)| *s);
                        let through_basis: f64 = own
                            .iter()
                            .filter_map(|&(k, s)| basic_row[k].map(|r| s * self.t[r][j]))
                            .sum();
                        (self.obj[j].max(0.0), own_cost - through_basis)
                    });
                limits(steps)
            })
            .collect();
        LpDuals {
            row_dual,
            rhs_range,
            cost_range,
        }
    }
}

/// How far `delta` may rise and fall while every `value + delta * rate`
/// stays non-negative.
fn limits(steps: impl Iterator<Item = (f64, f64)>) -> (f64, f64) {
    let (mut up, mut down) = (f64::INFINITY, f64::INFINITY);
    for (value, rate) in steps {
        if rate < -EPS {
            up = up.min(value / -rate);
        } else if rate > EPS {
            down = down.min(value / rate);
        }
    }
    (up, down)
}
