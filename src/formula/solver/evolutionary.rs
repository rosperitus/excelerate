//! Evolutionary, Excel's Solver method for models that are not smooth:
//! `IF`, `ABS`, lookups, steps. A population of points inside the variables'
//! bounds breeds and mutates; a child takes the place of the worst member when
//! it beats it. It finds a good point, never proves one best, so a solve by it
//! ends `Feasible` at most, as Excel's ends "Solver cannot improve the current
//! solution".
//!
//! A point that meets every constraint beats one that does not; of two that
//! do not, the one violating less wins; of two that do, the better objective
//! (Deb's feasibility rules), so no penalty weight needs tuning per model.

use super::{Evaluator, Outcome, PRECISION, Sense, SolverGoal, project, shape, violation};

/// Members of the population, Excel's default.
const POPULATION: usize = 100;
/// The chance of each variable of a child being mutated, Excel's default.
const MUTATION_RATE: f64 = 0.075;
/// Children in a row that may fail to improve the best point before the
/// search stops; Excel stops after thirty seconds without improvement.
// ponytail: a trial count, not a clock: the same model stops at the same place
// on every machine. A model whose trials are slow may want fewer.
const STALL: u64 = 2_000;
/// The relative change that counts as improving the best point, Excel's
/// Convergence option.
const CONVERGENCE: f64 = 1e-4;
/// The seed: a fixed one, so a solve repeats. Excel's 0 means the clock.
const SEED: u64 = 0;

/// `SplitMix64`: small, and the same sequence on every platform.
struct Rng(u64);

impl Rng {
    fn next(&mut self) -> u64 {
        self.0 = self.0.wrapping_add(0x9E37_79B9_7F4A_7C15);
        let mut z = self.0;
        z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
        z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
        z ^ (z >> 31)
    }

    /// Uniform in `[0, 1)`.
    #[allow(clippy::cast_precision_loss, reason = "53 bits fit a double exactly")]
    fn unit(&mut self) -> f64 {
        (self.next() >> 11) as f64 / (1u64 << 53) as f64
    }

    /// Uniform in `0..n`, for `n > 0`.
    #[allow(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        clippy::cast_precision_loss,
        reason = "a population index"
    )]
    fn below(&mut self, n: usize) -> usize {
        ((self.unit() * n as f64) as usize).min(n - 1)
    }
}

#[derive(Debug, Clone)]
struct Member {
    x: Vec<f64>,
    /// The objective to minimise.
    phi: f64,
    /// The worst violation of a constraint.
    violation: f64,
}

impl Member {
    const fn feasible(&self) -> bool {
        self.violation <= PRECISION
    }

    fn beats(&self, other: &Self) -> bool {
        match (self.feasible(), other.feasible()) {
            (true, false) => true,
            (false, true) => false,
            (false, false) => self.violation < other.violation,
            (true, true) => self.phi < other.phi,
        }
    }

    /// Whether it beats `other` by enough to count as progress.
    fn improves_on(&self, other: &Self) -> bool {
        if self.feasible() && other.feasible() {
            self.phi < other.phi - CONVERGENCE * (1.0 + other.phi.abs())
        } else {
            self.beats(other)
        }
    }
}

/// A child of two parents: each variable somewhere between theirs, and now
/// and then mutated, to anywhere in its bounds or a step near where it was.
fn breed(rng: &mut Rng, a: &[f64], b: &[f64], (lo, hi): (&[f64], &[f64])) -> Vec<f64> {
    let mut child: Vec<f64> = a
        .iter()
        .zip(b)
        .map(|(p, q)| rng.unit().mul_add(q - p, *p))
        .collect();
    for (j, v) in child.iter_mut().enumerate() {
        if rng.unit() < MUTATION_RATE {
            let span = hi[j] - lo[j];
            *v = if rng.unit() < 0.5 {
                rng.unit().mul_add(span, lo[j])
            } else {
                (rng.unit() - 0.5).mul_add(0.1 * span, *v)
            };
        }
    }
    child
}

/// The best point the search finds within `lo..hi`, from `x0`. Every bound
/// is finite: the caller refuses a model without them, as Excel does.
pub(super) fn evolve(
    ev: &mut Evaluator,
    x0: &[f64],
    (lo, hi): (&[f64], &[f64]),
    integer: &[bool],
    goal: SolverGoal,
) -> Outcome {
    let rows = ev.rows.clone();
    let senses: Vec<Sense> = rows.iter().map(|r| r.sense).collect();
    let mut rng = Rng(SEED ^ 0x2545_F491_4F6C_DD1D);
    let snap = |x: &mut Vec<f64>| {
        project(x, lo, hi);
        for ((v, int), (l, h)) in x.iter_mut().zip(integer).zip(lo.iter().zip(hi)) {
            if *int {
                *v = v.round().max(l.ceil()).min(h.floor());
            }
        }
    };
    let score = |ev: &mut Evaluator, x: Vec<f64>| {
        let point = ev.eval(&x)?;
        let (phi, cons) = shape(&point, &rows, goal);
        let worst = violation(&cons, &senses);
        Some(Member {
            x,
            phi: if phi.is_nan() { f64::INFINITY } else { phi },
            violation: if worst.is_nan() { f64::INFINITY } else { worst },
        })
    };

    let mut population: Vec<Member> = Vec::with_capacity(POPULATION);
    let mut start = x0.to_vec();
    snap(&mut start);
    for k in 0..POPULATION {
        let mut x = if k == 0 {
            start.clone()
        } else {
            lo.iter()
                .zip(hi)
                .map(|(l, h)| rng.unit().mul_add(h - l, *l))
                .collect()
        };
        snap(&mut x);
        match score(ev, x) {
            Some(member) => population.push(member),
            None => break,
        }
    }
    let Some(mut best) = population.first().cloned() else {
        return Outcome::Limit;
    };
    for member in &population {
        if member.beats(&best) {
            best = member.clone();
        }
    }

    let mut stalled = 0;
    while stalled < STALL && !ev.exhausted() && population.len() > 1 {
        let pick = |rng: &mut Rng| {
            let (a, b) = (rng.below(population.len()), rng.below(population.len()));
            if population[a].beats(&population[b]) {
                a
            } else {
                b
            }
        };
        let (a, b) = (pick(&mut rng), pick(&mut rng));
        let mut child = breed(&mut rng, &population[a].x, &population[b].x, (lo, hi));
        snap(&mut child);
        let Some(child) = score(ev, child) else { break };
        stalled += 1;
        if child.improves_on(&best) {
            stalled = 0;
        }
        if child.beats(&best) {
            best = child.clone();
        }
        let worst = (0..population.len())
            .reduce(|w, k| {
                if population[w].beats(&population[k]) {
                    k
                } else {
                    w
                }
            })
            .unwrap_or(0);
        if child.beats(&population[worst]) {
            population[worst] = child;
        }
    }

    if best.feasible() {
        Outcome::Solved(best.x, best.phi, false)
    } else if ev.exhausted() {
        Outcome::Limit
    } else {
        Outcome::Infeasible
    }
}
