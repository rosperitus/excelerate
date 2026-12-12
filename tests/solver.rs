//! Solver on sheet models with answers worked out by hand.

#![allow(clippy::unwrap_used, clippy::expect_used)]

use std::io::Cursor;

use excelerate::coordinate::{CellRef, Range};
use excelerate::formula::eval::recalculate;
use excelerate::formula::solver::{
    Bound, Relation, SolverConstraint, SolverGoal, SolverMethod, SolverModel, SolverStatus,
    save_model, saved_model, solve,
};
use excelerate::model::{CellValue, Spreadsheet, Worksheet};
use excelerate::progress::Options;
use excelerate::{at, reader::xlsx::read_xlsx_from, writer::xlsx::write_xlsx_to};

fn range(r: &str) -> Range {
    Range::parse(r).unwrap()
}

fn sheet(cells: &[(&str, CellValue)]) -> Spreadsheet {
    let mut book = Spreadsheet::empty();
    let mut ws = Worksheet::new("Plan").unwrap();
    for (a, v) in cells {
        ws.set(CellRef::parse(a).unwrap(), v.clone());
    }
    book.add_sheet(ws).unwrap();
    recalculate(&mut book, None, &Options::default());
    book
}

fn num(book: &Spreadsheet, a: &str) -> f64 {
    book.sheet(0)
        .unwrap()
        .get(CellRef::parse(a).unwrap())
        .unwrap()
        .value
        .as_number()
        .unwrap()
}

fn le(cells: &str, v: f64) -> SolverConstraint {
    SolverConstraint {
        cells: range(cells),
        relation: Relation::LessOrEqual,
        bound: Bound::Value(v),
    }
}

/// x in A1, y in B1; profit 3x + 5y in C1; resources in A2:A3.
fn product_mix() -> (Spreadsheet, SolverModel) {
    let book = sheet(&[
        ("A1", CellValue::Number(0.0)),
        ("B1", CellValue::Number(0.0)),
        ("C1", CellValue::formula("3*A1+5*B1")),
        ("A2", CellValue::formula("2*B1")),
        ("A3", CellValue::formula("3*A1+2*B1")),
    ]);
    let mut model = SolverModel::new(at!("C1"), SolverGoal::Max, vec![range("A1:B1")]);
    model.constraints = vec![le("A1", 4.0), le("A2", 12.0), le("A3", 18.0)];
    (book, model)
}

#[test]
fn simplex_solves_a_product_mix() {
    let (mut book, mut model) = product_mix();
    model.method = SolverMethod::SimplexLp;
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Optimal);
    assert!((num(&book, "A1") - 2.0).abs() < 1e-9 && (num(&book, "B1") - 6.0).abs() < 1e-9);
    // The workbook is recomputed with the answer kept.
    assert!((num(&book, "C1") - 36.0).abs() < 1e-9);
    assert!((solved.objective - 36.0).abs() < 1e-9);
}

#[test]
fn grg_finds_the_same_optimum() {
    let (mut book, model) = product_mix();
    let solved = solve(&mut book, 0, &model).unwrap();
    assert!(
        matches!(
            solved.status,
            SolverStatus::Optimal | SolverStatus::Feasible
        ),
        "{solved:?}"
    );
    assert!(
        (num(&book, "C1") - 36.0).abs() < 1e-3,
        "{}",
        num(&book, "C1")
    );
}

#[test]
fn a_knapsack_of_binary_choices() {
    // Values 10, 13, 7, 8 for weights 5, 6, 3, 4; capacity 10: take items 2 and 4 (21).
    let mut cells = vec![
        ("E1", CellValue::formula("SUMPRODUCT(A1:D1,A2:D2)")),
        ("E2", CellValue::formula("SUMPRODUCT(A1:D1,A3:D3)")),
    ];
    let values = [("A2", 10.0), ("B2", 13.0), ("C2", 7.0), ("D2", 8.0)];
    let weights = [("A3", 5.0), ("B3", 6.0), ("C3", 3.0), ("D3", 4.0)];
    for (a, v) in values.iter().chain(&weights) {
        cells.push((a, CellValue::Number(*v)));
    }
    let mut book = sheet(&cells);
    let mut model = SolverModel::new(at!("E1"), SolverGoal::Max, vec![range("A1:D1")]);
    model.method = SolverMethod::SimplexLp;
    model.constraints = vec![
        le("E2", 10.0),
        SolverConstraint {
            cells: range("A1:D1"),
            relation: Relation::Binary,
            bound: Bound::None,
        },
    ];
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Optimal);
    let picks: Vec<f64> = ["A1", "B1", "C1", "D1"]
        .iter()
        .map(|a| num(&book, a))
        .collect();
    assert_eq!(picks, [0.0, 1.0, 0.0, 1.0]);
    assert!((num(&book, "E1") - 21.0).abs() < 1e-9);
}

#[test]
fn grg_on_a_curved_model() {
    // The point of x + y <= 2 nearest (3, 1) is (2, 0).
    let mut book = sheet(&[
        ("A1", CellValue::Number(0.0)),
        ("B1", CellValue::Number(0.0)),
        ("C1", CellValue::formula("(A1-3)^2+(B1-1)^2")),
        ("C2", CellValue::formula("A1+B1")),
    ]);
    let mut model = SolverModel::new(at!("C1"), SolverGoal::Min, vec![range("A1:B1")]);
    model.non_negative = false;
    model.constraints = vec![le("C2", 2.0)];
    let solved = solve(&mut book, 0, &model).unwrap();
    assert!(
        matches!(
            solved.status,
            SolverStatus::Optimal | SolverStatus::Feasible
        ),
        "{solved:?}"
    );
    assert!(
        (num(&book, "A1") - 2.0).abs() < 1e-3,
        "{}",
        num(&book, "A1")
    );
    assert!(num(&book, "B1").abs() < 1e-3, "{}", num(&book, "B1"));

    // Simplex refuses a curve, and the cells go back.
    book.sheet_mut(0).unwrap().set(at!("A1"), 0.5);
    model.method = SolverMethod::SimplexLp;
    let refused = solve(&mut book, 0, &model).unwrap();
    assert_eq!(refused.status, SolverStatus::NotLinear);
    assert!((num(&book, "A1") - 0.5).abs() < f64::EPSILON);
}

#[test]
fn value_of_infeasible_and_errors() {
    let (mut book, mut model) = product_mix();
    model.method = SolverMethod::SimplexLp;
    model.goal = SolverGoal::Value(20.0);
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Optimal);
    assert!((num(&book, "C1") - 20.0).abs() < 1e-9);

    let (mut book, mut model) = product_mix();
    model.method = SolverMethod::SimplexLp;
    model.constraints.push(SolverConstraint {
        cells: range("A1"),
        relation: Relation::GreaterOrEqual,
        bound: Bound::Value(5.0),
    });
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Infeasible);
    assert!(num(&book, "A1").abs() < f64::EPSILON);

    let (mut book, mut model) = product_mix();
    model.objective = at!("A1");
    assert!(solve(&mut book, 0, &model).is_err());
}

#[test]
fn the_model_travels_in_excel_s_names() {
    let (mut book, mut model) = product_mix();
    model.method = SolverMethod::SimplexLp;
    model.constraints.push(SolverConstraint {
        cells: range("A1:B1"),
        relation: Relation::Integer,
        bound: Bound::None,
    });
    model.constraints.push(SolverConstraint {
        cells: range("A3"),
        relation: Relation::LessOrEqual,
        bound: Bound::Cells(range("A2")),
    });
    save_model(&mut book, 0, &model);
    let opt = book
        .defined_names
        .iter()
        .find(|d| d.name == "solver_opt")
        .unwrap();
    assert_eq!(opt.formula, "Plan!$C$1");
    assert!(opt.hidden);

    let mut bytes = Vec::new();
    write_xlsx_to(&book, Cursor::new(&mut bytes)).unwrap();
    let back = read_xlsx_from(Cursor::new(bytes)).unwrap();
    let read = saved_model(&back, 0).unwrap();
    assert_eq!(read, model);
    assert_eq!(saved_model(&back, 1), None);
}

#[test]
fn running_out_of_trials_is_not_infeasible() {
    // Solvable, but one trial is not enough to linearise two variables.
    let (mut book, mut model) = product_mix();
    model.method = SolverMethod::SimplexLp;
    model.max_trials = 1;
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Limit);
}

#[test]
fn a_failed_solve_puts_the_variables_back_as_they_were() {
    let (mut book, mut model) = product_mix();
    book.sheet_mut(0).unwrap().set(at!("A1"), "start here");
    book.sheet_mut(0).unwrap().remove(at!("B1"));
    model.method = SolverMethod::SimplexLp;
    model.constraints.push(SolverConstraint {
        cells: range("A1"),
        relation: Relation::GreaterOrEqual,
        bound: Bound::Value(5.0),
    });
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Infeasible);
    let ws = book.sheet(0).unwrap();
    assert_eq!(
        ws.get(at!("A1")).map(|c| c.value.clone()),
        Some(CellValue::from("start here"))
    );
    assert!(ws.get(at!("B1")).is_none());
}

#[test]
fn a_bad_model_is_a_solver_error() {
    let (mut book, mut model) = product_mix();
    model.objective = at!("A1");
    assert!(matches!(
        solve(&mut book, 0, &model),
        Err(excelerate::Error::Solver(_))
    ));
}

#[test]
fn a_saved_model_naming_another_sheet_is_not_read_as_this_one() {
    let (mut book, model) = product_mix();
    save_model(&mut book, 0, &model);
    assert!(saved_model(&book, 0).is_some());
    let adj = book
        .defined_names
        .iter_mut()
        .find(|d| d.name == "solver_adj")
        .unwrap();
    adj.formula = "Other!$A$1:$B$1".into();
    assert_eq!(saved_model(&book, 0), None);

    let (mut book, mut model) = product_mix();
    model.constraints = vec![le("A2", 12.0)];
    save_model(&mut book, 0, &model);
    let rhs = book
        .defined_names
        .iter_mut()
        .find(|d| d.name == "solver_rhs1")
        .unwrap();
    rhs.formula = "Plan!$B$1*2".into();
    assert_eq!(saved_model(&book, 0), None);
}

#[test]
fn an_error_in_the_model_is_not_called_nonlinear() {
    let mut book = sheet(&[
        ("A1", CellValue::Number(0.0)),
        ("B1", CellValue::formula("SQRT(A1-10)")),
    ]);
    let mut model = SolverModel::new(at!("B1"), SolverGoal::Max, vec![range("A1")]);
    model.method = SolverMethod::SimplexLp;
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::ErrorValue);
}

#[test]
fn simplex_reads_the_model_inside_the_bounds() {
    // Linear inside A1 <= 4 and an error past it: starting at the bound, a
    // step outside would call the model broken.
    let mut book = sheet(&[
        ("A1", CellValue::Number(4.0)),
        ("B1", CellValue::Number(0.0)),
        ("C1", CellValue::formula("A1+B1+IF(A1>4,NA(),0)")),
    ]);
    let mut model = SolverModel::new(at!("C1"), SolverGoal::Max, vec![range("A1:B1")]);
    model.method = SolverMethod::SimplexLp;
    model.constraints = vec![le("A1", 4.0), le("B1", 2.0)];
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Optimal);
    assert!((num(&book, "C1") - 6.0).abs() < 1e-9);
}

/// Wyndor Glass (Hillier and Lieberman, Introduction to Operations Research):
/// max 3x + 5y + z, plant 1 `x <= 4`, plant 2 `2y <= 12` against a cell,
/// plant 3 `3x + 2y + 4z <= 18`. The textbook's shadow prices and ranges,
/// plus z, which stays out: reduced cost 1 - 4 * 1 = -3, and it lifts the
/// floor of x's coefficient from 0 to 0.75, where z would pay.
fn wyndor(goal: SolverGoal) -> (Spreadsheet, SolverModel) {
    let book = sheet(&[
        ("A1", CellValue::Number(0.0)),
        ("B1", CellValue::Number(0.0)),
        ("C1", CellValue::Number(0.0)),
        ("D1", CellValue::formula("3*A1+5*B1+C1")),
        ("D2", CellValue::formula("-D1")),
        ("E1", CellValue::formula("A1")),
        ("E2", CellValue::formula("2*B1")),
        ("F2", CellValue::Number(12.0)),
        ("E3", CellValue::formula("3*A1+2*B1+4*C1")),
    ]);
    let objective = if goal == SolverGoal::Max {
        at!("D1")
    } else {
        at!("D2")
    };
    let mut model = SolverModel::new(objective, goal, vec![range("A1:C1")]);
    model.method = SolverMethod::SimplexLp;
    model.constraints = vec![
        le("E1", 4.0),
        SolverConstraint {
            cells: range("E2"),
            relation: Relation::LessOrEqual,
            bound: Bound::Cells(range("F2")),
        },
        le("E3", 18.0),
    ];
    (book, model)
}

fn close(a: f64, b: f64) -> bool {
    (a.is_infinite() && b.is_infinite() && a.signum() == b.signum()) || (a - b).abs() < 1e-7
}

#[test]
fn the_sensitivity_report_of_a_textbook_model() {
    let inf = f64::INFINITY;
    for goal in [SolverGoal::Max, SolverGoal::Min] {
        let (mut book, model) = wyndor(goal);
        let solved = solve(&mut book, 0, &model).unwrap();
        assert_eq!(solved.status, SolverStatus::Optimal);
        let report = solved.sensitivity.expect("an LP optimum has a report");
        // Minimising -(3x + 5y + z) is the same model: every price and
        // coefficient turns sign, and a coefficient's rise becomes a fall.
        let s = if goal == SolverGoal::Max { 1.0 } else { -1.0 };

        // (cell, value, reduced cost, coefficient, increase, decrease)
        let variables = [
            ("A1", 2.0, 0.0, 3.0, 4.5, 2.25),
            ("B1", 6.0, 0.0, 5.0, inf, 3.0),
            ("C1", 0.0, -3.0, 1.0, 3.0, inf),
        ];
        assert_eq!(report.variables.len(), 3);
        for (got, (cell, value, reduced, coef, up, down)) in report.variables.iter().zip(variables)
        {
            let (up, down) = if s > 0.0 { (up, down) } else { (down, up) };
            assert_eq!(got.cell, CellRef::parse(cell).unwrap());
            assert!(close(got.value, value), "{cell} value {got:?}");
            assert!(
                close(got.reduced_cost, s * reduced),
                "{cell} reduced cost {got:?}"
            );
            assert!(
                close(got.coefficient, s * coef),
                "{cell} coefficient {got:?}"
            );
            assert!(close(got.allowable_increase, up), "{cell} increase {got:?}");
            assert!(
                close(got.allowable_decrease, down),
                "{cell} decrease {got:?}"
            );
        }

        // (cell, value, shadow price, right side, increase, decrease)
        let constraints = [
            ("E1", 2.0, 0.0, 4.0, inf, 2.0),
            ("E2", 12.0, 1.5, 12.0, 6.0, 6.0),
            ("E3", 18.0, 1.0, 18.0, 6.0, 6.0),
        ];
        assert_eq!(report.constraints.len(), 3);
        for (got, (cell, value, price, rhs, up, down)) in report.constraints.iter().zip(constraints)
        {
            assert_eq!(got.cell, CellRef::parse(cell).unwrap());
            assert!(close(got.value, value), "{cell} value {got:?}");
            assert!(
                close(got.shadow_price, s * price),
                "{cell} shadow price {got:?}"
            );
            assert!(close(got.right_side, rhs), "{cell} right side {got:?}");
            assert!(close(got.allowable_increase, up), "{cell} increase {got:?}");
            assert!(
                close(got.allowable_decrease, down),
                "{cell} decrease {got:?}"
            );
        }
    }
}

/// A shadow price is what one more unit of the right side is worth: solving
/// again with it raised says the same, inside the allowable range and not
/// past it.
#[test]
fn a_shadow_price_is_what_solving_again_finds() {
    let solve_with = |plant2: f64| {
        let (mut book, model) = wyndor(SolverGoal::Max);
        book.sheet_mut(0).unwrap().set(at!("F2"), plant2);
        recalculate(&mut book, None, &Options::default());
        solve(&mut book, 0, &model).unwrap().objective
    };
    let base = solve_with(12.0);
    assert!(close(solve_with(13.0) - base, 1.5));
    assert!(close(solve_with(18.0) - base, 6.0 * 1.5));
    // Past the allowable increase of 6 the price is no longer 1.5.
    assert!(solve_with(19.0) - solve_with(18.0) < 1.5 - 1e-6);
}

#[test]
fn no_report_without_a_linear_optimum() {
    let (mut book, mut model) = wyndor(SolverGoal::Max);
    model.method = SolverMethod::GrgNonlinear;
    assert!(solve(&mut book, 0, &model).unwrap().sensitivity.is_none());

    let (mut book, mut model) = wyndor(SolverGoal::Max);
    model.constraints.push(SolverConstraint {
        cells: range("A1:C1"),
        relation: Relation::Integer,
        bound: Bound::None,
    });
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(solved.status, SolverStatus::Optimal);
    assert!(
        solved.sensitivity.is_none(),
        "Excel gives no report for an integer model"
    );

    let (mut book, mut model) = wyndor(SolverGoal::Value(30.0));
    model.objective = at!("D1");
    assert!(solve(&mut book, 0, &model).unwrap().sensitivity.is_none());
}

/// A model with steps and kinks, which GRG cannot follow: |x - 3.7| +
/// 2|y - 2| plus a penalty step, y whole, x + y <= 5. The best point keeps
/// y = 2 and pushes x down to 3: 0.7.
fn kinked() -> (Spreadsheet, SolverModel) {
    let book = sheet(&[
        ("A1", CellValue::Number(0.0)),
        ("B1", CellValue::Number(0.0)),
        (
            "C1",
            CellValue::formula("ABS(A1-3.7)+2*ABS(B1-2)+IF(A1>4.5,5,0)"),
        ),
        ("D1", CellValue::formula("A1+B1")),
    ]);
    let mut model = SolverModel::new(at!("C1"), SolverGoal::Min, vec![range("A1:B1")]);
    model.method = SolverMethod::Evolutionary;
    model.constraints = vec![
        le("A1:B1", 10.0),
        le("D1", 5.0),
        SolverConstraint {
            cells: range("B1"),
            relation: Relation::Integer,
            bound: Bound::None,
        },
    ];
    (book, model)
}

#[test]
fn evolutionary_searches_a_model_that_is_not_smooth() {
    let (mut book, model) = kinked();
    let solved = solve(&mut book, 0, &model).unwrap();
    assert_eq!(
        solved.status,
        SolverStatus::Feasible,
        "it proves nothing optimal"
    );
    assert!(solved.objective < 0.75, "{solved:?}");
    assert!((num(&book, "B1") - 2.0).abs() < 1e-9, "{solved:?}");
    assert!(num(&book, "D1") <= 5.0 + 1e-6, "{solved:?}");
    assert!(solved.sensitivity.is_none());

    // Seeded the same every time: the same model, the same answer.
    let (mut again, model) = kinked();
    assert_eq!(solve(&mut again, 0, &model).unwrap(), solved);
}

#[test]
fn evolutionary_wants_every_variable_bounded() {
    let (mut book, mut model) = kinked();
    model.constraints.remove(0);
    let err = solve(&mut book, 0, &model).unwrap_err();
    assert!(err.to_string().contains("bound"), "{err}");
}

#[test]
fn the_evolutionary_method_travels_in_excel_s_names() {
    let (mut book, model) = kinked();
    save_model(&mut book, 0, &model);
    assert_eq!(
        saved_model(&book, 0).unwrap().method,
        SolverMethod::Evolutionary
    );
}
