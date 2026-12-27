//! Small dense linear algebra shared by the formula engine and the chart
//! trend lines, which need it without the engine.

/// Inverts a square matrix by Gauss-Jordan with partial pivoting.
pub(crate) fn invert_matrix(matrix: &[Vec<f64>]) -> Option<Vec<Vec<f64>>> {
    let n = matrix.len();
    // The matrix beside an identity; row-reducing the left half turns the
    // right half into the inverse.
    let mut work: Vec<Vec<f64>> = matrix
        .iter()
        .enumerate()
        .map(|(i, row)| {
            let mut line = row.clone();
            line.extend((0..n).map(|j| f64::from(u8::from(i == j))));
            line
        })
        .collect();

    for column in 0..n {
        // The largest remaining entry makes the steadiest pivot.
        let pivot =
            (column..n).max_by(|a, b| work[*a][column].abs().total_cmp(&work[*b][column].abs()))?;
        if work[pivot][column].abs() < 1.0e-300 {
            // Singular: the predictors are not independent.
            return None;
        }
        work.swap(column, pivot);
        let scale = work[column][column];
        for value in &mut work[column] {
            *value /= scale;
        }
        for row in 0..n {
            if row == column {
                continue;
            }
            let factor = work[row][column];
            if factor == 0.0 {
                continue;
            }
            // The pivot row is read while another is written, so the two have
            // to be borrowed apart.
            let (before, after) = work.split_at_mut(row.max(column));
            let (target, source) = if row > column {
                (&mut after[0], &before[column])
            } else {
                (&mut before[row], &after[0])
            };
            for (value, pivot) in target.iter_mut().zip(source.iter()) {
                *value -= factor * pivot;
            }
        }
    }
    Some(work.into_iter().map(|row| row[n..].to_vec()).collect())
}
