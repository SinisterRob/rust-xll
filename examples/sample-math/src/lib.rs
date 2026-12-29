//! Deterministic fixture crate for testing `rust-xll` transpilation,
//! `XLOPER12` marshalling, grid adapters, dynamic-array spills, and handle getters.

use core::fmt;

/// Typed domain validation error.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum MathError {
    /// Division by zero.
    DivideByZero,
    /// Matrix dimensions were invalid.
    InvalidShape,
}

impl fmt::Display for MathError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::DivideByZero => write!(f, "division by zero"),
            Self::InvalidShape => write!(f, "invalid matrix shape"),
        }
    }
}

impl std::error::Error for MathError {}

/// Non-owning row-major 2D matrix view (mirrors `TriangleView<'_>`).
#[derive(Debug, Clone, Copy)]
pub struct MatrixView<'a> {
    /// Number of rows.
    pub rows: usize,
    /// Number of columns.
    pub cols: usize,
    /// Row-major cells; `NaN` marks missing values.
    pub data: &'a [f64],
}

/// Summary statistics over a numeric vector.
#[derive(Debug, Clone, PartialEq)]
pub struct SeriesStats {
    /// Number of finite elements.
    pub count: usize,
    /// Arithmetic sum of finite elements.
    pub sum: f64,
    /// Arithmetic mean of finite elements.
    pub mean: f64,
    /// Cumulative prefix sums.
    pub cumsum: Vec<f64>,
}

/// Add two finite numbers.
pub fn add(a: f64, b: f64) -> f64 {
    a + b
}

/// Divide `numerator` by `denominator`, returning a typed error on zero denominator.
pub fn safe_div(numerator: f64, denominator: f64) -> Result<f64, MathError> {
    if denominator == 0.0 {
        return Err(MathError::DivideByZero);
    }
    Ok(numerator / denominator)
}

/// Scale every value in `values` by `factor` (defaults to `1.0` when omitted).
pub fn scale_vec(values: &[f64], factor: Option<f64>) -> Vec<f64> {
    let k = factor.unwrap_or(1.0);
    values.iter().map(|&v| v * k).collect()
}

/// Sum finite cells along each row of a 2D matrix (`NaN` cells are ignored).
pub fn row_sums(mat: &MatrixView<'_>) -> Result<Vec<f64>, MathError> {
    if mat.rows == 0 || mat.cols == 0 || mat.rows.checked_mul(mat.cols) != Some(mat.data.len()) {
        return Err(MathError::InvalidShape);
    }
    Ok(mat
        .data
        .chunks_exact(mat.cols)
        .map(|row| {
            row.iter()
                .copied()
                .filter(|v| v.is_finite())
                .fold(0.0, |sum, v| sum + v)
        })
        .collect())
}

/// Compute count, sum, mean, and prefix sums over a 1D slice.
pub fn summarize(values: &[f64]) -> Result<SeriesStats, MathError> {
    if values.is_empty() {
        return Err(MathError::InvalidShape);
    }
    let mut sum = 0.0;
    let mut count = 0usize;
    let mut cumsum = Vec::with_capacity(values.len());
    for &v in values {
        if v.is_finite() {
            sum += v;
            count += 1;
        }
        cumsum.push(sum);
    }
    if count == 0 {
        return Err(MathError::DivideByZero);
    }
    Ok(SeriesStats {
        count,
        sum,
        mean: sum / (count as f64),
        cumsum,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn row_sums_rejects_overflow_and_ignores_nonfinite_values() {
        let mat = MatrixView {
            rows: 2,
            cols: 2,
            data: &[1.0, f64::NAN, f64::INFINITY, -2.0],
        };
        assert_eq!(row_sums(&mat), Ok(vec![1.0, -2.0]));
        assert_eq!(
            row_sums(&MatrixView {
                rows: usize::MAX,
                ..mat
            }),
            Err(MathError::InvalidShape)
        );
    }
}
