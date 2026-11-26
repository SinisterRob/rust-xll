//! Bidirectional type marshalling between `XLOPER12` and Rust values, ranges,
//! grids, tables, and panic-safe FFI boundary guards.

use core::panic::AssertUnwindSafe;

use crate::error::{AbiError, XlErr};
use crate::xloper::{
    OwnedXloper12, XLTYPE_BOOL, XLTYPE_ERR, XLTYPE_INT, XLTYPE_MISSING, XLTYPE_MULTI, XLTYPE_NIL,
    XLTYPE_NUM, XLTYPE_STR, Xloper12,
};

/// Policy for empty Excel cells (`xltypeNil` / `xltypeMissing`) inside numeric ranges.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum BlankPolicy {
    /// Coerce empty cells to `f64::NAN` (matches actuarial triangle unobserved cells).
    #[default]
    Nan,
    /// Reject empty cells with [`AbiError::BlankCellNotAllowed`].
    Error,
    /// Coerce empty cells to `0.0`.
    Zero,
}

/// Policy for reporting Rust errors and panics back to Excel.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ErrorMode {
    /// Return native Excel error cells (`#VALUE!`, `#NUM!`, `#N/A`, `#DIV/0!`).
    #[default]
    ExcelError,
    /// Return a diagnostic string (`"#ERR: <message>"`) to aid worksheet debugging.
    ErrorString,
}

/// Orientation when spilling a 1D Rust vector (`Vec<T>`) into Excel.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum VectorOrientation {
    /// Vertical column spill (`N x 1`).
    #[default]
    Column,
    /// Horizontal row spill (`1 x N`).
    Row,
}

/// Row-major 2D numeric matrix extracted from an Excel range.
#[derive(Debug, Clone, PartialEq)]
pub struct Grid2D {
    /// Number of rows in the Excel range.
    pub rows: usize,
    /// Number of columns in the Excel range.
    pub cols: usize,
    /// Row-major values of length `rows * cols`.
    pub data: Vec<f64>,
}

/// Dereference a raw `LPXLOPER12` pointer with null checking.
///
/// Intended exclusively for Excel-supplied `LPXLOPER12` pointers at FFI entry points.
#[allow(clippy::not_unsafe_ptr_arg_deref)]
pub fn deref_arg<'a>(ptr: *const Xloper12, arg: &'static str) -> Result<&'a Xloper12, AbiError> {
    if ptr.is_null() {
        return Err(AbiError::NullPointer { arg });
    }
    Ok(unsafe { &*ptr })
}

/// Extract a finite `f64` scalar from an `XLOPER12`.
pub fn from_xloper_f64(ptr: *const Xloper12, arg: &'static str) -> Result<f64, AbiError> {
    let op = deref_arg(ptr, arg)?;
    extract_f64_cell(op, arg, BlankPolicy::Error, 0, 0, true)
}

/// Extract an `f64` scalar allowing `NaN` when the cell is blank under `policy`.
pub fn from_xloper_f64_with_policy(
    ptr: *const Xloper12,
    arg: &'static str,
    policy: BlankPolicy,
) -> Result<f64, AbiError> {
    let op = deref_arg(ptr, arg)?;
    extract_f64_cell(op, arg, policy, 0, 0, false)
}

fn extract_f64_cell(
    op: &Xloper12,
    arg: &'static str,
    blank_policy: BlankPolicy,
    row: usize,
    col: usize,
    require_finite: bool,
) -> Result<f64, AbiError> {
    match op.base_type() {
        XLTYPE_NUM => {
            let v = unsafe { op.val.num };
            if require_finite && !v.is_finite() {
                return Err(AbiError::NotFinite { arg });
            }
            Ok(v)
        }
        XLTYPE_INT => Ok(f64::from(unsafe { op.val.w })),
        XLTYPE_BOOL => Ok(if unsafe { op.val.xbool } != 0 {
            1.0
        } else {
            0.0
        }),
        XLTYPE_NIL | XLTYPE_MISSING => match blank_policy {
            BlankPolicy::Nan => Ok(f64::NAN),
            BlankPolicy::Zero => Ok(0.0),
            BlankPolicy::Error => Err(AbiError::BlankCellNotAllowed { arg, row, col }),
        },
        XLTYPE_ERR => Err(AbiError::ExcelErrorCell {
            arg,
            code: unsafe { op.val.err },
        }),
        XLTYPE_MULTI => {
            if let Some((1, 1, slice)) = op.as_multi() {
                extract_f64_cell(&slice[0], arg, blank_policy, row, col, require_finite)
            } else {
                Err(AbiError::TypeMismatch {
                    arg,
                    expected: "numeric scalar",
                    actual_xltype: op.base_type(),
                })
            }
        }
        other => Err(AbiError::TypeMismatch {
            arg,
            expected: "numeric scalar",
            actual_xltype: other,
        }),
    }
}

/// Extract an exact integer (`i64`) from an `XLOPER12`.
pub fn from_xloper_i64(ptr: *const Xloper12, arg: &'static str) -> Result<i64, AbiError> {
    let op = deref_arg(ptr, arg)?;
    if op.base_type() == XLTYPE_INT {
        return Ok(i64::from(unsafe { op.val.w }));
    }
    let v = from_xloper_f64(ptr, arg)?;
    if v.fract() != 0.0 || v < (i64::MIN as f64) || v > (i64::MAX as f64) {
        return Err(AbiError::IntegerOutOfRange { arg, value: v });
    }
    Ok(v as i64)
}

/// Extract an exact `i32` from an `XLOPER12`.
pub fn from_xloper_i32(ptr: *const Xloper12, arg: &'static str) -> Result<i32, AbiError> {
    let v = from_xloper_i64(ptr, arg)?;
    i32::try_from(v).map_err(|_| AbiError::IntegerOutOfRange {
        arg,
        value: v as f64,
    })
}

/// Extract an exact `u32` from an `XLOPER12`.
pub fn from_xloper_u32(ptr: *const Xloper12, arg: &'static str) -> Result<u32, AbiError> {
    let v = from_xloper_i64(ptr, arg)?;
    u32::try_from(v).map_err(|_| AbiError::IntegerOutOfRange {
        arg,
        value: v as f64,
    })
}

/// Extract an exact `u64` from an `XLOPER12`.
pub fn from_xloper_u64(ptr: *const Xloper12, arg: &'static str) -> Result<u64, AbiError> {
    let v = from_xloper_f64(ptr, arg)?;
    if v.fract() != 0.0 || v < 0.0 || v > 9_007_199_254_740_992.0 {
        return Err(AbiError::IntegerOutOfRange { arg, value: v });
    }
    Ok(v as u64)
}

/// Extract an exact `usize` from an `XLOPER12`.
pub fn from_xloper_usize(ptr: *const Xloper12, arg: &'static str) -> Result<usize, AbiError> {
    let v = from_xloper_u64(ptr, arg)?;
    usize::try_from(v).map_err(|_| AbiError::IntegerOutOfRange {
        arg,
        value: v as f64,
    })
}

/// Extract a boolean from an `XLOPER12`.
pub fn from_xloper_bool(ptr: *const Xloper12, arg: &'static str) -> Result<bool, AbiError> {
    let op = deref_arg(ptr, arg)?;
    match op.base_type() {
        XLTYPE_BOOL => Ok(unsafe { op.val.xbool } != 0),
        XLTYPE_NUM => Ok(unsafe { op.val.num } != 0.0),
        XLTYPE_INT => Ok(unsafe { op.val.w } != 0),
        XLTYPE_ERR => Err(AbiError::ExcelErrorCell {
            arg,
            code: unsafe { op.val.err },
        }),
        XLTYPE_MULTI => {
            if let Some((1, 1, slice)) = op.as_multi() {
                from_xloper_bool(&slice[0], arg)
            } else {
                Err(AbiError::TypeMismatch {
                    arg,
                    expected: "boolean",
                    actual_xltype: op.base_type(),
                })
            }
        }
        other => Err(AbiError::TypeMismatch {
            arg,
            expected: "boolean",
            actual_xltype: other,
        }),
    }
}

/// Extract a UTF-8 `String` from an `XLOPER12`.
pub fn from_xloper_string(ptr: *const Xloper12, arg: &'static str) -> Result<String, AbiError> {
    let op = deref_arg(ptr, arg)?;
    match op.base_type() {
        XLTYPE_STR => Ok(op.as_string().unwrap_or_default()),
        XLTYPE_ERR => Err(AbiError::ExcelErrorCell {
            arg,
            code: unsafe { op.val.err },
        }),
        XLTYPE_MULTI => {
            if let Some((1, 1, slice)) = op.as_multi() {
                from_xloper_string(&slice[0], arg)
            } else {
                Err(AbiError::TypeMismatch {
                    arg,
                    expected: "string",
                    actual_xltype: op.base_type(),
                })
            }
        }
        other => Err(AbiError::TypeMismatch {
            arg,
            expected: "string",
            actual_xltype: other,
        }),
    }
}

/// Extract an optional value (`xltypeMissing` or `xltypeNil` maps to `Ok(None)`).
#[allow(clippy::not_unsafe_ptr_arg_deref)]
pub fn from_xloper_option<T, F>(
    ptr: *const Xloper12,
    arg: &'static str,
    parser: F,
) -> Result<Option<T>, AbiError>
where
    F: FnOnce(*const Xloper12, &'static str) -> Result<T, AbiError>,
{
    if ptr.is_null() {
        return Ok(None);
    }
    let op = unsafe { &*ptr };
    if matches!(op.base_type(), XLTYPE_MISSING | XLTYPE_NIL) {
        return Ok(None);
    }
    parser(ptr, arg).map(Some)
}

/// Extract a 1D `Vec<f64>` from a row range (`1 x N`), column range (`N x 1`), or scalar.
pub fn from_xloper_vec_f64(
    ptr: *const Xloper12,
    arg: &'static str,
    blank_policy: BlankPolicy,
) -> Result<Vec<f64>, AbiError> {
    let op = deref_arg(ptr, arg)?;
    match op.base_type() {
        XLTYPE_MULTI => {
            let Some((rows, cols, slice)) = op.as_multi() else {
                return Err(AbiError::EmptyRange { arg });
            };
            if rows > 1 && cols > 1 {
                return Err(AbiError::Expected1DRange { arg, rows, cols });
            }
            let mut out = Vec::with_capacity(slice.len());
            for (idx, cell) in slice.iter().enumerate() {
                let r = idx / cols;
                let c = idx % cols;
                out.push(extract_f64_cell(cell, arg, blank_policy, r, c, false)?);
            }
            Ok(out)
        }
        XLTYPE_ERR => Err(AbiError::ExcelErrorCell {
            arg,
            code: unsafe { op.val.err },
        }),
        XLTYPE_MISSING | XLTYPE_NIL => Err(AbiError::EmptyRange { arg }),
        _ => Ok(vec![extract_f64_cell(op, arg, blank_policy, 0, 0, false)?]),
    }
}

/// Extract a 1D `Vec<usize>` from a row range, column range, or scalar.
pub fn from_xloper_vec_usize(
    ptr: *const Xloper12,
    arg: &'static str,
) -> Result<Vec<usize>, AbiError> {
    let floats = from_xloper_vec_f64(ptr, arg, BlankPolicy::Error)?;
    let mut out = Vec::with_capacity(floats.len());
    for v in floats {
        if !v.is_finite() || v.fract() != 0.0 || v < 0.0 || v > 9_007_199_254_740_992.0 {
            return Err(AbiError::IntegerOutOfRange { arg, value: v });
        }
        out.push(v as usize);
    }
    Ok(out)
}

/// Extract a row-major 2D `f64` matrix (`Grid2D`) from an Excel range.
///
/// Under [`BlankPolicy::Nan`], unobserved cells (such as the lower-right cells
/// of an actuarial loss-development triangle) become `f64::NAN`.
pub fn from_xloper_grid2d(
    ptr: *const Xloper12,
    arg: &'static str,
    blank_policy: BlankPolicy,
) -> Result<Grid2D, AbiError> {
    let op = deref_arg(ptr, arg)?;
    match op.base_type() {
        XLTYPE_MULTI => {
            let Some((rows, cols, slice)) = op.as_multi() else {
                return Err(AbiError::EmptyRange { arg });
            };
            let mut data = Vec::with_capacity(slice.len());
            for (idx, cell) in slice.iter().enumerate() {
                let r = idx / cols;
                let c = idx % cols;
                data.push(extract_f64_cell(cell, arg, blank_policy, r, c, false)?);
            }
            Ok(Grid2D { rows, cols, data })
        }
        XLTYPE_ERR => Err(AbiError::ExcelErrorCell {
            arg,
            code: unsafe { op.val.err },
        }),
        XLTYPE_MISSING | XLTYPE_NIL => Err(AbiError::EmptyRange { arg }),
        _ => {
            let v = extract_f64_cell(op, arg, blank_policy, 0, 0, false)?;
            Ok(Grid2D {
                rows: 1,
                cols: 1,
                data: vec![v],
            })
        }
    }
}

// ===========================================================================
// Outbound conversions: Rust -> OwnedXloper12
// ===========================================================================

/// Convert an `f64` to an Excel cell (`#NUM!` if non-finite).
#[must_use]
pub fn to_xloper_f64(value: f64) -> OwnedXloper12 {
    if value.is_finite() {
        OwnedXloper12::num(value)
    } else {
        OwnedXloper12::err(XlErr::Num)
    }
}

/// Convert an `f64` cell inside a table or vector spill (`#N/A` if `NaN`, `#NUM!` if infinite).
#[must_use]
pub fn to_xloper_f64_table_cell(value: f64) -> OwnedXloper12 {
    if value.is_finite() {
        OwnedXloper12::num(value)
    } else if value.is_nan() {
        OwnedXloper12::err(XlErr::Na)
    } else {
        OwnedXloper12::err(XlErr::Num)
    }
}

/// Convert an integer (`i64`, `usize`, `u32`, etc.) to an Excel numeric cell.
#[must_use]
pub fn to_xloper_usize(value: usize) -> OwnedXloper12 {
    OwnedXloper12::num(value as f64)
}

/// Convert an `i64` to an Excel numeric cell.
#[must_use]
pub fn to_xloper_i64(value: i64) -> OwnedXloper12 {
    OwnedXloper12::num(value as f64)
}

/// Convert a `u64` to an Excel numeric cell.
#[must_use]
pub fn to_xloper_u64(value: u64) -> OwnedXloper12 {
    OwnedXloper12::num(value as f64)
}

/// Convert a `bool` to an Excel boolean cell.
#[must_use]
pub fn to_xloper_bool(value: bool) -> OwnedXloper12 {
    OwnedXloper12::bool(value)
}

/// Convert a string slice to an Excel string cell.
pub fn to_xloper_str(value: &str) -> Result<OwnedXloper12, AbiError> {
    OwnedXloper12::str(value)
}

fn to_xloper_vec_cells(
    cells: Vec<OwnedXloper12>,
    orientation: VectorOrientation,
) -> Result<OwnedXloper12, AbiError> {
    if cells.is_empty() {
        return Ok(OwnedXloper12::err(XlErr::Na));
    }
    let len = cells.len();
    match orientation {
        VectorOrientation::Column => OwnedXloper12::multi(len, 1, cells),
        VectorOrientation::Row => OwnedXloper12::multi(1, len, cells),
    }
}

/// Spill a 1D slice of `f64` as either a column (`N x 1`) or row (`1 x N`) dynamic array.
pub fn to_xloper_vec_f64(
    values: &[f64],
    orientation: VectorOrientation,
) -> Result<OwnedXloper12, AbiError> {
    let cells = values
        .iter()
        .map(|&v| to_xloper_f64_table_cell(v))
        .collect();
    to_xloper_vec_cells(cells, orientation)
}

/// Spill a 1D slice of `usize` as either a column (`N x 1`) or row (`1 x N`) dynamic array.
pub fn to_xloper_vec_usize(
    values: &[usize],
    orientation: VectorOrientation,
) -> Result<OwnedXloper12, AbiError> {
    let cells = values.iter().map(|&v| to_xloper_usize(v)).collect();
    to_xloper_vec_cells(cells, orientation)
}

/// Spill a row-major [`Grid2D`] as a 2D Excel dynamic array.
pub fn to_xloper_grid2d(grid: &Grid2D) -> Result<OwnedXloper12, AbiError> {
    if grid.rows == 0 || grid.cols == 0 || grid.data.len() != grid.rows.saturating_mul(grid.cols) {
        return Err(AbiError::AllocationOverflow {
            rows: grid.rows,
            cols: grid.cols,
        });
    }
    let cells: Vec<OwnedXloper12> = grid
        .data
        .iter()
        .map(|&v| to_xloper_f64_table_cell(v))
        .collect();
    OwnedXloper12::multi(grid.rows, grid.cols, cells)
}

/// Spill a 2-column key-value table (`metric | value`) into Excel.
pub fn to_xloper_key_value_table(
    rows: Vec<(&str, OwnedXloper12)>,
) -> Result<OwnedXloper12, AbiError> {
    if rows.is_empty() {
        return Ok(OwnedXloper12::err(XlErr::Na));
    }
    let n_rows = rows.len();
    let mut cells = Vec::with_capacity(n_rows * 2);
    for (key, value) in rows {
        cells.push(OwnedXloper12::str(key)?);
        cells.push(value);
    }
    OwnedXloper12::multi(n_rows, 2, cells)
}

/// Spill named columns as a rectangular Excel dynamic-array table.
///
/// Shorter columns are padded with `xltypeNil` cells so heterogeneous struct
/// vectors (such as `n - 1` LDFs next to `n` reserves) form a valid Excel grid.
pub fn to_xloper_column_table(
    headers: Option<&[&str]>,
    mut columns: Vec<Vec<OwnedXloper12>>,
) -> Result<OwnedXloper12, AbiError> {
    let n_cols = columns.len();
    if n_cols == 0 {
        return Ok(OwnedXloper12::err(XlErr::Na));
    }
    let data_rows = columns.iter().map(Vec::len).max().unwrap_or(0);
    let header_rows = usize::from(headers.is_some());
    let total_rows = data_rows + header_rows;
    if total_rows == 0 {
        return Ok(OwnedXloper12::err(XlErr::Na));
    }

    let mut cells = Vec::with_capacity(total_rows * n_cols);
    if let Some(hdrs) = headers {
        for col_idx in 0..n_cols {
            let label = hdrs.get(col_idx).copied().unwrap_or("");
            cells.push(OwnedXloper12::str(label)?);
        }
    }

    // Reverse each column so `pop()` yields elements in O(1) without moving out of indices.
    for col in &mut columns {
        col.reverse();
    }
    for _ in 0..data_rows {
        for col in &mut columns {
            cells.push(col.pop().unwrap_or_else(OwnedXloper12::nil));
        }
    }

    OwnedXloper12::multi(total_rows, n_cols, cells)
}

/// Convert an [`AbiError`] into an Excel return value according to [`ErrorMode`].
#[must_use]
pub fn error_to_xloper(err: &AbiError, mode: ErrorMode) -> OwnedXloper12 {
    match mode {
        ErrorMode::ExcelError => OwnedXloper12::err(err.to_xl_err()),
        ErrorMode::ErrorString => {
            let text = format!("#ERR: {err}");
            OwnedXloper12::str_truncated(&text, 1024)
        }
    }
}

/// Panic-safe UDF execution wrapper.
///
/// Catches any Rust unwind at the FFI boundary and converts both [`AbiError`]
/// and caught panics into DLL-owned `XLOPER12` error values so Excel never crashes.
pub fn catch_udf<F>(error_mode: ErrorMode, f: F) -> *mut Xloper12
where
    F: FnOnce() -> Result<OwnedXloper12, AbiError>,
{
    match std::panic::catch_unwind(AssertUnwindSafe(f)) {
        Ok(Ok(val)) => val.into_dll_return(),
        Ok(Err(err)) => error_to_xloper(&err, error_mode).into_dll_return(),
        Err(payload) => {
            let msg = if let Some(s) = payload.downcast_ref::<&str>() {
                (*s).to_string()
            } else if let Some(s) = payload.downcast_ref::<String>() {
                s.clone()
            } else {
                "unknown panic".to_string()
            };
            let err = AbiError::PanicCaught(msg);
            error_to_xloper(&err, error_mode).into_dll_return()
        }
    }
}
