//! Typed errors and Excel error code mapping for `xll-abi`.

use core::fmt;

/// Standard Microsoft Excel worksheet error codes (`XLCALL.H`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[repr(i32)]
pub enum XlErr {
    /// `#NULL!` (`xlerrNull = 0`).
    Null = 0,
    /// `#DIV/0!` (`xlerrDiv0 = 7`).
    Div0 = 7,
    /// `#VALUE!` (`xlerrValue = 15`).
    Value = 15,
    /// `#REF!` (`xlerrRef = 23`).
    Ref = 23,
    /// `#NAME?` (`xlerrName = 29`).
    Name = 29,
    /// `#NUM!` (`xlerrNum = 36`).
    Num = 36,
    /// `#N/A` (`xlerrNA = 42`).
    Na = 42,
}

impl XlErr {
    /// Convert a raw `XLCALL.H` integer error code to [`XlErr`], if recognized.
    #[must_use]
    pub const fn from_code(code: i32) -> Option<Self> {
        match code {
            0 => Some(Self::Null),
            7 => Some(Self::Div0),
            15 => Some(Self::Value),
            23 => Some(Self::Ref),
            29 => Some(Self::Name),
            36 => Some(Self::Num),
            42 => Some(Self::Na),
            _ => None,
        }
    }

    /// Raw `XLCALL.H` integer error code.
    #[must_use]
    pub const fn code(self) -> i32 {
        self as i32
    }
}

/// Typed errors across the Excel C-API marshalling, handle, and callback boundaries.
#[derive(Debug, Clone, PartialEq)]
pub enum AbiError {
    /// Excel passed a null `LPXLOPER12` pointer for a required argument.
    NullPointer {
        /// Argument name.
        arg: &'static str,
    },
    /// Input cell or range element contained an Excel error value.
    ExcelErrorCell {
        /// Argument name.
        arg: &'static str,
        /// Raw `xlerr*` code.
        code: i32,
    },
    /// Input `XLOPER12` did not match the expected Rust parameter type.
    TypeMismatch {
        /// Argument name.
        arg: &'static str,
        /// Expected description.
        expected: &'static str,
        /// Raw `xltype` mask received.
        actual_xltype: u32,
    },
    /// Range had zero rows or zero columns.
    EmptyRange {
        /// Argument name.
        arg: &'static str,
    },
    /// A 1D slice parameter received a genuine 2D matrix (`rows > 1 && cols > 1`).
    Expected1DRange {
        /// Argument name.
        arg: &'static str,
        /// Observed row count.
        rows: usize,
        /// Observed column count.
        cols: usize,
    },
    /// Numeric argument was NaN or infinite where a finite value is required.
    NotFinite {
        /// Argument name.
        arg: &'static str,
    },
    /// Floating-point input could not be converted losslessly to the target integer type.
    IntegerOutOfRange {
        /// Argument name.
        arg: &'static str,
        /// Original Excel numeric value.
        value: f64,
    },
    /// Encountered an empty cell under `BlankPolicy::Error`.
    BlankCellNotAllowed {
        /// Argument name.
        arg: &'static str,
        /// Zero-based row index inside the range.
        row: usize,
        /// Zero-based column index inside the range.
        col: usize,
    },
    /// Handle key was not found in the active handle registry.
    UnknownHandle {
        /// Missing handle string.
        handle: String,
    },
    /// Handle exists in the registry, but stores a different Rust type.
    HandleTypeMismatch {
        /// Handle string.
        handle: String,
        /// Expected Rust type name.
        expected: &'static str,
    },
    /// `Excel12v` / `MdCallBack12` returned a non-zero `xlret*` code.
    ExcelCallbackFailed {
        /// Function identifier (`xlfn`).
        xlfn: i32,
        /// Non-zero `xlret*` return code.
        ret_code: i32,
    },
    /// Could not resolve `MdCallBack12` in the host process.
    CallbackUnavailable,
    /// UTF-16 string exceeded Excel's `XLOPER12` 32,767 code-unit limit.
    StringTooLong {
        /// Observed UTF-16 code-unit length.
        len: usize,
        /// Maximum supported UTF-16 length.
        max: usize,
    },
    /// Array dimensions exceeded `i32::MAX` or overflowed `rows * cols`.
    AllocationOverflow {
        /// Requested rows.
        rows: usize,
        /// Requested columns.
        cols: usize,
    },
    /// Target Rust function returned `Err(e)`.
    DomainError(String),
    /// A panic was caught at the FFI boundary before unwinding into Excel.
    PanicCaught(String),
}

impl AbiError {
    /// Map this error to the most appropriate Microsoft Excel error code.
    #[must_use]
    pub const fn to_xl_err(&self) -> XlErr {
        match self {
            Self::ExcelErrorCell { code, .. } => match XlErr::from_code(*code) {
                Some(err) => err,
                None => XlErr::Value,
            },
            Self::NotFinite { .. }
            | Self::IntegerOutOfRange { .. }
            | Self::AllocationOverflow { .. } => XlErr::Num,
            Self::UnknownHandle { .. } => XlErr::Na,
            Self::NullPointer { .. }
            | Self::TypeMismatch { .. }
            | Self::EmptyRange { .. }
            | Self::Expected1DRange { .. }
            | Self::BlankCellNotAllowed { .. }
            | Self::HandleTypeMismatch { .. }
            | Self::ExcelCallbackFailed { .. }
            | Self::CallbackUnavailable
            | Self::StringTooLong { .. }
            | Self::DomainError(_)
            | Self::PanicCaught(_) => XlErr::Value,
        }
    }
}

impl fmt::Display for AbiError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::NullPointer { arg } => write!(f, "null XLOPER12 pointer for argument '{arg}'"),
            Self::ExcelErrorCell { arg, code } => {
                write!(f, "Excel error code {code} in argument '{arg}'")
            }
            Self::TypeMismatch {
                arg,
                expected,
                actual_xltype,
            } => write!(
                f,
                "type mismatch for '{arg}': expected {expected}, got xltype 0x{actual_xltype:04X}"
            ),
            Self::EmptyRange { arg } => write!(f, "empty range for argument '{arg}'"),
            Self::Expected1DRange { arg, rows, cols } => write!(
                f,
                "expected 1D range for argument '{arg}', got {rows}x{cols} matrix"
            ),
            Self::NotFinite { arg } => write!(f, "non-finite numeric value for argument '{arg}'"),
            Self::IntegerOutOfRange { arg, value } => {
                write!(f, "value {value} out of integer range for argument '{arg}'")
            }
            Self::BlankCellNotAllowed { arg, row, col } => {
                write!(
                    f,
                    "blank cell at ({row}, {col}) not allowed for argument '{arg}'"
                )
            }
            Self::UnknownHandle { handle } => write!(f, "unknown object handle '{handle}'"),
            Self::HandleTypeMismatch { handle, expected } => {
                write!(
                    f,
                    "handle '{handle}' does not hold expected type {expected}"
                )
            }
            Self::ExcelCallbackFailed { xlfn, ret_code } => {
                write!(f, "Excel12v(0x{xlfn:04X}) failed with xlret={ret_code}")
            }
            Self::CallbackUnavailable => {
                write!(f, "Excel MdCallBack12 entry point is unavailable")
            }
            Self::StringTooLong { len, max } => {
                write!(f, "UTF-16 string length {len} exceeds Excel limit {max}")
            }
            Self::AllocationOverflow { rows, cols } => {
                write!(f, "array dimensions {rows}x{cols} overflow XLOPER12 limits")
            }
            Self::DomainError(msg) => write!(f, "{msg}"),
            Self::PanicCaught(msg) => write!(f, "panic caught at XLL boundary: {msg}"),
        }
    }
}

impl std::error::Error for AbiError {}
