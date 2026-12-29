//! 64-bit Microsoft Excel `XLOPER12` C-ABI definitions and leak-checked ownership.
//!
//! Layout and numeric constants match Microsoft's Excel 2013+ XLL SDK (`XLCALL.H`)
//! for 64-bit (`x86_64-pc-windows-msvc`) builds. Because Windows x64 is LLP64
//! while Linux x64 is LP64, all integer fields use fixed-width Rust primitives
//! (`i32`, `u32`, `u16`, `usize`) so the binary layout is identical on Linux test
//! hosts and Windows targets (`sizeof(Xloper12) == 32`, `align == 8`).

use core::ffi::c_void;
use core::mem::{align_of, offset_of, size_of};
use core::ptr;
use core::sync::atomic::{AtomicUsize, Ordering};

use crate::error::{AbiError, XlErr};

// ===========================================================================
// XLCALL.H type constants & bitmasks
// ===========================================================================

/// 64-bit IEEE floating-point number (`double`).
pub const XLTYPE_NUM: u32 = 0x0001;
/// Length-prefixed UTF-16 string (`XCHAR*`).
pub const XLTYPE_STR: u32 = 0x0002;
/// Boolean (`INT32`, `0` or `1`).
pub const XLTYPE_BOOL: u32 = 0x0004;
/// Multi-area worksheet reference (`XLMREF12*`).
pub const XLTYPE_REF: u32 = 0x0008;
/// Worksheet error code (`xlerr*`).
pub const XLTYPE_ERR: u32 = 0x0010;
/// Macro flow control value.
pub const XLTYPE_FLOW: u32 = 0x0020;
/// Two-dimensional array (`rows x columns` of `XLOPER12`).
pub const XLTYPE_MULTI: u32 = 0x0040;
/// Omitted optional argument.
pub const XLTYPE_MISSING: u32 = 0x0080;
/// Empty cell or nil value.
pub const XLTYPE_NIL: u32 = 0x0100;
/// Single-area worksheet reference (`XLREF12`).
pub const XLTYPE_SREF: u32 = 0x0400;
/// 32-bit signed integer (`INT32`).
pub const XLTYPE_INT: u32 = 0x0800;
/// Binary blob (`XLTYPE_STR | XLTYPE_INT`).
pub const XLTYPE_BIGDATA: u32 = XLTYPE_STR | XLTYPE_INT;

/// Mask removing ownership bits to inspect the base `xltype`.
pub const XLTYPE_MASK: u32 = 0x0FFF;
/// Memory owned by Excel; must be released via `Excel12v(xlFree, ...)`.
pub const XLBIT_XL_FREE: u32 = 0x1000;
/// Memory owned by the XLL DLL; Excel calls `xlAutoFree12` to reclaim it.
pub const XLBIT_DLL_FREE: u32 = 0x4000;

// ===========================================================================
// XLCALL.H callback return codes (`xlret*`)
// ===========================================================================

/// Callback succeeded.
pub const XLRET_SUCCESS: i32 = 0;
/// Macro/command aborted by user or low memory.
pub const XLRET_ABORT: i32 = 1;
/// Invalid function number or insufficient permissions.
pub const XLRET_INV_XLFN: i32 = 2;
/// Invalid number of arguments.
pub const XLRET_INV_COUNT: i32 = 4;
/// Invalid `XLOPER12` structure or type.
pub const XLRET_INV_XLOPER: i32 = 8;
/// Stack overflow detected by Excel.
pub const XLRET_STACK_OVFL: i32 = 16;
/// Command-equivalent function failed.
pub const XLRET_FAILED: i32 = 32;
/// Referenced cell has not been calculated yet.
pub const XLRET_UNCALCED: i32 = 64;
/// Non-thread-safe callback invoked from a thread-safe (`$`) UDF.
pub const XLRET_NOT_THREAD_SAFE: i32 = 128;

// ===========================================================================
// XLCALL.H function numbers
// ===========================================================================

/// Bit flag identifying DLL-only special C-API functions.
pub const XL_SPECIAL: i32 = 0x4000;
/// Free Excel-owned memory (`0 | xlSpecial`).
pub const XL_FREE: i32 = XL_SPECIAL;
/// Coerce an `XLOPER12` to another type (`2 | xlSpecial`).
pub const XL_COERCE: i32 = 2 | XL_SPECIAL;
/// Retrieve the full path of the active XLL (`9 | xlSpecial`).
pub const XL_GET_NAME: i32 = 9 | XL_SPECIAL;
/// Register a DLL function or command (`xlfRegister = 149`).
pub const XLF_REGISTER: i32 = 149;
/// Unregister a previously registered DLL function (`xlfUnregister = 201`).
pub const XLF_UNREGISTER: i32 = 201;

/// Maximum UTF-16 code-unit length for an `XLOPER12` string (`u16` length prefix, signed Excel cap).
pub const MAX_XLOPER12_STR_LEN: usize = 32_767;
/// Maximum UTF-16 code-unit length for Excel Function Wizard help / category strings.
pub const MAX_WIZARD_STR_LEN: usize = 255;

// ===========================================================================
// XLCALL.H 64-bit structs & unions
// ===========================================================================

/// Excel 12 row index (`INT32`).
pub type Rw = i32;
/// Excel 12 column index (`INT32`).
pub type Col = i32;
/// Excel 12 wide character (`WCHAR` / UTF-16 code unit).
pub type Xchar = u16;
/// Excel 12 boolean (`INT32`).
pub type XlBool = i32;
/// Excel 12 worksheet identifier (`DWORD_PTR`).
pub type IdSheet = usize;

/// Single rectangular worksheet reference (`XLREF12`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
#[repr(C)]
pub struct Xlref12 {
    /// First row (0-indexed).
    pub rw_first: Rw,
    /// Last row (0-indexed, inclusive).
    pub rw_last: Rw,
    /// First column (0-indexed).
    pub col_first: Col,
    /// Last column (0-indexed, inclusive).
    pub col_last: Col,
}

/// Multi-area reference header (`XLMREF12`).
#[derive(Debug, Clone, Copy)]
#[repr(C)]
pub struct Xlmref12 {
    /// Number of entries in `reftbl`.
    pub count: u16,
    /// First reference entry (flexible trailing array in C).
    pub reftbl: [Xlref12; 1],
}

/// Single-reference payload inside `XLOPER12::val`.
#[derive(Debug, Clone, Copy)]
#[repr(C)]
pub struct Xloper12Sref {
    /// Always `1` for a single reference.
    pub count: u16,
    /// Single rectangular reference.
    pub r#ref: Xlref12,
}

/// Multi-reference payload inside `XLOPER12::val`.
#[derive(Debug, Clone, Copy)]
#[repr(C)]
pub struct Xloper12Mref {
    /// Pointer to `XLMREF12`.
    pub lpmref: *mut Xlmref12,
    /// Worksheet identifier.
    pub id_sheet: IdSheet,
}

/// Two-dimensional array payload inside `XLOPER12::val`.
#[derive(Debug, Clone, Copy)]
#[repr(C)]
pub struct Xloper12Array {
    /// Row-major pointer to `rows * columns` `XLOPER12` elements.
    pub lparray: *mut Xloper12,
    /// Number of rows.
    pub rows: Rw,
    /// Number of columns.
    pub columns: Col,
}

/// Flow-control union inside `Xloper12Flow`.
#[derive(Clone, Copy)]
#[repr(C)]
pub union Xloper12FlowVal {
    /// Flow nesting level.
    pub level: i32,
    /// Control flag.
    pub tbctrl: i32,
    /// Worksheet identifier.
    pub id_sheet: IdSheet,
}

/// Flow-control payload inside `XLOPER12::val` (forces 24-byte union size on x64).
#[derive(Clone, Copy)]
#[repr(C)]
pub struct Xloper12Flow {
    /// Flow value.
    pub valflow: Xloper12FlowVal,
    /// Row coordinate.
    pub rw: Rw,
    /// Column coordinate.
    pub col: Col,
    /// Flow type byte.
    pub xlflow: u8,
}

/// Binary blob handle union inside `Xloper12BigData`.
#[derive(Clone, Copy)]
#[repr(C)]
pub union Xloper12BigDataHandle {
    /// Pointer to raw bytes.
    pub lpb_data: *mut u8,
    /// Win32 handle.
    pub hdata: *mut c_void,
}

/// Binary blob payload inside `XLOPER12::val`.
#[derive(Clone, Copy)]
#[repr(C)]
pub struct Xloper12BigData {
    /// Raw data pointer or handle.
    pub h: Xloper12BigDataHandle,
    /// Byte length (`long` on Windows LLP64 = 32-bit signed integer).
    pub cb_data: i32,
}

/// Tagged union payload of [`Xloper12`].
#[derive(Clone, Copy)]
#[repr(C)]
pub union Xloper12Val {
    /// IEEE-754 double (`XLTYPE_NUM`).
    pub num: f64,
    /// Length-prefixed UTF-16 buffer (`XLTYPE_STR`).
    pub str: *mut Xchar,
    /// Boolean (`XLTYPE_BOOL`, `0` or `1`).
    pub xbool: XlBool,
    /// Error code (`XLTYPE_ERR`).
    pub err: i32,
    /// 32-bit integer (`XLTYPE_INT`).
    pub w: i32,
    /// Single reference (`XLTYPE_SREF`).
    pub sref: Xloper12Sref,
    /// Multi-area reference (`XLTYPE_REF`).
    pub mref: Xloper12Mref,
    /// 2D array (`XLTYPE_MULTI`).
    pub array: Xloper12Array,
    /// Flow control (`XLTYPE_FLOW`).
    pub flow: Xloper12Flow,
    /// Binary blob (`XLTYPE_BIGDATA`).
    pub bigdata: Xloper12BigData,
}

/// Microsoft Excel 2007+ `XLOPER12` tagged variant (`sizeof == 32` on x64).
#[derive(Clone, Copy)]
#[repr(C)]
pub struct Xloper12 {
    /// Payload selected by `xltype & XLTYPE_MASK`.
    pub val: Xloper12Val,
    /// Type tag bitwise-ORed with optional memory-ownership flags.
    pub xltype: u32,
}

// Compile-time ABI layout verification for 64-bit Windows Excel.
const _: () = {
    assert!(size_of::<Xlref12>() == 16);
    assert!(size_of::<Xloper12Array>() == 16);
    assert!(offset_of!(Xloper12Array, lparray) == 0);
    assert!(offset_of!(Xloper12Array, rows) == 8);
    assert!(offset_of!(Xloper12Array, columns) == 12);
    assert!(size_of::<Xloper12Val>() == 24);
    assert!(align_of::<Xloper12Val>() == 8);
    assert!(size_of::<Xloper12>() == 32);
    assert!(align_of::<Xloper12>() == 8);
    assert!(offset_of!(Xloper12, val) == 0);
    assert!(offset_of!(Xloper12, xltype) == 24);
};

impl Default for Xloper12 {
    fn default() -> Self {
        Self::nil()
    }
}

impl Xloper12 {
    const fn new(xltype: u32, val: Xloper12Val) -> Self {
        Self { xltype, val }
    }

    /// Create a stack `xltypeNil` value.
    #[must_use]
    pub const fn nil() -> Self {
        Self::new(XLTYPE_NIL, Xloper12Val { w: 0 })
    }

    /// Create a stack `xltypeMissing` value.
    #[must_use]
    pub const fn missing() -> Self {
        Self::new(XLTYPE_MISSING, Xloper12Val { w: 0 })
    }

    /// Create a stack `xltypeNum` value.
    #[must_use]
    pub const fn num(value: f64) -> Self {
        Self::new(XLTYPE_NUM, Xloper12Val { num: value })
    }

    /// Create a stack `xltypeInt` value.
    #[must_use]
    pub const fn int(value: i32) -> Self {
        Self::new(XLTYPE_INT, Xloper12Val { w: value })
    }

    /// Create a stack `xltypeBool` value.
    #[must_use]
    pub const fn bool(value: bool) -> Self {
        Self::new(
            XLTYPE_BOOL,
            Xloper12Val {
                xbool: value as i32,
            },
        )
    }

    /// Create a stack `xltypeErr` value.
    #[must_use]
    pub const fn err(err: XlErr) -> Self {
        Self::new(XLTYPE_ERR, Xloper12Val { err: err.code() })
    }

    /// Return `xltype` with memory ownership flags stripped.
    #[must_use]
    pub const fn base_type(&self) -> u32 {
        self.xltype & XLTYPE_MASK
    }

    /// Read a numeric value from `xltypeNum` or `xltypeInt`.
    #[must_use]
    pub fn as_f64(&self) -> Option<f64> {
        match self.base_type() {
            XLTYPE_NUM => Some(unsafe { self.val.num }),
            XLTYPE_INT => Some(f64::from(unsafe { self.val.w })),
            _ => None,
        }
    }

    /// Read a boolean value from `xltypeBool`.
    #[must_use]
    pub fn as_bool(&self) -> Option<bool> {
        if self.base_type() == XLTYPE_BOOL {
            Some(unsafe { self.val.xbool } != 0)
        } else {
            None
        }
    }

    /// Read an Excel error code from `xltypeErr`.
    #[must_use]
    pub fn as_err_code(&self) -> Option<i32> {
        if self.base_type() == XLTYPE_ERR {
            Some(unsafe { self.val.err })
        } else {
            None
        }
    }

    /// Decode a length-prefixed UTF-16 `xltypeStr` into a Rust `String`.
    #[must_use]
    pub fn as_string(&self) -> Option<String> {
        if self.base_type() != XLTYPE_STR {
            return None;
        }
        let ptr = unsafe { self.val.str };
        if ptr.is_null() {
            return Some(String::new());
        }
        let len = unsafe { *ptr } as usize;
        let units = unsafe { core::slice::from_raw_parts(ptr.add(1), len) };
        Some(String::from_utf16_lossy(units))
    }

    /// Borrow a 2D `xltypeMulti` slice as `(rows, cols, &[Xloper12])`.
    #[must_use]
    pub fn as_multi(&self) -> Option<(usize, usize, &[Xloper12])> {
        if self.base_type() != XLTYPE_MULTI {
            return None;
        }
        let arr = unsafe { self.val.array };
        if arr.rows <= 0 || arr.columns <= 0 || arr.lparray.is_null() {
            return None;
        }
        let rows = arr.rows as usize;
        let cols = arr.columns as usize;
        let count = rows.checked_mul(cols)?;
        if count > isize::MAX as usize / size_of::<Self>() {
            return None;
        }
        let slice = unsafe { core::slice::from_raw_parts(arr.lparray, count) };
        Some((rows, cols, slice))
    }
}

// ===========================================================================
// Leak-tracked DLL-owned allocations & RAII wrapper
// ===========================================================================

static LIVE_OPERS: AtomicUsize = AtomicUsize::new(0);
static LIVE_STRINGS: AtomicUsize = AtomicUsize::new(0);
static LIVE_ARRAYS: AtomicUsize = AtomicUsize::new(0);

/// Snapshot of currently live DLL-owned `XLOPER12` heap allocations.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AllocationStats {
    /// Boxed `Xloper12` return structs not yet reclaimed by `xlAutoFree12`.
    pub live_opers: usize,
    /// Length-prefixed UTF-16 string buffers currently allocated.
    pub live_strings: usize,
    /// `XLTYPE_MULTI` element buffers currently allocated.
    pub live_arrays: usize,
}

/// Return current live DLL-owned allocation counts (used for leak-freedom tests).
#[must_use]
pub fn allocation_stats() -> AllocationStats {
    AllocationStats {
        live_opers: LIVE_OPERS.load(Ordering::SeqCst),
        live_strings: LIVE_STRINGS.load(Ordering::SeqCst),
        live_arrays: LIVE_ARRAYS.load(Ordering::SeqCst),
    }
}

/// Prefix the UTF-16 payload with its length and append a NUL sentinel.
fn encode_string(value: &str, limit: usize) -> *mut Xchar {
    let mut buf = Vec::with_capacity(value.len().min(limit) + 2);
    buf.push(0);
    buf.extend(value.encode_utf16().take(limit));
    // Truncation may split a surrogate pair. Never leave its high half in Excel.
    if matches!(buf.last(), Some(0xD800..=0xDBFF)) {
        buf.pop();
    }
    buf[0] = (buf.len() - 1) as u16;
    buf.push(0);
    LIVE_STRINGS.fetch_add(1, Ordering::SeqCst);
    Box::into_raw(buf.into_boxed_slice()).cast()
}

pub(crate) fn alloc_xl_string(s: &str) -> Result<*mut Xchar, AbiError> {
    if s.len() > MAX_XLOPER12_STR_LEN {
        let len = s.encode_utf16().count();
        if len > MAX_XLOPER12_STR_LEN {
            return Err(AbiError::StringTooLong {
                len,
                max: MAX_XLOPER12_STR_LEN,
            });
        }
    }
    Ok(encode_string(s, MAX_XLOPER12_STR_LEN))
}

/// Free a string buffer previously allocated by [`alloc_xl_string`].
///
/// # Safety
/// `ptr` must have been returned by [`alloc_xl_string`] and not yet freed.
pub(crate) unsafe fn free_xl_string(ptr: *mut Xchar) {
    if ptr.is_null() {
        return;
    }
    let len = unsafe { *ptr } as usize;
    let slice_ptr = ptr::slice_from_raw_parts_mut(ptr, len + 2);
    drop(unsafe { Box::from_raw(slice_ptr) });
    LIVE_STRINGS.fetch_sub(1, Ordering::SeqCst);
}

/// RAII wrapper for a DLL-constructed `XLOPER12`.
///
/// Use this for temporary arguments passed into `Excel12v`, or transfer
/// ownership to Excel via [`OwnedXloper12::into_dll_return`].
#[repr(transparent)]
pub struct OwnedXloper12(Xloper12);

impl OwnedXloper12 {
    /// Construct an `xltypeNil` value.
    #[must_use]
    pub const fn nil() -> Self {
        Self(Xloper12::nil())
    }

    /// Construct an `xltypeMissing` value.
    #[must_use]
    pub const fn missing() -> Self {
        Self(Xloper12::missing())
    }

    /// Construct an `xltypeNum` value.
    #[must_use]
    pub const fn num(value: f64) -> Self {
        Self(Xloper12::num(value))
    }

    /// Construct an `xltypeInt` value.
    #[must_use]
    pub const fn int(value: i32) -> Self {
        Self(Xloper12::int(value))
    }

    /// Construct an `xltypeBool` value.
    #[must_use]
    pub const fn bool(value: bool) -> Self {
        Self(Xloper12::bool(value))
    }

    /// Construct an `xltypeErr` value.
    #[must_use]
    pub const fn err(err: XlErr) -> Self {
        Self(Xloper12::err(err))
    }

    /// Construct an `xltypeStr` value from a UTF-8 string.
    pub fn str(value: &str) -> Result<Self, AbiError> {
        Ok(Self::string_buffer(alloc_xl_string(value)?))
    }

    fn string_buffer(ptr: *mut Xchar) -> Self {
        Self(Xloper12::new(XLTYPE_STR, Xloper12Val { str: ptr }))
    }

    /// Construct an `xltypeStr` truncated cleanly to at most `max_utf16` UTF-16 units.
    #[must_use]
    pub fn str_truncated(value: &str, max_utf16: usize) -> Self {
        let limit = max_utf16.min(MAX_XLOPER12_STR_LEN);
        Self::string_buffer(encode_string(value, limit))
    }

    /// Construct a 2D `xltypeMulti` array from row-major elements.
    pub fn multi(rows: usize, cols: usize, elements: Vec<OwnedXloper12>) -> Result<Self, AbiError> {
        if rows == 0
            || cols == 0
            || rows.checked_mul(cols) != Some(elements.len())
            || rows > i32::MAX as usize
            || cols > i32::MAX as usize
        {
            return Err(AbiError::AllocationOverflow { rows, cols });
        }
        // The transparent wrapper has the exact stride and alignment Excel expects.
        // Keep ownership in the boxed slice until Drop reconstructs it.
        let array = Xloper12Array {
            lparray: Box::into_raw(elements.into_boxed_slice()).cast(),
            rows: rows as i32,
            columns: cols as i32,
        };
        LIVE_ARRAYS.fetch_add(1, Ordering::SeqCst);
        Ok(Self(Xloper12::new(XLTYPE_MULTI, Xloper12Val { array })))
    }

    /// Borrow the underlying raw `Xloper12`.
    #[must_use]
    pub const fn as_raw(&self) -> &Xloper12 {
        &self.0
    }

    /// Mutably borrow the underlying raw `Xloper12` (for passing pointers to `Excel12v`).
    pub fn as_raw_mut(&mut self) -> &mut Xloper12 {
        &mut self.0
    }

    /// Transfer ownership to Excel as a heap-allocated `LPXLOPER12` flagged with `XLBIT_DLL_FREE`.
    ///
    /// Excel will pass this pointer back to [`free_dll_xloper`] (via `xlAutoFree12`)
    /// once it finishes copying the return value into the worksheet.
    #[must_use]
    pub fn into_dll_return(mut self) -> *mut Xloper12 {
        self.0.xltype |= XLBIT_DLL_FREE;
        LIVE_OPERS.fetch_add(1, Ordering::SeqCst);
        Box::into_raw(Box::new(self)).cast()
    }
}

impl Drop for OwnedXloper12 {
    fn drop(&mut self) {
        match self.0.base_type() {
            // SAFETY: these payloads are allocated by string_buffer and multi.
            // Dropping the original boxed slice runs Drop on every nested cell.
            XLTYPE_STR => unsafe { free_xl_string(self.0.val.str) },
            XLTYPE_MULTI => {
                let array = unsafe { self.0.val.array };
                if !array.lparray.is_null() && array.rows > 0 && array.columns > 0 {
                    let len = array.rows as usize * array.columns as usize;
                    let cells = ptr::slice_from_raw_parts_mut(array.lparray.cast::<Self>(), len);
                    drop(unsafe { Box::from_raw(cells) });
                    LIVE_ARRAYS.fetch_sub(1, Ordering::SeqCst);
                }
            }
            _ => {}
        }
    }
}

/// Reclaim a `*mut Xloper12` previously returned to Excel by [`OwnedXloper12::into_dll_return`].
///
/// Called directly from the XLL's exported `xlAutoFree12` entry point.
///
/// # Safety
/// `px_free` must either be null or a pointer previously produced by
/// [`OwnedXloper12::into_dll_return`] and not yet freed.
pub unsafe fn free_dll_xloper(px_free: *mut Xloper12) {
    if px_free.is_null() {
        return;
    }
    // SAFETY: into_dll_return transferred this exact Box to the host.
    drop(unsafe { Box::from_raw(px_free.cast::<OwnedXloper12>()) });
    LIVE_OPERS.fetch_sub(1, Ordering::SeqCst);
}
