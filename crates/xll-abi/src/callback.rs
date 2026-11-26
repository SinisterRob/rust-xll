//! Dynamic resolution of Excel's `MdCallBack12` entry point (`Excel12v`) and test mock hook.
//!
//! On 64-bit Windows (`target_os = "windows"`), `MdCallBack12` is resolved lazily
//! from the hosting `EXCEL.EXE` process via `GetModuleHandleW(NULL)` and
//! `GetProcAddress`, eliminating any compile-time dependency on Microsoft's
//! proprietary `xlcall32.lib`.
//!
//! On non-Windows hosts (and in unit tests), callers can install a mock
//! [`Excel12Proc`] callback to test full `xlAutoOpen` / `xlfRegister` /
//! `xlAutoClose` behavior natively on Linux.

use core::ffi::c_void;
use core::ptr;
use core::sync::atomic::{AtomicPtr, Ordering};

use crate::error::AbiError;
use crate::xloper::{
    XL_FREE, XL_GET_NAME, XLBIT_XL_FREE, XLRET_SUCCESS, XLTYPE_MULTI, XLTYPE_STR, Xloper12,
};

/// Raw C-API signature of Excel's exported `MdCallBack12` router (`EXCEL12PROC`).
pub type Excel12Proc =
    unsafe extern "system" fn(i32, i32, *const *mut Xloper12, *mut Xloper12) -> i32;

static MOCK_CALLBACK: AtomicPtr<c_void> = AtomicPtr::new(ptr::null_mut());
#[cfg(target_os = "windows")]
static RESOLVED_CALLBACK: AtomicPtr<c_void> = AtomicPtr::new(ptr::null_mut());

#[cfg(target_os = "windows")]
#[link(name = "kernel32")]
unsafe extern "system" {
    fn GetModuleHandleW(lp_module_name: *const u16) -> *mut c_void;
    fn GetProcAddress(h_module: *mut c_void, lp_proc_name: *const i8) -> *mut c_void;
}

/// Install or clear a mock `MdCallBack12` callback for offline testing.
pub fn set_mock_callback(callback: Option<Excel12Proc>) {
    let ptr = callback.map_or(ptr::null_mut(), |f| f as *mut c_void);
    MOCK_CALLBACK.store(ptr, Ordering::SeqCst);
}

fn resolve_callback() -> Option<Excel12Proc> {
    let mock = MOCK_CALLBACK.load(Ordering::SeqCst);
    if !mock.is_null() {
        return Some(unsafe { core::mem::transmute::<*mut c_void, Excel12Proc>(mock) });
    }

    #[cfg(target_os = "windows")]
    {
        let cached = RESOLVED_CALLBACK.load(Ordering::Acquire);
        if !cached.is_null() {
            return Some(unsafe { core::mem::transmute::<*mut c_void, Excel12Proc>(cached) });
        }
        let hmod = unsafe { GetModuleHandleW(ptr::null()) };
        if hmod.is_null() {
            return None;
        }
        let proc_ptr = unsafe { GetProcAddress(hmod, c"MdCallBack12".as_ptr()) };
        if proc_ptr.is_null() {
            return None;
        }
        RESOLVED_CALLBACK.store(proc_ptr, Ordering::Release);
        Some(unsafe { core::mem::transmute::<*mut c_void, Excel12Proc>(proc_ptr) })
    }

    #[cfg(not(target_os = "windows"))]
    {
        None
    }
}

/// Invoke Excel's C-API (`Excel12v`) with `xlfn` and a slice of argument pointers.
pub fn excel12v(xlfn: i32, args: &mut [&mut Xloper12]) -> Result<Xloper12, AbiError> {
    let callback = resolve_callback().ok_or(AbiError::CallbackUnavailable)?;
    let count = i32::try_from(args.len()).map_err(|_| AbiError::ExcelCallbackFailed {
        xlfn,
        ret_code: crate::xloper::XLRET_INV_COUNT,
    })?;
    let mut ptrs: Vec<*mut Xloper12> = args.iter_mut().map(|op| (*op) as *mut Xloper12).collect();
    let mut res = Xloper12::nil();
    let ret = unsafe {
        callback(
            xlfn,
            count,
            if ptrs.is_empty() {
                ptr::null()
            } else {
                ptrs.as_mut_ptr().cast_const()
            },
            &mut res,
        )
    };
    if ret != XLRET_SUCCESS {
        return Err(AbiError::ExcelCallbackFailed {
            xlfn,
            ret_code: ret,
        });
    }
    Ok(res)
}

/// Release an Excel-allocated `XLOPER12` by calling `Excel12v(xlFree, ...)`.
pub fn xl_free(oper: &mut Xloper12) {
    let needs_free =
        (oper.xltype & XLBIT_XL_FREE) != 0 || matches!(oper.base_type(), XLTYPE_STR | XLTYPE_MULTI);
    if !needs_free {
        return;
    }
    let _ = excel12v(XL_FREE, &mut [oper]);
    *oper = Xloper12::nil();
}

/// RAII wrapper around an `XLOPER12` returned by Excel (calls `xlFree` on drop).
pub struct ExcelOwnedXloper12 {
    inner: Xloper12,
}

impl ExcelOwnedXloper12 {
    /// Wrap a raw `Xloper12` returned by `excel12v`.
    #[must_use]
    pub const fn new(inner: Xloper12) -> Self {
        Self { inner }
    }

    /// Borrow the raw `Xloper12`.
    #[must_use]
    pub const fn as_raw(&self) -> &Xloper12 {
        &self.inner
    }

    /// Mutably borrow the raw `Xloper12` (for passing into another `Excel12v` call).
    pub fn as_raw_mut(&mut self) -> &mut Xloper12 {
        &mut self.inner
    }
}

impl Drop for ExcelOwnedXloper12 {
    fn drop(&mut self) {
        xl_free(&mut self.inner);
    }
}

/// Query Excel for the active XLL module path (`xlGetName`).
pub fn xl_get_name() -> Result<ExcelOwnedXloper12, AbiError> {
    let mut empty: [&mut Xloper12; 0] = [];
    let res = excel12v(XL_GET_NAME, &mut empty)?;
    Ok(ExcelOwnedXloper12::new(res))
}
