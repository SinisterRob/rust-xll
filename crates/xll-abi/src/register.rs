//! Excel UDF registration (`xlfRegister`), unregistration (`xlfUnregister`),
//! and add-in lifecycle helpers (`xlAutoOpen`, `xlAutoClose`, `xlAddInManagerInfo12`).

use std::sync::Mutex;

use crate::callback::{ExcelOwnedXloper12, excel12v, xl_get_name};
use crate::error::{AbiError, XlErr};
use crate::handles;
use crate::xloper::{MAX_WIZARD_STR_LEN, OwnedXloper12, XLF_REGISTER, XLF_UNREGISTER, Xloper12};

/// Metadata describing a single exported Excel UDF.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct UdfSpec {
    /// Exported C symbol name in the DLL/XLL (case-sensitive).
    pub c_name: &'static str,
    /// Formula name visible to Excel users (e.g. `"RK.MACK"`).
    pub excel_name: &'static str,
    /// `xlfRegister` type string (e.g. `"QQQ$"` for 2 `LPXLOPER12` args, thread-safe).
    pub type_text: &'static str,
    /// Comma-separated argument names shown in the Function Wizard.
    pub arg_names: &'static str,
    /// Excel Function Wizard category.
    pub category: &'static str,
    /// Function description shown in the Function Wizard.
    pub function_help: &'static str,
    /// Per-argument descriptions shown in the Function Wizard.
    pub arg_helps: &'static [&'static str],
}

static IDS: Mutex<Vec<f64>> = Mutex::new(Vec::new());

/// Register all `specs` with Excel during `xlAutoOpen`.
///
/// Follows the Microsoft Excel XLL SDK `xlfRegister` (Form 1) parameter order,
/// truncates Function Wizard strings to 255 UTF-16 code units, and pads the
/// final argument help string with two trailing spaces to work around Excel's
/// historical Function Wizard 2-character truncation quirk.
pub fn register_udfs(specs: &[UdfSpec]) -> Result<usize, AbiError> {
    let mut xll_name = xl_get_name()?;
    let mut ids = Vec::with_capacity(specs.len());

    for spec in specs {
        match register_one(xll_name.as_raw_mut(), spec) {
            Ok(id) => ids.push(id),
            Err(err) => {
                unregister(ids);
                return Err(err);
            }
        }
    }
    IDS.lock()
        .unwrap_or_else(std::sync::PoisonError::into_inner)
        .extend(ids);
    Ok(specs.len())
}

fn register_one(name: &mut Xloper12, spec: &UdfSpec) -> Result<f64, AbiError> {
    let text = |s: &str| OwnedXloper12::str_truncated(s, MAX_WIZARD_STR_LEN);
    let mut args = vec![
        text(spec.c_name),
        text(spec.type_text),
        text(spec.excel_name),
        text(spec.arg_names),
        OwnedXloper12::int(1), // worksheet function
        text(spec.category),
        OwnedXloper12::missing(),
        OwnedXloper12::missing(),
        text(spec.function_help),
    ];
    if let Some((last, rest)) = spec.arg_helps.split_last() {
        args.extend(rest.iter().map(|s| text(s)));
        args.push(text(&format!("{last}  ")));
    }
    let mut refs = Vec::with_capacity(1 + args.len());
    refs.push(name);
    refs.extend(args.iter_mut().map(OwnedXloper12::as_raw_mut));
    let result = ExcelOwnedXloper12::new(excel12v(XLF_REGISTER, &mut refs)?);
    result.as_raw().as_f64().ok_or_else(|| {
        AbiError::DomainError(format!("Excel did not register '{}'", spec.excel_name))
    })
}

/// Unregister every function previously registered by [`register_udfs`] and clear the handle store.
pub fn unregister_all() -> usize {
    handles::clear();
    let ids = core::mem::take(
        &mut *IDS
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner),
    );
    unregister(ids)
}

fn unregister(ids: Vec<f64>) -> usize {
    ids.into_iter()
        .filter(|&id| excel12v(XLF_UNREGISTER, &mut [&mut Xloper12::num(id)]).is_ok())
        .count()
}

/// Implementation helper for `xlAddInManagerInfo12`.
///
/// Returns the add-in display name when `px_action == 1`, otherwise `#VALUE!`.
#[must_use]
#[allow(clippy::not_unsafe_ptr_arg_deref)]
pub fn addin_manager_info(px_action: *const Xloper12, display_name: &str) -> *mut Xloper12 {
    if !px_action.is_null() {
        let op = unsafe { &*px_action };
        if op.as_f64() == Some(1.0) {
            return OwnedXloper12::str_truncated(display_name, MAX_WIZARD_STR_LEN)
                .into_dll_return();
        }
    }
    OwnedXloper12::err(XlErr::Value).into_dll_return()
}
