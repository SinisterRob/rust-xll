//! Excel UDF registration (`xlfRegister`), unregistration (`xlfUnregister`),
//! and add-in lifecycle helpers (`xlAutoOpen`, `xlAutoClose`, `xlAddInManagerInfo12`).

use std::sync::{Mutex, OnceLock};

use crate::callback::{excel12v, xl_get_name};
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

fn registered_ids() -> &'static Mutex<Vec<f64>> {
    static IDS: OnceLock<Mutex<Vec<f64>>> = OnceLock::new();
    IDS.get_or_init(|| Mutex::new(Vec::new()))
}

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
        let mut proc_name = OwnedXloper12::str_truncated(spec.c_name, MAX_WIZARD_STR_LEN);
        let mut type_text = OwnedXloper12::str_truncated(spec.type_text, MAX_WIZARD_STR_LEN);
        let mut func_text = OwnedXloper12::str_truncated(spec.excel_name, MAX_WIZARD_STR_LEN);
        let mut arg_text = OwnedXloper12::str_truncated(spec.arg_names, MAX_WIZARD_STR_LEN);
        let mut macro_type = OwnedXloper12::int(1); // 1 = worksheet function
        let mut category = OwnedXloper12::str_truncated(spec.category, MAX_WIZARD_STR_LEN);
        let mut shortcut = OwnedXloper12::missing();
        let mut help_topic = OwnedXloper12::missing();
        let mut func_help = OwnedXloper12::str_truncated(spec.function_help, MAX_WIZARD_STR_LEN);

        let mut arg_help_opers: Vec<OwnedXloper12> = spec
            .arg_helps
            .iter()
            .enumerate()
            .map(|(idx, text)| {
                if idx + 1 == spec.arg_helps.len() {
                    let padded = format!("{text}  ");
                    OwnedXloper12::str_truncated(&padded, MAX_WIZARD_STR_LEN)
                } else {
                    OwnedXloper12::str_truncated(text, MAX_WIZARD_STR_LEN)
                }
            })
            .collect();

        let mut arg_refs: Vec<&mut Xloper12> = Vec::with_capacity(10 + arg_help_opers.len());
        arg_refs.push(xll_name.as_raw_mut());
        arg_refs.push(proc_name.as_raw_mut());
        arg_refs.push(type_text.as_raw_mut());
        arg_refs.push(func_text.as_raw_mut());
        arg_refs.push(arg_text.as_raw_mut());
        arg_refs.push(macro_type.as_raw_mut());
        arg_refs.push(category.as_raw_mut());
        arg_refs.push(shortcut.as_raw_mut());
        arg_refs.push(help_topic.as_raw_mut());
        arg_refs.push(func_help.as_raw_mut());
        for help_oper in &mut arg_help_opers {
            arg_refs.push(help_oper.as_raw_mut());
        }

        let res = excel12v(XLF_REGISTER, &mut arg_refs)?;
        if let Some(reg_id) = res.as_f64() {
            ids.push(reg_id);
        }
    }

    let count = ids.len();
    let mut guard = registered_ids()
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    guard.extend(ids);
    Ok(count)
}

/// Unregister every function previously registered by [`register_udfs`] and clear the handle store.
pub fn unregister_all() -> usize {
    handles::clear();
    let ids: Vec<f64> = {
        let mut guard = registered_ids()
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        core::mem::take(&mut *guard)
    };
    let mut unregistered = 0;
    for id in ids {
        let mut id_oper = OwnedXloper12::num(id);
        if excel12v(XLF_UNREGISTER, &mut [id_oper.as_raw_mut()]).is_ok() {
            unregistered += 1;
        }
    }
    unregistered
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
