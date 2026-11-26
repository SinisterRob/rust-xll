//! Pure-Rust 64-bit Microsoft Excel XLL (`XLOPER12`) ABI runtime.
//!
//! Zero external crates and zero Microsoft C SDK dependencies. Provides:
//!
//! * Exact 64-bit `#[repr(C)]` [`xloper::Xloper12`] layout (`sizeof == 32`, `align == 8`).
//! * Lazy Win32 `MdCallBack12` resolution with an offline mock hook ([`callback`]).
//! * Bidirectional marshalling for scalars, 1D slices, 2D grids with blank-cell policies,
//!   dynamic array spill tables, and panic-safe UDF execution ([`convert`]).
//! * Thread-safe opaque object handle storage ([`handles`]).
//! * `xlfRegister` / `xlfUnregister` / `xlAddInManagerInfo12` lifecycle helpers ([`register`]).

pub mod callback;
pub mod convert;
pub mod error;
pub mod handles;
pub mod register;
pub mod xloper;

pub use convert::{BlankPolicy, ErrorMode, Grid2D, VectorOrientation, catch_udf};
pub use error::{AbiError, XlErr};
pub use register::{UdfSpec, addin_manager_info, register_udfs, unregister_all};
pub use xloper::{AllocationStats, OwnedXloper12, Xloper12, allocation_stats, free_dll_xloper};

#[cfg(test)]
#[allow(clippy::expect_used, clippy::unwrap_used, clippy::panic)]
mod tests {
    use core::mem::{align_of, offset_of, size_of};
    use std::sync::{Mutex, OnceLock};

    use super::*;
    use crate::callback::set_mock_callback;
    use crate::xloper::{
        XL_FREE, XL_GET_NAME, XLBIT_DLL_FREE, XLF_REGISTER, XLF_UNREGISTER, XLRET_SUCCESS,
        XLTYPE_ERR, XLTYPE_MULTI, XLTYPE_NUM, XLTYPE_STR,
    };

    fn alloc_test_lock() -> std::sync::MutexGuard<'static, ()> {
        static LOCK: OnceLock<Mutex<()>> = OnceLock::new();
        LOCK.get_or_init(|| Mutex::new(()))
            .lock()
            .unwrap_or_else(|p| p.into_inner())
    }

    #[test]
    fn xloper12_x64_layout_matches_microsoft_sdk() {
        assert_eq!(size_of::<Xloper12>(), 32);
        assert_eq!(align_of::<Xloper12>(), 8);
        assert_eq!(offset_of!(Xloper12, val), 0);
        assert_eq!(offset_of!(Xloper12, xltype), 24);
    }

    #[test]
    fn dll_return_and_autofree_leak_zero_allocations() {
        let _guard = alloc_test_lock();
        let before = allocation_stats();
        let table = convert::to_xloper_column_table(
            Some(&["origin", "reserve"]),
            vec![
                vec![OwnedXloper12::num(1.0), OwnedXloper12::num(2.0)],
                vec![OwnedXloper12::num(100.5), OwnedXloper12::num(250.25)],
            ],
        )
        .expect("table");
        let ptr = table.into_dll_return();
        assert!(!ptr.is_null());
        let raw = unsafe { &*ptr };
        assert_eq!(raw.xltype, XLTYPE_MULTI | XLBIT_DLL_FREE);
        let (rows, cols, slice) = raw.as_multi().expect("multi");
        assert_eq!((rows, cols), (3, 2));
        assert_eq!(slice[0].as_string().as_deref(), Some("origin"));
        assert_eq!(slice[1].as_string().as_deref(), Some("reserve"));
        assert_eq!(slice[2].as_f64(), Some(1.0));
        assert_eq!(slice[5].as_f64(), Some(250.25));

        unsafe { free_dll_xloper(ptr) };
        let after = allocation_stats();
        assert_eq!(after, before);
    }

    #[test]
    fn grid2d_coerces_blank_cells_to_nan_for_triangles() {
        let _guard = alloc_test_lock();
        let grid_oper = OwnedXloper12::multi(
            2,
            2,
            vec![
                OwnedXloper12::num(100.0),
                OwnedXloper12::num(150.0),
                OwnedXloper12::num(120.0),
                OwnedXloper12::nil(),
            ],
        )
        .expect("multi");
        let grid =
            convert::from_xloper_grid2d(grid_oper.as_raw(), "tri", BlankPolicy::Nan).expect("grid");
        assert_eq!(grid.rows, 2);
        assert_eq!(grid.cols, 2);
        assert_eq!(grid.data[0], 100.0);
        assert_eq!(grid.data[1], 150.0);
        assert_eq!(grid.data[2], 120.0);
        assert!(grid.data[3].is_nan());

        let err = convert::from_xloper_grid2d(grid_oper.as_raw(), "tri", BlankPolicy::Error)
            .expect_err("blank should fail under BlankPolicy::Error");
        assert_eq!(
            err,
            AbiError::BlankCellNotAllowed {
                arg: "tri",
                row: 1,
                col: 1
            }
        );
    }

    #[test]
    fn vec_f64_rejects_2d_matrix_and_accepts_row_or_column() {
        let _guard = alloc_test_lock();
        let row_oper = OwnedXloper12::multi(
            1,
            3,
            vec![
                OwnedXloper12::num(1.0),
                OwnedXloper12::num(2.0),
                OwnedXloper12::num(3.0),
            ],
        )
        .expect("row");
        let v = convert::from_xloper_vec_f64(row_oper.as_raw(), "v", BlankPolicy::Error)
            .expect("row vec");
        assert_eq!(v, vec![1.0, 2.0, 3.0]);

        let mat_oper = OwnedXloper12::multi(
            2,
            2,
            vec![
                OwnedXloper12::num(1.0),
                OwnedXloper12::num(2.0),
                OwnedXloper12::num(3.0),
                OwnedXloper12::num(4.0),
            ],
        )
        .expect("mat");
        let err = convert::from_xloper_vec_f64(mat_oper.as_raw(), "v", BlankPolicy::Error)
            .expect_err("2D matrix must fail");
        assert_eq!(
            err,
            AbiError::Expected1DRange {
                arg: "v",
                rows: 2,
                cols: 2
            }
        );
    }

    #[test]
    fn catch_udf_contains_panics_and_domain_errors() {
        let _guard = alloc_test_lock();
        let before = allocation_stats();
        let panic_ptr = catch_udf(
            ErrorMode::ErrorString,
            || -> Result<OwnedXloper12, AbiError> {
                panic!("boom");
            },
        );
        let raw = unsafe { &*panic_ptr };
        assert_eq!(raw.base_type(), XLTYPE_STR);
        let msg = raw.as_string().expect("string");
        assert!(msg.contains("boom"), "unexpected message: {msg}");
        unsafe { free_dll_xloper(panic_ptr) };

        let err_ptr = catch_udf(
            ErrorMode::ExcelError,
            || -> Result<OwnedXloper12, AbiError> { Err(AbiError::NotFinite { arg: "x" }) },
        );
        let raw_err = unsafe { &*err_ptr };
        assert_eq!(raw_err.base_type(), XLTYPE_ERR);
        assert_eq!(raw_err.as_err_code(), Some(XlErr::Num.code()));
        unsafe { free_dll_xloper(err_ptr) };

        assert_eq!(allocation_stats(), before);
    }

    #[test]
    fn handle_store_roundtrip_and_type_check() {
        let h = handles::insert("rk", vec![1.0_f64, 2.0, 3.0]);
        assert!(h.starts_with("rk#"));
        let val = handles::get::<Vec<f64>>(&h, "Vec<f64>").expect("get");
        assert_eq!(*val, vec![1.0, 2.0, 3.0]);
        let bad = handles::get::<String>(&h, "String").expect_err("wrong type");
        assert!(matches!(bad, AbiError::HandleTypeMismatch { .. }));
        assert!(handles::remove(&h));
        let missing = handles::get::<Vec<f64>>(&h, "Vec<f64>").expect_err("removed");
        assert!(matches!(missing, AbiError::UnknownHandle { .. }));
    }

    #[derive(Debug, Default)]
    struct MockLog {
        registered: Vec<(String, String, String, String, Vec<String>)>,
        unregistered: Vec<f64>,
        freed_count: usize,
    }

    fn mock_log() -> &'static Mutex<MockLog> {
        static LOG: OnceLock<Mutex<MockLog>> = OnceLock::new();
        LOG.get_or_init(|| Mutex::new(MockLog::default()))
    }

    unsafe extern "system" fn mock_excel12(
        xlfn: i32,
        coper: i32,
        rgpxloper12: *const *mut Xloper12,
        res: *mut Xloper12,
    ) -> i32 {
        let mut log = mock_log().lock().expect("lock");
        match xlfn {
            XL_GET_NAME => {
                let str_ptr = crate::xloper::alloc_xl_string("C:\\addins\\test.xll").expect("str");
                unsafe {
                    *res = Xloper12 {
                        val: crate::xloper::Xloper12Val { str: str_ptr },
                        xltype: XLTYPE_STR,
                    };
                }
                XLRET_SUCCESS
            }
            XL_FREE => {
                if coper == 1 && !rgpxloper12.is_null() {
                    let op = unsafe { &mut **rgpxloper12 };
                    if op.base_type() == XLTYPE_STR {
                        unsafe { crate::xloper::free_xl_string(op.val.str) };
                        op.val.str = core::ptr::null_mut();
                    }
                    log.freed_count += 1;
                }
                XLRET_SUCCESS
            }
            XLF_REGISTER => {
                let args = unsafe { core::slice::from_raw_parts(rgpxloper12, coper as usize) };
                let get_s = |idx: usize| -> String {
                    unsafe { &*args[idx] }.as_string().unwrap_or_default()
                };
                let mut arg_helps = Vec::new();
                for idx in 10..args.len() {
                    arg_helps.push(get_s(idx));
                }
                log.registered
                    .push((get_s(1), get_s(2), get_s(3), get_s(4), arg_helps));
                let id = log.registered.len() as f64;
                unsafe {
                    *res = Xloper12::num(id);
                }
                XLRET_SUCCESS
            }
            XLF_UNREGISTER => {
                if coper == 1 && !rgpxloper12.is_null() {
                    if let Some(id) = unsafe { &**rgpxloper12 }.as_f64() {
                        log.unregistered.push(id);
                    }
                }
                unsafe {
                    *res = Xloper12::bool(true);
                }
                XLRET_SUCCESS
            }
            _ => XLRET_SUCCESS,
        }
    }

    #[test]
    fn register_and_unregister_roundtrip_via_mock_excel() {
        let _guard = alloc_test_lock();
        let specs = [UdfSpec {
            c_name: "xll_add",
            excel_name: "MATH.ADD",
            type_text: "QQQ$",
            arg_names: "a, b",
            category: "Math",
            function_help: "Add two numbers.",
            arg_helps: &["Left operand", "Right operand"],
        }];

        set_mock_callback(Some(mock_excel12));
        let count = register_udfs(&specs).expect("register");
        assert_eq!(count, 1);

        let unreg = unregister_all();
        set_mock_callback(None);
        assert_eq!(unreg, 1);

        let log = mock_log().lock().expect("lock");
        assert_eq!(log.registered.len(), 1);
        assert_eq!(log.registered[0].0, "xll_add");
        assert_eq!(log.registered[0].1, "QQQ$");
        assert_eq!(log.registered[0].2, "MATH.ADD");
        assert_eq!(log.registered[0].3, "a, b");
        // Final argument help is padded with two trailing spaces for Excel wizard safety.
        assert_eq!(log.registered[0].4, vec!["Left operand", "Right operand  "]);
        assert_eq!(log.unregistered, vec![1.0]);
        assert_eq!(log.freed_count, 1);
    }

    #[test]
    fn addin_manager_info_returns_name_for_action_1() {
        let _guard = alloc_test_lock();
        let action_1 = Xloper12::int(1);
        let ptr = addin_manager_info(&action_1, "Reserving Kernels");
        let raw = unsafe { &*ptr };
        assert_eq!(raw.base_type(), XLTYPE_STR);
        assert_eq!(raw.as_string().as_deref(), Some("Reserving Kernels"));
        unsafe { free_dll_xloper(ptr) };

        let action_0 = Xloper12::int(0);
        let ptr_err = addin_manager_info(&action_0, "Reserving Kernels");
        let raw_err = unsafe { &*ptr_err };
        assert_eq!(raw_err.base_type(), XLTYPE_ERR);
        assert_eq!(raw_err.as_err_code(), Some(XlErr::Value.code()));
        unsafe { free_dll_xloper(ptr_err) };
    }

    #[test]
    fn numeric_scalar_and_option_conversions() {
        let num = Xloper12::num(42.0);
        assert_eq!(convert::from_xloper_usize(&num, "n").expect("usize"), 42);
        assert_eq!(convert::from_xloper_u32(&num, "n").expect("u32"), 42);
        assert_eq!(convert::from_xloper_i64(&num, "n").expect("i64"), 42);

        let missing = Xloper12::missing();
        assert_eq!(
            convert::from_xloper_option(&missing, "opt", convert::from_xloper_f64).expect("opt"),
            None
        );
        assert_eq!(
            convert::from_xloper_option(&num, "opt", convert::from_xloper_f64).expect("opt"),
            Some(42.0)
        );
        let frac = Xloper12::num(1.5);
        assert!(convert::from_xloper_usize(&frac, "n").is_err());

        let inf_out = convert::to_xloper_f64(f64::INFINITY);
        assert_eq!(inf_out.as_raw().base_type(), XLTYPE_ERR);
        assert_eq!(inf_out.as_raw().as_err_code(), Some(XlErr::Num.code()));
        let ok_out = convert::to_xloper_f64(3.25);
        assert_eq!(ok_out.as_raw().base_type(), XLTYPE_NUM);
        assert_eq!(ok_out.as_raw().as_f64(), Some(3.25));
    }
}
