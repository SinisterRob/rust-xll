//! End-to-end CLI, dry-run manifest, and native generated-code execution tests.
#![allow(clippy::expect_used, clippy::unwrap_used, clippy::panic)]

use std::fs;
use std::path::PathBuf;
use std::process::Command;

use tempfile::TempDir;
use xll_codegen::{XllConfig, transpile_from_config};

fn workspace_root() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("..")
        .join("..")
        .canonicalize()
        .expect("workspace root")
}

fn rust_xll_bin() -> PathBuf {
    PathBuf::from(env!("CARGO_BIN_EXE_rust-xll"))
}

#[test]
fn cli_dry_run_writes_reproducible_manifest_and_snapshot() {
    let root = workspace_root();
    let cfg_path = root.join("examples").join("sample-math").join("xll.yaml");
    let out_dir = TempDir::new().expect("tempdir");

    let status = Command::new(rust_xll_bin())
        .args([
            "build",
            "--config",
            &cfg_path.display().to_string(),
            "--output",
            &out_dir.path().display().to_string(),
            "--dry-run",
        ])
        .output()
        .expect("run rust-xll build --dry-run");
    assert!(
        status.status.success(),
        "dry-run failed: {}",
        String::from_utf8_lossy(&status.stderr)
    );

    let summary = String::from_utf8(status.stdout).unwrap();
    assert!(summary.contains("15 PE symbols expected"));
    assert!(!summary.contains("verified"));

    let manifest_path = out_dir.path().join("manifest.json");
    let snapshot_path = out_dir.path().join("config.snapshot.yaml");
    let gen_lib = out_dir.path().join("generated").join("src").join("lib.rs");
    let gen_def = out_dir.path().join("generated").join("exports.def");

    assert!(manifest_path.is_file());
    assert!(snapshot_path.is_file());
    assert!(gen_lib.is_file());
    assert!(gen_def.is_file());

    let manifest_json: serde_json::Value =
        serde_json::from_str(&fs::read_to_string(&manifest_path).expect("read manifest"))
            .expect("valid JSON");
    assert_eq!(manifest_json["dry_run"], true);
    assert_eq!(manifest_json["seed"], 42069);
    assert_eq!(manifest_json["target_triple"], "x86_64-pc-windows-msvc");
    assert_eq!(manifest_json["udfs"].as_array().expect("udfs").len(), 10);
}

#[test]
fn cli_init_produces_valid_starter_yaml() {
    let out_dir = TempDir::new().expect("tempdir");
    let yaml_path = out_dir.path().join("xll.yaml");
    let output = Command::new(rust_xll_bin())
        .args([
            "init",
            "--output",
            &yaml_path.display().to_string(),
            "--package",
            "demo-pkg",
            "--crate-name",
            "demo_pkg",
            "--target-path",
            r"C:\tools\new project",
        ])
        .output()
        .expect("run init");
    assert!(
        output.status.success(),
        "init failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let cfg = XllConfig::load(&yaml_path).expect("starter yaml must validate");
    assert_eq!(cfg.addin.name, "demo_pkg");
    assert_eq!(cfg.target.path, r"C:\tools\new project");
    assert_eq!(cfg.build.seed, 42069);
}

#[test]
fn cli_inspect_reports_the_same_catalog_as_build() {
    let config = workspace_root().join("examples/sample-math/xll.yaml");
    let out = TempDir::new().unwrap();
    let run = |args: &[&str]| {
        let output = Command::new(rust_xll_bin())
            .args(args)
            .args(["--json", "-c"])
            .arg(&config)
            .output()
            .unwrap();
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        serde_json::from_slice::<serde_json::Value>(&output.stdout).unwrap()
    };
    let inspected = run(&["inspect"]);
    let built = run(&[
        "build",
        "--dry-run",
        "--output",
        out.path().to_str().unwrap(),
    ]);
    assert_eq!(inspected["discovered_pub_functions"], 5);
    assert_eq!(inspected["discovered_pub_structs"], 2);
    assert_eq!(inspected["udfs"], built["udfs"]);
    assert_eq!(
        inspected["expected_pe_exports"],
        built["expected_pe_exports"]
    );
}

#[test]
fn generated_sample_math_wrapper_compiles_and_executes_natively() {
    let root = workspace_root();
    let sample_dir = root.join("examples").join("sample-math");
    let cfg = XllConfig::load(&sample_dir.join("xll.yaml")).expect("load config");
    let abi_path = root.join("crates").join("xll-abi");

    let generated = transpile_from_config(&cfg, &sample_dir, &abi_path).expect("transpile");
    let temp = TempDir::new().expect("tempdir");
    generated
        .write_to_dir(temp.path())
        .expect("write generated");

    // Append an integration test inside the generated wrapper crate that directly calls
    // the emitted extern "system" C-ABI UDFs and verifies values + zero memory leaks.
    let tests_dir = temp.path().join("tests");
    fs::create_dir_all(&tests_dir).expect("mkdir tests");
    let test_src = r#"
use sample_math_xll::{
    xlAddInManagerInfo12, xlAutoClose, xlAutoFree12, xll_add, xll_row_sums, xll_safe_div,
    xll_scale_vec, xll_summarize, xll_summarize_cumsum, xll_summarize_kv, xll_summarize_mean,
};
use xll_abi::{OwnedXloper12, XlErr, Xloper12, allocation_stats};

#[test]
fn execute_transpiled_udfs_end_to_end() {
    let before = allocation_stats();

    // 1. Scalar UDF: =SM.ADD(1.5, 2.25)
    let a = Xloper12::num(1.5);
    let b = Xloper12::num(2.25);
    let res = xll_add(&a, &b);
    assert_eq!(unsafe { &*res }.as_f64(), Some(3.75));
    unsafe { xlAutoFree12(res) };

    // 2. Result<f64, E> error handling: =SM.SAFE_DIV(10, 0) -> #VALUE!
    let ten = Xloper12::num(10.0);
    let zero = Xloper12::num(0.0);
    let err_res = xll_safe_div(&ten, &zero);
    assert_eq!(unsafe { &*err_res }.as_err_code(), Some(XlErr::Value.code()));
    unsafe { xlAutoFree12(err_res) };

    // 3. Optional argument + row spill: =SM.SCALE_VEC({2, 4, 6}, <missing>)
    let vec_in = OwnedXloper12::multi(
        1,
        3,
        vec![OwnedXloper12::num(2.0), OwnedXloper12::num(4.0), OwnedXloper12::num(6.0)],
    )
    .expect("vec");
    let missing = Xloper12::missing();
    let scaled = xll_scale_vec(vec_in.as_raw(), &missing);
    {
        let raw = unsafe { &*scaled };
        let (r, c, elems) = raw.as_multi().expect("row spill");
        assert_eq!((r, c), (1, 3));
        assert_eq!(elems[0].as_f64(), Some(2.0));
        assert_eq!(elems[1].as_f64(), Some(4.0));
        assert_eq!(elems[2].as_f64(), Some(6.0));
    }
    unsafe { xlAutoFree12(scaled) };

    let doubled = xll_scale_vec(vec_in.as_raw(), &Xloper12::num(2.0));
    let (rows, cols, cells) = unsafe { &*doubled }.as_multi().expect("row spill");
    assert_eq!((rows, cols), (1, 3));
    let values: Vec<_> = cells.iter().map(|c| c.as_f64().unwrap()).collect();
    assert_eq!(values, [4.0, 8.0, 12.0]);
    unsafe { xlAutoFree12(doubled) };

    // 4. 2D GridAdapter with blank -> NaN triangle cell: =SM.ROW_SUMS({10, 20; 30, <nil>})
    let tri = OwnedXloper12::multi(
        2,
        2,
        vec![
            OwnedXloper12::num(10.0),
            OwnedXloper12::num(20.0),
            OwnedXloper12::num(30.0),
            OwnedXloper12::nil(),
        ],
    )
    .expect("tri");
    let sums = xll_row_sums(tri.as_raw());
    {
        let raw = unsafe { &*sums };
        let (r, c, elems) = raw.as_multi().expect("col spill");
        assert_eq!((r, c), (2, 1));
        assert_eq!(elems[0].as_f64(), Some(30.0));
        assert_eq!(elems[1].as_f64(), Some(30.0));
    }
    unsafe { xlAutoFree12(sums) };

    // 5. Handle mode + auto-generated getter UDFs: =SM.SUMMARIZE -> =SM.SUMMARIZE.MEAN / CUMSUM
    let handle_ptr = xll_summarize(vec_in.as_raw());
    let handle_str = unsafe { &*handle_ptr }.as_string().expect("handle");
    assert!(handle_str.starts_with("sm#"));

    let mean_ptr = xll_summarize_mean(handle_ptr);
    assert_eq!(unsafe { &*mean_ptr }.as_f64(), Some(4.0));
    unsafe { xlAutoFree12(mean_ptr) };

    let cumsum_ptr = xll_summarize_cumsum(handle_ptr);
    {
        let (r, c, elems) = unsafe { &*cumsum_ptr }.as_multi().expect("cumsum");
        assert_eq!((r, c), (3, 1));
        assert_eq!(elems[0].as_f64(), Some(2.0));
        assert_eq!(elems[1].as_f64(), Some(6.0));
        assert_eq!(elems[2].as_f64(), Some(12.0));
    }
    unsafe { xlAutoFree12(cumsum_ptr) };
    unsafe { xlAutoFree12(handle_ptr) };

    // 6. Key-value table spill: =SM.SUMMARIZE_KV({2, 4, 6})
    let kv_ptr = xll_summarize_kv(vec_in.as_raw());
    {
        let (r, c, elems) = unsafe { &*kv_ptr }.as_multi().expect("kv");
        assert_eq!((r, c), (3, 2));
        assert_eq!(elems[0].as_string().as_deref(), Some("count"));
        assert_eq!(elems[1].as_f64(), Some(3.0));
        assert_eq!(elems[2].as_string().as_deref(), Some("sum"));
        assert_eq!(elems[3].as_f64(), Some(12.0));
        assert_eq!(elems[4].as_string().as_deref(), Some("mean"));
        assert_eq!(elems[5].as_f64(), Some(4.0));
    }
    unsafe { xlAutoFree12(kv_ptr) };

    // 7. Add-in manager info + xlAutoClose handle cleanup
    let act1 = Xloper12::int(1);
    let info = xlAddInManagerInfo12(&act1);
    assert_eq!(unsafe { &*info }.as_string().as_deref(), Some("Sample Math XLL"));
    unsafe { xlAutoFree12(info) };

    assert_eq!(xlAutoClose(), 1);
    assert!(xll_abi::handles::is_empty());

    drop(vec_in);
    drop(tri);
    assert_eq!(allocation_stats(), before, "zero DLL allocations leaked");
}
"#;
    fs::write(tests_dir.join("e2e.rs"), test_src).expect("write e2e test");

    let target_cache = root.join("target").join("generated-test-cache");
    let out = Command::new("cargo")
        .args([
            "test",
            "--manifest-path",
            &temp.path().join("Cargo.toml").display().to_string(),
            "--target-dir",
            &target_cache.display().to_string(),
        ])
        .output()
        .expect("run generated crate cargo test");
    assert!(
        out.status.success(),
        "generated sample-math runtime test failed!\nstdout:\n{}\nstderr:\n{}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
}

#[test]
fn generated_reserving_kernels_wrapper_executes_actuarial_benchmarks() {
    let root = workspace_root();
    let rk_cfg_dir = root.join("examples").join("reserving-kernels");
    let rk_cfg_path = rk_cfg_dir.join("xll.yaml");
    let cfg = XllConfig::load(&rk_cfg_path).expect("load reserving-kernels xll.yaml");
    let target_root = cfg.resolve_target_path(&rk_cfg_dir);
    if !target_root.join("Cargo.toml").is_file() {
        // Self-contained CI fallback when sibling reserving-kernels repo is absent.
        return;
    }

    let abi_path = root.join("crates").join("xll-abi");
    let generated = transpile_from_config(&cfg, &rk_cfg_dir, &abi_path).expect("transpile rk");
    assert_eq!(generated.udfs.len(), 34);

    let temp = TempDir::new().expect("tempdir");
    generated.write_to_dir(temp.path()).expect("write rk");

    let tests_dir = temp.path().join("tests");
    fs::create_dir_all(&tests_dir).expect("mkdir tests");
    let test_src = r#"
use reserving_kernels_xll::{
    xlAutoClose, xlAutoFree12, xll_cape_cod_elr, xll_chain_ladder,
    xll_chain_ladder_reserve, xll_ldf_vw, xll_mack, xll_mack_reserve,
    xll_mack_summary, xll_mack_tail_summary, xll_mack_total_reserve,
    xll_mack_total_standard_error, xll_odp_fit,
};
use xll_abi::{OwnedXloper12, Xloper12, allocation_stats};

fn sample_4x4_excel_triangle() -> OwnedXloper12 {
    // 4x4 cumulative paid triangle with blank lower-right cells (xltypeNil -> NaN).
    OwnedXloper12::multi(
        4,
        4,
        vec![
            OwnedXloper12::num(1000.0), OwnedXloper12::num(1500.0), OwnedXloper12::num(1700.0), OwnedXloper12::num(1800.0),
            OwnedXloper12::num(1200.0), OwnedXloper12::num(1800.0), OwnedXloper12::num(2000.0), OwnedXloper12::nil(),
            OwnedXloper12::num(1500.0), OwnedXloper12::num(2100.0), OwnedXloper12::nil(),       OwnedXloper12::nil(),
            OwnedXloper12::num(1800.0), OwnedXloper12::nil(),       OwnedXloper12::nil(),       OwnedXloper12::nil(),
        ],
    )
    .expect("4x4 triangle")
}

#[test]
fn reserving_kernels_udfs_match_published_math_and_leak_zero() {
    let before = allocation_stats();
    let tri = sample_4x4_excel_triangle();
    let tail = Xloper12::num(1.0);

    // 1. Volume-weighted LDFs (row spill: 1 x 3).
    let ldf_ptr = xll_ldf_vw(tri.as_raw());
    let ldfs: Vec<f64> = {
        let (r, c, elems) = unsafe { &*ldf_ptr }.as_multi().expect("ldf row");
        assert_eq!((r, c), (1, 3));
        elems.iter().map(|e| e.as_f64().expect("num")).collect()
    };
    assert!((ldfs[0] - (5400.0 / 3700.0)).abs() < 1e-12);
    assert!((ldfs[1] - (3700.0 / 3300.0)).abs() < 1e-12);
    assert!((ldfs[2] - (1800.0 / 1700.0)).abs() < 1e-12);

    // 2. Chain Ladder table spill (headers + 4 origin rows x 3 cols) and scalar reserve.
    let cl_ptr = xll_chain_ladder(tri.as_raw(), ldf_ptr, &tail);
    {
        let (r, c, elems) = unsafe { &*cl_ptr }.as_multi().expect("cl table");
        assert_eq!((r, c), (5, 3));
        assert_eq!(elems[0].as_string().as_deref(), Some("latest"));
        assert_eq!(elems[1].as_string().as_deref(), Some("ultimates"));
        assert_eq!(elems[2].as_string().as_deref(), Some("reserves"));
        // Origin 0 is fully developed -> reserve == 0.
        assert!((elems[5].as_f64().expect("r0")).abs() < 1e-12);
    }
    let cl_res_ptr = xll_chain_ladder_reserve(tri.as_raw(), ldf_ptr, &tail);
    let cl_total_reserve = unsafe { &*cl_res_ptr }.as_f64().expect("cl total reserve");
    assert!(cl_total_reserve > 1000.0);

    // 3. Cape Cod ELR.
    let prem = OwnedXloper12::multi(
        4,
        1,
        vec![
            OwnedXloper12::num(4000.0),
            OwnedXloper12::num(4500.0),
            OwnedXloper12::num(5000.0),
            OwnedXloper12::num(5500.0),
        ],
    )
    .expect("prem");
    let elr_ptr = xll_cape_cod_elr(tri.as_raw(), ldf_ptr, &tail, prem.as_raw());
    let cc_elr = unsafe { &*elr_ptr }.as_f64().expect("cc elr");
    assert!(cc_elr > 0.3 && cc_elr < 0.7);
    unsafe { xlAutoFree12(elr_ptr) };

    unsafe { xlAutoFree12(cl_res_ptr) };
    unsafe { xlAutoFree12(cl_ptr) };
    unsafe { xlAutoFree12(ldf_ptr) };

    // 4. Mack handle + field getters + summary consistency with Chain Ladder.
    let mack_handle = xll_mack(tri.as_raw(), &tail);
    assert!(unsafe { &*mack_handle }.as_string().expect("handle").starts_with("rk#"));

    let mack_res_ptr = xll_mack_total_reserve(mack_handle);
    let mack_total_res = unsafe { &*mack_res_ptr }.as_f64().expect("mack reserve");
    assert!((mack_total_res - cl_total_reserve).abs() < 1e-9);
    unsafe { xlAutoFree12(mack_res_ptr) };

    let mack_se_ptr = xll_mack_total_standard_error(mack_handle);
    let mack_se = unsafe { &*mack_se_ptr }.as_f64().expect("mack se");
    assert!(mack_se > 0.0 && mack_se.is_finite());
    unsafe { xlAutoFree12(mack_se_ptr) };

    let mack_vec_ptr = xll_mack_reserve(mack_handle);
    {
        let (r, c, _) = unsafe { &*mack_vec_ptr }.as_multi().expect("mack reserve col");
        assert_eq!((r, c), (4, 1));
    }
    unsafe { xlAutoFree12(mack_vec_ptr) };
    unsafe { xlAutoFree12(mack_handle) };

    // Mack summary KV spill + Mack (1999) tail-uncertainty summary.
    let mack_kv = xll_mack_summary(tri.as_raw(), &tail);
    let (r, c, _) = unsafe { &*mack_kv }.as_multi().expect("mack kv");
    assert_eq!((r, c), (4, 2));
    unsafe { xlAutoFree12(mack_kv) };

    let tf = Xloper12::num(1.05);
    let t_sig = Xloper12::num(0.001);
    let t_se = Xloper12::num(0.02);
    let mack_tail = xll_mack_tail_summary(tri.as_raw(), &tf, &t_sig, &t_se);
    {
        let (r, c, elems) = unsafe { &*mack_tail }.as_multi().expect("mack tail kv");
        assert_eq!((r, c), (4, 2));
        // Tail SE strictly increases total standard error over fixed-tail SE.
        let tail_total_se = elems[5].as_f64().expect("tail total se");
        assert!(tail_total_se > mack_se);
    }
    unsafe { xlAutoFree12(mack_tail) };

    // 5. ODP GLM fit with omitted optional enum policy (defaults to Strict).
    let missing = Xloper12::missing();
    let odp = xll_odp_fit(tri.as_raw(), &tail, &missing);
    {
        let (r, c, elems) = unsafe { &*odp }.as_multi().expect("odp kv");
        assert_eq!((r, c), (8, 2));
        assert_eq!(elems[8].as_string().as_deref(), Some("total_reserve"));
        assert!((elems[9].as_f64().expect("odp reserve") - cl_total_reserve).abs() < 1e-8);
    }
    unsafe { xlAutoFree12(odp) };

    assert_eq!(xlAutoClose(), 1);
    assert!(xll_abi::handles::is_empty());

    drop(prem);
    drop(tri);
    assert_eq!(allocation_stats(), before, "zero DLL allocations leaked");
}
"#;
    fs::write(tests_dir.join("e2e_rk.rs"), test_src).expect("write rk test");

    let target_cache = root.join("target").join("generated-test-cache");
    let out = Command::new("cargo")
        .args([
            "test",
            "--manifest-path",
            &temp.path().join("Cargo.toml").display().to_string(),
            "--target-dir",
            &target_cache.display().to_string(),
        ])
        .output()
        .expect("run generated rk test");
    assert!(
        out.status.success(),
        "generated reserving-kernels runtime test failed!\nstdout:\n{}\nstderr:\n{}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
}

#[test]
fn repeated_builds_track_module_resolution_and_restore_modified_outputs() {
    let project = TempDir::new().unwrap();
    let root = project.path();
    let out = root.join("out");
    let src = root.join("src");
    fs::create_dir_all(src.join("nested")).unwrap();
    let config = root.join("xll.yaml");
    let yaml = "addin: {name: sample, display_name: Sample}
target: {package: sample, crate_name: sample, path: '.'}
exports: [{rust_path: 'nested::add'}]";
    fs::write(&config, yaml).unwrap();
    let body = |n: &str| format!("pub fn add({n}: f64) -> f64 {{ {n} }}");
    fs::write(
        src.join("lib.rs"),
        format!("pub mod nested;\n//{}", " ".repeat(150_000)),
    )
    .unwrap();
    let nested = src.join("nested/mod.rs");
    fs::write(&nested, body("x")).unwrap();
    let run = || {
        Command::new(rust_xll_bin())
            .args(["build", "--dry-run", "--json", "-c"])
            .arg(&config)
            .arg("-o")
            .arg(&out)
            .output()
            .unwrap()
    };
    let catalog = || {
        let result = run();
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        serde_json::from_slice::<serde_json::Value>(&result.stdout).unwrap()["udfs"].clone()
    };
    let original = catalog();
    let cache = out.join(".rust-xll-cache.json");
    let saved = fs::read(&cache).unwrap();
    let epoch = std::time::SystemTime::UNIX_EPOCH;
    fs::File::options()
        .write(true)
        .open(&cache)
        .unwrap()
        .set_modified(epoch)
        .unwrap();
    assert_eq!(original, catalog());
    assert_eq!(cache.metadata().unwrap().modified().unwrap(), epoch);

    fs::write(&cache, b"broken").unwrap();
    assert_eq!(original, catalog());
    assert_eq!(fs::read(&cache).unwrap(), saved);
    fs::remove_file(&cache).unwrap();
    assert_eq!(original, catalog());
    assert_eq!(fs::read(&cache).unwrap(), saved);
    let metadata = out.join("generated/xll_metadata.json");
    fs::remove_file(&metadata).unwrap();
    assert_eq!(original, catalog());
    assert!(metadata.is_file());
    let wrapper = out.join("generated/src/lib.rs");
    let clean = fs::read(&wrapper).unwrap();
    fs::write(&wrapper, "edited").unwrap();
    assert_eq!(original, catalog());
    assert_eq!(fs::read(&wrapper).unwrap(), clean);
    let stamp = nested.metadata().unwrap().modified().unwrap();
    fs::write(&nested, body("y")).unwrap();
    fs::File::options()
        .write(true)
        .open(&nested)
        .unwrap()
        .set_modified(stamp)
        .unwrap();
    assert_eq!(catalog()[0]["arg_names"][0], "y");
    let direct = src.join("nested.rs");
    fs::write(&direct, body("z")).unwrap();
    assert_eq!(catalog()[0]["arg_names"][0], "z");
    fs::write(
        &config,
        yaml.replace("name: sample,", "name: sample, function_prefix: 'DEMO.',"),
    )
    .unwrap();
    assert_eq!(catalog()[0]["excel_name"], "DEMO.NESTED_ADD");
    fs::write(&direct, "pub fn add(").unwrap();
    assert!(!run().status.success());
    fs::remove_file(direct).unwrap();
    assert_eq!(catalog()[0]["arg_names"][0], "y");
}
