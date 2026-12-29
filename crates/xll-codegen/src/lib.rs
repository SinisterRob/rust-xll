//! Config-first `syn` AST transpiler from pure-Rust libraries to 64-bit Excel XLL wrappers.

pub mod config;
pub mod emit;
pub mod error;
pub mod inspect;
pub mod types;

use std::path::Path;

pub use config::{
    AddinConfig, BlankPolicyConfig, BuildBackend, BuildConfig, BuildProfile, EnumAdapterConfig,
    ErrorModeConfig, ExportSpec, GridAdapterConfig, ReturnMode, StructAdapterConfig,
    StructAdapterField, TargetConfig, VectorOrientationConfig, XllConfig,
};
pub use emit::{
    AbiDependency, ExportedUdfRecord, GeneratedCrate, LIFECYCLE_EXPORTS, generate_wrapper_crate,
    generate_wrapper_crate_with_abi,
};
pub use error::CodegenError;
pub use inspect::{CrateIndex, FnParam, InspectedField, InspectedFn, InspectedStruct};

/// High-level entry point: load `xll.yaml`, inspect the target crate, and emit the XLL wrapper crate
/// referencing a local `xll-abi` path.
pub fn transpile_from_config(
    config: &XllConfig,
    config_dir: &Path,
    xll_abi_path: &Path,
) -> Result<GeneratedCrate, CodegenError> {
    let abi_abs = xll_abi_path
        .canonicalize()
        .unwrap_or_else(|_| xll_abi_path.to_path_buf());
    transpile_from_config_with_abi(config, config_dir, AbiDependency::Path(&abi_abs))
}

/// High-level entry point: load `xll.yaml`, inspect the target crate, and emit the XLL wrapper crate
/// using the specified [`AbiDependency`] strategy for `xll-abi`.
pub fn transpile_from_config_with_abi(
    config: &XllConfig,
    config_dir: &Path,
    xll_abi: AbiDependency<'_>,
) -> Result<GeneratedCrate, CodegenError> {
    let target_root = config.resolve_target_path(config_dir);
    let index = CrateIndex::inspect_crate(&target_root)?;
    let target_abs = target_root
        .canonicalize()
        .unwrap_or_else(|_| target_root.clone());
    generate_wrapper_crate_with_abi(config, &index, &target_abs, xll_abi)
}

#[cfg(test)]
#[allow(clippy::expect_used, clippy::unwrap_used, clippy::panic)]
mod tests {
    use std::path::PathBuf;

    use super::*;

    fn workspace_root() -> PathBuf {
        PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("..")
            .join("..")
            .canonicalize()
            .expect("workspace root")
    }

    #[test]
    fn sample_math_transpiles_deterministically() {
        let root = workspace_root();
        let sample_dir = root.join("examples").join("sample-math");
        let cfg = XllConfig::load(&sample_dir.join("xll.yaml")).expect("load config");
        let abi = root.join("crates").join("xll-abi");

        let gen1 = transpile_from_config(&cfg, &sample_dir, &abi).expect("codegen 1");
        let gen2 = transpile_from_config(&cfg, &sample_dir, &abi).expect("codegen 2");
        assert_eq!(gen1, gen2, "codegen must be bit-for-bit deterministic");

        // 6 base exports + 4 handle getters for SeriesStats = 10 UDFs.
        assert_eq!(gen1.udfs.len(), 10);
        assert!(gen1.udfs.iter().any(|u| u.excel_name == "SM.ADD"));
        assert!(gen1.udfs.iter().any(|u| u.excel_name == "SM.ROW_SUMS"));
        assert!(gen1.udfs.iter().any(|u| u.excel_name == "SM.SUMMARIZE"));
        assert!(
            gen1.udfs
                .iter()
                .any(|u| u.excel_name == "SM.SUMMARIZE.MEAN")
        );
        assert!(
            gen1.udfs
                .iter()
                .any(|u| u.excel_name == "SM.SUMMARIZE.CUMSUM")
        );
        assert!(gen1.udfs.iter().any(|u| u.excel_name == "SM.SUMMARIZE_KV"));

        // Verify exports.def contains all lifecycle exports + UDF symbols.
        for lifecycle in LIFECYCLE_EXPORTS {
            assert!(gen1.exports_def.contains(lifecycle), "missing {lifecycle}");
        }
        assert!(gen1.lib_rs.contains("pub extern \"system\" fn xll_add("));
        assert!(gen1.lib_rs.contains("sample_math::MatrixView"));
    }

    #[test]
    fn writing_an_unchanged_wrapper_preserves_cargo_inputs() {
        let root = workspace_root();
        let dir = root.join("examples/sample-math");
        let cfg = XllConfig::load(&dir.join("xll.yaml")).unwrap();
        let generated = transpile_from_config(&cfg, &dir, &root.join("crates/xll-abi")).unwrap();
        let out = tempfile::tempdir().unwrap();
        generated.write_to_dir(out.path()).unwrap();
        let path = out.path().join("src/lib.rs");
        let file = std::fs::File::options().write(true).open(&path).unwrap();
        let stamp = std::time::UNIX_EPOCH + std::time::Duration::from_secs(1_000_000_000);
        file.set_modified(stamp).unwrap();
        drop(file);
        generated.write_to_dir(out.path()).unwrap();
        assert_eq!(path.metadata().unwrap().modified().unwrap(), stamp);
        std::fs::write(&path, "stale").unwrap();
        generated.write_to_dir(out.path()).unwrap();
        assert_eq!(std::fs::read_to_string(path).unwrap(), generated.lib_rs);
    }

    #[test]
    fn rejects_collisions_with_implicit_exports() {
        let root = workspace_root();
        let dir = root.join("examples/sample-math");
        let mut cfg = XllConfig::load(&dir.join("xll.yaml")).unwrap();
        for (c, excel) in [
            ("xlAutoOpen", "ADD"),
            ("xll_summarize_mean", "ADD"),
            ("xll_add", "summarize.mean"),
        ] {
            cfg.exports[0].c_name = Some(c.into());
            cfg.exports[0].excel_name = Some(excel.into());
            let err = transpile_from_config(&cfg, &dir, &root.join("crates/xll-abi")).unwrap_err();
            assert!(err.to_string().contains("duplicate"));
        }
    }

    #[test]
    fn optional_adapters_are_never_silently_replaced_with_none() {
        let dir = workspace_root().join("examples/sample-math");
        let cfg = XllConfig::load(&dir.join("xll.yaml")).unwrap();
        let ty = syn::parse_str("Option<MatrixView>").unwrap();
        let err = types::classify_param(&ty, &cfg, &CrateIndex::default(), "", "sum", "grid")
            .unwrap_err();
        assert!(matches!(err, CodegenError::UnsupportedType { .. }));
    }

    #[test]
    fn nested_modules_and_associated_functions_keep_their_own_paths() {
        let root = tempfile::tempdir().unwrap();
        let src = root.path().join("src");
        std::fs::create_dir_all(src.join("outer/inner")).unwrap();
        std::fs::write(src.join("lib.rs"), "pub mod outer;").unwrap();
        std::fs::write(src.join("outer.rs"), "pub mod inner { pub mod child; }").unwrap();
        std::fs::write(
            src.join("outer/inner/child.rs"),
            r#"
            pub struct Data { pub n: usize }
            impl Data {
                /// Count values.
                pub fn count(n: usize) -> usize { n }
                pub fn skip(&self) {}
            }
            pub fn identity(x: f64) -> f64 { x }
        "#,
        )
        .unwrap();
        let index = CrateIndex::inspect_crate(root.path()).unwrap();
        assert_eq!(index.functions.len(), 2);
        let count = &index.functions["outer::inner::child::Data::count"];
        assert_eq!(count.doc_summary, "Count values.");
        assert_eq!(count.params[0].name, "n");
        assert!(
            index
                .functions
                .contains_key("outer::inner::child::identity")
        );
    }

    #[test]
    fn golden_exports_def_format_is_stable() {
        let root = workspace_root();
        let sample_dir = root.join("examples").join("sample-math");
        let cfg = XllConfig::load(&sample_dir.join("xll.yaml")).expect("load config");
        let abi = root.join("crates").join("xll-abi");
        let generated = transpile_from_config(&cfg, &sample_dir, &abi).expect("codegen");

        let expected = "\
; Generated automatically by rust-xll.
LIBRARY \"sample_math\"
EXPORTS
    xlAddInManagerInfo12
    xlAutoClose
    xlAutoFree12
    xlAutoOpen
    xlAutoRemove
    xll_add
    xll_row_sums
    xll_safe_div
    xll_scale_vec
    xll_summarize
    xll_summarize_count
    xll_summarize_cumsum
    xll_summarize_kv
    xll_summarize_mean
    xll_summarize_sum
";
        assert_eq!(generated.exports_def, expected);
    }

    #[test]
    fn config_rejects_duplicate_excel_names_and_32bit_target() {
        let yaml = r#"
addin:
  name: "bad"
  display_name: "Bad"
target:
  package: "sample-math"
  crate_name: "sample_math"
  path: "."
build:
  target_triple: "i686-pc-windows-msvc"
exports:
  - rust_path: "add"
"#;
        let err = XllConfig::from_yaml_str(yaml).expect_err("32-bit must fail");
        assert!(err.to_string().contains("x86_64-pc-windows-msvc"));

        let dup_yaml = r#"
addin:
  name: "dup"
  display_name: "Dup"
target:
  package: "sample-math"
  crate_name: "sample_math"
  path: "."
exports:
  - rust_path: "add"
    excel_name: "SAME"
  - rust_path: "safe_div"
    excel_name: "SAME"
"#;
        let err = XllConfig::from_yaml_str(dup_yaml).expect_err("duplicate must fail");
        assert!(err.to_string().contains("duplicate Excel function name"));
    }

    #[test]
    fn escape_toml_path_strips_windows_verbatim_prefixes() {
        use std::path::Path;

        assert_eq!(
            emit::escape_toml_path(Path::new("/home/robbit/crate")),
            "/home/robbit/crate"
        );
        assert_eq!(
            emit::escape_toml_path(Path::new(r"\\?\D:\a\rust-xll\examples\sample-math")),
            "D:/a/rust-xll/examples/sample-math"
        );
        assert_eq!(
            emit::escape_toml_path(Path::new(r"//?/D:\a\rust-xll\examples\sample-math")),
            "D:/a/rust-xll/examples/sample-math"
        );
        assert_eq!(
            emit::escape_toml_path(Path::new(r"\\?\UNC\server\share\crate")),
            "//server/share/crate"
        );
    }

    #[test]
    fn version_abi_dependency_emits_crates_io_requirement() {
        let root = workspace_root();
        let sample_dir = root.join("examples").join("sample-math");
        let cfg = XllConfig::load(&sample_dir.join("xll.yaml")).expect("load config");

        let generated =
            transpile_from_config_with_abi(&cfg, &sample_dir, AbiDependency::Version("0.1.0"))
                .expect("codegen with crates.io abi version");
        assert!(
            generated.cargo_toml.contains("xll-abi = \"0.1.0\""),
            "expected version dep in Cargo.toml:\n{}",
            generated.cargo_toml
        );
    }
}
