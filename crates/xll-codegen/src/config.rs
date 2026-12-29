//! Declarative `xll.yaml` configuration schema and validation.

use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::path::{Path, PathBuf};

use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};

use crate::error::CodegenError;

/// Top-level `xll.yaml` configuration document.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct XllConfig {
    /// Add-in identity and global Excel defaults.
    pub addin: AddinConfig,
    /// Target Rust library crate to transpile.
    pub target: TargetConfig,
    /// Cross-compilation and reproducibility settings.
    #[serde(default)]
    pub build: BuildConfig,
    /// Declarative 2D range-to-struct adapters (e.g., `TriangleView`, `MatrixView`).
    #[serde(default)]
    pub grid_adapters: BTreeMap<String, GridAdapterConfig>,
    /// Declarative Excel-string-to-Rust-enum adapters (e.g., `MonotonicityPolicy`).
    #[serde(default)]
    pub enum_adapters: BTreeMap<String, EnumAdapterConfig>,
    /// Declarative flat scalar config struct adapters expanded into Excel arguments (e.g., `BootstrapConfig`).
    #[serde(default)]
    pub struct_adapters: BTreeMap<String, StructAdapterConfig>,
    /// Explicit list of Rust functions to expose as Excel UDFs.
    #[serde(default)]
    pub exports: Vec<ExportSpec>,
}

/// Add-in metadata and global marshalling defaults.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct AddinConfig {
    /// Output stem (produces `<name>.xll`).
    pub name: String,
    /// Display name returned by `xlAddInManagerInfo12`.
    pub display_name: String,
    /// Default Excel Function Wizard category.
    #[serde(default = "default_category")]
    pub category: String,
    /// Optional prefix prepended to Excel UDF names (e.g. `"RK."`).
    #[serde(default)]
    pub function_prefix: String,
    /// Prefix for opaque handle tokens (`"<handle_prefix>#1"`).
    #[serde(default = "default_handle_prefix")]
    pub handle_prefix: String,
    /// Whether to register UDFs with `$` (Excel multi-threaded calculation).
    #[serde(default = "default_true")]
    pub thread_safe: bool,
    /// Global error representation mode.
    #[serde(default)]
    pub error_mode: ErrorModeConfig,
    /// Default 1D spill orientation (`column` or `row`).
    #[serde(default)]
    pub default_vector_orientation: VectorOrientationConfig,
    /// Default empty-cell handling policy (`nan`, `error`, or `zero`).
    #[serde(default)]
    pub default_blank_policy: BlankPolicyConfig,
}

/// Target Rust library crate locator.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TargetConfig {
    /// Cargo package name in the target crate's `Cargo.toml`.
    pub package: String,
    /// Rust library identifier (underscores) used in generated `use` paths.
    pub crate_name: String,
    /// Path to the target crate directory (relative to `xll.yaml` or absolute).
    pub path: String,
    /// Optional Cargo features to enable when linking the target crate.
    #[serde(default)]
    pub features: Vec<String>,
}

/// Cross-compilation and build metadata configuration.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct BuildConfig {
    /// Rust target triple (64-bit Windows Excel default: `x86_64-pc-windows-msvc`).
    #[serde(default = "default_target_triple")]
    pub target_triple: String,
    /// Cargo build profile.
    #[serde(default)]
    pub profile: BuildProfile,
    /// Build backend (`cargo-xwin` or native `cargo`).
    #[serde(default)]
    pub backend: BuildBackend,
    /// Statically link the MSVC C runtime (`+crt-static`) so `.xll` has zero `VCRUNTIME140.dll` dependency.
    #[serde(default = "default_true")]
    pub crt_static: bool,
    /// Deterministic seed captured in the build manifest.
    #[serde(default = "default_seed")]
    pub seed: u64,
}

impl Default for BuildConfig {
    fn default() -> Self {
        Self {
            target_triple: default_target_triple(),
            profile: BuildProfile::Release,
            backend: BuildBackend::CargoXwin,
            crt_static: true,
            seed: default_seed(),
        }
    }
}

/// Adapter mapping a 2D Excel range (`Grid2D`) to a domain Rust struct (e.g. `TriangleView`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct GridAdapterConfig {
    /// Fully qualified Rust struct path (e.g. `"reserving_kernels::types::TriangleView"`).
    pub rust_path: String,
    /// Struct field receiving row count (`usize`).
    pub rows_field: String,
    /// Struct field receiving column count (`usize`).
    pub cols_field: String,
    /// Struct field receiving row-major data (`&[f64]` or `Vec<f64>`).
    pub data_field: String,
    /// When `true`, passes `&grid.data` (borrowed slice); when `false`, moves `grid.data` (`Vec<f64>`).
    #[serde(default = "default_true")]
    pub borrowed_slice: bool,
    /// Optional blank-cell override for this grid adapter.
    #[serde(default)]
    pub blank_policy: Option<BlankPolicyConfig>,
}

/// Adapter mapping an Excel string (case-insensitive) to a Rust unit enum variant.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct EnumAdapterConfig {
    /// Fully qualified Rust enum path (e.g. `"reserving_kernels::validate::MonotonicityPolicy"`).
    pub rust_path: String,
    /// Optional default variant ident used when Excel passes blank/missing.
    #[serde(default)]
    pub default_variant: Option<String>,
    /// Map of lowercase Excel string label -> Rust enum variant identifier.
    pub variants: BTreeMap<String, String>,
}

/// One field of a flattened input struct adapter.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct StructAdapterField {
    /// Rust struct field identifier (and Excel argument name).
    pub name: String,
    /// Scalar Rust primitive type (`"f64"`, `"usize"`, `"u64"`, `"u32"`, `"i64"`, `"i32"`, `"bool"`, `"String"`).
    pub ty: String,
    /// Optional literal default expression when omitted in Excel (e.g. `"42069"`, `"1000"`, `"0.0"`).
    #[serde(default)]
    pub default: Option<String>,
}

/// Adapter expanding a flat scalar Rust config struct (e.g. `BootstrapConfig`, `MackTailSpec`)
/// into positional Excel arguments.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct StructAdapterConfig {
    /// Fully qualified Rust struct path.
    pub rust_path: String,
    /// Ordered fields expanded as Excel parameters.
    pub fields: Vec<StructAdapterField>,
}

/// Single exported Rust function specification.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ExportSpec {
    /// Crate-relative Rust path to a `pub fn` (e.g. `"mack::analyze"`, `"ldf::volume_weighted"`).
    pub rust_path: String,
    /// Excel worksheet name (without `addin.function_prefix`). Defaults to uppercased `rust_path`.
    #[serde(default)]
    pub excel_name: Option<String>,
    /// Exported C symbol name in the DLL. Defaults to `xll_<snake_name>`.
    #[serde(default)]
    pub c_name: Option<String>,
    /// Optional Function Wizard category override.
    #[serde(default)]
    pub category: Option<String>,
    /// Optional Function Wizard description override (defaults to Rust doc comment).
    #[serde(default)]
    pub help: Option<String>,
    /// Optional thread-safety (`$`) override.
    #[serde(default)]
    pub thread_safe: Option<bool>,
    /// Optional 1D vector orientation override.
    #[serde(default)]
    pub vector_orientation: Option<VectorOrientationConfig>,
    /// Optional blank-cell policy override.
    #[serde(default)]
    pub blank_policy: Option<BlankPolicyConfig>,
    /// Return conversion strategy for struct-returning functions.
    #[serde(default)]
    pub return_mode: ReturnMode,
    /// Emit a header row in `table` return mode.
    #[serde(default = "default_true")]
    pub headers: bool,
    /// Explicit subset of struct fields for `table`, `key_value`, or `handle` getter generation.
    #[serde(default)]
    pub fields: Vec<String>,
    /// Single struct field name when `return_mode == field`.
    #[serde(default)]
    pub field: Option<String>,
}

/// Error rendering mode in `xll.yaml`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum ErrorModeConfig {
    /// Native Excel error cell (`#VALUE!`, `#NUM!`, `#N/A`).
    #[default]
    ExcelError,
    /// Diagnostic `"#ERR: ..."` string cell.
    ErrorString,
}

/// 1D vector spill orientation in `xll.yaml`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum VectorOrientationConfig {
    /// Vertical spill (`N x 1`).
    #[default]
    Column,
    /// Horizontal spill (`1 x N`).
    Row,
}

/// Blank cell coercion policy in `xll.yaml`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum BlankPolicyConfig {
    /// Map empty cells (`xltypeNil`) to `f64::NAN`.
    #[default]
    Nan,
    /// Reject empty cells with `#VALUE!`.
    Error,
    /// Map empty cells to `0.0`.
    Zero,
}

/// Strategy for returning Rust structs to Excel.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum ReturnMode {
    /// Infer automatically (table if vector fields exist, otherwise key-value).
    #[default]
    Auto,
    /// Multi-column dynamic array spill (with optional header row).
    Table,
    /// Two-column `metric | value` dynamic array spill for scalar fields.
    KeyValue,
    /// Store `Arc<T>` in handle registry, return `"<prefix>#N"`, and emit field-getter UDFs.
    Handle,
    /// Extract a single named field directly.
    Field,
}

/// Cargo profile selection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum BuildProfile {
    /// Optimized release build (`--release`).
    #[default]
    Release,
    /// Unoptimized debug build.
    Dev,
}

/// Cross-compilation backend.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum BuildBackend {
    /// Cross-compile from Linux/macOS to Windows MSVC using `cargo xwin`.
    #[default]
    #[serde(rename = "cargo-xwin", alias = "cargo_xwin")]
    CargoXwin,
    /// Native `cargo build` (e.g. on Windows MSVC host).
    #[serde(rename = "cargo")]
    Cargo,
}

fn default_category() -> String {
    "Rust XLL".to_string()
}

fn default_handle_prefix() -> String {
    "xll".to_string()
}

fn default_target_triple() -> String {
    "x86_64-pc-windows-msvc".to_string()
}

const fn default_true() -> bool {
    true
}

const fn default_seed() -> u64 {
    42069
}

/// Explicit exports and generated getters share both namespaces.
pub(crate) struct ExportNames {
    pub symbols: BTreeSet<String>,
    formulas: BTreeSet<String>,
}

impl ExportNames {
    pub fn insert(&mut self, excel: &str, symbol: &str) -> Result<(), CodegenError> {
        if !self.formulas.insert(excel.to_ascii_uppercase()) {
            return Err(CodegenError::InvalidConfig(format!(
                "duplicate Excel function name '{excel}'"
            )));
        }
        if !self.symbols.insert(symbol.to_owned()) {
            return Err(CodegenError::InvalidConfig(format!(
                "duplicate C export symbol name '{symbol}'"
            )));
        }
        Ok(())
    }
}

impl XllConfig {
    /// Load and validate `xll.yaml` from disk.
    pub fn load(path: &Path) -> Result<Self, CodegenError> {
        let raw = fs::read_to_string(path).map_err(|source| CodegenError::Io {
            path: path.to_path_buf(),
            source,
        })?;
        Self::from_yaml_str(&raw)
    }

    /// Parse and validate YAML text directly.
    pub fn from_yaml_str(raw: &str) -> Result<Self, CodegenError> {
        let cfg: Self = serde_yaml::from_str(raw)?;
        cfg.validate()?;
        Ok(cfg)
    }

    /// Resolve the target crate's root directory relative to `config_dir`.
    #[must_use]
    pub fn resolve_target_path(&self, config_dir: &Path) -> PathBuf {
        config_dir.join(&self.target.path)
    }

    /// Deterministic SHA-256 hex digest of the canonical YAML representation.
    pub fn canonical_sha256(&self) -> Result<String, CodegenError> {
        let yaml = serde_yaml::to_string(self)?;
        let digest = Sha256::digest(yaml.as_bytes());
        Ok(format!("{digest:x}"))
    }

    /// Validate identifiers, target triple, export uniqueness, and return mode contracts.
    pub fn validate(&self) -> Result<(), CodegenError> {
        self.validate_names().map(drop)
    }

    pub(crate) fn validate_names(&self) -> Result<ExportNames, CodegenError> {
        for (key, name) in [
            ("addin.name", &self.addin.name),
            ("target.crate_name", &self.target.crate_name),
        ] {
            if !is_valid_rust_ident(name) {
                return Err(CodegenError::InvalidConfig(format!(
                    "{key} '{name}' must be a valid ASCII Rust identifier"
                )));
            }
        }
        if self.target.package.trim().is_empty() {
            return Err(CodegenError::InvalidConfig(
                "target.package must not be empty".to_string(),
            ));
        }
        if self.build.target_triple != "x86_64-pc-windows-msvc" {
            return Err(CodegenError::InvalidConfig(format!(
                "unsupported build.target_triple '{}': v0.1 targets 64-bit Windows Excel ('x86_64-pc-windows-msvc')",
                self.build.target_triple
            )));
        }
        if self.exports.is_empty() {
            return Err(CodegenError::InvalidConfig(
                "exports list must contain at least one function".to_string(),
            ));
        }

        let mut names = ExportNames {
            formulas: BTreeSet::new(),
            symbols: crate::LIFECYCLE_EXPORTS
                .iter()
                .map(|s| s.to_string())
                .collect(),
        };

        for exp in &self.exports {
            if exp.rust_path.trim().is_empty() {
                return Err(CodegenError::InvalidConfig(
                    "export.rust_path must not be empty".to_string(),
                ));
            }
            if exp.return_mode == ReturnMode::Field
                && exp.field.as_deref().unwrap_or("").trim().is_empty()
            {
                return Err(CodegenError::InvalidConfig(format!(
                    "export '{}' with return_mode: field requires `field` to be set",
                    exp.rust_path
                )));
            }
            let c_name = self.resolve_c_name(exp);
            if !is_valid_rust_ident(&c_name) {
                return Err(CodegenError::InvalidConfig(format!(
                    "resolved C symbol name '{c_name}' for '{}' is not a valid identifier",
                    exp.rust_path
                )));
            }
            names.insert(&self.resolve_excel_name(exp), &c_name)?;
        }

        for (adapter_key, adapter) in &self.grid_adapters {
            if !is_valid_rust_ident(adapter_key) {
                return Err(CodegenError::InvalidConfig(format!(
                    "grid_adapters key '{adapter_key}' must be a valid Rust type identifier"
                )));
            }
            if !is_valid_rust_ident(&adapter.rows_field)
                || !is_valid_rust_ident(&adapter.cols_field)
                || !is_valid_rust_ident(&adapter.data_field)
            {
                return Err(CodegenError::InvalidConfig(format!(
                    "grid_adapters.{adapter_key} field names must be valid Rust identifiers"
                )));
            }
        }

        for (enum_key, adapter) in &self.enum_adapters {
            if !is_valid_rust_ident(enum_key) {
                return Err(CodegenError::InvalidConfig(format!(
                    "enum_adapters key '{enum_key}' must be a valid Rust type identifier"
                )));
            }
            if adapter.variants.is_empty() {
                return Err(CodegenError::InvalidConfig(format!(
                    "enum_adapters.{enum_key}.variants must not be empty"
                )));
            }
            for variant in adapter.variants.values() {
                if !is_valid_rust_ident(variant) {
                    return Err(CodegenError::InvalidConfig(format!(
                        "enum_adapters.{enum_key} variant '{variant}' must be a valid Rust identifier"
                    )));
                }
            }
            if let Some(def) = &adapter.default_variant {
                if !is_valid_rust_ident(def) {
                    return Err(CodegenError::InvalidConfig(format!(
                        "enum_adapters.{enum_key}.default_variant '{def}' must be a valid Rust identifier"
                    )));
                }
            }
        }

        for (struct_key, adapter) in &self.struct_adapters {
            if !is_valid_rust_ident(struct_key) {
                return Err(CodegenError::InvalidConfig(format!(
                    "struct_adapters key '{struct_key}' must be a valid Rust type identifier"
                )));
            }
            if adapter.fields.is_empty() {
                return Err(CodegenError::InvalidConfig(format!(
                    "struct_adapters.{struct_key}.fields must not be empty"
                )));
            }
            for field in &adapter.fields {
                if !is_valid_rust_ident(&field.name) {
                    return Err(CodegenError::InvalidConfig(format!(
                        "struct_adapters.{struct_key} field '{}' must be a valid Rust identifier",
                        field.name
                    )));
                }
            }
        }

        Ok(names)
    }

    /// Compute the full Excel worksheet formula name (with `addin.function_prefix`).
    #[must_use]
    pub fn resolve_excel_name(&self, exp: &ExportSpec) -> String {
        let base = match &exp.excel_name {
            Some(name) if !name.trim().is_empty() => name.trim().to_string(),
            _ => exp.rust_path.replace("::", "_").to_ascii_uppercase(),
        };
        format!("{}{base}", self.addin.function_prefix)
    }

    /// Compute the unmangled C export symbol name for an export spec.
    #[must_use]
    pub fn resolve_c_name(&self, exp: &ExportSpec) -> String {
        if let Some(c) = &exp.c_name {
            if !c.trim().is_empty() {
                return c.trim().to_string();
            }
        }
        let stem = exp
            .excel_name
            .as_deref()
            .filter(|s| !s.trim().is_empty())
            .unwrap_or(&exp.rust_path);
        format!("xll_{}", sanitize_ident(stem))
    }
}

/// Convert an arbitrary name (e.g. `"RK.MACK_TABLE"` or `"ldf::volume_weighted"`) into a lowercase ASCII identifier.
#[must_use]
pub fn sanitize_ident(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    let mut prev_underscore = false;
    for ch in raw.chars() {
        if ch.is_ascii_alphanumeric() {
            out.push(ch.to_ascii_lowercase());
            prev_underscore = false;
        } else if !prev_underscore && !out.is_empty() {
            out.push('_');
            prev_underscore = true;
        }
    }
    while out.ends_with('_') {
        out.pop();
    }
    if out.is_empty() || out.as_bytes()[0].is_ascii_digit() {
        out.insert(0, 'f');
    }
    out
}

/// Check whether `s` is a valid non-empty ASCII Rust identifier.
#[must_use]
pub fn is_valid_rust_ident(s: &str) -> bool {
    let mut chars = s.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !(first.is_ascii_alphabetic() || first == '_') {
        return false;
    }
    chars.all(|c| c.is_ascii_alphanumeric() || c == '_')
}
