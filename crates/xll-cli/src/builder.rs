//! End-to-end XLL build orchestrator (codegen -> cross-compile -> rename -> PE verify -> manifest).

use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

use xll_codegen::{
    AbiDependency, BuildBackend, BuildProfile, XllConfig, transpile_from_config_with_abi,
};

use crate::error::CliError;
use crate::manifest::{BuildManifest, create_manifest};
use crate::pe_verify::verify_xll_binary;

/// Options controlling a `rust-xll build` invocation.
#[derive(Debug, Clone)]
pub struct BuildOptions {
    /// Path to `xll.yaml`.
    pub config_path: PathBuf,
    /// Output directory for `.xll`, `manifest.json`, and `config.snapshot.yaml`.
    pub output_dir: PathBuf,
    /// Optional explicit path to `crates/xll-abi`.
    pub xll_abi_path: Option<PathBuf>,
    /// Optional shared Cargo target directory (speeds up repeated builds).
    pub cargo_target_dir: Option<PathBuf>,
    /// Validate and generate plan/files without invoking the Windows cross-compiler.
    pub dry_run: bool,
}

/// Resolved `xll-abi` dependency source for generated wrapper crates.
#[derive(Debug, Clone)]
pub enum AbiSource {
    /// Local filesystem checkout (`--xll-abi-path` or detected workspace root).
    Path(PathBuf),
    /// Published `crates.io` version requirement when running a standalone installed CLI.
    Version(String),
}

impl AbiSource {
    /// Convert into the borrowed [`AbiDependency`] used by `xll-codegen`.
    pub fn as_dep(&self) -> AbiDependency<'_> {
        match self {
            Self::Path(path) => AbiDependency::Path(path.as_path()),
            Self::Version(ver) => AbiDependency::Version(ver.as_str()),
        }
    }

    fn tool_root(&self) -> Option<PathBuf> {
        match self {
            Self::Path(path) => path.parent().and_then(Path::parent).map(Path::to_path_buf),
            Self::Version(_) => None,
        }
    }
}

/// Resolve `xll-abi` from an explicit override, a local workspace checkout, or fall back
/// to the matching `crates.io` version when invoked from a standalone `cargo install`.
pub fn resolve_xll_abi(explicit: Option<&Path>) -> Result<AbiSource, CliError> {
    if let Some(p) = explicit {
        if p.join("Cargo.toml").is_file() {
            return Ok(AbiSource::Path(
                p.canonicalize().unwrap_or_else(|_| p.to_path_buf()),
            ));
        }
        return Err(CliError::XllAbiNotFound);
    }

    let mut candidates = Vec::new();
    // 1. Compile-time workspace path (works seamlessly for local dev / CI runs).
    let manifest_dir = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    candidates.push(manifest_dir.join("..").join("xll-abi"));
    // 2. Current working directory workspace layout.
    if let Ok(cwd) = std::env::current_dir() {
        candidates.push(cwd.join("crates").join("xll-abi"));
    }
    // 3. Relative to current executable.
    if let Ok(exe) = std::env::current_exe() {
        if let Some(parent) = exe.parent() {
            candidates.push(parent.join("..").join("..").join("crates").join("xll-abi"));
        }
    }

    for cand in candidates {
        if cand.join("Cargo.toml").is_file() {
            return Ok(AbiSource::Path(cand.canonicalize().unwrap_or(cand)));
        }
    }
    Ok(AbiSource::Version(env!("CARGO_PKG_VERSION").to_string()))
}

/// Execute the full `rust-xll build` pipeline.
pub fn run_build(opts: &BuildOptions) -> Result<BuildManifest, CliError> {
    let config_abs = opts
        .config_path
        .canonicalize()
        .map_err(|source| CliError::Io {
            path: opts.config_path.clone(),
            source,
        })?;
    let config_dir = config_abs.parent().unwrap_or_else(|| Path::new("."));
    let config = XllConfig::load(&config_abs)?;
    let abi_source = resolve_xll_abi(opts.xll_abi_path.as_deref())?;
    let target_root = config.resolve_target_path(config_dir);

    let generated = transpile_from_config_with_abi(&config, config_dir, abi_source.as_dep())?;

    fs::create_dir_all(&opts.output_dir).map_err(|source| CliError::Io {
        path: opts.output_dir.clone(),
        source,
    })?;
    let generated_dir = opts.output_dir.join("generated");
    generated.write_to_dir(&generated_dir)?;

    // Snapshot canonical config alongside outputs for reproducibility.
    let snapshot_yaml = serde_yaml::to_string(&config)?;
    let snapshot_path = opts.output_dir.join("config.snapshot.yaml");
    fs::write(&snapshot_path, snapshot_yaml).map_err(|source| CliError::Io {
        path: snapshot_path,
        source,
    })?;

    let tool_root = abi_source.tool_root();

    if opts.dry_run {
        let manifest = create_manifest(
            &config,
            &target_root,
            tool_root.as_deref(),
            &generated_dir,
            &opts.output_dir,
            None,
            None,
            generated.expected_pe_exports,
            generated.udfs,
            true,
        )?;
        write_manifest(&opts.output_dir, &manifest)?;
        return Ok(manifest);
    }

    let cargo_target_dir = opts
        .cargo_target_dir
        .clone()
        .unwrap_or_else(|| opts.output_dir.join("cargo-target"));
    let dll_path = compile_cdylib(&config, &generated_dir, &cargo_target_dir)?;

    let xll_path = opts.output_dir.join(format!("{}.xll", config.addin.name));
    fs::copy(&dll_path, &xll_path).map_err(|source| CliError::Io {
        path: xll_path.clone(),
        source,
    })?;

    let pe_report = verify_xll_binary(&xll_path, &generated.expected_pe_exports)?;

    let manifest = create_manifest(
        &config,
        &target_root,
        tool_root.as_deref(),
        &generated_dir,
        &opts.output_dir,
        Some(&xll_path),
        Some(pe_report),
        generated.expected_pe_exports,
        generated.udfs,
        false,
    )?;
    write_manifest(&opts.output_dir, &manifest)?;
    Ok(manifest)
}

fn compile_cdylib(
    config: &XllConfig,
    generated_dir: &Path,
    cargo_target_dir: &Path,
) -> Result<PathBuf, CliError> {
    let mut cmd = Command::new("cargo");
    let mut display_parts = vec!["cargo".to_string()];

    match config.build.backend {
        BuildBackend::CargoXwin => {
            cmd.arg("xwin")
                .arg("build")
                .arg("--xwin-arch")
                .arg("x86_64");
            display_parts.push("xwin".to_string());
            display_parts.push("build".to_string());
            display_parts.push("--xwin-arch".to_string());
            display_parts.push("x86_64".to_string());
        }
        BuildBackend::Cargo => {
            cmd.arg("build");
            display_parts.push("build".to_string());
        }
    }

    cmd.arg("--manifest-path")
        .arg(generated_dir.join("Cargo.toml"))
        .arg("--target")
        .arg(&config.build.target_triple)
        .arg("--target-dir")
        .arg(cargo_target_dir);

    display_parts.push("--target".to_string());
    display_parts.push(config.build.target_triple.clone());

    let profile_dir = match config.build.profile {
        BuildProfile::Release => {
            cmd.arg("--release");
            display_parts.push("--release".to_string());
            "release"
        }
        BuildProfile::Dev => "debug",
    };

    if config.build.crt_static {
        let existing =
            std::env::var("CARGO_TARGET_X86_64_PC_WINDOWS_MSVC_RUSTFLAGS").unwrap_or_default();
        let flags = if existing.trim().is_empty() {
            "-C target-feature=+crt-static".to_string()
        } else {
            format!("{existing} -C target-feature=+crt-static")
        };
        cmd.env("CARGO_TARGET_X86_64_PC_WINDOWS_MSVC_RUSTFLAGS", flags);
    }

    let output = cmd.output().map_err(|source| CliError::Io {
        path: PathBuf::from("cargo"),
        source,
    })?;

    if !output.status.success() {
        let stderr = String::from_utf8_lossy(&output.stderr).into_owned();
        return Err(CliError::BuildCommandFailed {
            command: display_parts.join(" "),
            code: output.status.code(),
            stderr,
        });
    }

    let dll_path = cargo_target_dir
        .join(&config.build.target_triple)
        .join(profile_dir)
        .join(format!("{}_xll.dll", config.addin.name));
    if !dll_path.is_file() {
        return Err(CliError::MissingDllArtifact(dll_path));
    }
    Ok(dll_path)
}

fn write_manifest(output_dir: &Path, manifest: &BuildManifest) -> Result<(), CliError> {
    let path = output_dir.join("manifest.json");
    let json = serde_json::to_string_pretty(manifest)?;
    fs::write(&path, json).map_err(|source| CliError::Io { path, source })
}
