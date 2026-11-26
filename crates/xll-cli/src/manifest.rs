//! Reproducible build manifest and hashing helpers.

use std::fs;
use std::path::Path;
use std::process::Command;

use chrono::Utc;
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use xll_codegen::{ExportedUdfRecord, XllConfig};

use crate::error::CliError;
use crate::pe_verify::PeExportReport;

/// Reproducible build manifest emitted alongside every compiled `.xll`.
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct BuildManifest {
    /// Version of `rust-xll` that produced this artifact.
    pub rust_xll_version: String,
    /// UTC ISO-8601 build timestamp.
    pub built_at_utc: String,
    /// Configured deterministic seed.
    pub seed: u64,
    /// Target triple (`x86_64-pc-windows-msvc`).
    pub target_triple: String,
    /// Target crate git commit SHA (if inside a git repository).
    pub target_git_sha: Option<String>,
    /// `rust-xll` git commit SHA (if available).
    pub tool_git_sha: Option<String>,
    /// Canonical SHA-256 checksum of `xll.yaml`.
    pub config_sha256: String,
    /// SHA-256 checksum of the target crate's `Cargo.lock` (if present).
    pub target_lockfile_sha256: Option<String>,
    /// SHA-256 checksum of the generated wrapper crate's `Cargo.lock` (if present).
    pub generated_lockfile_sha256: Option<String>,
    /// Path to the emitted `.xll` artifact (None in `--dry-run`).
    pub xll_path: Option<String>,
    /// SHA-256 checksum of the emitted `.xll` artifact.
    pub xll_sha256: Option<String>,
    /// Byte length of the emitted `.xll` artifact.
    pub xll_size_bytes: Option<u64>,
    /// PE32+ verification report (None in `--dry-run`).
    pub pe_report: Option<PeExportReport>,
    /// Expected PE exports (lifecycle + UDFs).
    pub expected_pe_exports: Vec<String>,
    /// Catalog of all exported Excel UDFs.
    pub udfs: Vec<ExportedUdfRecord>,
    /// Output directory used for this run.
    pub output_dir: String,
    /// Whether this manifest was produced by `--dry-run`.
    pub dry_run: bool,
}

/// Compute SHA-256 hex digest of a file on disk.
pub fn sha256_file(path: &Path) -> Result<String, CliError> {
    let bytes = fs::read(path).map_err(|source| CliError::Io {
        path: path.to_path_buf(),
        source,
    })?;
    let digest = Sha256::digest(&bytes);
    Ok(format!("{digest:x}"))
}

/// Query `git rev-parse HEAD` inside `dir`, returning `None` if unavailable.
#[must_use]
pub fn git_head_sha(dir: &Path) -> Option<String> {
    let out = Command::new("git")
        .arg("-C")
        .arg(dir)
        .args(["rev-parse", "HEAD"])
        .output()
        .ok()?;
    if !out.status.success() {
        return None;
    }
    let sha = String::from_utf8_lossy(&out.stdout).trim().to_string();
    if sha.is_empty() { None } else { Some(sha) }
}

/// Construct a [`BuildManifest`] with reproducible checksums and metadata.
#[allow(clippy::too_many_arguments)]
pub fn create_manifest(
    config: &XllConfig,
    target_root: &Path,
    tool_root: Option<&Path>,
    generated_dir: &Path,
    output_dir: &Path,
    xll_path: Option<&Path>,
    pe_report: Option<PeExportReport>,
    expected_pe_exports: Vec<String>,
    udfs: Vec<ExportedUdfRecord>,
    dry_run: bool,
) -> Result<BuildManifest, CliError> {
    let config_sha256 = config.canonical_sha256()?;
    let target_lock = target_root.join("Cargo.lock");
    let target_lockfile_sha256 = if target_lock.is_file() {
        Some(sha256_file(&target_lock)?)
    } else {
        None
    };
    let gen_lock = generated_dir.join("Cargo.lock");
    let generated_lockfile_sha256 = if gen_lock.is_file() {
        Some(sha256_file(&gen_lock)?)
    } else {
        None
    };

    let (xll_path_str, xll_sha256, xll_size_bytes) = if let Some(xp) = xll_path {
        let meta = fs::metadata(xp).map_err(|source| CliError::Io {
            path: xp.to_path_buf(),
            source,
        })?;
        (
            Some(xp.display().to_string()),
            Some(sha256_file(xp)?),
            Some(meta.len()),
        )
    } else {
        (None, None, None)
    };

    Ok(BuildManifest {
        rust_xll_version: env!("CARGO_PKG_VERSION").to_string(),
        built_at_utc: Utc::now().to_rfc3339(),
        seed: config.build.seed,
        target_triple: config.build.target_triple.clone(),
        target_git_sha: git_head_sha(target_root),
        tool_git_sha: tool_root.and_then(git_head_sha),
        config_sha256,
        target_lockfile_sha256,
        generated_lockfile_sha256,
        xll_path: xll_path_str,
        xll_sha256,
        xll_size_bytes,
        pe_report,
        expected_pe_exports,
        udfs,
        output_dir: output_dir.display().to_string(),
        dry_run,
    })
}
