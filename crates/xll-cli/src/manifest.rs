//! Reproducible build manifest and hashing helpers.

use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

use crate::builder::Plan;
use chrono::Utc;
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use xll_codegen::ExportedUdfRecord;

use crate::error::{CliError, io_at};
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

fn sha256(bytes: &[u8]) -> String {
    format!("{:x}", Sha256::digest(bytes))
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

fn lock_digest(root: &Path) -> Result<Option<String>, CliError> {
    let lock = root.join("Cargo.lock");
    lock.is_file()
        .then(|| {
            fs::read(&lock)
                .map(|data| sha256(&data))
                .map_err(io_at(&lock))
        })
        .transpose()
}

/// Record the same generated exports for dry runs and verified builds.
pub fn create_manifest(
    plan: Plan,
    output_dir: &Path,
    snapshot: &str,
    binary: Option<(PathBuf, Vec<u8>, PeExportReport)>,
) -> Result<BuildManifest, CliError> {
    let config = plan.config;
    let generated = plan.wrapper.generated;
    Ok(BuildManifest {
        rust_xll_version: env!("CARGO_PKG_VERSION").to_string(),
        built_at_utc: Utc::now().to_rfc3339(),
        seed: config.build.seed,
        target_triple: config.build.target_triple,
        target_git_sha: git_head_sha(&plan.target_root),
        tool_git_sha: plan.tool_root.as_deref().and_then(git_head_sha),
        config_sha256: sha256(snapshot.as_bytes()),
        target_lockfile_sha256: lock_digest(&plan.target_root)?,
        generated_lockfile_sha256: lock_digest(&output_dir.join("generated"))?,
        xll_path: binary
            .as_ref()
            .map(|(path, _, _)| path.display().to_string()),
        xll_sha256: binary.as_ref().map(|(_, bytes, _)| sha256(bytes)),
        xll_size_bytes: binary.as_ref().map(|(_, bytes, _)| bytes.len() as u64),
        dry_run: binary.is_none(),
        pe_report: binary.map(|(_, _, report)| report),
        expected_pe_exports: generated.expected_pe_exports,
        udfs: generated.udfs,
        output_dir: output_dir.display().to_string(),
    })
}
