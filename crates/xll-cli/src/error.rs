//! Typed errors for `xll-cli`.

use std::path::PathBuf;

use thiserror::Error;
use xll_codegen::CodegenError;

/// Top-level CLI error enum.
#[derive(Debug, Error)]
pub enum CliError {
    /// Codegen or configuration error.
    #[error(transparent)]
    Codegen(#[from] CodegenError),
    /// Filesystem I/O error.
    #[error("I/O error at {path}: {source}")]
    Io {
        /// File or directory path.
        path: PathBuf,
        /// Underlying OS error.
        #[source]
        source: std::io::Error,
    },
    /// JSON serialization error.
    #[error("JSON serialization error: {0}")]
    Json(#[from] serde_json::Error),
    /// YAML serialization error.
    #[error("YAML serialization error: {0}")]
    Yaml(#[from] serde_yaml::Error),
    /// External build command (`cargo xwin` / `cargo`) failed.
    #[error("build command `{command}` failed (exit code {code:?}): {stderr}")]
    BuildCommandFailed {
        /// Invoked command line.
        command: String,
        /// Process exit status code.
        code: Option<i32>,
        /// Captured stderr tail.
        stderr: String,
    },
    /// Expected compiled `.dll` artifact was not produced by Cargo.
    #[error("compiled DLL artifact not found at {0}")]
    MissingDllArtifact(PathBuf),
    /// PE32+ binary verification failed.
    #[error("PE verification failed for {path}: {reason}")]
    PeVerificationFailed {
        /// Path to the `.xll` / `.dll` file.
        path: PathBuf,
        /// Verification failure reason.
        reason: String,
    },
    /// Required runtime crate `xll-abi` could not be located.
    #[error("could not locate xll-abi crate; pass `--xll-abi-path <dir>` explicitly")]
    XllAbiNotFound,
}

pub fn io_at(path: impl Into<PathBuf>) -> impl FnOnce(std::io::Error) -> CliError {
    move |source| CliError::Io {
        path: path.into(),
        source,
    }
}
