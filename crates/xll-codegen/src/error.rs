//! Typed errors for `xll-codegen`.

use std::path::PathBuf;

use thiserror::Error;

/// Errors returned during configuration validation, AST inspection, or XLL wrapper emission.
#[derive(Debug, Error)]
pub enum CodegenError {
    /// Failed reading a source or configuration file.
    #[error("I/O error at {path}: {source}")]
    Io {
        /// File path involved.
        path: PathBuf,
        /// Underlying OS error.
        #[source]
        source: std::io::Error,
    },
    /// Failed parsing `xll.yaml`.
    #[error("invalid YAML configuration: {0}")]
    Yaml(#[from] serde_yaml::Error),
    /// Failed parsing a Rust source file with `syn`.
    #[error("failed to parse Rust file {path}: {message}")]
    SynParse {
        /// File path that failed to parse.
        path: PathBuf,
        /// `syn` diagnostic message.
        message: String,
    },
    /// Configuration failed semantic validation.
    #[error("configuration validation error: {0}")]
    InvalidConfig(String),
    /// An exported `rust_path` could not be found in the target crate's public modules.
    #[error("exported function '{rust_path}' not found in target crate '{crate_name}'")]
    FunctionNotFound {
        /// Target crate name.
        crate_name: String,
        /// Requested module-relative path.
        rust_path: String,
    },
    /// A parameter or return type is not supported by the Excel ABI type algebra.
    #[error("unsupported type '{ty}' in function '{function}' ({context})")]
    UnsupportedType {
        /// Function path.
        function: String,
        /// Parameter or return position description.
        context: String,
        /// Rendered Rust type.
        ty: String,
    },
    /// Referenced return struct could not be resolved in the target crate.
    #[error(
        "return struct '{struct_name}' for function '{function}' was not found in target crate"
    )]
    StructNotFound {
        /// Function path.
        function: String,
        /// Unresolved struct name.
        struct_name: String,
    },
    /// Requested field does not exist or is unsupported on the target struct.
    #[error(
        "field '{field}' on struct '{struct_name}' (function '{function}') is invalid: {reason}"
    )]
    InvalidStructField {
        /// Function path.
        function: String,
        /// Struct name.
        struct_name: String,
        /// Field name.
        field: String,
        /// Failure detail.
        reason: String,
    },
}
