//! Standalone `rust-xll` CLI for transpiling, cross-compiling, and verifying 64-bit Excel XLL add-ins.

mod builder;
mod error;
mod manifest;
mod pe_verify;

use std::fs;
use std::path::{Path, PathBuf};
use std::process::ExitCode;

use chrono::Local;
use clap::{Parser, Subcommand};
use xll_codegen::{CrateIndex, XllConfig, transpile_from_config_with_abi};

use crate::builder::{BuildOptions, resolve_xll_abi, run_build};
use crate::error::CliError;
use crate::manifest::BuildManifest;
use crate::pe_verify::verify_xll_binary;

/// Standalone 64-bit Rust-to-Excel (XLL) transpiler and builder.
#[derive(Debug, Parser)]
#[command(name = "rust-xll", version, about)]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Debug, Subcommand)]
enum Commands {
    /// Transpile a Rust crate from `xll.yaml`, cross-compile to 64-bit Windows `.xll`, and verify PE exports.
    Build {
        /// Path to `xll.yaml` configuration file.
        #[arg(short, long)]
        config: PathBuf,
        /// Output directory (defaults to `./outputs/YYYYMMDD_HHMMSS/`).
        #[arg(short, long)]
        output: Option<PathBuf>,
        /// Optional override path to the `xll-abi` runtime crate.
        #[arg(long)]
        xll_abi_path: Option<PathBuf>,
        /// Optional shared Cargo target directory to reuse build artifacts across runs.
        #[arg(long)]
        cargo_target_dir: Option<PathBuf>,
        /// Validate, emit generated wrapper crate, and write dry-run manifest without compiling.
        #[arg(long)]
        dry_run: bool,
        /// Emit machine-readable JSON summary on stdout.
        #[arg(long)]
        json: bool,
    },
    /// Inspect a target crate and show all transpiled Excel UDFs without building.
    Inspect {
        /// Path to `xll.yaml` configuration file.
        #[arg(short, long)]
        config: PathBuf,
        /// Optional override path to the `xll-abi` runtime crate.
        #[arg(long)]
        xll_abi_path: Option<PathBuf>,
        /// Emit machine-readable JSON output.
        #[arg(long)]
        json: bool,
    },
    /// Verify a compiled 64-bit `.xll` PE32+ binary offline (checks AMD64 DLL headers and exports).
    Verify {
        /// Path to the `.xll` file to inspect.
        xll_path: PathBuf,
        /// Optional `manifest.json` from `rust-xll build` to verify every expected UDF export.
        #[arg(long)]
        manifest: Option<PathBuf>,
        /// Additional required symbol names to assert in the export table.
        #[arg(long = "expect")]
        expect: Vec<String>,
        /// Emit machine-readable JSON report.
        #[arg(long)]
        json: bool,
    },
    /// Write a commented starter `xll.yaml` configuration file.
    Init {
        /// Destination path for `xll.yaml`.
        #[arg(short, long, default_value = "xll.yaml")]
        output: PathBuf,
        /// Target Cargo package name.
        #[arg(long)]
        package: String,
        /// Target Rust crate library identifier (underscores).
        #[arg(long)]
        crate_name: String,
        /// Relative or absolute path to target crate root.
        #[arg(long, default_value = ".")]
        target_path: String,
    },
}

fn main() -> ExitCode {
    let cli = Cli::parse();
    match dispatch(cli) {
        Ok(()) => ExitCode::SUCCESS,
        Err(err) => {
            eprintln!("error: {err}");
            ExitCode::FAILURE
        }
    }
}

fn dispatch(cli: Cli) -> Result<(), CliError> {
    match cli.command {
        Commands::Build {
            config,
            output,
            xll_abi_path,
            cargo_target_dir,
            dry_run,
            json,
        } => {
            let output_dir = output.unwrap_or_else(default_output_dir);
            let manifest = run_build(&BuildOptions {
                config_path: config,
                output_dir,
                xll_abi_path,
                cargo_target_dir,
                dry_run,
            })?;
            if json {
                println!("{}", serde_json::to_string_pretty(&manifest)?);
            } else {
                print_build_summary(&manifest);
            }
            Ok(())
        }
        Commands::Inspect {
            config,
            xll_abi_path,
            json,
        } => {
            let cfg_abs = config.canonicalize().map_err(|source| CliError::Io {
                path: config.clone(),
                source,
            })?;
            let cfg_dir = cfg_abs.parent().unwrap_or_else(|| Path::new("."));
            let cfg = XllConfig::load(&cfg_abs)?;
            let abi = resolve_xll_abi(xll_abi_path.as_deref())?;
            let generated = transpile_from_config_with_abi(&cfg, cfg_dir, abi.as_dep())?;
            let target_root = cfg.resolve_target_path(cfg_dir);
            let index = CrateIndex::inspect_crate(&target_root)?;

            if json {
                let payload = serde_json::json!({
                    "addin": cfg.addin.name,
                    "target_crate": cfg.target.crate_name,
                    "discovered_pub_functions": index.functions.len(),
                    "discovered_pub_structs": index.structs.len(),
                    "expected_pe_exports": generated.expected_pe_exports,
                    "udfs": generated.udfs,
                });
                println!("{}", serde_json::to_string_pretty(&payload)?);
            } else {
                println!(
                    "Add-in: {} ({})\nTarget crate: {} ({} pub fns, {} pub structs discovered)",
                    cfg.addin.name,
                    cfg.addin.display_name,
                    cfg.target.crate_name,
                    index.functions.len(),
                    index.structs.len()
                );
                println!("Exported UDFs ({}):", generated.udfs.len());
                for udf in &generated.udfs {
                    println!(
                        "  ={}({})  [{} -> {}]",
                        udf.excel_name,
                        udf.arg_names.join(", "),
                        udf.type_text,
                        udf.c_name
                    );
                }
            }
            Ok(())
        }
        Commands::Verify {
            xll_path,
            manifest,
            mut expect,
            json,
        } => {
            if let Some(m_path) = manifest {
                let raw = fs::read_to_string(&m_path).map_err(|source| CliError::Io {
                    path: m_path,
                    source,
                })?;
                let parsed: BuildManifest = serde_json::from_str(&raw)?;
                expect.extend(parsed.expected_pe_exports);
            }
            let report = verify_xll_binary(&xll_path, &expect)?;
            if json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "PE32+ verified: {}\n  machine: 0x{:04X} (AMD64)\n  dll: {}\n  pe32+: {}\n  imports ({}): {}\n  exports ({}): {}",
                    xll_path.display(),
                    report.machine,
                    report.is_dll,
                    report.is_pe32_plus,
                    report.imports.len(),
                    report.imports.join(", "),
                    report.exports.len(),
                    report.exports.join(", ")
                );
            }
            Ok(())
        }
        Commands::Init {
            output,
            package,
            crate_name,
            target_path,
        } => {
            let content = format!(
                r#"# Generated by `rust-xll init`.
addin:
  name: "{crate_name}"
  display_name: "{package} XLL"
  category: "{package}"
  function_prefix: ""
  handle_prefix: "xll"
  thread_safe: true
  error_mode: "excel_error"
  default_vector_orientation: "column"
  default_blank_policy: "nan"

target:
  package: "{package}"
  crate_name: "{crate_name}"
  path: "{target_path}"
  features: []

build:
  target_triple: "x86_64-pc-windows-msvc"
  profile: "release"
  backend: "cargo-xwin"
  seed: 42069

grid_adapters: {{}}

exports:
  - rust_path: "replace_with_pub_fn"
"#
            );
            fs::write(&output, content).map_err(|source| CliError::Io {
                path: output.clone(),
                source,
            })?;
            println!("Wrote starter configuration to {}", output.display());
            Ok(())
        }
    }
}

fn default_output_dir() -> PathBuf {
    let stamp = Local::now().format("%Y%m%d_%H%M%S").to_string();
    PathBuf::from("outputs").join(stamp)
}

fn print_build_summary(m: &BuildManifest) {
    if m.dry_run {
        println!("Dry-run complete (no Windows binary compiled).");
    } else {
        println!("Build & PE32+ verification succeeded.");
    }
    println!("  Output dir: {}", m.output_dir);
    println!("  Target:     {}", m.target_triple);
    println!("  Seed:       {}", m.seed);
    println!("  Config SHA: {}", m.config_sha256);
    if let Some(ref xp) = m.xll_path {
        println!(
            "  XLL binary: {xp} ({} bytes, sha256={})",
            m.xll_size_bytes.unwrap_or(0),
            m.xll_sha256.as_deref().unwrap_or("n/a")
        );
    }
    println!(
        "  UDFs:       {} exported ({} PE symbols verified)",
        m.udfs.len(),
        m.expected_pe_exports.len()
    );
}
