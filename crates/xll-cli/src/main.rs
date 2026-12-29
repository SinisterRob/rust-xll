//! Standalone `rust-xll` CLI for transpiling, cross-compiling, and verifying 64-bit Excel XLL add-ins.

mod builder;
mod cache;
mod error;
mod manifest;
mod pe_verify;

use std::fs;
use std::path::PathBuf;
use std::process::ExitCode;

use clap::{Parser, Subcommand};

use crate::builder::{BuildOptions, plan, run_build};
use crate::error::{CliError, io_at};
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
    Build(BuildOptions),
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
        Commands::Build(options) => {
            let manifest = run_build(&options)?;
            if options.json {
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
            let plan = plan(&config, xll_abi_path.as_deref(), None)?;
            let cfg = plan.config;
            let generated = plan.wrapper.generated;
            if json {
                let payload = serde_json::json!({
                    "addin": cfg.addin.name,
                    "target_crate": cfg.target.crate_name,
                    "discovered_pub_functions": plan.wrapper.functions,
                    "discovered_pub_structs": plan.wrapper.structs,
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
                    plan.wrapper.functions,
                    plan.wrapper.structs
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
                let raw = fs::read_to_string(&m_path).map_err(io_at(&m_path))?;
                let parsed: BuildManifest = serde_json::from_str(&raw)?;
                expect.extend(parsed.expected_pe_exports);
            }
            let bytes = fs::read(&xll_path).map_err(io_at(&xll_path))?;
            let report = verify_xll_binary(&xll_path, &bytes, &expect)?;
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
            // JSON string literals are valid double-quoted YAML, including Windows paths.
            let display_name = serde_json::to_string(&format!("{package} XLL"))?;
            let package = serde_json::to_string(&package)?;
            let crate_name = serde_json::to_string(&crate_name)?;
            let target_path = serde_json::to_string(&target_path)?;
            let content = format!(
                r#"# Generated by `rust-xll init`.
addin:
  name: {crate_name}
  display_name: {display_name}
  category: {package}

target:
  package: {package}
  crate_name: {crate_name}
  path: {target_path}

# Use "cargo" on Windows with MSVC.
build:
  backend: "cargo-xwin"

exports:
  - rust_path: "replace_with_pub_fn"
"#
            );
            fs::write(&output, content).map_err(io_at(&output))?;
            println!("Wrote starter configuration to {}", output.display());
            Ok(())
        }
    }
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
    let status = if m.dry_run { "expected" } else { "verified" };
    println!(
        "  UDFs:       {} exported ({} PE symbols {status})",
        m.udfs.len(),
        m.expected_pe_exports.len()
    );
}
