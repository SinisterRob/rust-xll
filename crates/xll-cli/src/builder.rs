//! End-to-end XLL build orchestrator (codegen -> cross-compile -> rename -> PE verify -> manifest).

use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

use xll_codegen::{
    AbiDependency, BuildBackend, BuildProfile, CrateIndex, XllConfig,
    generate_wrapper_crate_with_abi,
};

use crate::cache::{Sources, Wrapper};
use crate::error::{CliError, io_at};
use crate::manifest::{BuildManifest, create_manifest};
use crate::pe_verify::verify_xll_binary;

/// Options controlling a `rust-xll build` invocation.
#[derive(Debug, clap::Args)]
pub struct BuildOptions {
    /// Path to `xll.yaml` configuration file.
    #[arg(short, long)]
    pub config: PathBuf,
    /// Output directory (defaults to `./outputs/YYYYMMDD_HHMMSS/`).
    #[arg(short, long)]
    pub output: Option<PathBuf>,
    /// Optional override path to the `xll-abi` runtime crate.
    #[arg(long)]
    pub xll_abi_path: Option<PathBuf>,
    /// Optional shared Cargo target directory to reuse build artifacts across runs.
    #[arg(long)]
    pub cargo_target_dir: Option<PathBuf>,
    /// Validate, emit generated wrapper crate, and write dry-run manifest without compiling.
    #[arg(long)]
    pub dry_run: bool,
    /// Emit machine-readable JSON summary on stdout.
    #[arg(long)]
    pub json: bool,
}

/// Inspect the same crate once for both the wrapper and the CLI discovery counts.
pub struct Plan {
    pub config: XllConfig,
    pub target_root: PathBuf,
    pub tool_root: Option<PathBuf>,
    pub wrapper: Wrapper,
}

pub fn plan(config: &Path, abi: Option<&Path>, output: Option<&Path>) -> Result<Plan, CliError> {
    let path = config.canonicalize().map_err(io_at(config))?;
    let config = XllConfig::load(&path)?;
    let target_root = config.resolve_target_path(path.parent().unwrap_or(Path::new(".")));
    let abi = resolve_xll_abi(abi)?;
    let dependency = abi.as_deref().map_or(
        AbiDependency::Version(env!("CARGO_PKG_VERSION")),
        AbiDependency::Path,
    );
    let target_abs = target_root
        .canonicalize()
        .unwrap_or_else(|_| target_root.clone());
    let key = (&target_abs, &config, &dependency);
    let cached = output.and_then(|dir| Sources::load(dir, &target_abs, &key));
    let mut sources = Sources::default();
    let wrapper = match cached {
        Some(wrapper) => wrapper,
        None => {
            let index = CrateIndex::inspect_with_sources(&target_root, |path, text| {
                if output.is_some() {
                    sources.observe(path.strip_prefix(&target_root).unwrap_or(path), text);
                }
            })?;
            Wrapper {
                generated: generate_wrapper_crate_with_abi(
                    &config,
                    &index,
                    &target_abs,
                    dependency.clone(),
                )?,
                functions: index.functions.len(),
                structs: index.structs.len(),
            }
        }
    };
    if let Some(dir) = output {
        wrapper.generated.write_to_dir(&dir.join("generated"))?;
        sources.save(dir, &key, &wrapper);
    }
    Ok(Plan {
        config,
        target_root,
        wrapper,
        tool_root: abi
            .as_deref()
            .and_then(Path::parent)
            .and_then(Path::parent)
            .map(Path::to_owned),
    })
}

fn resolve_xll_abi(explicit: Option<&Path>) -> Result<Option<PathBuf>, CliError> {
    let local = |path: PathBuf| {
        path.join("Cargo.toml")
            .is_file()
            .then(|| path.canonicalize().unwrap_or(path))
    };
    if let Some(path) = explicit {
        return local(path.to_owned())
            .map(Some)
            .ok_or(CliError::XllAbiNotFound);
    }
    let sibling = Path::new(env!("CARGO_MANIFEST_DIR")).join("../xll-abi");
    Ok(local(sibling)
        .or_else(|| local(PathBuf::from("crates/xll-abi")))
        .or_else(|| {
            local(
                std::env::current_exe()
                    .ok()?
                    .parent()?
                    .join("../../crates/xll-abi"),
            )
        }))
}

/// Execute the full `rust-xll build` pipeline.
pub fn run_build(opts: &BuildOptions) -> Result<BuildManifest, CliError> {
    let output = opts.output.clone().unwrap_or_else(|| {
        let stamp = chrono::Local::now().format("%Y%m%d_%H%M%S").to_string();
        PathBuf::from("outputs").join(stamp)
    });
    let plan = plan(&opts.config, opts.xll_abi_path.as_deref(), Some(&output))?;
    let config = &plan.config;
    let generated_dir = output.join("generated");

    // Snapshot canonical config alongside outputs for reproducibility.
    let snapshot_yaml = serde_yaml::to_string(config)?;
    let snapshot_path = output.join("config.snapshot.yaml");
    fs::write(&snapshot_path, &snapshot_yaml).map_err(io_at(&snapshot_path))?;

    let binary = if opts.dry_run {
        None
    } else {
        let cargo_target_dir = opts
            .cargo_target_dir
            .clone()
            .unwrap_or_else(|| output.join("cargo-target"));
        let dll_path = compile_cdylib(config, &generated_dir, &cargo_target_dir)?;

        let xll_path = output.join(format!("{}.xll", config.addin.name));
        fs::copy(dll_path, &xll_path).map_err(io_at(&xll_path))?;
        let bytes = fs::read(&xll_path).map_err(io_at(&xll_path))?;
        let report = verify_xll_binary(
            &xll_path,
            &bytes,
            &plan.wrapper.generated.expected_pe_exports,
        )?;
        Some((xll_path, bytes, report))
    };
    let manifest = create_manifest(plan, &output, &snapshot_yaml, binary)?;
    let path = output.join("manifest.json");
    fs::write(&path, serde_json::to_string_pretty(&manifest)?).map_err(io_at(&path))?;
    Ok(manifest)
}

fn compile_cdylib(
    config: &XllConfig,
    generated_dir: &Path,
    cargo_target_dir: &Path,
) -> Result<PathBuf, CliError> {
    let mut cmd = Command::new("cargo");
    match config.build.backend {
        BuildBackend::CargoXwin => cmd.args(["xwin", "build", "--xwin-arch", "x86_64"]),
        BuildBackend::Cargo => cmd.arg("build"),
    };

    cmd.arg("--manifest-path")
        .arg(generated_dir.join("Cargo.toml"))
        .arg("--target")
        .arg(&config.build.target_triple)
        .arg("--target-dir")
        .arg(cargo_target_dir);

    let profile_dir = match config.build.profile {
        BuildProfile::Release => {
            cmd.arg("--release");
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

    let output = cmd.output().map_err(io_at("cargo"))?;
    if !output.status.success() {
        let stderr = String::from_utf8_lossy(&output.stderr).into_owned();
        return Err(CliError::BuildCommandFailed {
            command: format!("{cmd:?}"),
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
