<picture>
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/SinisterRob/rust-xll/main/assets/banner.png" />
  <img src="https://raw.githubusercontent.com/SinisterRob/rust-xll/main/assets/banner-light.png" alt="rust-xll — Excel XLLs in Rust" width="100%" />
</picture>

# rust-xll — Rust-to-Excel XLL Toolchain

## Purpose

`rust-xll` is a config-first transpiler, pure-Rust `XLOPER12` ABI runtime, and cross-compilation CLI for turning unmodified pure-Rust numeric libraries into standalone 64-bit Windows Microsoft Excel `.xll` add-ins.

Declare the functions, adapters, and return layouts you want exposed in an `xll.yaml` manifest, then generate and build a native add-in from Linux (via `cargo-xwin`) or Windows MSVC—with no Microsoft Excel C SDK, no .NET/Excel-DNA, no Python/PyXLL, and no VBA. Generated add-ins link the MSVC C runtime statically (`+crt-static`) by default, avoiding a `VCRUNTIME140.dll` dependency on target machines.

The workspace separates the runtime ABI (`xll-abi`, zero external dependencies), AST inspection and wrapper emission (`xll-codegen`), and build/PE32+ verification orchestration (`xll-cli`, binary `rust-xll`).

## API Stability

`rust-xll` is at `v0.1.x`. Core `xll.yaml` configuration sections, `XLOPER12` layout assertions, deterministic code generation, and offline PE32+ export verification are tested in CI. Pre-1.0 minor releases may refine the manifest schema or wrapper APIs; changes are tracked in [`CHANGELOG.md`](https://github.com/SinisterRob/rust-xll/blob/main/CHANGELOG.md).

## Documentation & Repository

- Source repository: <https://github.com/SinisterRob/rust-xll>
- API documentation: <https://docs.rs/xll-abi> · <https://docs.rs/xll-codegen> · <https://docs.rs/xll-cli>
- Release notes: [`CHANGELOG.md`](https://github.com/SinisterRob/rust-xll/blob/main/CHANGELOG.md)
- Annotated configuration schema: [`config.defaults.yaml`](https://github.com/SinisterRob/rust-xll/blob/main/config.defaults.yaml)
- Worked fixture config: [`examples/sample-math/xll.yaml`](https://github.com/SinisterRob/rust-xll/blob/main/examples/sample-math/xll.yaml)
- Actuarial reference config: [`examples/reserving-kernels/xll.yaml`](https://github.com/SinisterRob/rust-xll/blob/main/examples/reserving-kernels/xll.yaml)

## Installation

`rust-xll` requires Rust 1.85 or later.

```bash
cargo install xll-cli
```

Or install from a local checkout:

```bash
cargo install --path crates/xll-cli
```

When run inside a `rust-xll` checkout (or passed `--xll-abi-path <dir>`), generated wrapper crates reference the local `xll-abi` path. When run from a standalone `cargo install xll-cli`, generated wrapper crates depend on the matching `xll-abi` version from `crates.io`.

For Linux → 64-bit Windows MSVC cross-compilation, also install:

```bash
rustup target add x86_64-pc-windows-msvc
cargo install --locked cargo-xwin
# Requires `clang` and `lld` on PATH.
```

## Getting Started

### Inspect & Dry-Run

Preview discovered Rust items and exported Excel UDFs, then emit a wrapper crate and reproducible manifest without compiling for Windows:

```bash
rust-xll inspect --config examples/sample-math/xll.yaml
rust-xll build --config examples/sample-math/xll.yaml --dry-run
```

### Build a 64-bit Windows `.xll`

```bash
rust-xll build \
  --config examples/sample-math/xll.yaml \
  --cargo-target-dir target/xwin-cache
```

On Windows with native MSVC tools, set `build.backend: "cargo"` in `xll.yaml`. The build produces `<output>/<name>.xll`, `config.snapshot.yaml`, `generated/`, and `manifest.json` containing config, lockfile, git, and binary SHA-256 checksums plus the full UDF catalog.

### Verify an `.xll` Offline

```bash
rust-xll verify outputs/<run>/sample_math.xll \
  --manifest outputs/<run>/manifest.json
```

### Scaffold a New Config

```bash
rust-xll init --package my-crate --crate-name my_crate --target-path .
```

### Load in 64-bit Windows Excel

1. Copy `<name>.xll` to a Windows machine running 64-bit Microsoft Excel.
2. If downloaded over the network, right-click the file → **Properties** → **Unblock** (or place it in an Excel Trusted Location; sign with Authenticode for enterprise distribution).
3. Open **File → Options → Add-ins → Manage: Excel Add-ins → Go → Browse** and select the `.xll`.

## Where to start in the source

| Task | Entry point |
| --- | --- |
| Configure a target crate and Excel exports | [`config.defaults.yaml`](https://github.com/SinisterRob/rust-xll/blob/main/config.defaults.yaml) |
| Inspect `XLOPER12` layout, callbacks, handles, and marshalling | [`crates/xll-abi/src/lib.rs`](https://github.com/SinisterRob/rust-xll/blob/main/crates/xll-abi/src/lib.rs) |
| Customize AST discovery or generated wrapper code | [`crates/xll-codegen/src/lib.rs`](https://github.com/SinisterRob/rust-xll/blob/main/crates/xll-codegen/src/lib.rs) |
| Follow build orchestration, manifests, or PE32+ verification | [`crates/xll-cli/src/main.rs`](https://github.com/SinisterRob/rust-xll/blob/main/crates/xll-cli/src/main.rs) |
| Study a minimal end-to-end fixture | [`examples/sample-math/xll.yaml`](https://github.com/SinisterRob/rust-xll/blob/main/examples/sample-math/xll.yaml) |
| Study a larger unmodified library mapping | [`examples/reserving-kernels/xll.yaml`](https://github.com/SinisterRob/rust-xll/blob/main/examples/reserving-kernels/xll.yaml) |

## Crates & CLI

| Component | Scope |
| --- | --- |
| `xll-abi` | Pure-Rust 64-bit `#[repr(C)]` `XLOPER12` runtime (`sizeof == 32`, `align == 8`), lazy `MdCallBack12` resolution (`GetModuleHandleW` / `GetProcAddress`), offline mock callback hook, leak-tracked `xlAutoFree12` reclamation, scalar/1D/`Grid2D`/dynamic-array marshalling, thread-safe opaque handles cleared on `xlAutoClose`, and panic-safe `catch_udf` boundary (`panic = "unwind"`) |
| `xll-codegen` | Stable-Rust `syn` AST inspector (public functions, structs, type aliases, cleaned doc comments), declarative `grid_adapters`, `enum_adapters`, and `struct_adapters`, five struct return modes (`auto`, `table`, `key_value`, `field`, `handle` with companion `<FUNC>.<FIELD>` getters), and deterministic emission of `Cargo.toml`, `build.rs`, `exports.def`, `src/lib.rs`, and `xll_metadata.json` |
| `xll-cli` (`rust-xll`) | `build` (codegen → compile → rename → PE32+ verify → manifest), `inspect` (preview discovered symbols and UDFs), `verify` (offline PE32+ AMD64 DLL, import table, lifecycle, and UDF export check), and `init` (starter `xll.yaml` generator) |

## Verification & Determinism

- **ABI layout & ownership**: compile-time assertions verify 64-bit `XLOPER12` size (`32`), alignment (`8`), and field offsets against Microsoft `XLCALL.H`. Native Linux E2E tests exercise generated wrapper UDFs against the offline mock `MdCallBack12` hook and assert balanced allocation counts after `xlAutoFree12` / `xlAutoClose`.
- **Deterministic generation & provenance**: wrapper emission is sorted and byte-for-byte deterministic. Every build writes `config.snapshot.yaml` and `manifest.json` recording tool/target git SHAs, canonical config SHA-256, lockfile SHA-256s, configured seed, and output `.xll` SHA-256.
- **Offline PE32+ verification**: `rust-xll verify` parses the emitted binary in pure Rust to confirm AMD64 machine (`0x8664`), `IMAGE_FILE_DLL`, PE32+ magic (`0x020B`), import table DLLs, all five mandatory Excel lifecycle exports (`xlAutoOpen`, `xlAutoClose`, `xlAutoRemove`, `xlAutoFree12`, `xlAddInManagerInfo12`), and every expected UDF symbol.
- **Cross-platform path hygiene**: generated `Cargo.toml` paths normalize Windows extended-length verbatim prefixes (`\\?\`, `\\?\UNC\`) before TOML emission.
- **Live Excel host testing**: automated CI runs Linux unit/native-wrapper tests and a native Windows MSVC build plus offline PE32+ verification. Interactive testing inside desktop 64-bit Microsoft Excel (add-in loading, repeated recalculation, and runtime error handling) is a manual verification step and is not automated in CI.

## Running the Tests

```bash
cargo fmt --all -- --check
cargo clippy --workspace --all-targets -- -D warnings
cargo test --workspace
cargo run -p xll-cli -- build --config examples/sample-math/xll.yaml --dry-run --output outputs/ci-dry-run
```

## License

Dual-licensed under [MIT](https://github.com/SinisterRob/rust-xll/blob/main/LICENSE-MIT) or [Apache-2.0](https://github.com/SinisterRob/rust-xll/blob/main/LICENSE-APACHE), at your option.

## Contributions

Bug reports, numerical parity checks, and feature requests are welcome via GitHub issues. External code pull requests are not being accepted at this stage.
