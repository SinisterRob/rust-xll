# rust-xll

Config-first Rust-to-Excel (64-bit `.xll`) transpiler and cross-compilation toolchain.

Point `rust-xll` at an unmodified pure-Rust numeric crate with a declarative `xll.yaml` manifest to generate a native, zero-runtime 64-bit Windows Microsoft Excel XLL add-in directly from Linux (via `cargo-xwin`) or Windows MSVC — no Microsoft Excel C SDK, no .NET/Excel-DNA, no Python/PyXLL, and no VBA.

---

## Architecture

The workspace is structured into three decoupled crates with clear layer boundaries:

```text
xll-abi (pure-Rust XLOPER12 runtime, zero external deps)
   ^
xll-codegen (config schema + syn AST inspector + deterministic wrapper emitter)
   ^
xll-cli (`rust-xll` CLI + cargo-xwin builder + pure-Rust PE32+ export verifier + build manifest)
```

### 1. `xll-abi`
- Exact 64-bit `#[repr(C)]` `XLOPER12` ABI layout (`sizeof == 32`, `align == 8`, compile-time offset assertions matching Microsoft `XLCALL.H`).
- Lazy `GetModuleHandleW(NULL)` / `GetProcAddress("MdCallBack12")` resolution on Windows (zero `xlcall32.lib` link dependency), plus an offline mock callback hook for native Linux testing.
- Leak-tracked `xlAutoFree12` reclamation (`xlbitDLLFree` ownership with deterministic length-prefixed UTF-16 string and `xltypeMulti` slice deallocation).
- Bidirectional marshalling:
  - Scalars: `f64`, `i64`, `i32`, `u32`, `u64`, `usize`, `bool`, `&str`, `String`, `Option<T>`.
  - 1D ranges (`&[f64]`, `Vec<f64>`, `&[usize]`, `Vec<usize>`) and 2D row-major grids (`Grid2D`) with configurable blank-cell coercion (`nan` -> `f64::NAN`, `error`, or `zero`).
  - Dynamic-array spills (`xltypeMulti`): 1D row/column spills, 2-column key-value tables, and rectangular multi-column tables with headers.
  - Thread-safe opaque object handle registry (`"rk#1"`, cleared automatically on `xlAutoClose`).
  - Panic-safe `catch_udf` boundary (`panic = "unwind"`, `std::panic::catch_unwind`) converting Rust `Result::Err` and panics into `#VALUE!`/`#NUM!` or `"#ERR: ..."` cells without crashing Excel.

### 2. `xll-codegen`
- Walks the target crate's module tree via `syn` (stable Rust) to extract public functions, associated functions, public named-field structs, type aliases, and cleaned Rust doc comments for Excel's Function Wizard.
- Supports declarative domain adapters in `xll.yaml` so existing Rust libraries require **zero source changes**:
  - `grid_adapters`: maps 2D Excel ranges directly to domain types such as `TriangleView<'_>` or `MatrixView<'_>` (`xltypeNil` blank cells in an upper triangle coerce to `f64::NAN`).
  - `enum_adapters`: maps case-insensitive Excel strings (with optional defaults) to Rust unit enums.
  - `struct_adapters`: expands flat scalar config structs (such as `BootstrapConfig` or `MackTailSpec`) into positional Excel parameters with defaults.
- Supports five struct return modes: `auto`, `table` (multi-column spill), `key_value` (`metric | value` spill), `field` (single field extraction), and `handle` (stores `Arc<T>` and auto-generates companion `<FUNC>.<FIELD>(handle)` getter UDFs).
- Emits deterministic `Cargo.toml`, `build.rs`, `exports.def`, `src/lib.rs`, and `xll_metadata.json`.

### 3. `xll-cli` (`rust-xll`)
- `rust-xll build --config xll.yaml [--output <dir>] [--dry-run] [--json]`
  - Default output directory: `./outputs/YYYYMMDD_HHMMSS/`.
  - Cross-compiles to `x86_64-pc-windows-msvc` with static CRT (`+crt-static`, zero `VCRUNTIME140.dll` dependency) via `cargo xwin` (or native `cargo` on Windows), renames `.dll` -> `.xll`, verifies the PE32+ binary offline, and writes `manifest.json` + `config.snapshot.yaml` (config SHA-256, git SHAs, lockfile checksums, deterministic seed, `.xll` SHA-256, and UDF catalog).
- `rust-xll inspect --config xll.yaml [--json]` — previews discovered Rust items and exported Excel UDFs.
- `rust-xll verify <file.xll> [--manifest manifest.json] [--expect SYM...]` — offline pure-Rust PE32+ verification checking AMD64 machine (`0x8664`), `IMAGE_FILE_DLL`, PE32+ magic (`0x020B`), PE import table DLLs, mandatory Excel lifecycle exports (`xlAutoOpen`, `xlAutoClose`, `xlAutoRemove`, `xlAutoFree12`, `xlAddInManagerInfo12`), and every expected UDF symbol.
- `rust-xll init --package <pkg> --crate-name <ident> --target-path <dir>` — scaffolds a starter `xll.yaml`.

---

## Prerequisites (Linux -> 64-bit Windows MSVC)

```bash
rustup target add x86_64-pc-windows-msvc
cargo install --locked cargo-xwin
# Also requires `clang` and `lld` on PATH.
```

---

## Quick Start

### Inspect & Dry-Run

```bash
cargo run -p xll-cli -- inspect --config examples/sample-math/xll.yaml
cargo run -p xll-cli -- build --config examples/sample-math/xll.yaml --dry-run
```

### Build a 64-bit Windows `.xll` from Linux

```bash
cargo run -p xll-cli -- build \
  --config examples/reserving-kernels/xll.yaml \
  --cargo-target-dir target/xwin-cache
```

This compiles an unmodified `reserving-kernels` crate into a single standalone `reserving_kernels.xll` exporting 39 native Excel actuarial formulas (including `=RK.LDF_VW(A1:J10)`, `=RK.CHAIN_LADDER(...)`, `=RK.BF(...)`, `=RK.CAPE_COD_ELR(...)`, `=RK.MACK(A1:J10, 1.0)` + handle getters, `=RK.MACK_TABLE(...)`, `=RK.ODP_FIT(...)`, `=RK.BOOTSTRAP_ODP(A1:J10, 1.0, 5000, 42069)`, `=RK.EXPECTED_LAYER(...)`).

### Verify Any `.xll` Offline

```bash
cargo run -p xll-cli -- verify outputs/<run>/reserving_kernels.xll \
  --manifest outputs/<run>/manifest.json
```

### Loading in 64-bit Windows Excel

1. Copy the generated `<name>.xll` to a Windows machine running 64-bit Microsoft Excel.
2. If downloaded over the network, right-click the file -> **Properties** -> **Unblock** (or place it in an Excel Trusted Location; sign with Authenticode for enterprise distribution).
3. Open via **File -> Options -> Add-ins -> Manage: Excel Add-ins -> Browse** (or drag-and-drop into Excel for a one-off session).

---

## Testing & Quality Checks

```bash
cargo test --workspace
cargo fmt --all -- --check
cargo clippy --workspace --all-targets -- -D warnings
```

---

## License

Dual-licensed under [MIT](LICENSE-MIT) or [Apache-2.0](LICENSE-APACHE) at your option.
