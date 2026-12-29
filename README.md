<picture>
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/SinisterRob/rust-xll/main/assets/banner.png" />
  <img src="https://raw.githubusercontent.com/SinisterRob/rust-xll/main/assets/banner-light.png" alt="rust-xll — Excel XLLs in Rust" width="100%" />
</picture>

# rust-xll — Excel Add-ins in Rust

## Purpose

`rust-xll` builds native add-ins for 64-bit Windows Excel from existing Rust libraries. Choose the public functions to expose in `xll.yaml`, give them worksheet names, and specify how their results should fill cells. The Rust library needs no Excel-specific code.

In [sample-math](https://github.com/SinisterRob/rust-xll/blob/main/examples/sample-math/src/lib.rs), [`xll.yaml`](https://github.com/SinisterRob/rust-xll/blob/main/examples/sample-math/xll.yaml) maps Rust’s `add` function to `SM.ADD`. In Excel, `=SM.ADD(1.5, 2.25)` returns **3.75**.

Build on Windows with MSVC or cross-compile from Linux with `cargo-xwin`. The generated add-in uses a Rust implementation of Excel’s `XLOPER12` interface and links the MSVC runtime statically by default. It requires no Excel C SDK, .NET, Python, or VBA.

## API Stability

`rust-xll` is at `v0.1.x`. The configuration schema and Rust APIs may change in minor releases before 1.0. See the [changelog](https://github.com/SinisterRob/rust-xll/blob/main/CHANGELOG.md) for details.

## Documentation & Repository

- [Source repository](https://github.com/SinisterRob/rust-xll) and [annotated configuration](https://github.com/SinisterRob/rust-xll/blob/main/config.defaults.yaml)
- API documentation for [xll-abi](https://docs.rs/xll-abi), [xll-codegen](https://docs.rs/xll-codegen), and [xll-cli](https://docs.rs/xll-cli)
- [Reserving example](https://github.com/SinisterRob/rust-xll/blob/main/examples/reserving-kernels/xll.yaml) for chain ladder, Mack, and ODP models in [reserving-kernels](https://github.com/SinisterRob/reserving-kernels)

## Installation

Use Rust 1.85 or later. Install the `rust-xll` command from crates.io with `cargo install xll-cli`, or run the following from the repository root.

```sh
cargo install --locked --path crates/xll-cli
```

The CLI looks for a local `xll-abi` checkout and otherwise uses the matching crates.io version. Pass `--xll-abi-path` to select a specific checkout.

## Getting Started

Run these examples from the repository root. Inspection and generation work without Windows or Excel.

```sh
rust-xll inspect -c examples/sample-math/xll.yaml
rust-xll build -c examples/sample-math/xll.yaml --dry-run -o outputs/preview
```

The sample defines six exports. Four getters for `SeriesStats` bring the total to ten worksheet functions. The dry run writes the wrapper crate to `outputs/preview/generated/`, alongside `config.snapshot.yaml` and `manifest.json`.

### Build and verify the add-in

On **Windows** with the MSVC toolchain, change `build.backend` in the sample configuration to `"cargo"`.

On **Linux**, keep `"cargo-xwin"`, make sure `clang` and `lld` are on your path, and install the cross-compilation tools.

```sh
rustup target add x86_64-pc-windows-msvc
cargo install --locked cargo-xwin
```

The build verifies the add-in automatically. Run `verify` to repeat the check offline after copying the files.

```sh
rust-xll build -c examples/sample-math/xll.yaml -o outputs/math
rust-xll verify outputs/math/sample_math.xll --manifest outputs/math/manifest.json
```

Reuse the same output directory to let Cargo skip unchanged wrapper files. Use `--cargo-target-dir` to share compiled dependencies across output directories.

For larger libraries, `build` also saves the wrapper in `.rust-xll-cache.json` in the output directory. It checks the source contents, configuration, dependency paths, and CLI binary before reuse. Delete the file to force a fresh inspection. Each compiled build still runs Cargo and verifies the add-in.

### Try the worksheet functions

In 64-bit Windows Excel, open **File → Options → Add-ins**. Under **Manage**, select **Excel Add-ins → Go → Browse** and choose `outputs/math/sample_math.xll`. Load only add-ins you trust and follow your organization’s signing and trusted location policies.

Enter `2`, `4`, and `6` in cells A1 through A3. Try the following formulas in separate cells with room for the results to spill.

| Formula | Result |
| --- | --- |
| `=SM.ADD(1.5, 2.25)` | `3.75` |
| `=SM.SAFE_DIV(10, 0)` | `#VALUE!` from the Rust domain error |
| `=SM.SCALE_VEC(A1:A3, 2)` | One row containing `4`, `8`, and `12` |
| `=SM.SUMMARIZE_KV(A1:A3)` | Two columns pairing count, sum, and mean with `3`, `12`, and `4` |

To reuse a result, enter `=SM.SUMMARIZE(A1:A3)` in B1. It returns a handle such as `sm#1`. Then `=SM.SUMMARIZE.MEAN(B1)` returns `4` and `=SM.SUMMARIZE.CUMSUM(B1)` spills `2`, `6`, and `12` down a column. Closing the add-in clears the handles.

### Configure your own library

From your library root, create a starter file and replace `replace_with_pub_fn` with a public function path relative to the crate root.

```sh
rust-xll init --package my-crate --crate-name my_crate --target-path .
```

For a library that defines `add`, the following entry names the worksheet function `ADD`. Setting `addin.function_prefix` to `"SM."` produces the sample name `SM.ADD`.

```yaml
exports:
  - rust_path: add
    excel_name: ADD
```

Relative paths in `target.path` start at the configuration file’s directory. The inspector follows module declarations from `src/lib.rs` without expanding macros. Compile the wrapper to confirm that it links.

## Where to start in the source

| Crate | Responsibility |
| --- | --- |
| [xll-abi](https://github.com/SinisterRob/rust-xll/tree/main/crates/xll-abi/src) | Excel callbacks, registration, memory ownership, cell conversion, and handles. No external dependencies. |
| [xll-codegen](https://github.com/SinisterRob/rust-xll/tree/main/crates/xll-codegen/src) | Configuration, Rust signatures, type mapping, and wrapper generation. |
| [xll-cli](https://github.com/SinisterRob/rust-xll/tree/main/crates/xll-cli/src) | The `init`, `inspect`, `build`, and `verify` commands, build manifests, and Windows binary checks. |

## Mapping Rust values to Excel

Scalars map to individual cells. A numeric slice can take a row or column, and returned vectors spill vertically by default. Grid adapters map rectangular ranges to matrix types. Enum adapters map text labels to variants, and struct adapters expand a configuration struct into positional arguments.

For a returned struct, select public fields with `fields` and choose a `return_mode`.

| Mode | Worksheet result |
| --- | --- |
| `auto` | A table if the selection contains vectors, otherwise key-value pairs |
| `table` | One column per vector, with optional headers and blank padding for shorter columns. Scalar-only selections use key-value pairs. |
| `key_value` | One row per scalar field, with the field name in the first column |
| `field` | The single field specified by `field` |
| `handle` | An object token and a separate getter function for each selected field |

## Verification & Determinism

The runtime checks the 64-bit `XLOPER12` layout at compile time. Tests exercise registration through a mock Excel callback, call generated functions directly, and check that freeing their results balances allocation counts.

For the same inputs and dependency paths, wrapper generation is deterministic. The manifest records the build time, seed, configuration digest, available Git revisions and lockfile digests, and the compiled file’s SHA-256 when present.

`verify` checks the AMD64 DLL headers and five Excel lifecycle exports, and reports imported DLLs. With `--manifest`, it also checks every expected function name. It does not compare the binary’s SHA-256. Loading and recalculating in desktop Excel remain manual tests.

## Running the Tests

```sh
cargo fmt --all -- --check
cargo clippy --workspace --all-targets --locked -- -D warnings
cargo test --workspace --locked
```

The sample library is self-contained. The actuarial integration test also runs when the [reserving configuration](https://github.com/SinisterRob/rust-xll/blob/main/examples/reserving-kernels/xll.yaml) points to a local checkout of `reserving-kernels`.

## License

Dual-licensed under [MIT](https://github.com/SinisterRob/rust-xll/blob/main/LICENSE-MIT) or [Apache-2.0](https://github.com/SinisterRob/rust-xll/blob/main/LICENSE-APACHE), at your option.

## Contributions

[GitHub issues](https://github.com/SinisterRob/rust-xll/issues) are open for bug reports, numerical parity checks, and feature requests. External code pull requests are currently closed.
