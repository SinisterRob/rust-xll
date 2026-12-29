# Changelog

All notable changes to `rust-xll` are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.1] - 2026-12-29

### Added
- `CrateIndex::inspect_with_sources` reports the source files read during inspection and missing module paths that could change resolution.
- The README walks through building an add-in, loading it in Excel, and checking worksheet formulas against their expected results.

### Changed
- `inspect` reads the target crate once. Repeated builds preserve unchanged wrapper files so Cargo can reuse prior work.
- `build` caches wrappers for larger libraries and checks source contents and module resolution before reuse. The manifest hashes the same binary bytes that passed PE verification.
- `init` writes a shorter configuration with the same defaults and escapes Windows paths.
- Numeric ranges and tables use fewer intermediate buffers.

### Fixed
- Reject duplicate worksheet names and symbols, including generated getters and lifecycle exports. Report unsupported optional adapters instead of passing `None`.
- Resolve modules nested inside inline modules, reject out-of-range signed integers, and roll back partial registrations when Excel rejects a function.
- Distinguish expected exports in dry runs from verified exports in builds. Bound PE directory reads by the available file data.

## [0.1.0] - 2026-12-29

### Added
- `xll-abi`: pure-Rust 64-bit Microsoft Excel `XLOPER12` ABI runtime with zero external dependencies, lazy `MdCallBack12` resolution, offline mock callback hook, leak-tracked `xlAutoFree12` reclamation, scalar/1D/`Grid2D`/dynamic-array marshalling, thread-safe opaque handle storage, and panic-safe `catch_udf` boundary.
- `xll-codegen`: config-first `syn` AST inspector and deterministic wrapper emitter supporting `grid_adapters`, `enum_adapters`, `struct_adapters`, and five struct return modes (`auto`, `table`, `key_value`, `field`, `handle`).
- `xll-cli` (`rust-xll`): `build`, `inspect`, `verify`, and `init` subcommands, static MSVC CRT (`+crt-static`) cross-compilation via `cargo-xwin` or native `cargo`, reproducible `manifest.json` + `config.snapshot.yaml`, and offline pure-Rust PE32+ verification.
- `AbiDependency` support in `xll-codegen` and `xll-cli` so standalone `cargo install xll-cli` binaries emit a `crates.io` `xll-abi` version dependency when no local workspace checkout is present.
- Crates.io package metadata (`readme`, `documentation`, `keywords`, `categories`) across `xll-abi`, `xll-codegen`, and `xll-cli`.
- Suite brand assets (`assets/banner.png`, `assets/banner-light.png`, `assets/social-preview.png`, `assets/emblem.png`) generated via `open-source-actuarial-brand`.

### Fixed
- Stripped Windows extended-length verbatim prefixes (`\\?\`, `\\?\UNC\`, `//?/`) in `escape_toml_path` so generated `Cargo.toml` manifests parse cleanly on native Windows MSVC builds.
- Added fail-fast `$ErrorActionPreference = 'Stop'` and `$LASTEXITCODE` checks in the `windows-xll-e2e` CI workflow step.
- Updated `examples/reserving-kernels/xll.yaml` path and module paths for `reserving-kernels` `v0.7.x` (removing defunct `BootstrapConfig` and free-function `excess_layers::*` exports and noting `reserving-kernels`'s standalone `bindings/xll/` add-in).

### Known Limitations
- CI validates Linux native wrapper execution (via mock `MdCallBack12`), native Windows MSVC compilation, and offline PE32+ headers/exports. Live interactive testing inside desktop 64-bit Microsoft Excel is not automated in CI.
