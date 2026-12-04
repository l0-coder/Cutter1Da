---
inclusion: always
---
# Tech

- **Language:** Rust, stable toolchain, edition 2021 or newer. `#![forbid(unsafe_code)]` in the library.
- **Layout:** one package: library `cutter1d` + binary `cutter1d-mcp`.
- **Dependencies (keep minimal):** `serde`, `serde_json`, `schemars` (tool input schemas), `thiserror`, MCP via the official Rust SDK `rmcp` (or a tiny hand-rolled JSON-RPC stdio loop). Dev: `proptest`.
- **Numbers:** all lengths are integer tenths (`Len(i64)`), never `f64` inside the algorithm. Convert at the JSON boundary only.
- **Errors:** library returns typed errors (`thiserror`); the MCP layer maps them to `isError: true` tool results. No `unwrap()`/`expect()` outside tests.
- **MCP transport:** stdio only. **stdout is protocol-only; log to stderr.** Tools must not read arbitrary file paths.
- **Determinism:** same input → same output. No randomness, no `HashMap` iteration order leaking into results (use `BTreeMap` / sorted `Vec`).
- **Testing:** unit tests next to code, golden tests in `tests/golden.rs`, property tests with `proptest` in `tests/props.rs`. Commit `proptest-regressions/`.
- **Quality gate before any commit:** `cargo fmt --check && cargo clippy --all-targets -- -D warnings && cargo test`.
- **Legacy sources:** VB6 files are GBK-encoded with Chinese comments. Read with `iconv -f GBK -t UTF-8`; do not modify the originals.
