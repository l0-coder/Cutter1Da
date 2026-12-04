# Implementation plan — Cutter1D

> DRAFT. ~2 days. Tick boxes as you go (Kiro can run these task-by-task). Each task lists the requirements it satisfies.
> Order matters: later tasks assume earlier ones are green (`cargo test`).

## Day 1 — library core

- [ ] 1. Scaffold the crate
  - `cargo new cutter1d --lib`, add `src/bin/cutter1d-mcp.rs` stub, `rustfmt.toml`, CI-free local check script (`cargo fmt --check && cargo clippy --all-targets -- -D warnings && cargo test`).
  - Add dev-dependency `proptest`, dependencies `serde`, `serde_json`, `schemars`, `thiserror`.
  - _Requirements: R7.2_

- [ ] 2. Model and units (`model.rs`, `params.rs`)
  - [ ] 2.1 `Len` newtype in integer tenths; `from_f64` truncates to 0.1 and rejects NaN/inf/≤0; `Display` as `x.y`.
  - [ ] 2.2 `Stock`, `Piece`, `Problem::normalize()` (merge equal lengths, sort longest-first).
  - [ ] 2.3 `Params` with legacy defaults + validation + `describe()`.
  - [ ] 2.4 Unit tests for each acceptance criterion in R1, R2.
  - _Requirements: R1, R2_

- [ ] 3. Legacy data-file parser (`legacy.rs`)
  - [ ] 3.1 Section state machine (`[Version]`, `[Stuff]`, `[Product]`, `[Parameter]`), trimming, blank-line skipping.
  - [ ] 3.2 Item-line parser (`id, length, qty`) with the legacy error messages.
  - [ ] 3.3 Parameter-line parser with the legacy name table; unknown names → warning.
  - [ ] 3.4 Version check; `Optimum Style != 2` → error.
  - [ ] 3.5 Table-driven tests for every error branch; **P10** round-trip property (needs a small `render_legacy_input`).
  - _Requirements: R3_

- [ ] 4. Single-pattern search (`search::best_pattern`)
  - [ ] 4.1 Port `GenerateBestFirstSolution` line-by-line (integer tenths, explicit stack instead of the `For` + modified loop counter).
  - [ ] 4.2 Unit tests: perfect fit, single size, forbidden offcut band, max-sizes cap, part longer than bar.
  - [ ] 4.3 **Golden tests** hand-traced from the VB6 (3–5 cases). Record the trace in `tests/golden/README.md`.
  - [ ] 4.4 Property tests **P1, P6** on `best_pattern` output.
  - _Requirements: R4.2–R4.7_

- [ ] 5. Planner (`search::solve_quick`, `search::solve_best`)
  - [ ] 5.1 `solve_quick` (single pass).
  - [ ] 5.2 Threshold sweep generator + `solve_best`; keep plan with fewest bars.
  - [ ] 5.3 Error paths: unsolvable part, no unlimited stock, budget exceeded.
  - [ ] 5.4 Property tests **P1–P8, P11** on whole plans.
  - _Requirements: R4, R5.1–R5.2_

- [ ] 6. Plan and validator (`plan.rs`, `validate.rs`)
  - [ ] 6.1 `Plan`, `Totals`, efficiency calc (2 decimals).
  - [ ] 6.2 `validate()` with violation codes from design §5.
  - [ ] 6.3 Property **P12** (solver output always valid; mutated plan always invalid).
  - _Requirements: R5, R6.4_

## Day 2 — MCP server, polish, submission assets

- [ ] 7. MCP server skeleton
  - [ ] 7.1 Add `rmcp` (check current API) or write the minimal JSON-RPC stdio loop; `initialize`, `tools/list`, `tools/call`.
  - [ ] 7.2 Guarantee stdout is protocol-only; logging to stderr.
  - [ ] 7.3 Integration test: spawn the binary, send `initialize` + `tools/list`, assert the four tools and schemas.
  - _Requirements: R6.1, R6.2, R6.7_

- [ ] 8. Implement the four tools
  - [ ] 8.1 `get_default_parameters`
  - [ ] 8.2 `parse_legacy_data`
  - [ ] 8.3 `solve_cutting_plan` (text summary + structured plan)
  - [ ] 8.4 `validate_plan`
  - [ ] 8.5 Error mapping to `isError: true`; safety budget (R6.8); no path inputs (R6.9).
  - [ ] 8.6 Integration tests through the real stdio loop for each tool, including one bad-input case each.
  - _Requirements: R6.3–R6.9_

- [ ] 9. Try it from an MCP client
  - [ ] 9.1 Register the server in `.kiro/settings/mcp.json` (command `cargo run --release --bin cutter1d-mcp` or the built binary).
  - [ ] 9.2 Ask the agent a real question in chat and confirm it calls `solve_cutting_plan` then `validate_plan`. Save a transcript/screenshot for the demo video.
  - _Requirements: R6_

- [ ] 10. Docs and legacy mapping
  - [ ] 10.1 README: what it is, VB6 → Rust mapping table, quick start, MCP config snippet, known differences (offcut convention, no-unlimited-stock behaviour, dropped modes).
  - [ ] 10.2 Make sure `/.kiro` is committed (specs, steering, hooks) and **not** in `.gitignore`; confirm `LICENSE` (MIT) is present.
  - _Requirements: R7.3_

- [ ] 11. Submission assets (see `devpost/`)
  - [ ] 11.1 Finalise project description and the "how I used Kiro" text with **real** details.
  - [ ] 11.2 Record the ≤ 3-minute demo, upload to YouTube (public), paste links.
  - [ ] 11.3 Optional prizes: blog post + `#KiroweenHackathon26` social post (links go in the form).

## Stretch (only after tasks 1–11 are green)

- [ ] S1. `use_limited_stock` (legacy `SearchOffcutFirst`): consume limited-quantity stock bars first.
- [ ] S2. `find_raw_length` (legacy `SearchRawLength`): custom order lengths for high-volume parts; rounds up to a multiple of 10 units.
- [ ] S3. Concurrent cutting (stack N bars per cut): `concurrent_qty` rounding and the "reduce by 2" fallback. Property **P13**.
- [ ] S4. Part identifiers (labels) → per-bar label layout (`ConstructIdentifierLayout`).
- [ ] S5. `render_legacy_text()` result-file writer + a `format_legacy_result` tool.
- [ ] S6. Cross-check with real VB6 outputs, if any old result files exist.
