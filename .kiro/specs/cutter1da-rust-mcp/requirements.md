# Requirements — Cutter1D: a 1‑D cutting‑stock optimizer, resurrected from VB6 as a Rust MCP server

> DRAFT for review. Derived from reading the legacy VB6 source in `l0-coder/Cutter1Da`
> (`Cutter.cls`, `mShadeCutter.bas`, `mPart.bas`, `mDataFile.bas`, `mDeclare.bas`, `mSolution.bas`).
> Behaviour references like "legacy: `GenerateBestFirstSolution`" point at the VB6 routine being ported.
> Items marked **[VERIFY]** must be confirmed against the VB6 behaviour (there is no VB6 runtime on the dev box,
> so verification is by hand-trace of the code → golden tests).

## Introduction

The legacy project is a VB6 ActiveX DLL (`Cutter1Da.dll`, ~3,100 lines, written 2002–2005) that solves a
**one-dimensional cutting-stock problem**: given a list of required piece lengths (with quantities) and a list of
stock bar lengths, it produces *cutting patterns* ("layouts") that satisfy all demand while keeping leftover
(offcut) small. It reads a text data file (`[Version]`, `[Stuff]`, `[Product]`, `[Parameter]` sections) and writes either
properties on the COM object or a result file.

This feature ports the core algorithm to a Rust library (`cutter1d`) and exposes it to AI agents as an
**MCP server over stdio** (`cutter1d-mcp`), so an agent can ask "how should I cut these parts out of these bars?" and get a
verifiable plan back.

### Scope

In scope (MVP, ~2 days): data model, legacy text-format parser, best-first pattern search with offcut-threshold sweep,
quick (single-pass) mode, kerf / head / tail allowances, max-distinct-sizes-per-bar, MCP tools, plan validator, tests.

Stretch (only if MVP is green): limited-stock "offcut first" pass, "find raw length" (custom order length) pass,
concurrent (stacked) cutting, part identifiers (labels) mapping, legacy result-file writer.

Out of scope: the COM/ADO surface (`SectionCount`, `m_Conn`, `m_Mdb`, … are empty stubs in the VB6), Win32 window-position
declares, the "simulate hand" algorithm (the VB6 returns *"This algorithm is preserved for the future"*), and optimizer
modes 0/1/3/4 (commented out in the VB6). A GUI.

### Glossary

- **Stock bar** — a raw bar with a length and a quantity. Legacy `[Stuff]`; quantity `0` means *unlimited supply*.
- **Part** — a required piece with a length and a quantity. Legacy `[Product]`.
- **Pattern / layout** — one way to cut a stock bar: a multiset of part lengths, repeated for N identical bars.
- **Kerf** — material lost per saw cut (`Cutting Waste`, default 5).
- **Offcut** — leftover length of a bar after its pattern is cut.
- **Usable length** — bar length minus head/tail preserve (and the kerf that accompanies each preserved end).

## Requirements

### R1 — Problem model and units
**User story:** As an agent developer, I want a typed problem description so that I can send stock, parts and parameters as JSON.

Acceptance criteria
1. WHEN a problem is submitted THE SYSTEM SHALL represent every length with one decimal digit of precision (legacy: lengths are stored as integers scaled by 10, `SCALEK = 10`) and SHALL reject lengths that are not finite positive numbers.
2. WHEN a length has more than one decimal digit THE SYSTEM SHALL truncate toward zero to one decimal digit and report the truncation in a warning (legacy: `Left$(...)*10 + Mid$(...,1)` truncates). **[VERIFY]**
3. WHEN two parts have the same length THE SYSTEM SHALL merge them into one entry with summed quantity (legacy: `AddOnePart`), and SHALL keep parts ordered longest-first.
4. WHEN two stock entries have the same length THE SYSTEM SHALL merge them with summed quantity, longest-first (legacy: `AddOneRawPart`).
5. WHEN the problem has more than 1,000 distinct part lengths or more than 1,000 distinct stock lengths THE SYSTEM SHALL return a validation error (legacy limit `LEN_PART = 1000`). **[VERIFY: keep or relax the limit]**

### R2 — Parameters and defaults
**User story:** As a user, I want sensible defaults that match the legacy program.

Acceptance criteria
1. WHEN a parameter is omitted THE SYSTEM SHALL use the legacy default: `cutting_waste=5`, `head_preserve=0`, `tail_preserve=0`, `offcut_preserve=1200`, `offcut_waste=300`, `offcut_max_waste=300`, `offcut_limited=false`, `offcut_first=false`, `long_first=true`, `max_size_qty=50`, `concurrent_qty=1`, `concurrent_decrease=false`, `concurrent_offcut=300`, `find_raw_length=false`, `find_raw_limited=10`, `find_raw_lower=4000`, `find_raw_upper=7000` (legacy: `InitParameter`).
2. WHEN `max_size_qty` is ≤ 0 or > 50 THE SYSTEM SHALL use 50 (legacy: `GenerateBestFirstSolution`).
3. WHEN any length-type parameter is negative THE SYSTEM SHALL return a validation error naming the parameter.
4. WHEN the `get_default_parameters` tool is called THE SYSTEM SHALL return all parameters with their defaults and a one-line description each.

### R3 — Legacy data-file import
**User story:** As the original author, I want my old `.dat` input files to still work.

Acceptance criteria
1. WHEN text containing a `[Version]` section is parsed THE SYSTEM SHALL accept it only if the version rounds to `1.0`, otherwise return an error that shows the expected and actual version (legacy: `VerValidate`).
2. WHEN a line in `[Stuff]` or `[Product]` has the form `id, length, quantity` THE SYSTEM SHALL add a stock bar or part; WHEN it does not have exactly three comma-separated fields, or the id is empty, or length/quantity is not numeric THE SYSTEM SHALL return an error that quotes the offending line (legacy: `AddOnePart`, `AddOneRawPart`).
3. WHEN a line in `[Parameter]` has the form `Name=value` THE SYSTEM SHALL map the legacy names (`Cutting Waste`, `Head Preserve`, `Tail Preserve`, `Offcut Preserve`, `Offcut Waste`, `Offcut MAX Waste`, `Max Size Qty`, `Offcut Limited`, `Offcut First`, `Long First`, `Concurrent Qty`, `Concurrent Decrease`, `Concurrent Offcut`, `Find Raw Length`, `Find Raw Limited`, `Find Raw Lower`, `Find Raw Upper`, `Identifier Enabled`, `Optimum Style`) to parameters; unknown names SHALL be ignored with a warning (legacy: silently ignored).
4. WHEN a parameter line has no `=` or a non-numeric value THE SYSTEM SHALL return an error quoting the line.
5. WHEN blank lines appear THE SYSTEM SHALL ignore them; WHEN text appears before any section header THE SYSTEM SHALL ignore it (legacy behaviour).
6. WHEN the file declares `Optimum Style` other than `2` THE SYSTEM SHALL return "unsupported optimization algorithm [n]" (legacy: only style 2 is implemented; style 5 is a stub).

### R4 — Pattern search (core algorithm)
**User story:** As a user, I want the optimizer to cover all demand using as few stock bars as possible.

Acceptance criteria
1. WHEN a problem with at least one unlimited-supply stock length is solved THE SYSTEM SHALL return a plan in which, for every part length, the total pieces cut across all patterns × bar counts equals the demanded quantity exactly (no under- or over-production).
2. WHEN a pattern is generated THE SYSTEM SHALL ensure Σ(piece lengths) + kerf × (pieces − 1) ≤ usable length of the bar, where usable length = bar length − (head_preserve + kerf if head_preserve > 0) − (tail_preserve + kerf if tail_preserve > 0) (legacy: `GenerateBestFirstSolution`).
3. WHEN generating a pattern THE SYSTEM SHALL consider parts longest-first and, for each, place as many as fit (bounded by remaining demand), then backtrack by removing pieces of the last-placed size (two at a time for sizes ≤ 1/10 of the bar length, otherwise one) to explore alternatives (legacy: depth-first search with `lngMinLength = nRawLength/10`).
4. WHEN `long_first` is true AND a candidate pattern's offcut is ≤ the current waste threshold THE SYSTEM SHALL accept the first such candidate found; OTHERWISE it SHALL keep the candidate with the smallest offcut among those whose offcut exceeds the threshold.
5. WHEN a pattern is accepted THE SYSTEM SHALL compute its repeat count as the minimum over its sizes of ⌊remaining_of_size ÷ count_in_pattern⌋ (rounded down to a multiple of `concurrent_qty`), emit one layout line `{bars: n, pieces: [...]}`, subtract the consumed demand, and repeat until demand is zero.
6. WHEN `max_size_qty` is set THE SYSTEM SHALL use at most that many distinct part lengths in any single pattern.
7. WHEN `offcut_limited` is true THE SYSTEM SHALL only accept patterns whose offcut is either < `offcut_waste` (treated as scrap) or > `offcut_preserve` (long enough to keep as a reusable offcut), and SHALL reject offcuts in between.
8. WHEN the mode is `best` THE SYSTEM SHALL repeat the entire planning loop once per waste threshold in a sweep and SHALL return the plan with the fewest total bars used (legacy: `SearchBestFirst`, keeps a plan only if its total bar count is strictly smaller). The legacy sweep is: threshold 0, then 1‑unit steps up to 10, 5-unit steps up to 100, 10-unit steps up to 300, 50-unit steps up to 800; the upper end is min(`offcut_waste`, 800) when `offcut_limited` is true, else 800. WHEN `concurrent_qty` ≥ 2 the legacy grid is coarser (steps of 25 / 50 / 100 / 200). **[VERIFY the exact grid by hand-tracing `arrCircle` construction.]**
9. WHEN the mode is `quick` THE SYSTEM SHALL run a single pass with threshold = min(`offcut_waste`, 100) if `offcut_limited`, else 100 (legacy: `SearchTimeFirst`).
10. WHEN a part is longer than the usable length of every unlimited stock bar THE SYSTEM SHALL return an error naming the stock length, part length and remaining quantity (legacy: *"存在无法用整料 […] 切割的型材段"*) and SHALL NOT panic or loop forever.
11. WHEN no stock length has unlimited supply THE SYSTEM SHALL either return a clear "need at least one unlimited stock length" error, or (stretch) solve against limited stock and report any uncut remainder. **[VERIFY: the legacy `SearchBestFirst` exits early in this case without assembling a result; the port should not copy that bug.]**
12. WHEN the same input and parameters are given twice THE SYSTEM SHALL return byte-identical output (determinism).

### R5 — Result reporting
**User story:** As an agent, I want machine-readable results that I can verify, plus a short human summary.

Acceptance criteria
1. WHEN a plan is returned THE SYSTEM SHALL include, per layout: stock length, bars used, pieces as `{length, count}`, offcut length per bar, and efficiency = (1 − offcut ÷ stock length) × 100 rounded to 2 decimals (legacy: `WriteResultToProperty`).
2. WHEN a plan is returned THE SYSTEM SHALL include totals: bars used per stock length, total piece length, total offcut, overall efficiency.
3. WHEN a plan is returned THE SYSTEM SHALL include a plain-text rendering in the legacy result format (`[Version] 2`, `[Layout]` lines `n; stock; len*qty, …; offcut; bars; 0`) so that old downstream tools could consume it. (stretch)
4. WHEN offcut is computed THE SYSTEM SHALL document whether it follows the legacy convention (`usable − Σ(len+kerf)`, which equals `−kerf` for a perfect fit when no tail is preserved) or the physical one. **[VERIFY / DECISION: choose physical, non-negative offcut and note the difference in the README.]**

### R6 — MCP server
**User story:** As an AI agent, I want tools I can call over MCP to optimize and verify cutting plans.

Acceptance criteria
1. WHEN the process starts THE SYSTEM SHALL speak MCP over stdio (JSON-RPC 2.0, newline-delimited), complete the `initialize` handshake, and advertise the `tools` capability with server name `cutter1d` and the crate version.
2. WHEN `tools/list` is called THE SYSTEM SHALL return exactly these tools, each with a JSON-Schema `inputSchema` and a description: `solve_cutting_plan`, `validate_plan`, `parse_legacy_data`, `get_default_parameters`.
3. WHEN `solve_cutting_plan` is called with `{stock, parts, params?, mode?}` THE SYSTEM SHALL return the plan from R4/R5 as structured JSON content plus a short text summary.
4. WHEN `validate_plan` is called with a problem and a plan THE SYSTEM SHALL check every invariant in R4.1, R4.2 and R4.6 and return `{valid: bool, violations: [...]}` with a human-readable message per violation.
5. WHEN `parse_legacy_data` is called with `{text}` THE SYSTEM SHALL return the parsed problem (stock, parts, params, warnings) without solving.
6. WHEN a tool receives invalid arguments or an unsolvable problem THE SYSTEM SHALL return a tool result with `isError: true` and a useful message, not a JSON-RPC protocol error and not a crash.
7. WHEN anything is written to stdout THE SYSTEM SHALL ensure it is only MCP protocol traffic (logs go to stderr).
8. WHEN a request exceeds a safety budget (default: 1,000 distinct lengths, 100,000 total pieces, or 10 s wall-clock) THE SYSTEM SHALL abort with an `isError` result rather than hang.
9. WHEN tools read input THE SYSTEM SHALL accept data only as JSON arguments or inline text — NOT arbitrary file paths — so the server cannot be used to read the host filesystem.

### R7 — Quality gates
Acceptance criteria
1. WHEN `cargo test` runs THE SYSTEM SHALL pass all unit, golden and property-based tests (see design.md → *Testing strategy*).
2. WHEN `cargo clippy --all-targets -- -D warnings` and `cargo fmt --check` run THE SYSTEM SHALL pass.
3. WHEN the repository is checked THE SYSTEM SHALL keep the original VB6 sources unmodified under `legacy-vb6/` (or at the repo root as they are now) and include a README section mapping each VB6 routine to its Rust counterpart.

## Property-based test ideas (proptest) — feed these into design.md / tasks.md

Let `plan = solve(problem)` for randomly generated problems (1–8 distinct part lengths 10.0–2000.0, quantities 1–60, one unlimited stock length 3000.0–7000.0 that is ≥ the longest part + allowances, kerf 0–10).

| # | Property | Notes |
|---|----------|-------|
| P1 | **No overlap / fits in bar:** for each layout, Σ len·count + kerf·(pieces−1) ≤ usable length of the stock bar | R4.2 |
| P2 | **Total used ≤ stock:** total consumed length per stock length ≤ bars_used × stock length (and, with limited stock, bars_used ≤ available) | |
| P3 | **Demand conservation:** for every part length, Σ(count × bars) == demanded quantity (nothing missing, nothing extra) | R4.1 |
| P4 | **Lower bound:** total bars ≥ ⌈Σ(len·qty) ÷ usable length⌉ | sanity bound |
| P5 | **Efficiency range:** 0 ≤ efficiency ≤ 100 for every layout and overall | |
| P6 | **Distinct-size cap:** pieces-per-layout distinct lengths ≤ `max_size_qty` | R4.6 |
| P7 | **Determinism:** `solve(p) == solve(p)` | R4.12 |
| P8 | **Input-order invariance:** shuffling the input part list does not change the plan (parts are merged and sorted) | R1.3 |
| P9 | **Quick vs best:** `bars(best) ≤ bars(quick)` when `concurrent_qty=1`. Candidate property — confirm that the quick threshold (100) lies on the best-mode sweep grid before asserting. | R4.8–4.9 |
| P10 | **Parser round-trip:** `parse(render_legacy(problem)) == problem` (after one-decimal normalisation) | R3 |
| P11 | **Never panics:** arbitrary (including nonsense) parameters/JSON produce `Ok` or a typed error, never a panic or hang | R6.6 |
| P12 | **Validator agrees with solver:** every plan produced by the solver is accepted by `validate_plan`; any plan with one piece's count incremented is rejected | R6.4 |
| P13 | **Concurrent multiples (stretch):** with `concurrent_qty = k`, each layout's bar count is a multiple of its own `concurrent_qty` (legacy rounds down to multiples) | |
