# Design — Cutter1D (Rust port + MCP server)

> DRAFT for review. Crate versions below were the latest on crates.io on 2026‑12‑02 (`rmcp` 3.12.1, `proptest` 1.12.0,
> `schemars` 1.2.3) — **check the `rmcp` API when you add it**; if its macros don't fit, the fallback is a ~150-line
> hand-written JSON-RPC/stdio loop (the MCP surface here is only `initialize`, `tools/list`, `tools/call`).

## 1. Overview

```
 ┌──────────────┐  JSON-RPC / stdio   ┌────────────────────────────┐
 │  MCP client  │ ──────────────────▶ │ cutter1d-mcp (bin)         │
 │ (Kiro, etc.) │ ◀────────────────── │  tools: solve_cutting_plan │
 └──────────────┘                     │         validate_plan      │
                                      │         parse_legacy_data  │
                                      │         get_default_params │
                                      └──────────────┬─────────────┘
                                                     │ calls
                                      ┌──────────────▼─────────────┐
                                      │ cutter1d (lib)             │
                                      │  model · params · legacy   │
                                      │  search · plan · validate  │
                                      └────────────────────────────┘
```

Workspace: one package with a library (`src/lib.rs`) and a binary (`src/bin/cutter1d-mcp.rs`). All algorithmic code is
pure, synchronous, `#![forbid(unsafe_code)]`, no I/O — so it is trivially testable and the MCP layer stays thin.

## 2. Legacy → Rust mapping

| VB6 routine / type | Role in the VB6 | Rust counterpart |
|---|---|---|
| `Part`, `PartIdentifier`, `Solution`, `PoleLayout`, `OptimumParameter` (`mDeclare.bas`) | Fixed-size record types; arrays sized by `LEN_*` constants | `model::{Piece, Stock, Pattern}`, `params::Params` (Vecs, no fixed caps except the documented budget) |
| `InitParameter` (`mPart.bas`) | Default parameters | `Params::default()` |
| `AddOneParameter` | `Name=value` parser; values ×10 | `legacy::parse_param_line` |
| `AddOnePart` / `AddOneRawPart` | Parse `id,len,qty`; insert sorted desc; merge equal lengths | `legacy::parse_item_line` + `model::Problem::normalize` |
| `ReadData` (`Cutter.cls`) | Section state machine over `[Version] [Stuff] [Product] [Parameter]` | `legacy::parse_data(text) -> Result<ParsedProblem, ParseError>` |
| `VerValidate` | Version must round to 1.0 | `legacy::check_version` |
| `GenerateBestFirstSolution` (`mShadeCutter.bas`) | DFS/backtracking to build **one** cutting pattern for one bar | `search::best_pattern(...)` |
| `SearchBestFirst` | Outer loop: sweep waste thresholds, greedy-plan the whole job per threshold, keep fewest bars | `search::solve_best` |
| `SearchTimeFirst` | Single pass, fixed threshold | `search::solve_quick` |
| `SearchOffcutFirst` (stretch) | Use limited-quantity stock bars first | `search::use_limited_stock` |
| `SearchRawLength` (stretch) | Choose a custom order length for parts with high volume | `search::find_raw_length` |
| `WriteResultToProperty` / `WriteResultToFile` | Build per-layout results; text result file | `plan::Plan`, `plan::render_legacy_text` |
| `ConstructIdentifierLayout` (stretch) | Map length-based layouts back to labelled part ids | `labels::assign` |
| `SearchSimulateHand`, modes 0/1/3/4, COM stubs | Not implemented in VB6 | Dropped (documented) |

## 3. Data model (Rust)

```rust
/// All lengths are stored as integer tenths (legacy SCALEK = 10).
pub struct Len(i64);                 // newtype: Len::from_f64(..) truncates to 0.1; Display divides by 10

pub struct Stock { pub id: String, pub length: Len, pub quantity: u32 } // quantity 0 = unlimited (legacy)
pub struct Piece { pub id: String, pub length: Len, pub quantity: u32 }

pub struct Params {
    pub kerf: Len,                    // "Cutting Waste"
    pub head_preserve: Len, pub tail_preserve: Len,
    pub offcut_preserve: Len, pub offcut_waste: Len, pub offcut_max_waste: Len,
    pub offcut_limited: bool, pub offcut_first: bool, pub long_first: bool,
    pub max_size_qty: u8,             // clamped to 1..=50
    pub concurrent_qty: u32, pub concurrent_decrease: bool, pub concurrent_offcut: Len,
    pub find_raw_length: bool, /* + limited/lower/upper */
}

pub struct Problem { pub stock: Vec<Stock>, pub pieces: Vec<Piece>, pub params: Params }

pub struct Pattern {                  // one line of the result
    pub stock_length: Len,
    pub bars: u32,                    // how many identical bars use this pattern
    pub cuts: Vec<(Len, u32)>,        // (piece length, count per bar) — longest first
    pub offcut: Len,                  // per bar
}
pub struct Plan { pub patterns: Vec<Pattern>, pub totals: Totals, pub warnings: Vec<String> }
```

Why integer tenths: it reproduces the legacy arithmetic exactly (no float drift, exact equality for "perfect fit"),
and makes proptest properties exact.

## 4. Algorithm (what the VB6 really does)

**Per-bar pattern search — `best_pattern(remaining, usable_len, kerf, max_sizes, threshold, long_first)`**

1. `usable = bar_len − (head + kerf if head>0) − (tail + kerf if tail>0)`.
2. Parts are sorted longest-first. Walk them in order; for part *i* with remaining demand > 0 and `offcut ≥ len_i` and fewer than `max_sizes` distinct sizes already placed: place `n = min(remaining_i, ⌊(offcut + kerf) / (len_i + kerf)⌋)` copies, `offcut −= (len_i + kerf)·n`. (With `offcut_limited` the count is reduced until the resulting offcut is outside the forbidden band `[offcut_waste, offcut_preserve]`.)
3. After the last part, a complete candidate exists. `repeat = min_i ⌊(remaining_i + used_i) / used_i⌋`, rounded down to a multiple of `concurrent_qty`; candidates with `repeat < concurrent_qty` are discarded.
4. If `offcut ≤ threshold`: with `long_first` take it and stop; otherwise keep the one with the largest `repeat`. If `offcut > threshold`: keep it only if no within-threshold candidate has been found yet and its offcut is smaller than the best so far.
5. Backtrack: drop one copy (two if the size ≤ bar_len/10 and ≥ 2 placed) of the last placed size, restore demand/offcut, and continue the walk from that size. Stop when nothing is left to remove.

**Planner — `solve_best`**

```
for threshold in sweep(params):               # 0,1..10,15..100,110..300,350..800 (see requirements R4.8)
    remaining = demand.clone(); bars = 0; layouts = []
    while remaining has demand:
        pattern = best_pattern(remaining, usable, ..., threshold)
        if pattern.bars == 0: shrink concurrent_qty (n>2 → n−2, else 1) or fail with "cannot cut part X from bar Y"
        layouts.push(pattern); remaining -= pattern.consumption(); bars += pattern.bars
    if bars < best_bars: best = layouts
return best
```

`solve_quick` = one iteration with `threshold = 100` (or `min(offcut_waste,100)` if `offcut_limited`).

**Termination:** each loop iteration consumes ≥ 1 piece, or errors; the DFS is bounded by the number of distinct sizes (≤ 50 placed) and demand. The MCP layer adds a wall-clock budget as a safety net (R6.8).

**Known legacy quirks to NOT copy** (verified by reading the code):
- `SearchBestFirst` returns early when there is no unlimited stock length, without assembling its result → port returns an explicit error (or solves with limited stock — stretch).
- `SearchTimeFirst` hard-codes `RawIndex = 1`.
- A perfect fit with no tail preserve yields `offcut = −kerf` in the legacy bookkeeping (last cut has no kerf) → port normalises to a physical, non-negative offcut and documents it.
- `Debug.Assert False` branches in the identifier code mark "should never happen" states → port returns `Err(Internal)`.

## 5. MCP interface

Transport: stdio, newline-delimited JSON-RPC 2.0. Logs → stderr only.

### Tool: `solve_cutting_plan`
Input schema (JSON):
```json
{
  "stock":  [{"id":"S1","length":6000,"quantity":0}],
  "parts":  [{"id":"A","length":1200,"quantity":10},{"id":"B","length":850.5,"quantity":7}],
  "params": {"kerf":5,"head_preserve":0,"tail_preserve":0,"max_size_qty":50},
  "mode":   "best"
}
```
Output: `content[0]` = short text summary; `structuredContent` = `Plan` (patterns, totals, warnings).

### Tool: `validate_plan`
Input: `{ stock, parts, params?, plan }` → `{ valid, violations: [{code, message, pattern_index?}] }`
Violation codes: `OVERFILLED_BAR`, `DEMAND_MISSING`, `DEMAND_EXCESS`, `TOO_MANY_SIZES`, `UNKNOWN_LENGTH`, `STOCK_EXCEEDED`.

### Tool: `parse_legacy_data`
Input: `{ "text": "[Version]\n1.0\n[Stuff]\nS1, 6000, 0\n[Product]\nA, 1200, 10\n[Parameter]\nCutting Waste=5" }` → `{ stock, parts, params, warnings }`.
(The text is the contents of a legacy data file; the server never opens paths.)

### Tool: `get_default_parameters`
No input → all parameters with defaults and descriptions (generated from `Params::describe()` so docs can't drift).

### Errors
Domain errors → `isError: true` with `{code, message}`. Only malformed JSON-RPC itself produces protocol-level errors.

## 6. Module layout (see steering/structure.md)

```
src/lib.rs            re-exports
src/model.rs          Len, Stock, Piece, Problem (+ normalize)
src/params.rs         Params, defaults, describe()
src/legacy.rs         data-file parser, legacy text renderer
src/search.rs         best_pattern, solve_best, solve_quick (+ stretch passes)
src/plan.rs           Pattern, Plan, Totals, efficiency
src/validate.rs       validate(problem, plan) -> Vec<Violation>
src/bin/cutter1d-mcp.rs   MCP server (rmcp or hand-rolled)
tests/golden.rs       hand-traced legacy examples
tests/props.rs        proptest properties P1–P13
```

## 7. Testing strategy

There is **no VB6 runtime** available, so equivalence is established three ways:
1. **Hand-traced golden tests** — pick 3–5 tiny inputs (e.g. 1 stock length, 2–3 piece lengths), trace `GenerateBestFirstSolution` on paper/with a scratch script, record the expected pattern. [TODO: David — if a Windows/VB6 environment or old result files exist, use real outputs here; that would be much stronger evidence.]
2. **Property-based tests (proptest)** — the invariants in requirements.md (P1–P13). Generators: stock length 3000–7000 (tenths), 1–8 piece lengths, quantities 1–60, kerf 0–10, optional head/tail. Shrinking makes failures readable ("2 pieces of 1500 in a 2999 bar").
3. **Differential self-check** — `validate_plan(solve(p))` must always be valid; mutating a plan must make it invalid.

Regression: any proptest failure persists to `proptest-regressions/` and is committed.

## 8. Risks and mitigations

| Risk | Mitigation |
|---|---|
| 2-day budget | MVP = model + parser + `solve_best/quick` + 4 tools. Stretch items are separate tasks. |
| `rmcp` API churn | Isolate in `bin/`; fallback hand-rolled loop is small. |
| Exact legacy equivalence of the DFS | Port line-by-line first, refactor later; golden tests from hand-traces. |
| Worst-case DFS runtime | Distinct-size cap + budget + timeout; proptest bounds sizes. |
| Legacy source is GBK-encoded with Chinese comments | Read/convert with `iconv -f GBK -t UTF-8` when porting; keep originals untouched. |
