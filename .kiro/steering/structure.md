---
inclusion: always
---
# Structure

```
.
├── .kiro/
│   ├── specs/cutter1d-mcp/{requirements,design,tasks}.md
│   ├── steering/{product,tech,structure}.md
│   ├── hooks/                # agent hooks (e.g. cargo check on save)
│   └── settings/mcp.json     # registers cutter1d-mcp for local testing
├── Cargo.toml
├── src/
│   ├── lib.rs
│   ├── model.rs              # Len, Stock, Piece, Problem
│   ├── params.rs             # Params + legacy defaults
│   ├── legacy.rs             # legacy data-file parser / text renderer
│   ├── search.rs             # best_pattern, solve_best, solve_quick
│   ├── plan.rs               # Pattern, Plan, Totals
│   ├── validate.rs           # plan validator
│   └── bin/cutter1d-mcp.rs   # MCP stdio server
├── tests/{golden.rs,props.rs}
├── legacy-vb6/ (or repo root)  # original VB6: Class/Cutter.cls, Modules/*.bas, Cutter1Da.vbp
├── LICENSE                   # MIT
└── README.md                 # includes VB6 → Rust mapping table
```

## Conventions
- One VB6 routine → one Rust function; name the legacy routine in the doc comment (`/// Port of GenerateBestFirstSolution`).
- Public API lives in `lib.rs` re-exports; the MCP binary only uses the public API.
- Keep `/.kiro` committed and out of `.gitignore` (hackathon requirement).
