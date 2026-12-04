---
inclusion: always
---
# Product — Cutter1D

Cutter1D is a one-dimensional cutting-stock optimizer: given stock bar lengths and required piece lengths (with quantities), it produces cutting patterns that satisfy all demand with little leftover material.

It is a **resurrection** of a legacy VB6 ActiveX DLL (`Cutter1Da`, written 2002–2005): the core algorithm is ported to Rust and exposed to AI agents as an **MCP server over stdio**.

## Principles
- **Faithful first, clever later.** Reproduce the legacy algorithm's behaviour before improving it. Differences from the VB6 must be deliberate and listed in the README.
- **Verifiable output.** Every plan can be checked by `validate_plan`; never return a plan that fails validation.
- **Never invent features.** Only document and ship what the VB6 code actually does (or what the spec explicitly adds). Modes that were stubs in VB6 stay out.
- **Agent-friendly.** Clear tool descriptions, JSON in/out, helpful error messages instead of crashes.

## Users
Developers and agents that need cut lists for bars/profiles (e.g. aluminium or PVC profile, pipe, lumber, rebar). Lengths are unitless (one decimal digit); the caller chooses mm/in/etc.

## Non-goals
GUI, database access (the VB6 ADO/COM stubs are empty), 2-D nesting, network services other than MCP-over-stdio.
