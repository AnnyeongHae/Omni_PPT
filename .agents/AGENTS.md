# Omni_PPT — Agent Workspace Rules

- **Project Type**: `python`
- **Source Root**: `src/omni_ppt/` (or `src/`)
- **Tests**: `tests/` | **Ephemeral Repro**: `scratch/` (gitignored)
- **Knowledge Base**: `docs/` (Obsidian-compatible Markdown + ADRs)

## Mandatory Harness Conventions
1. **No Root Clutter**: Never dump temporary scripts, debug screenshots, or raw logs in the project root; use `scratch/` or `logs/`.
2. **Token-Diet First**: Use `harness_smart_read` / `harness_get_skeleton` before reading large files.
3. **TDMR & Fast Gatekeeper**: Write `<=10`-line reproductions in `scratch/` and verify via `harness_polyglot_gatekeeper` (`<10s`) or `harness_uv_run`.
4. **Security Inoculator**: Never store JWTs in `localStorage`, never interpolate raw SQL, and never commit `.env` or secrets.
5. **Living Docs**: Record major architectural choices in `docs/decisions/` (ADR) and update `docs/00_Index.md`.
