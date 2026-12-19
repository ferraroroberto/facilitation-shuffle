# Project Instructions

Canonical instructions for AI coding agents working in this repository. Claude Code reads this file directly as project memory. Other agents (Cursor, Codex, etc.) reach it via the one-line `AGENTS.md` pointer.

## Streamlit conventions
*Apply only if this project uses Streamlit.*

- `st.set_page_config(layout="wide", page_title="...")` MUST be the first Streamlit call.
- Use `width="stretch"` (and `width="content"` where appropriate) in new and modified code. **Never** introduce new `use_container_width=True` — it is deprecated. When you touch existing code that uses `use_container_width`, migrate it.
- All mutable state in `st.session_state`. No module-level globals.
- `@st.cache_data` for DataFrames/files; `@st.cache_resource` for DB clients/models.
- Every widget needs a stable, explicit `key=`.
- UI code only in the UI directory (e.g. `app/`). Data logic stays in the non-UI package (e.g. `src/`). Never import `streamlit` from non-UI code.
- User feedback via `st.error()` / `st.warning()` / `st.success()`, not `st.write()`.
- **App layout:** main file (e.g. `app.py`) handles only page config, shared state, sidebar, and tab/radio routing. Each tab/mode lives in its own file exposing a `main(...)` (or `render_*`) function. Default to `st.tabs()`; use a sidebar radio only when asked.

## This repository
Streamlit app that randomizes workshop participants into 1-2-4-all breakout groups for Zoom sessions.
See `README.md` for setup, layout, and usage.

## Verification gate

There is no test suite. The gate is the security ratchet: `& .\.venv\Scripts\python.exe scripts/run_ratchets.py` (needs `ruff` in `.venv`; `semgrep`, `pip-audit`, `gitleaks` on `PATH`). The baseline in `.ratchets/security.json` stays empty: fix a finding at its source, and never add one to the baseline.

## Internal architecture

`docs/architecture.mmd` is a hand-authored Mermaid diagram of this repo's own internal structure — the Streamlit UI, the pure-data `src/` layer, the CLI path, and external dependencies. Update it in the same PR as any material structural change (a new phase in the group algorithm, a new UI tab, a new data source) — it is semantic content, not auto-generated, so it only stays correct by discipline.
