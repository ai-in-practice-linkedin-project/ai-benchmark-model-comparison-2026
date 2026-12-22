# ai-benchmark-model-comparison-2026

AI model comparison workbooks and the Excel updater scripts that maintain them

## Project overview

Workbooks that compare AI model capabilities (side by side comparison versions 1 to 6 and model comparison chart
workbooks) and versions 13 to 21 of an interactive Excel updater in Python with Windows launchers. The updater is
designed to ask for a model provider and an API key and to call that provider. The data in the workbooks was not
verified.

## Status

The 24 original files are in `sources/original/`, unchanged, and indexed in
[sources/README.md](sources/README.md). Their programs were parsed for syntax only: they were not run or tested.
The package in `src/` is still the blueprint's offline starting scaffold and does not call or replace them, so a
green CI run says nothing about the original programs.

## Supported assistants

The rules are in `AGENTS.md`. Codex reads it directly; `CLAUDE.md` imports it for Claude Code and
`.gemini/settings.json` points Gemini CLI to it. With any other assistant, ask it to read
`AGENTS.md` first.

## Development

```powershell
uv sync --locked --dev
uv run ruff check .
uv run ruff format --check .
uv run mypy
uv run pytest
uv run python scripts/run_mock_demo.py
```

See `AGENTS.md` for the rules AI assistants follow in this repository.
