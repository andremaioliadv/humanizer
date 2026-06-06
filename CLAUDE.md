# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this repo is

A Claude Code / OpenCode skill distributed as a single Markdown file. There is no build step, no runtime, and no code to compile or test. The only artifact that gets installed is `SKILL.md`.

## No build or test commands

This repo has no build, lint, or test infrastructure. The "product" is the prompt in `SKILL.md`. Validation is editorial — read the output, not a test runner.

## Key files

- `SKILL.md` — the canonical source of truth. YAML frontmatter (name, version, description, allowed-tools) followed by the full editor prompt with 30 numbered AI-writing patterns and a worked example. This is what gets installed.
- `README.md` — user-facing docs: installation paths, usage, a summary table of the 30 patterns, and a version history.
- `AGENTS.md` — maintenance contract for AI coding agents; superseded by this file but still accurate.

## Maintenance contract

`SKILL.md` and `README.md` must stay in sync. Every change that touches behavior must update both files in the same commit:

- **Patterns:** Currently 30 numbered patterns in four categories (Content, Language/Grammar, Style, Filler/Hedging). If you add, remove, or renumber any pattern, update the README summary table, the "N Patterns Detected" heading, and every cross-reference. Keep numbering stable unless deliberately renumbering all 30.
- **Version:** `SKILL.md` frontmatter has a `version:` field; `README.md` has a "Version History" section. Bump both together using semver. Add a short note to the README version history explaining non-trivial prompt changes.
- **YAML frontmatter:** Preserve valid YAML indentation in `SKILL.md`. The `allowed-tools` list is intentional — the skill is constrained to `Read`, `Write`, `Edit`, `Grep`, `Glob`, and `AskUserQuestion` (no Bash, no git operations).

## Architecture

The skill runtime (Claude Code or OpenCode) reads `SKILL.md`, extracts the frontmatter metadata and the prompt below the `---` delimiter, and executes the prompt as an editor agent. The prompt defines a four-step loop: draft rewrite → audit pass ("what makes this still obviously AI?") → final rewrite → summary of changes. The hard constraint across all steps is zero em/en dashes in the final output.

Pattern detection is cluster-based: isolated hits are not reliable AI signals; clusters of tells are. The `DETECTION GUIDANCE` section in `SKILL.md` lists false positives to avoid (e.g., curly quotes alone, em dashes alone, unsourced claims) and human-writing signals to preserve.
