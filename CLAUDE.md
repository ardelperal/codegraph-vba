# CLAUDE.md

Claude Code project guidance for this repository.

Primary instructions live in the canonical agent guide — import it:

@AGENTS.md

## Claude-only notes

- Prefer the repo-root `AGENTS.md` as the source of truth for build/test/architecture/house rules. Edit that file (not this wrapper) when guidance changes.
- Claude Code can `@`-import nested guides too (e.g. `@docs/AGENTS.md`) when working on design/eval docs; Codex loads nested `AGENTS.md` automatically when the session cwd is under that directory.
- Do not reintroduce a duplicated `## CodeGraph` MCP tool-guidance block here — `src/mcp/server-instructions.ts` is the single source of truth (issue #529); the installer strips legacy marker blocks on upgrade.

## Fork notes (codegraph-vba)

`AGENTS.md` is upstream CodeGraph's guide. This repository is the VBA fork, and these facts override it where they differ:

- **Identity:** published as `@aroman22/codegraph-vba` (repository `ardelperal/codegraph-vba`); the CLI binary is `codegraph-vba` (`codegraph-vba init`, `codegraph-vba upgrade`, …). Releases ship through GitHub Releases first; npm is optional. See `FORK_NOTES.md`.
- **Package manager:** pnpm (`packageManager` in `package.json`, `pnpm-lock.yaml`, and `pnpm-workspace.yaml` for the `ui` workspace). Use `pnpm install`, `pnpm run build`, `pnpm test`; do not commit a `package-lock.json`.
- **Engines:** `>=22.5.0 <25.0.0` (built-in `node:sqlite`); the dev toolchain (Vite 7, Vitest 4) needs Node 22.12+.
- **VBA / Access model:** besides upstream's kinds, `NodeKind` adds `query`, `form-layout`, `form-instance-control`, `report-layout`, and `EdgeKind` adds `event-handler`, `opens-form`, `opens-report`, `raises-event`, `subscribes-event`, `type-member` (`src/types.ts`).
