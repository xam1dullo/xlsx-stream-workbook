# AGENTS.md

Guidance for coding agents working in this repository.

## Project

`xlsx-stream-workbook` — zero-dependency streaming Excel (`.xlsx`) writer with multi-sheet and ZIP64 support, built directly on Node.js built-ins (`zlib`, `fs`, `crypto`, `worker_threads`).

- **Entry point**: `index.js` → `lib/StreamingWorkbook.js`
- **Type definitions**: `index.d.ts` — hand-written, checked by `npm run typecheck`
  against `types/consumer.ts`
- **Tests**: `node test/test.js` (`npm test`) — a `node:test` assertion suite (83 cases)
  that writes real `.xlsx` files into `os.tmpdir()` scratch directories (`jszip` is a
  devDependency used solely for round-trip archive verification in `test/`)
- **Node**: `>=18.0.0`
- **TypeScript**: `typescript@~7.0.0`, a devDependency. Only `index.d.ts` and
  `types/consumer.ts` are checked; `lib/` and `test/` are not type-checked.

## Agent skills

### Issue tracker

Issues live in this repo's GitHub Issues; skills use the `gh` CLI. See `docs/agents/issue-tracker.md`.

### Triage labels

Five canonical roles, each label string equal to its name (`needs-triage`, `needs-info`, `ready-for-agent`, `ready-for-human`, `wontfix`). See `docs/agents/triage-labels.md`.

### Domain docs

Single-context: one `CONTEXT.md` and `docs/adr/` at the repo root. See `docs/agents/domain.md`.
