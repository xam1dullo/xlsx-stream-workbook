# Contributing

Contributions are welcome. `xlsx-stream-workbook` is a small, zero-dependency streaming writer, so clarity, constant-memory guarantees, and strict OOXML correctness come before feature count.

## Prerequisites

- Node.js `>= 18.0.0` (CI runs Node 18, 20, 22, and 24)
- `npm`

## Setup and Verification

```bash
npm ci
npm test
npm pack --dry-run
```

- `npm test` runs `npm run typecheck` (`tsc --noEmit` checking `index.d.ts` against `types/consumer.ts`) followed by `node test/test.js` (the built-in `node:test` assertion suite).
- `npm pack --dry-run` checks that the published npm tarball stays restricted to the allowlist in `package.json#files`.

A change is not ready until both `npm test` and `npm pack --dry-run` are green.

## Architecture

The runtime surface is intentionally three modules under `lib/`, with a thin entry point and hand-written types:

| Path | Responsibility |
| --- | --- |
| `index.js` | CommonJS/ESM entry point exporting `StreamingWorkbook` (named and default) |
| `index.d.ts` | Hand-written TypeScript declarations (zero `@types/node` dependency) |
| `lib/StreamingWorkbook.js` | Public workbook API, sheet-name normalization and deduplication, lifecycle state, temp directory isolation, and cleanup |
| `lib/sheet-writer.js` | Backpressured row serialization, cell validation and escaping (`ST_Xstring`, Excel 1900 dates, inline strings, native booleans), CRC32, and raw DEFLATE streaming into `.bin` intermediate files |
| `lib/archive.js` | Streaming OOXML package part generation (`[Content_Types].xml`, `_rels/.rels`, `xl/workbook.xml`, `xl/_rels/workbook.xml.rels`, `xl/styles.xml`), ZIP/ZIP64 framing, and atomic merge |

For domain terminology and OOXML package invariants, read [`CONTEXT.md`](CONTEXT.md) and [`docs/research/ooxml-package-structure.md`](docs/research/ooxml-package-structure.md).

## Code and Pull Request Standards

- **Zero runtime dependencies**: `package.json` must not add runtime `dependencies`. Use Node.js built-ins only inside `index.js` and `lib/`.
- **Strict OOXML invariants**: Reject unrepresentable values at the call site with sheet, row, and column context rather than writing broken XML.
- **Regression tests**: Every bug fix must include a regression test in `test/test.js` that verifies the produced `.xlsx` archive.
- **Type declarations**: Any public API change must update `index.d.ts` and exercise the new surface in `types/consumer.ts`.
- **Style**: `'use strict'`, 4-space indentation, small focused functions. Keep comments concise and purposeful.
- **Commit titles**: Use [Conventional Commits](https://www.conventionalcommits.org/) (`feat:`, `fix:`, `docs:`, `refactor:`, `test:`, `chore:`, with `!` for breaking changes).

## Questions, Issues, and Security

- Usage questions and design ideas: [GitHub Discussions](https://github.com/xam1dullo/xlsx-stream-workbook/discussions)
- Bug reports and feature requests: [GitHub Issues](https://github.com/xam1dullo/xlsx-stream-workbook/issues)
- Security vulnerabilities: see [`SECURITY.md`](SECURITY.md) — do not open a public issue
