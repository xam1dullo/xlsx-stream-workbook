<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/brand/logo-dark.svg">
  <img src="https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/brand/logo.svg" alt="xlsx-stream-workbook" width="360">
</picture>

<h1>xlsx-stream-workbook</h1>

<p><strong>Rows pass through. Nothing accumulates.</strong> — Zero-dependency streaming Excel (<code>.xlsx</code>) writer for Node.js.</p>

<p>
  <a href="https://www.npmjs.com/package/xlsx-stream-workbook"><img src="https://img.shields.io/npm/v/xlsx-stream-workbook?style=flat-square&label=npm&color=c2410c&labelColor=111318" alt="npm version"></a>
  <a href="https://github.com/xam1dullo/xlsx-stream-workbook/actions/workflows/ci.yml"><img src="https://img.shields.io/github/actions/workflow/status/xam1dullo/xlsx-stream-workbook/ci.yml?branch=main&style=flat-square&label=CI&labelColor=111318" alt="CI"></a>
  <a href="https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/package.json"><img src="https://img.shields.io/badge/dependencies-0-111318?style=flat-square&labelColor=6b7280" alt="0 dependencies"></a>
  <a href="https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/LICENSE"><img src="https://img.shields.io/badge/license-MIT-6b7280?style=flat-square&labelColor=111318" alt="MIT License"></a>
</p>

<p>
  <a href="#quick-start">Quick Start</a> ·
  <a href="#benchmarks">Benchmarks</a> ·
  <a href="#comparison">Comparison</a> ·
  <a href="#api-reference">API</a> ·
  <a href="#migrating-from-v1">Migration</a> ·
  <a href="#contributing">Contributing</a>
</p>

</div>

Constant-memory multi-sheet `.xlsx` writer built exclusively on Node.js built-ins. Rows are serialized and compressed through a backpressured native `zlib` stream as each sheet is added, any iterable or async iterable is consumed lazily, and `save()` streams the pre-compressed worksheets directly into a ZIP/ZIP64 archive on disk in O(1) memory.

- **Zero runtime dependencies** — Pure Node.js built-ins (`zlib`, `fs`, `crypto`, `worker_threads`).
- **End-to-end O(1) memory** — Pre-compressed `.bin` sheet streams copy straight into the final archive with zero decompression or recompression.
- **ZIP64 and atomic saves** — Handles archives over 4 GiB or 65,535 entries and writes atomically via a sibling temporary file, creating parent directories automatically.
- **Parallel multi-sheet writes** — Add sheets concurrently with `Promise.all`; supports tabular, vertically sectioned, and sync/async iterable inputs with progress callbacks.
- **Strict OOXML fidelity** — Native Excel booleans (`t="b"`), Excel 1900 dates, `ST_Xstring` escaping, `xml:space="preserve"`, formula-safe inline strings, and call-site rejection of unrepresentable values.
- **Verified TypeScript surface** — Hand-written types (`CellValue`, `SheetOptions`, `readonly` arrays, `headers: null`) with zero `@types/node` dependency, checked on every `npm test`.

## Installation

```bash
npm install xlsx-stream-workbook
```

Requires Node.js `>= 18.0.0`.

## Quick Start

```javascript
const { StreamingWorkbook } = require('xlsx-stream-workbook');

async function createReport() {
    const workbook = new StreamingWorkbook();

    try {
        await workbook.addSheet('Users',
            ['ID', 'Name', 'Email'],
            [
                [1, 'John Doe', 'john@example.com'],
                [2, 'Jane Smith', 'jane@example.com'],
                [3, 'Bob Wilson', 'bob@example.com']
            ]
        );

        await workbook.addSheet('Orders',
            ['OrderID', 'UserID', 'Amount', 'Date'],
            [
                [101, 1, 250.00, new Date('2024-01-15T00:00:00Z')],
                [102, 2, 175.50, new Date('2024-01-16T00:00:00Z')],
                [103, 1, 89.99, new Date('2024-01-17T00:00:00Z')]
            ]
        );

        const result = await workbook.save('report.xlsx');
        console.log(`Created: ${result.filePath} (${result.fileSize} bytes)`);
    } finally {
        await workbook.cleanup();
    }
}

createReport();
```

## Benchmarks

Measured on Apple M3 Pro, Node.js `v25.7.0`, 6 mixed columns (`number`, `string`, `email`, `float`, `boolean`, `Date`), `compressionLevel: 6`, isolated Node process per row count, generator input:

| Rows | Cells | Write | Merge (`save`) | Total | Output `.xlsx` | Peak Heap | Peak RSS |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 10,000 | 60,000 | 40 ms | 2 ms | 42 ms | 0.37 MB | 7.2 MB | 68.4 MB |
| 100,000 | 600,000 | 216 ms | 4 ms | 220 ms | 3.78 MB | 16.3 MB | 87.1 MB |
| 500,000 | 3,000,000 | 1.01 s | 12 ms | 1.02 s | 18.75 MB | 20.8 MB | 125.4 MB |
| 1,000,000 | 6,000,000 | 2.02 s | 21 ms | 2.04 s | 37.47 MB | 33.9 MB | 161.0 MB |

Merge stays at 2–21 ms even at 1,000,000 rows because each sheet is already compressed into its `.bin` intermediate file during `addSheet` with exact CRC32 and byte counts recorded; `save()` streams those compressed payloads directly into the ZIP/ZIP64 output with zero decompression and zero recompression.

## Comparison

| Capability | `xlsx-stream-workbook` (v2) | `exceljs` (streaming writer) | `xlsx` (SheetJS) |
| --- | --- | --- | --- |
| Runtime dependencies | `0` | `~11 direct (~60 transitive)` | `0` (SheetJS 0.20 CDN) / `8` direct (npm 0.18) |
| Streaming write + merge RAM | `O(1)` end-to-end | `O(1)` sequential | In-memory |
| Parallel multi-sheet writes | Yes (`Promise.all`) | No (sequential) | N/A (in-memory) |
| Repeat saves / deferred target | Yes (`cleanupOnSave: false`) | No (fixed sink) | Yes |
| ZIP64 (`>4 GiB` / `>65,535` entries) | Yes | Via archiver | Limited |
| Cell styling & formulas | No (data export focus) | Yes | Formulas only (styling is Pro) |
| Reading existing workbooks | No (write-only) | Separate `WorkbookReader` | Yes |

Choose `exceljs` when you need cell styling, formulas, or reading alongside writing, or `xlsx` (SheetJS) for broad spreadsheet format reading/conversion. Choose `xlsx-stream-workbook` when you want fast, constant-memory, zero-dependency `.xlsx` data exports.

## How it works

Writing a workbook is a two-phase job, and knowing which phase you are in explains most of this library's behaviour — including why a second `save()` needs an opt-in.

**Phase one, write.** Every `addSheet` call streams that sheet's worksheet XML directly through raw DEFLATE (or uncompressed at level 0) into its own intermediate `.bin` stream file while tracking its exact CRC32 and sizes. Your data is written and forgotten; nothing accumulates in memory.

**Phase two, merge.** On `save()`, the package XML parts (`[Content_Types].xml`, `_rels/.rels`, `xl/workbook.xml`, `xl/_rels/workbook.xml.rels`, `xl/styles.xml`) are generated on the fly and each pre-compressed worksheet file is streamed straight from disk into the final ZIP/ZIP64 archive — zero decompression, zero recompression, O(1) RAM, and atomic rename into place.

That split has three consequences worth knowing up front:

- **The intermediate files are the only copy of your data.** Once a save releases them, the workbook cannot be saved or extended again. See [Repeat saves](#repeat-saves).
- **Adding sheets is cheap and parallel-safe.** Each sheet is independent, so `Promise.all` over several `addSheet` calls is fine — intermediate file identity uses process, worker thread, instance counter, and random bytes.
- **End-to-end constant memory.** Both `addSheet()` and `save()` stream in fixed-size chunks with backpressure, so memory stays flat even on huge multi-sheet workbooks (`saveAsBuffer()` buffers the finished bytes by definition).

<img src="https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/docs/diagrams/architecture.svg" alt="Rows are streamed through native zlib into one raw compressed intermediate file per sheet as each sheet is added, and those streams are then merged directly into a single ZIP64 workbook on save in constant memory." width="100%">

<sub>Open full-size: [**architecture.svg**](https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/docs/diagrams/architecture.svg) — or read the [**OOXML package structure guide**](https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/docs/research/ooxml-package-structure.md) for the real part inventory, the relationship chain, and a table separating what the spec requires from what is merely verified.</sub>

## API Reference

### `new StreamingWorkbook(options?)`

Create a new workbook instance.

**Options:**

| Option | Type | Default | Description |
| --- | --- | --- | --- |
| `tempDir` | `string` | a directory under the OS temp dir | Temporary directory for intermediate files. A directory you supply here is never removed by this library. |
| `cleanupOnSave` | `boolean` | `true` | Delete intermediate files after save. See [Repeat saves](#repeat-saves). |
| `compressionLevel` | `number` | `6` | ZIP compression level, `0`-`9`. Level `0` stores without compression. Any other value throws a `RangeError`. |

`save()` creates missing parent directories, so you do not have to `mkdir` first.

### `workbook.addSheet(name, headers, rows, options?)`

Add a sheet with data.

```javascript
await workbook.addSheet('Sheet1',
    ['Col1', 'Col2', 'Col3'],
    [
        ['A1', 'B1', 'C1'],
        ['A2', 'B2', 'C2']
    ]
);
```

Pass `null` or `[]` for `headers` to omit the header row and start data at row 1. `rows` accepts any plain array, iterable, or async iterable.

**With progress callback:**

```javascript
await workbook.addSheet('BigData', headers, rows, {
    onProgress: (completed, total) => {
        console.log(`Progress: ${completed}/${total}`);
    }
});
```

The callback contract is the same for all three add methods: it receives data rows completed, plus the total whenever the row count is knowable up front. Streaming from an iterator or a lazy iterable means the total is unknown, so it arrives as `undefined` and the callback reports a running count. The callback fires at least once on a non-empty sheet. Control the cadence with `progressInterval` (default `1000` rows):

```javascript
await workbook.addSheet('BigData', headers, rows, {
    progressInterval: 10_000,
    onProgress: (completed, total) => { /* ... */ }
});
```

The callback must be synchronous — a returned promise is not awaited — and if it throws, the write fails rather than being silently swallowed.

### `workbook.addSheetWithSections(name, sections, options?)`

Add a sheet with multiple sections (vertical layout).

```javascript
await workbook.addSheetWithSections('KPI Report', [
    {
        title: 'Sales Q1',
        headers: ['Product', 'Revenue', 'Units'],
        rows: [
            ['Widget A', 15000, 150],
            ['Widget B', 22000, 180]
        ]
    },
    {
        title: 'Sales Q2',
        headers: ['Product', 'Revenue', 'Units'],
        rows: [
            ['Widget A', 18000, 175],
            ['Widget B', 25000, 200]
        ]
    }
]);
```

**Output:**

```text
Sales Q1
Product    | Revenue | Units
Widget A   | 15000   | 150
Widget B   | 22000   | 180

Sales Q2
Product    | Revenue | Units
Widget A   | 18000   | 175
Widget B   | 25000   | 200
```

### `workbook.addSheetFromIterator(name, headers, iterator, options?)`

Add a sheet from an iterator or generator (for very large datasets).

```javascript
async function* generateLargeData() {
    for (let i = 0; i < 1_000_000; i++) {
        yield [i + 1, `User ${i}`, Math.random() * 1000];
    }
}

await workbook.addSheetFromIterator(
    'MassiveData',
    ['ID', 'Name', 'Value'],
    generateLargeData(),
    {
        onProgress: (count) => {
            if (count % 100_000 === 0) {
                console.log(`Written ${count} rows`);
            }
        }
    }
);
```

### `workbook.save(outputPath)`

Save workbook to file atomically via a sibling temporary file, creating missing parent directories if needed.

```javascript
const result = await workbook.save('output.xlsx');
// result: { filePath: string, fileSize: number, sheetCount: number }
```

### `workbook.saveAsBuffer()`

Save workbook and return it as a `Uint8Array`. At runtime the value is a Node `Buffer`, so `Buffer` consumers are unaffected, but the declared type resolves without `@types/node`.

```javascript
const buffer = await workbook.saveAsBuffer();
```

### `workbook.getSheets()`

Get information about added sheets. `rowCount` is the number of **data** rows, so counts are comparable across `addSheet`, `addSheetWithSections`, and `addSheetFromIterator`.

```javascript
const sheets = workbook.getSheets();
// [{ name: 'Sheet1', rowCount: 100 }, { name: 'Sheet2', rowCount: 50 }]
```

### `workbook.getTempFiles()`

Paths of the intermediate `.bin` files this workbook created. Useful when `cleanupOnSave: false` — you own their lifetime once you have them.

```javascript
const files = workbook.getTempFiles();
// ['/tmp/xlsx-stream-workbook-.../sheet_..._0.bin']
```

### `workbook.cleanup()`

Manually release the intermediate files. The workbook cannot be saved or extended afterwards. Safe to call multiple times (idempotent).

```javascript
await workbook.cleanup();
```

## TypeScript

Types ship in `index.d.ts` and are hand-written rather than generated, so they can say why a contract is what it is. They are checked on every `npm test` against a sample consumer (`types/consumer.ts`) that exercises every public method, so a declaration that narrows what the implementation accepts fails the build instead of reaching you.

```typescript
import { StreamingWorkbook } from 'xlsx-stream-workbook';
// or: import StreamingWorkbook from 'xlsx-stream-workbook';
```

Both import styles resolve to the class. Named and default imports are the same value, as are `const { StreamingWorkbook } = require(...)` and `const StreamingWorkbook = require(...)`.

The check runs under TypeScript 7.0, a devDependency, with `strict` on. Nothing in the public types references Node's ambient globals, so you do not need `@types/node` to use this package.

## Behaviour

### Cell values

A cell value that cannot be represented in the file is rejected at the call site, naming the sheet, row, and column — rather than written out as a file Excel refuses to open:

- `NaN` and `Infinity` are rejected (`TypeError`); `-0` is normalised to `0`.
- `boolean` values emit native Excel boolean cells (`t="b"`, `<v>1</v>` / `<v>0</v>`).
- `Date` values convert to Excel 1900 date serials with built-in short date formatting (`s="1"`). `Invalid Date` and non-Date prototypes reject with `TypeError`; dates before `1900-01-01` or after `9999-12-31` reject with `RangeError`.
- Types other than `string`, finite `number`, `boolean`, `Date`, `null`, and `undefined` are rejected. A row that is not an array is rejected too, rather than silently dropped.
- `null` and `undefined` leave the cell empty, which is what you want for sparse rows.
- Cell text is written as an explicitly-typed inline string (`t="inlineStr"`), so a leading `=` is text and not a formula. Leading/trailing whitespace and line breaks emit `xml:space="preserve"`. XML 1.0 illegal control characters are encoded via ECMA-376 `ST_Xstring` (`_xHHHH_`), literal `_xHHHH_` sequences are self-escaped (`_x005F_xHHHH_`), unpaired UTF-16 surrogates are rejected (`TypeError`), and strings over 32,767 characters are rejected (`RangeError`).

### Sheet names

Names are normalised against Excel's rules (31 UTF-16 code units with surrogate-safe truncation, no `\ / ? * [ ] :`, no control characters or `U+FFFE`/`U+FFFF`, no leading or trailing apostrophe, and the reserved name `History` renamed to `History_`) and then made unique across the workbook, comparing case-insensitively as Excel does. All three add methods (`addSheet`, `addSheetWithSections`, `addSheetFromIterator`) return `AddSheetResult` with the written `name` and `nameChanged: true` whenever the requested name was altered. TypeScript declarations require a `string`, while JavaScript callers passing `null` or `undefined` are normalised to `'Sheet'` with `nameChanged: true`.

### Repeat saves

The intermediate files are the only copy of your data. With the default `cleanupOnSave: true`, saving releases them, after which the workbook cannot be saved or extended again. To save more than once — or to add a sheet between saves — pass `cleanupOnSave: false` and call `cleanup()` when you are done:

```javascript
const workbook = new StreamingWorkbook({ cleanupOnSave: false });
try {
    await workbook.addSheet('Q1', headers, q1Rows);
    await workbook.save('q1.xlsx');
    await workbook.addSheet('Q2', headers, q2Rows);
    await workbook.save('q1-q2.xlsx');
} finally {
    await workbook.cleanup();
}
```

<img src="https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/docs/diagrams/lifecycle.svg" alt="A workbook starts empty, becomes open once a sheet has been written to an intermediate file, moves to saving when save is called, becomes merged when the output is written, and either returns to open or becomes sealed. Sealed is terminal for writes and saves: addSheet and save throw, while cleanup is idempotent and read-only getters remain safe." width="100%">

<sub>Open full-size: [**lifecycle.svg**](https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/docs/diagrams/lifecycle.svg)</sub>

### Package integrity

The merge is what makes the file valid. A workbook has exactly one `workbook.xml`, one `styles.xml`, and one relationship set no matter how many sheets, all generated directly alongside the streamed worksheets.

**Required by the spec, and enforced here**

- Every declared sheet resolves to a real part. ECMA-376 Part 1 §12.3.24 requires the `r:id` on a `<sheet>` element to reference a worksheet part.
- The Styles relationship is placed past every sheet id (`rId{N+1}`), so it can never collide with a worksheet's `r:id`, and `xl/styles.xml` includes both required `<fills>` (`none` and `gray125`) plus general and date `cellXfs`.

**Stricter than the spec, on purpose**

- Every non-`.rels` part gets an explicit `<Override>` carrying its specific media type; no generic `<Default Extension="xml"/>` fallback is emitted.
- Empty data rows and spacer rows between sections emit clean self-closing `<row r="N"/>` elements without `spans` attributes.

**No shared strings, deliberately.** Worksheets use inline strings (`t="inlineStr"`), so the package never needs `xl/sharedStrings.xml`. Each sheet can be streamed and compressed independently in a single pass with O(1) memory, and merged without shifting shared-string indices.

Part-by-part detail, with the clause citations and a spec-required-versus-verified table: [`docs/research/ooxml-package-structure.md`](https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/docs/research/ooxml-package-structure.md).

## Migrating from v1

v2.0.0 removes all runtime dependencies (`xlsx-write-stream`, `jszip`, and 58 transitive packages) and replaces them with an end-to-end streaming writer and ZIP64 archiver. Most call sites work unchanged, with three breaking changes to check:

1. **Native booleans (`t="b"`)**: `boolean` cells now emit native Excel booleans (`<c t="b"><v>1</v></c>` / `<v>0</v>`) instead of inline `"true"` / `"false"` strings. Update downstream parsers or snapshot tests that read raw XML or expected stringified booleans.
2. **Intermediate `.bin` streams**: Per-sheet intermediate files are now raw compressed (or stored, at level `0`) worksheet XML streams with a `.bin` extension instead of `.xlsx` archives. If you inspect `getTempFiles()`, do not open those paths as ZIP files.
3. **Empty `headers: []` omits the header row**: Passing `[]` for `headers` in `addSheet` or `addSheetFromIterator` now starts data at row 1 (matching `headers: null`) rather than emitting a blank row 1.

See [`CHANGELOG.md`](https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/CHANGELOG.md) for the full list of additions, fixes, and removals.

## Examples

### Large Dataset with Progress

```javascript
const { StreamingWorkbook } = require('xlsx-stream-workbook');

async function exportLargeData(data) {
    const workbook = new StreamingWorkbook();

    try {
        const result = await workbook.addSheet(
            'Export',
            ['ID', 'Timestamp', 'Value', 'Category'],
            data,
            {
                onProgress: (current, total) => {
                    const label = total !== undefined
                        ? `${((current / total) * 100).toFixed(1)}%`
                        : `${current} rows`;
                    process.stdout.write(`\rExporting: ${label}`);
                }
            }
        );

        console.log(`\nWrote ${result.rowCount} rows in ${result.duration}ms`);

        await workbook.save('large-export.xlsx');
    } finally {
        await workbook.cleanup();
    }
}
```

### Multi-Sheet Report with Sections

```javascript
const { StreamingWorkbook } = require('xlsx-stream-workbook');

async function createNetworkReport() {
    const workbook = new StreamingWorkbook();

    try {
        await workbook.addSheet('Traffic',
            ['Site', 'Hour', 'Traffic_MB'],
            trafficData
        );

        await workbook.addSheetWithSections('KPIs by Day', [
            { title: 'CS_TRAFFIC', headers: ['BSC', 'D1', 'D2', 'D3'], rows: csData },
            { title: 'PS_TRAFFIC', headers: ['BSC', 'D1', 'D2', 'D3'], rows: psData },
            { title: 'DROP_RATE', headers: ['BSC', 'D1', 'D2', 'D3'], rows: dropData }
        ]);

        await workbook.addSheet('Cells', cellHeaders, cellData);

        await workbook.save('network-report.xlsx');
    } finally {
        await workbook.cleanup();
    }
}
```

### Express.js Download Endpoint

```javascript
const express = require('express');
const { StreamingWorkbook } = require('xlsx-stream-workbook');

const app = express();

app.get('/download/report', async (req, res) => {
    const workbook = new StreamingWorkbook({ cleanupOnSave: true });
    try {
        await workbook.addSheet('Data', headers, data);

        const buffer = await workbook.saveAsBuffer();

        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename="report.xlsx"');
        res.send(buffer);
    } catch (error) {
        res.status(500).json({ error: error.message });
    } finally {
        await workbook.cleanup();
    }
});
```

## Performance Tips

1. **Pass an iterable or async iterable, not an array** — Both `addSheet` and `addSheetFromIterator` accept sync and async iterables and consume them lazily, so a generator never has to exist in full.
2. **Use `save()` for very large workbooks** — `save()` streams pre-compressed sheet files straight into the output ZIP/ZIP64 archive in O(1) RAM. `saveAsBuffer()` necessarily holds the finished archive in memory.
3. **Adjust compression level** — Lower levels (`1`-`3`) are faster, higher (`7`-`9`) produce smaller files, and `0` disables compression entirely.
4. **Adding sheets in parallel is safe** — `Promise.all` over `addSheet` calls produces a valid workbook in call order; intermediate file identity is isolated across instances and worker threads.

## Requirements

- Node.js `>= 18.0.0` (the test suite uses the built-in `node:test` runner)

## Dependencies

None — **zero runtime dependencies**. Built exclusively on Node.js built-ins (`zlib`, `fs`, `crypto`, `worker_threads`).

## Brand

The identity is built from one idea: rows pass through, nothing accumulates. The mark is a page frame with a bar that replaces its middle edge and extends past both sides, which is the library's two phases in one shape.

<img src="https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/brand/board.svg" alt="The xlsx-stream-workbook identity system: mark, construction, application, promise, colour, type, print, direction and system." width="100%">

<sub>Full-size: [**board.svg**](https://raw.githubusercontent.com/xam1dullo/xlsx-stream-workbook/main/brand/board.svg) · [**brand.md**](https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/brand/brand.md) for the rationale, colour and type rules, and usage constraints. Logo and mark come in light and dark variants; regenerate the PNGs with `python3 brand/rasterize.py`.</sub>

## Contributing

Contributions are welcome. Read [`CONTRIBUTING.md`](https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/CONTRIBUTING.md) for setup, architecture, and pull request standards, and [`SECURITY.md`](https://github.com/xam1dullo/xlsx-stream-workbook/blob/main/SECURITY.md) for reporting vulnerabilities. `npm test` runs the typecheck and the full suite, so a change is not done until both are green.

## License

MIT © Khamidullo Khudoyberdiev
