# xlsx-stream-workbook

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="brand/logo-dark.svg">
  <img src="brand/logo.svg" alt="xlsx-stream-workbook" width="360">
</picture>

[![npm version](https://img.shields.io/npm/v/xlsx-stream-workbook?label=npm)](https://www.npmjs.com/package/xlsx-stream-workbook)
[![CI](https://github.com/xam1dullo/xlsx-stream-workbook/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/xam1dullo/xlsx-stream-workbook/actions/workflows/ci.yml)
[![types](https://img.shields.io/badge/types-TypeScript-3178C6)](index.d.ts)
[![license](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![node](https://img.shields.io/badge/node-%3E%3D18-5FA04E)](package.json)

📊 **Zero-dependency streaming Excel workbook writer with multiple worksheets and ZIP64 support**

Constant-memory solution for creating Excel (`.xlsx`) files with multiple sheets, handling 100K+ rows end-to-end without buffering the workbook in RAM.

Rows are serialized and compressed through a backpressured native `zlib` stream as each sheet is added, any iterable or async iterable is consumed lazily, and `save()` streams the pre-compressed worksheets directly into a ZIP/ZIP64 archive on disk in O(1) memory.

## Features

- ✅ **Zero runtime dependencies** - Pure Node.js built-ins (`zlib`, `fs`, `crypto`, `worker_threads`)
- ✅ **True O(1) RAM end-to-end streaming** - Pre-compressed sheet streams are copied straight into the final archive
- ✅ **ZIP64 support** - Handles archives larger than 4 GB or exceeding 65,535 entries
- ✅ **Safe parallel writes** - Sheets can be added concurrently without collisions
- ✅ **Multiple worksheets** - Create workbooks with many sheets
- ✅ **Sectioned sheets** - Vertical multi-section layouts
- ✅ **Iterator support** - Use sync or async generators for massive datasets
- ✅ **Progress callbacks** - Track write progress
- ✅ **Atomic file saves & buffer output** - Save atomically to file or return a buffer directly
- ✅ **Strict OOXML fidelity** - Native booleans (`t="b"`), Excel 1900 dates, `ST_Xstring` escaping, and loud rejection of bad input
- ✅ **TypeScript support** - Hand-written types (`CellValue`, `readonly` arrays, `headers: null`), verified on every test run

## Installation

```bash
npm install xlsx-stream-workbook
```

## How it works

Writing a workbook is a two-phase job, and knowing which phase you are in explains most of this library's behaviour — including why a second `save()` needs an opt-in.

**Phase one, write.** Every `addSheet` call streams that sheet's worksheet XML directly through raw DEFLATE (or uncompressed at level 0) into its own intermediate `.bin` stream file while tracking its exact CRC32 and sizes. Your data is written and forgotten; nothing accumulates in memory.

**Phase two, merge.** On `save()`, the package XML parts (`[Content_Types].xml`, `_rels/.rels`, `xl/workbook.xml`, `xl/_rels/workbook.xml.rels`, `xl/styles.xml`) are generated on the fly and each pre-compressed worksheet file is streamed straight from disk into the final ZIP/ZIP64 archive — zero decompression, zero recompression, O(1) RAM, and atomic rename into place.

That split has three consequences worth knowing up front:

- **The intermediate files are the only copy of your data.** Once a save releases them, the workbook cannot be saved or extended again. See [Repeat saves](#repeat-saves).
- **Adding sheets is cheap and parallel-safe.** Each sheet is independent, so `Promise.all` over several `addSheet` calls is fine — temp file identity uses process, worker thread, instance counter, and random bytes.
- **End-to-end constant memory.** Both `addSheet()` and `save()` stream in fixed-size chunks with backpressure, so memory stays flat even on huge multi-sheet workbooks (`saveAsBuffer()` buffers the finished bytes by definition).

<img src="docs/diagrams/architecture.svg" alt="Rows are streamed through native zlib into one raw compressed intermediate file per sheet as each sheet is added, and those streams are then merged directly into a single ZIP64 workbook on save in constant memory." width="100%">

<sub>Open it full-size: [**architecture.svg**](docs/diagrams/architecture.svg) · [**architecture.html**](docs/diagrams/architecture.html) — or read the [**annotated walkthrough**](docs/diagrams/architecture-full.html) for the real part inventory, the relationship chain, and a table separating what the spec requires from what is merely verified.</sub>

## Quick Start

```javascript
const { StreamingWorkbook } = require('xlsx-stream-workbook');

async function createReport() {
    const workbook = new StreamingWorkbook();
    
    // Add a simple sheet
    await workbook.addSheet('Users', 
        ['ID', 'Name', 'Email'],
        [
            [1, 'John Doe', 'john@example.com'],
            [2, 'Jane Smith', 'jane@example.com'],
            [3, 'Bob Wilson', 'bob@example.com']
        ]
    );
    
    // Add another sheet
    await workbook.addSheet('Orders',
        ['OrderID', 'UserID', 'Amount', 'Date'],
        [
            [101, 1, 250.00, '2024-01-15'],
            [102, 2, 175.50, '2024-01-16'],
            [103, 1, 89.99, '2024-01-17']
        ]
    );
    
    // Save to file
    const result = await workbook.save('report.xlsx');
    console.log(`Created: ${result.filePath} (${result.fileSize} bytes)`);
}

createReport();
```

## API Reference

### `new StreamingWorkbook(options?)`

Create a new workbook instance.

**Options:**
| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `tempDir` | string | a directory under the OS temp dir | Temporary directory for intermediate files. A directory you supply here is never removed by this library. |
| `cleanupOnSave` | boolean | `true` | Delete temp files after save. See [Repeat saves](#repeat-saves). |
| `compressionLevel` | number | `6` | ZIP compression level, 0-9. Level 0 stores without compression. Any other value throws a `RangeError`. |

`save()` creates missing parent directories, so you do not have to `mkdir` first.

### `workbook.addSheet(name, headers, rows, options?)`

Add a worksheet with data.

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

The callback contract is the same for all three add methods: it receives rows completed, plus the total whenever the row count is knowable up front. Streaming from an iterator or a lazy iterable means the total is unknown, so it arrives as `undefined` and the callback reports a running count. The callback fires at least once on a non-empty sheet. Control the cadence with `progressInterval` (default 1000 rows):

```javascript
await workbook.addSheet('BigData', headers, rows, {
    progressInterval: 10_000,
    onProgress: (completed, total) => { /* ... */ }
});
```

The callback must be synchronous — a returned promise is not awaited — and if it throws, the write fails rather than being silently swallowed.

### `workbook.addSheetWithSections(name, sections, options?)`

Add a worksheet with multiple sections (vertical layout).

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
```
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

Add a worksheet from an iterator or generator (for very large datasets).

```javascript
// Generator for 1 million rows
async function* generateLargeData() {
    for (let i = 0; i < 1000000; i++) {
        yield [i + 1, `User ${i}`, Math.random() * 1000];
    }
}

await workbook.addSheetFromIterator(
    'MassiveData',
    ['ID', 'Name', 'Value'],
    generateLargeData(),
    {
        onProgress: (count) => {
            if (count % 100000 === 0) {
                console.log(`Written ${count} rows`);
            }
        }
    }
);
```

### `workbook.save(outputPath)`

Save workbook to file.

```javascript
const result = await workbook.save('output.xlsx');
// result: { filePath: string, fileSize: number, sheetCount: number }
```

### `workbook.saveAsBuffer()`

Save workbook and return it as a `Uint8Array`. At runtime the value is a Node `Buffer`, so `Buffer` consumers are unaffected, but the declared type resolves without `@types/node`.

```javascript
const buffer = await workbook.saveAsBuffer();
// Use buffer for HTTP response, email attachment, etc.
```

### `workbook.getSheets()`

Get information about added sheets. `rowCount` is the number of **data** rows, so counts are comparable across `addSheet`, `addSheetWithSections` and `addSheetFromIterator`.

```javascript
const sheets = workbook.getSheets();
// [{ name: 'Sheet1', rowCount: 100 }, { name: 'Sheet2', rowCount: 50 }]
```

### `workbook.getTempFiles()`

Paths of the intermediate files this workbook created. Useful when `cleanupOnSave: false` — you own their lifetime once you have them.

```javascript
const files = workbook.getTempFiles(); // ['/tmp/xlsx-stream-workbook-.../sheet_..._0.bin']
```

### `workbook.cleanup()`

Manually release the intermediate files. The workbook cannot be saved or extended afterwards.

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

A cell value that cannot be represented in the file is rejected at the call site, naming the sheet, row and column — rather than written out as a file Excel refuses to open:

- `NaN` and `Infinity` are rejected (`TypeError`); `-0` is normalised to `0`.
- `boolean` values emit native Excel boolean cells (`t="b"`, `<v>1</v>` / `<v>0</v>`).
- `Date` values convert to Excel 1900 date serials with built-in short date formatting (`s="1"`). `Invalid Date` and non-Date prototypes reject with `TypeError`; dates before `1900-01-01` reject with `RangeError`.
- Types other than `string`, finite `number`, `boolean`, `Date`, `null` and `undefined` are rejected. A row that is not an array is rejected too, rather than silently dropped.
- `null` and `undefined` leave the cell empty, which is what you want for sparse rows.
- Cell text is written as an explicitly-typed inline string (`t="inlineStr"`), so a leading `=` is text and not a formula. Leading/trailing whitespace and line breaks emit `xml:space="preserve"`. XML 1.0 illegal control characters are encoded via ECMA-376 `ST_Xstring` (`_xHHHH_`), literal `_xHHHH_` sequences are self-escaped (`_x005F_xHHHH_`), unpaired UTF-16 surrogates are rejected (`TypeError`), and strings over 32,767 characters are rejected (`RangeError`).

### Sheet names

Names are normalised against Excel's rules (31 UTF-16 code units with surrogate-safe truncation, no `\ / ? * [ ] :`, no control characters or `U+FFFE`/`U+FFFF`, no leading or trailing apostrophe, and the reserved name `History` renamed to `History_`) and then made unique across the workbook, comparing case-insensitively as Excel does. If your name was altered (including `null` or `undefined`), `addSheet` returns `nameChanged: true` along with the `name` actually used.

### Repeat saves

The intermediate files are the only copy of your data. With the default `cleanupOnSave: true`, saving releases them, after which the workbook cannot be saved or extended again. To save more than once — or to add a sheet between saves — pass `cleanupOnSave: false` and call `cleanup()` when you are done:

```javascript
const workbook = new StreamingWorkbook({ cleanupOnSave: false });
await workbook.addSheet('Q1', headers, q1Rows);
await workbook.save('q1.xlsx');
await workbook.addSheet('Q2', headers, q2Rows);
await workbook.save('q1-q2.xlsx');
await workbook.cleanup();
```

<img src="docs/diagrams/lifecycle.svg" alt="A workbook starts empty, becomes open once a sheet has been written to an intermediate file, moves to saving when save is called, becomes merged when the output is written, and either returns to open or becomes sealed. Sealed is terminal for writes and saves: addSheet and save throw, while cleanup is idempotent and read-only getters remain safe." width="100%">

<sub>Open it full-size: [**lifecycle.svg**](docs/diagrams/lifecycle.svg) · [**lifecycle.html**](docs/diagrams/lifecycle.html)</sub>

### Package integrity

The merge is what makes the file valid. A workbook has exactly one `workbook.xml`, one `styles.xml`, and one relationship set no matter how many sheets, all generated directly alongside the streamed worksheets.

**Required by the spec, and enforced here**

- Every declared sheet resolves to a real part. ECMA-376 Part 1 §12.3.24 requires the `r:id` on a `<sheet>` element to reference a worksheet part.
- The Styles relationship is placed past every sheet id (`rId{N+1}`), so it can never collide with a worksheet's `r:id`, and `xl/styles.xml` includes both required `<fills>` (`none` and `gray125`) plus general and date `cellXfs`.

**Stricter than the spec, on purpose**

- Every non-`.rels` part gets an explicit `<Override>` carrying its specific media type; no generic `<Default Extension="xml"/>` fallback is emitted.
- Empty data rows and spacer rows between sections emit clean self-closing `<row r="N"/>` elements without `spans` attributes.

**No shared strings, deliberately.** Worksheets use inline strings (`t="inlineStr"`), so the package never needs `xl/sharedStrings.xml`. Each sheet can be streamed and compressed independently in a single pass with O(1) memory, and merged without shifting shared-string indices.

Part-by-part detail, with the clause citations and a spec-required-versus-verified table: [`docs/research/ooxml-package-structure.md`](docs/research/ooxml-package-structure.md).

## Examples

### Large Dataset with Progress

```javascript
const { StreamingWorkbook } = require('xlsx-stream-workbook');

async function exportLargeData(data) {
    const workbook = new StreamingWorkbook();
    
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
}
```

### Multi-Sheet Report with Sections

```javascript
const { StreamingWorkbook } = require('xlsx-stream-workbook');

async function createNetworkReport() {
    const workbook = new StreamingWorkbook();
    
    // Sheet 1: Simple data
    await workbook.addSheet('Traffic', 
        ['Site', 'Hour', 'Traffic_MB'],
        trafficData
    );
    
    // Sheet 2: Sectioned KPIs
    await workbook.addSheetWithSections('KPIs by Day', [
        { title: 'CS_TRAFFIC', headers: ['BSC', 'D1', 'D2', 'D3'], rows: csData },
        { title: 'PS_TRAFFIC', headers: ['BSC', 'D1', 'D2', 'D3'], rows: psData },
        { title: 'DROP_RATE', headers: ['BSC', 'D1', 'D2', 'D3'], rows: dropData }
    ]);
    
    // Sheet 3: Large cell data
    await workbook.addSheet('Cells', cellHeaders, cellData);
    
    await workbook.save('network-report.xlsx');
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

1. **Pass an iterable or async iterable, not an array** - Both `addSheet` and `addSheetFromIterator` accept sync and async iterables and consume them lazily, so a generator never has to exist in full.
2. **Use `save()` for very large workbooks** - `save()` streams pre-compressed sheet files straight into the output ZIP/ZIP64 archive in O(1) RAM. `saveAsBuffer()` necessarily holds the finished archive in memory.
3. **Adjust compression level** - Lower levels (1-3) are faster, higher (7-9) produce smaller files, and 0 disables compression entirely.
4. **Adding sheets in parallel is safe** - `Promise.all` over `addSheet` calls produces a valid workbook in call order; temp file identity is isolated across instances and worker threads.

## Requirements

- Node.js >= 18.0.0 (the test suite uses the built-in `node:test` runner)

## Dependencies

None — **zero runtime dependencies**. Built exclusively on Node.js built-ins (`zlib`, `fs`, `crypto`, `worker_threads`).

## Contributing

Contributions are welcome! Please open an issue or submit a pull request. `npm test` runs the typecheck and the full suite, so a change is not done until both are green.

## Brand

The identity is built from one idea: rows pass through, nothing accumulates. The mark is a page frame with a bar that replaces its middle edge and extends past both sides, which is the library's two phases in one shape.

<img src="brand/board.svg" alt="The xlsx-stream-workbook identity system: mark, construction, application, promise, colour, type, print, direction and system." width="100%">

<sub>Full-size: [**board.svg**](brand/board.svg) · [**brand.md**](brand/brand.md) for the rationale, colour and type rules, and usage constraints. Logo and mark come in light and dark variants; regenerate the PNGs with `python3 brand/rasterize.py`.</sub>

## License

MIT © Khamidullo Khudoyberdiev
