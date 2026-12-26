'use strict';

/**
 * xlsx-stream-workbook — assertion suite.
 */

const { test, describe } = require('node:test');
const assert = require('node:assert');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { Worker } = require('node:worker_threads');

const JSZip = require('jszip');
const { StreamingWorkbook } = require('../index');
const {
    writeArchiveToBuffer,
    buildLocalFileHeader,
    buildCentralDirectoryHeader,
    buildEndOfCentralDirectory
} = require('../lib/archive');
const { crc32, crc32Js } = require('../lib/sheet-writer');
const { readArchive, validateArchive, compressible } = require('./helpers');

const roots = [];
function scratch() {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'xsw-test-'));
    roots.push(dir);
    return dir;
}
process.on('exit', () => {
    for (const dir of roots) {
        try {
            fs.rmSync(dir, { recursive: true, force: true });
        } catch {
            /* best effort */
        }
    }
});

const newWorkbook = (options = {}) =>
    new StreamingWorkbook({ tempDir: path.join(scratch(), 'tmp'), ...options });

async function assertValid(buffer, context) {
    const violations = await validateArchive(buffer);
    assert.deepStrictEqual(violations, [], `${context}: ${violations.join('; ')}`);
}

// ---------------------------------------------------------------------------
// Seam: the validator itself, and smoke coverage
// ---------------------------------------------------------------------------

describe('seam', () => {
    test('the validator catches an unreadable archive', async () => {
        assert.match((await validateArchive(Buffer.from('not a zip')))[0], /unreadable/);
    });

    test('the validator catches a declared sheet with a missing worksheet part', async () => {
        const zip = new JSZip();
        zip.file(
            '_rels/.rels',
            '<Relationships><Relationship Id="rId1" Type="t" Target="xl/workbook.xml"/></Relationships>'
        );
        zip.file(
            'xl/workbook.xml',
            '<workbook xmlns:r="r"><sheets><sheet name="Ghost" sheetId="1" r:id="rId1"/></sheets></workbook>'
        );
        zip.file(
            'xl/_rels/workbook.xml.rels',
            '<Relationships><Relationship Id="rId1" Type="t" Target="worksheets/sheet1.xml"/>' +
                '<Relationship Id="rId2" Type="s" Target="styles.xml"/></Relationships>'
        );
        zip.file(
            'xl/styles.xml',
            '<styleSheet><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills></styleSheet>'
        );
        zip.file(
            '[Content_Types].xml',
            '<Types><Default Extension="rels" ContentType="a"/>' +
                '<Override PartName="/xl/workbook.xml" ContentType="b"/>' +
                '<Override PartName="/xl/styles.xml" ContentType="c"/></Types>'
        );
        const violations = await validateArchive(await zip.generateAsync({ type: 'nodebuffer' }));
        assert.ok(
            violations.some((v) => /Ghost/.test(v) && /missing part/.test(v)),
            `expected missing-part violation, got ${JSON.stringify(violations)}`
        );
    });

    test('the validator catches a part with no explicit content type override', async () => {
        const zip = new JSZip();
        zip.file(
            '_rels/.rels',
            '<Relationships><Relationship Id="rId1" Type="t" Target="xl/workbook.xml"/></Relationships>'
        );
        zip.file(
            'xl/workbook.xml',
            '<workbook xmlns:r="r"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
        );
        zip.file(
            'xl/_rels/workbook.xml.rels',
            '<Relationships><Relationship Id="rId1" Type="t" Target="worksheets/sheet1.xml"/>' +
                '<Relationship Id="rId2" Type="s" Target="styles.xml"/></Relationships>'
        );
        zip.file('xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="1"/></sheetData></worksheet>');
        zip.file(
            'xl/styles.xml',
            '<styleSheet><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills></styleSheet>'
        );
        zip.file('xl/undeclared.xml', '<x/>');
        zip.file(
            '[Content_Types].xml',
            '<Types><Default Extension="rels" ContentType="a"/><Default Extension="xml" ContentType="b"/>' +
                '<Override PartName="/xl/workbook.xml" ContentType="c"/>' +
                '<Override PartName="/xl/styles.xml" ContentType="e"/>' +
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="d"/></Types>'
        );
        const violations = await validateArchive(await zip.generateAsync({ type: 'nodebuffer' }));
        assert.ok(
            violations.some((v) => /undeclared\.xml/.test(v) && /no declared content type override/.test(v)),
            `expected a content-type override violation, got ${JSON.stringify(violations)}`
        );
    });

    test('the validator catches a raw carriage return inside cell text', async () => {
        const zip = new JSZip();
        zip.file(
            '_rels/.rels',
            '<Relationships><Relationship Id="rId1" Type="t" Target="xl/workbook.xml"/></Relationships>'
        );
        zip.file(
            'xl/workbook.xml',
            '<workbook xmlns:r="r"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
        );
        zip.file(
            'xl/_rels/workbook.xml.rels',
            '<Relationships><Relationship Id="rId1" Type="t" Target="worksheets/sheet1.xml"/>' +
                '<Relationship Id="rId2" Type="s" Target="styles.xml"/></Relationships>'
        );
        zip.file(
            'xl/worksheets/sheet1.xml',
            '<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a\rb</t></is></c></row></sheetData></worksheet>'
        );
        zip.file(
            'xl/styles.xml',
            '<styleSheet><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills></styleSheet>'
        );
        zip.file(
            '[Content_Types].xml',
            '<Types><Default Extension="rels" ContentType="a"/>' +
                '<Override PartName="/xl/workbook.xml" ContentType="b"/>' +
                '<Override PartName="/xl/styles.xml" ContentType="c"/>' +
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="d"/></Types>'
        );
        const violations = await validateArchive(await zip.generateAsync({ type: 'nodebuffer' }));
        assert.ok(
            violations.some((v) => /carriage return/.test(v)),
            `expected raw carriage-return violation, got ${JSON.stringify(violations)}`
        );
    });

    test('original scenario: basic multi-sheet workbook', async () => {
        const wb = newWorkbook();
        await wb.addSheet('Users', ['ID', 'Name', 'Email', 'Age'], [
            [1, 'John Doe', 'john@example.com', 30],
            [2, 'Jane Smith', 'jane@example.com', 25],
            [3, 'Bob Wilson', 'bob@example.com', 35],
        ]);
        await wb.addSheet('Orders', ['OrderID', 'UserID', 'Product', 'Amount'], [
            [101, 1, 'Widget A', 99.99],
            [102, 2, 'Widget B', 149.99],
            [103, 1, 'Widget C', 79.99],
        ]);
        const result = await wb.save(path.join(scratch(), 'basic.xlsx'));
        assert.strictEqual(result.sheetCount, 2);
        assert.ok(result.fileSize > 0);
        assert.strictEqual(result.fileSize, fs.statSync(result.filePath).size);

        const buf = fs.readFileSync(result.filePath);
        await assertValid(buf, 'basic multi-sheet');
        const archive = await readArchive(buf);
        assert.deepStrictEqual(archive.declaredSheets.map((s) => s.name), ['Users', 'Orders']);
        assert.strictEqual(archive.sheetData[0].rows.length, 4);
        assert.strictEqual(archive.sheetData[1].rows[1].C.text, 'Widget A');
    });

    test('original scenario: sectioned sheet', async () => {
        const wb = newWorkbook();
        const result = await wb.addSheetWithSections('KPI_Report', [
            { title: 'CS_TRAFFIC_ERL', headers: ['BSC', 'Day1'], rows: [['BSC01', 1000]] },
            { title: 'DROP_RATE_%', headers: ['BSC', 'Day1'], rows: [['BSC01', 0.5]] },
        ]);
        assert.strictEqual(result.rowCount, 2);
        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'sectioned');
        const archive = await readArchive(buffer);
        assert.strictEqual(archive.sheetData[0].rows[0].A.text, 'CS_TRAFFIC_ERL');
    });

    test('original scenario: large dataset with progress', async () => {
        const wb = newWorkbook();
        const rows = Array.from({ length: 10000 }, (_, i) => [
            i + 1,
            `Cell_${String(i).padStart(5, '0')}`,
            `Site_${Math.floor(i / 100)}`,
            i * 1.5,
            i / 100,
        ]);
        let last = null;
        const result = await wb.addSheet('LargeData', ['ID', 'Cell', 'Site', 'Traffic_MB', 'Drop_Rate'], rows, {
            onProgress: (current, total) => {
                last = { current, total };
            },
        });
        assert.strictEqual(result.rowCount, 10000);
        assert.ok(last, 'onProgress never fired');
        assert.strictEqual(last.total, 10000);
        assert.strictEqual(last.current, 10000);
        await assertValid(await wb.saveAsBuffer(), 'large dataset');
    });

    test('original scenario: generator-based writing', async () => {
        async function* generateRows() {
            for (let i = 0; i < 5000; i++) yield [i + 1, `Item_${i}`, i * 0.5];
        }
        const wb = newWorkbook();
        const result = await wb.addSheetFromIterator('Generated', ['ID', 'Name', 'Value'], generateRows());
        assert.strictEqual(result.rowCount, 5000);
        const archive = await readArchive(await wb.saveAsBuffer());
        assert.strictEqual(archive.sheetData[0].rows.length, 5001);
    });

    test('original scenario: buffer output', async () => {
        const wb = newWorkbook();
        await wb.addSheet('BufferTest', ['A', 'B', 'C'], [
            [1, 2, 3],
            [4, 5, 6],
        ]);
        const buffer = await wb.saveAsBuffer();
        assert.ok(Buffer.isBuffer(buffer));
        await assertValid(buffer, 'buffer output');
    });
});

// ---------------------------------------------------------------------------
// Temp file identity & isolation
// ---------------------------------------------------------------------------

describe('temp file identity', () => {
    test('parallel adds produce a valid workbook with every sheet intact', async () => {
        const wb = newWorkbook();
        await Promise.all(
            Array.from({ length: 6 }, (_, i) => wb.addSheet(`S${i}`, ['x'], [[i], [i * 10]]))
        );

        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'parallel adds');

        const archive = await readArchive(buffer);
        assert.strictEqual(archive.declaredSheets.length, 6);
        assert.strictEqual(archive.sheetData.length, 6);
        for (const sheet of archive.sheetData) {
            assert.strictEqual(sheet.rows.length, 3, `sheet ${sheet.name} lost rows`);
        }
    });

    test('parallel adds write to distinct temp files', async () => {
        const tempDir = path.join(scratch(), 'tmp');
        const wb = new StreamingWorkbook({ tempDir });
        await Promise.all(Array.from({ length: 6 }, (_, i) => wb.addSheet(`S${i}`, ['x'], [[i]])));
        assert.strictEqual(fs.readdirSync(tempDir).length, 6);
    });

    test('parallel adds come out in call order, not completion order', async () => {
        for (let attempt = 0; attempt < 5; attempt++) {
            const wb = newWorkbook();
            const names = ['First', 'Second', 'Third', 'Fourth', 'Fifth', 'Sixth'];
            await Promise.all(names.map((name, i) => wb.addSheet(name, ['x'], [[i]])));
            assert.deepStrictEqual(
                wb.getSheets().map((s) => s.name),
                names,
                `attempt ${attempt}: sheets are out of call order`
            );
            const archive = await readArchive(await wb.saveAsBuffer());
            assert.deepStrictEqual(archive.declaredSheets.map((s) => s.name), names);
        }
    });

    test('a failed parallel add leaves the others intact and reports exact sheetCount', async () => {
        const wb = newWorkbook();
        const results = await Promise.allSettled([
            wb.addSheet('Good1', ['x'], [[1]]),
            wb.addSheet('Bad', ['x'], [[NaN]]),
            wb.addSheet('Good2', ['x'], [[3]]),
        ]);
        assert.deepStrictEqual(
            results.map((r) => r.status),
            ['fulfilled', 'rejected', 'fulfilled']
        );
        assert.deepStrictEqual(wb.getSheets().map((s) => s.name), ['Good1', 'Good2']);
        assert.strictEqual(wb._slots.length, 2, 'failed add slot should be spliced out');
        assert.strictEqual(wb.sheets.length, 2);

        const outPath = path.join(scratch(), 'partial.xlsx');
        const saved = await wb.save(outPath);
        assert.strictEqual(saved.sheetCount, 2);
        await assertValid(fs.readFileSync(outPath), 'partial parallel failure');
    });

    test('all-failed adds leave no slot leaks and make save/saveAsBuffer reject with No sheets', async () => {
        const wb = newWorkbook();
        await assert.rejects(() => wb.addSheet('Bad1', ['x'], [[NaN]]));
        await assert.rejects(() => wb.addSheet('Bad2', ['x'], [[Infinity]]));
        assert.strictEqual(wb._slots.length, 0);
        await assert.rejects(() => wb.save(path.join(scratch(), 'none.xlsx')), /No sheets/);
        await assert.rejects(() => wb.saveAsBuffer(), /No sheets/);
    });

    test('two workbooks sharing an explicit tempDir do not collide', async () => {
        const tempDir = path.join(scratch(), 'shared');
        const a = new StreamingWorkbook({ tempDir });
        const b = new StreamingWorkbook({ tempDir });
        await Promise.all([a.addSheet('A', ['x'], [[1]]), b.addSheet('B', ['x'], [[2]])]);
        assert.strictEqual(fs.readdirSync(tempDir).length, 2);
    });

    test('two default-tempDir workbooks in the same process are isolated', async () => {
        const a = new StreamingWorkbook();
        const b = new StreamingWorkbook();
        assert.notStrictEqual(a.options.tempDir, b.options.tempDir);

        await a.addSheet('A', ['x'], [[1]]);
        await b.addSheet('B', ['x'], [[2]]);
        await assertValid(await a.saveAsBuffer(), 'first default instance');
        assert.ok(!fs.existsSync(a.options.tempDir));

        await b.addSheet('B2', ['x'], [[3]]);
        const bufB = await b.saveAsBuffer();
        await assertValid(bufB, 'second default instance');
        assert.ok(!fs.existsSync(b.options.tempDir));
    });

    test('parallel worker_threads create valid isolated workbooks', async () => {
        const outDir = scratch();
        const entryPath = path.resolve(__dirname, '../index.js');
        const workerCode = `
            const { workerData, parentPort } = require('node:worker_threads');
            const { StreamingWorkbook } = require(workerData.entryPath);
            (async () => {
                const wb = new StreamingWorkbook();
                await wb.addSheet('W', ['id'], [[workerData.id], [workerData.id * 10]]);
                const res = await wb.save(workerData.outPath);
                parentPort.postMessage(res);
            })().catch((err) => { throw err; });
        `;

        const results = await Promise.all(
            [1, 2, 3, 4].map(
                (id) =>
                    new Promise((resolve, reject) => {
                        const outPath = path.join(outDir, `worker-${id}.xlsx`);
                        const w = new Worker(workerCode, {
                            eval: true,
                            workerData: { id, entryPath, outPath }
                        });
                        w.once('message', resolve);
                        w.once('error', reject);
                    })
            )
        );

        for (let i = 0; i < results.length; i++) {
            const buf = fs.readFileSync(results[i].filePath);
            await assertValid(buf, `worker ${i + 1}`);
            const archive = await readArchive(buf);
            assert.strictEqual(archive.sheetData[0].rows[1].A.raw, String(i + 1));
        }
    });
});

// ---------------------------------------------------------------------------
// Save & atomicity
// ---------------------------------------------------------------------------

describe('save', () => {
    test('creates missing parent directories', async () => {
        const wb = newWorkbook();
        await wb.addSheet('S', ['a'], [[1]]);
        const target = path.join(scratch(), 'deeply', 'nested', 'out.xlsx');
        const result = await wb.save(target);
        assert.ok(fs.existsSync(result.filePath));
    });

    test('saving twice works when the caller keeps the intermediate files', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('S', ['a'], [[1]]);
        const dir = scratch();
        const first = await wb.save(path.join(dir, 'first.xlsx'));
        const second = await wb.save(path.join(dir, 'second.xlsx'));
        assert.notStrictEqual(first.filePath, second.filePath);
        const a = await readArchive(fs.readFileSync(first.filePath));
        const b = await readArchive(fs.readFileSync(second.filePath));
        assert.deepStrictEqual(a.declaredSheets, b.declaredSheets);
    });

    test('a sheet added between two saves appears in the second file', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        const dir = scratch();
        await wb.addSheet('First', ['a'], [[1]]);
        await wb.save(path.join(dir, 'one.xlsx'));
        await wb.addSheet('Second', ['a'], [[2]]);
        await wb.save(path.join(dir, 'two.xlsx'));
        const archive = await readArchive(fs.readFileSync(path.join(dir, 'two.xlsx')));
        assert.deepStrictEqual(archive.declaredSheets.map((s) => s.name), ['First', 'Second']);
    });

    test('saving again after automatic cleanup fails with an actionable message', async () => {
        const wb = newWorkbook();
        await wb.addSheet('S', ['a'], [[1]]);
        const dir = scratch();
        await wb.save(path.join(dir, 'one.xlsx'));
        await assert.rejects(
            () => wb.save(path.join(dir, 'two.xlsx')),
            (err) => {
                assert.ok(!/ENOENT/.test(err.message), 'must not surface a raw filesystem error');
                assert.match(err.message, /cleanupOnSave|cleanup\(\)/);
                return true;
            }
        );
    });

    test('atomic save preserves an existing target file if assembly fails', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('S', ['a'], [[1]]);
        const target = path.join(scratch(), 'existing.xlsx');
        const originalContent = Buffer.from('original-precious-workbook-bytes');
        fs.writeFileSync(target, originalContent);

        // Remove the intermediate file so reading fails mid-save.
        for (const tempFile of wb.getTempFiles()) {
            fs.unlinkSync(tempFile);
        }

        await assert.rejects(() => wb.save(target));
        assert.deepStrictEqual(fs.readFileSync(target), originalContent);
        const leftovers = fs.readdirSync(path.dirname(target)).filter((f) => f.endsWith('.tmp'));
        assert.deepStrictEqual(leftovers, [], 'no temp archive file left behind');
        await wb.cleanup();
    });

    test('save handles 240-char output filename without ENAMETOOLONG and validates outputPath', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('S', ['a'], [[1]]);

        await assert.rejects(() => wb.save(123), TypeError);
        await assert.rejects(() => wb.save('   '), RangeError);

        const longName = `${'a'.repeat(235)}.xlsx`;
        const target = path.join(scratch(), longName);
        const saved = await wb.save(target);
        assert.strictEqual(saved.filePath, target);
        await assertValid(fs.readFileSync(target), '240-char filename');
        await wb.cleanup();
    });
});

// ---------------------------------------------------------------------------
// Lifecycle state machine & concurrency
// ---------------------------------------------------------------------------

describe('lifecycle state machine', () => {
    const delayedRows = () =>
        (async function* () {
            yield [1];
            await new Promise((r) => setTimeout(r, 30));
            yield [2];
        })();

    test('save() rejects while an addSheet() is in flight', async () => {
        const wb = newWorkbook();
        const addPromise = wb.addSheet('Slow', ['x'], delayedRows());
        await assert.rejects(() => wb.save(path.join(scratch(), 'race.xlsx')), /still being added/);
        await assert.rejects(() => wb.saveAsBuffer(), /still being added/);
        await addPromise;
        await assertValid(await wb.saveAsBuffer(), 'after slow add completes');
    });

    test('cleanup() rejects while an addSheet() is in flight', async () => {
        const wb = newWorkbook();
        const addPromise = wb.addSheet('Slow', ['x'], delayedRows());
        await assert.rejects(() => wb.cleanup(), /still being added/);
        await addPromise;
        await wb.cleanup();
        // Calling cleanup() again is idempotent.
        await wb.cleanup();
    });

    test('concurrent cleanup() calls share the same release promise and wait until files are removed', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('S1', ['a'], [[1]]);
        await wb.addSheet('S2', ['a'], [[2]]);
        const files = wb.getTempFiles();
        assert.strictEqual(files.length, 2);

        const firstDone = wb.cleanup().then(() => files.every((f) => !fs.existsSync(f)));
        const secondDone = wb.cleanup().then(() => files.every((f) => !fs.existsSync(f)));
        const [a, b] = await Promise.all([firstDone, secondDone]);
        assert.strictEqual(a, true, 'first cleanup() resolved before files were deleted');
        assert.strictEqual(b, true, 'second concurrent cleanup() resolved before files were deleted');
    });

    test('concurrent save() and addSheet()/cleanup() during save() are rejected', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('Big', ['a', 'b'], compressible(500, 'c'));

        const out1 = path.join(scratch(), 'first.xlsx');
        const out2 = path.join(scratch(), 'second.xlsx');
        const firstSave = wb.save(out1);

        await assert.rejects(() => wb.save(out2), /already in progress/);
        await assert.rejects(() => wb.saveAsBuffer(), /already in progress/);
        await assert.rejects(() => wb.addSheet('Late', ['x'], [[1]]), /being saved/);
        await assert.rejects(() => wb.cleanup(), /save is in progress/);

        await firstSave;
        await assertValid(fs.readFileSync(out1), 'first save succeeded');
        await wb.cleanup();
    });
});

// ---------------------------------------------------------------------------
// Sheet names
// ---------------------------------------------------------------------------

describe('sheet names', () => {
    const namesOf = (wb) => wb.getSheets().map((s) => s.name);

    test('names that sanitise identically stay distinct', async () => {
        const wb = newWorkbook();
        await wb.addSheet('a/b', ['x'], [[1]]);
        await wb.addSheet('a?b', ['x'], [[2]]);
        const names = namesOf(wb);
        assert.strictEqual(new Set(names.map((n) => n.toLowerCase())).size, 2, `duplicate: ${names}`);
    });

    test('long names sharing a prefix stay distinct', async () => {
        const wb = newWorkbook();
        const base = 'A'.repeat(31);
        await wb.addSheet(base, ['x'], [[1]]);
        await wb.addSheet(`${base}B`, ['x'], [[2]]);
        const names = namesOf(wb);
        assert.strictEqual(names.length, 2);
        for (const n of names) assert.ok(n.length <= 31, `"${n}" exceeds the Excel limit`);
    });

    test('Excel-illegal characters, control characters and U+FFFE/U+FFFF are removed', async () => {
        const wb = newWorkbook();
        await wb.addSheet('a:b*c?d[e]f\\g/h', ['x'], [[1]]);
        await wb.addSheet(`bad\x07\x7f\uFFFE\uFFFFname`, ['x'], [[2]]);
        const names = namesOf(wb);
        for (const n of names) {
            assert.ok(!/[\\/?*:[\]\x00-\x1f\x7f\uFFFE\uFFFF]/.test(n), `illegal character in "${n}"`);
        }
        assert.strictEqual(names[1], 'badname');
        await assertValid(await wb.saveAsBuffer(), 'sanitized sheet names');
    });

    test('empty, null and undefined names yield valid distinct sheets with nameChanged=true', async () => {
        const wb = newWorkbook();
        const r1 = await wb.addSheet('', ['x'], [[1]]);
        const r2 = await wb.addSheet('   ', ['x'], [[2]]);
        const r3 = await wb.addSheet(null, ['x'], [[3]]);
        const r4 = await wb.addSheet(undefined, ['x'], [[4]]);
        for (const r of [r1, r2, r3, r4]) {
            assert.strictEqual(r.nameChanged, true);
            assert.ok(r.name.length > 0);
        }
        assert.strictEqual(new Set(namesOf(wb)).size, 4);
    });

    test('reserved Excel name History (case-insensitive) is renamed to History_', async () => {
        const wb = newWorkbook();
        const r1 = await wb.addSheet('History', ['x'], [[1]]);
        const r2 = await wb.addSheet('history', ['x'], [[2]]);
        assert.strictEqual(r1.name, 'History_');
        assert.strictEqual(r1.nameChanged, true);
        assert.strictEqual(r2.name, 'History__2');
        assert.strictEqual(r2.nameChanged, true);
    });

    test('surrogate-pair truncation at 31 code units never splits an emoji', async () => {
        const wb = newWorkbook();
        const withEmojiAtBoundary = 'a'.repeat(30) + '🚀';
        const r1 = await wb.addSheet(withEmojiAtBoundary, ['x'], [[1]]);
        assert.strictEqual(r1.name, 'a'.repeat(30));
        assert.strictEqual(r1.nameChanged, true);

        const withEmojiAtSuffixBoundary = 'b'.repeat(28) + '🚀';
        const r2 = await wb.addSheet(withEmojiAtSuffixBoundary, ['x'], [[2]]);
        const r3 = await wb.addSheet(withEmojiAtSuffixBoundary, ['x'], [[3]]);
        assert.strictEqual(r2.name, 'b'.repeat(28) + '🚀');
        assert.strictEqual(r3.name, 'b'.repeat(28) + '_2');
        for (const name of [r1.name, r2.name, r3.name]) {
            assert.ok(name.length <= 31);
            assert.strictEqual(Buffer.from(name, 'utf8').toString('utf8'), name);
        }
        await assertValid(await wb.saveAsBuffer(), 'surrogate-safe sheet names');
    });

    test('the caller is told when a name was altered', async () => {
        const wb = newWorkbook();
        const result = await wb.addSheet('a/b', ['x'], [[1]]);
        assert.strictEqual(result.nameChanged, true);
        assert.strictEqual(result.name, 'a_b');
        const clean = await wb.addSheet('plain', ['x'], [[2]]);
        assert.strictEqual(clean.nameChanged, false);
    });

    test('non-string sheet names set nameChanged=true and reject unconvertible values cleanly', async () => {
        const wb = newWorkbook();
        const rNum = await wb.addSheet(123, ['x'], [[1]]);
        const rBool = await wb.addSheet(true, ['x'], [[2]]);
        assert.strictEqual(rNum.name, '123');
        assert.strictEqual(rNum.nameChanged, true);
        assert.strictEqual(rBool.name, 'true');
        assert.strictEqual(rBool.nameChanged, true);

        await assert.rejects(() => wb.addSheet(Symbol('sym'), ['x'], [[3]]), (err) =>
            err instanceof TypeError && /Invalid sheet name/.test(err.message)
        );
        await assert.rejects(() => wb.addSheet(Object.create(null), ['x'], [[4]]), (err) =>
            err instanceof TypeError && /Invalid sheet name/.test(err.message)
        );
    });

    test('sheet names containing _xHHHH_ sequences are ST_Xstring-escaped in workbook.xml', async () => {
        const wb = newWorkbook();
        const tricky = ['Bad_x002F_Name', 'Data_x0041_1', 'Sales_x0020_Q1'];
        for (const name of tricky) {
            await wb.addSheet(name, ['x'], [[1]]);
        }
        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'ST_Xstring sheet names');
        const archive = await readArchive(buffer);
        const wbXml = await archive.zip.file('xl/workbook.xml').async('string');
        assert.match(wbXml, /Bad_x005F_x002F_Name/);
        assert.match(wbXml, /Data_x005F_x0041_1/);
        assert.match(wbXml, /Sales_x005F_x0020_Q1/);
        assert.deepStrictEqual(archive.declaredSheets.map((s) => s.name), tricky);
    });

    test('uniqueness suffixing is deterministic across runs', async () => {
        const run = async () => {
            const wb = newWorkbook();
            await wb.addSheet('a/b', ['x'], [[1]]);
            await wb.addSheet('a?b', ['x'], [[2]]);
            await wb.addSheet('a*b', ['x'], [[3]]);
            return namesOf(wb);
        };
        assert.deepStrictEqual(await run(), await run());
    });
});

// ---------------------------------------------------------------------------
// Cell values, OOXML fidelity, dates, booleans, ST_Xstring & limits
// ---------------------------------------------------------------------------

describe('cell values', () => {
    test('a non-finite number is rejected naming sheet, row and column', async () => {
        const wb = newWorkbook();
        await assert.rejects(
            () => wb.addSheet('Metrics', ['a', 'b'], [[1, 2], [3, NaN]]),
            (err) => {
                assert.ok(err instanceof TypeError);
                assert.match(err.message, /Metrics/);
                assert.match(err.message, /row 3/i);
                assert.match(err.message, /column B/i);
                assert.match(err.message, /NaN/);
                return true;
            }
        );
    });

    test('Infinity and unsupported types are rejected', async () => {
        const wb = newWorkbook();
        await assert.rejects(() => wb.addSheet('M', ['a'], [[Infinity]]), /Infinity/);
        await assert.rejects(() => wb.addSheet('M', ['a'], [[10n]]), TypeError);
        await assert.rejects(() => wb.addSheet('M', ['a'], [[Symbol('s')]]), TypeError);
        await assert.rejects(() => wb.addSheet('M', ['a'], [[{}]]), TypeError);
    });

    test('Invalid Date, fake Date prototype, pre-1900 Date and year-10000+ Date are rejected', async () => {
        const wb = newWorkbook();
        await assert.rejects(
            () => wb.addSheet('Dates', ['d'], [[new Date(NaN)]]),
            (err) => err instanceof TypeError && /Dates/.test(err.message) && /row 2/i.test(err.message)
        );
        await assert.rejects(
            () => wb.addSheet('Dates', ['d'], [[Object.create(Date.prototype)]]),
            (err) => err instanceof TypeError && /Dates/.test(err.message) && /column A/i.test(err.message)
        );
        await assert.rejects(
            () => wb.addSheet('Dates', ['d'], [[new Date(Date.UTC(1899, 11, 31))]]),
            (err) => err instanceof RangeError && /1900/.test(err.message)
        );
        await assert.rejects(
            () => wb.addSheet('Dates', ['d'], [[new Date(Date.UTC(10000, 0, 1))]]),
            (err) => err instanceof RangeError && /9999/.test(err.message) && /Dates/.test(err.message)
        );
    });

    test('valid Dates including 9999-12-31 convert accurately to Excel 1900 date serials with date style s="1"', async () => {
        const wb = newWorkbook();
        const maxDate = new Date(Date.UTC(9999, 11, 31, 23, 59, 59));
        await wb.addSheet('Dates', ['d'], [
            [new Date(Date.UTC(1900, 0, 1))],
            [new Date(Date.UTC(1900, 1, 28))],
            [new Date(Date.UTC(1900, 2, 1))],
            [new Date(Date.UTC(2025, 0, 1))],
            [maxDate],
        ]);
        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'dates');
        const archive = await readArchive(buffer);
        const rows = archive.sheetData[0].rows;
        assert.strictEqual(rows[1].A.raw, '1');
        assert.strictEqual(rows[1].A.style, 1);
        assert.strictEqual(rows[2].A.raw, '59');
        assert.strictEqual(rows[3].A.raw, '61');
        assert.strictEqual(rows[4].A.raw, String(Date.UTC(2025, 0, 1) / 86400000 + 25569));
        assert.strictEqual(rows[5].A.raw, String(maxDate.getTime() / 86400000 + 25569));
    });

    test('booleans emit native Excel t="b" cells, -0 normalizes to 0, whitespace gets xml:space="preserve"', async () => {
        const wb = newWorkbook();
        await wb.addSheet('Types', ['bool', 'num', 'str'], [
            [true, -0, ' leading'],
            [false, 42, 'trailing '],
            [null, undefined, 'line1\nline2'],
            [null, 0, 'plain'],
        ]);
        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'native types');
        const archive = await readArchive(buffer);
        const xml = archive.sheetData[0].xml;
        assert.match(xml, /<c r="A2" t="b"><v>1<\/v><\/c>/);
        assert.match(xml, /<c r="A3" t="b"><v>0<\/v><\/c>/);
        assert.match(xml, /<c r="B2" t="n"><v>0<\/v><\/c>/);

        const rows = archive.sheetData[0].rows;
        assert.strictEqual(rows[1].A.boolean, true);
        assert.strictEqual(rows[2].A.boolean, false);
        assert.strictEqual(rows[1].B.raw, '0');
        assert.strictEqual(rows[1].C.text, ' leading');
        assert.strictEqual(rows[1].C.preserveSpace, true);
        assert.strictEqual(rows[2].C.text, 'trailing ');
        assert.strictEqual(rows[2].C.preserveSpace, true);
        assert.strictEqual(rows[3].C.text, 'line1\nline2');
        assert.strictEqual(rows[3].C.preserveSpace, true);
        assert.strictEqual(rows[4].C.text, 'plain');
        assert.strictEqual(rows[4].C.preserveSpace, false);
    });

    test('ST_Xstring encodes illegal XML control chars, \\r, and overlapping literal _xHHHH_', async () => {
        const wb = newWorkbook();
        const cases = [
            'a\x00b\x07c\uFFFE',
            'keep _x0001_ literal',
            '_x005F_x0001_',
            '_x0001_x0002_',
            '_x0041_x0042_',
            '_x0001_\x01',
            '\x01\x02',
            'line1\r\nline2',
            'a\rb',
            'foo_x1234\r\nbar',
            '_x0001\u0002',
            '_x005F\r',
            '_x0001_x0002\r',
            'hello 🚀 world',
            '=SUM(A1:A2) & <tag>',
        ];
        await wb.addSheet('Strings', ['val'], cases.map((v) => [v]));
        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'ST_Xstring');
        const archive = await readArchive(buffer);
        const rows = archive.sheetData[0].rows;

        assert.strictEqual(rows[1].A.rawTextXml, 'a_x0000_b_x0007_c_xFFFE_');
        assert.strictEqual(rows[2].A.rawTextXml, 'keep _x005F_x0001_ literal');
        assert.strictEqual(rows[3].A.rawTextXml, '_x005F_x005F_x005F_x0001_');
        assert.strictEqual(rows[4].A.rawTextXml, '_x005F_x0001_x005F_x0002_');
        assert.strictEqual(rows[8].A.rawTextXml, 'line1_x000D_\nline2');
        assert.strictEqual(rows[9].A.rawTextXml, 'a_x000D_b');
        assert.strictEqual(rows[10].A.rawTextXml, 'foo_x005F_x1234_x000D_\nbar');
        assert.strictEqual(rows[11].A.rawTextXml, '_x005F_x0001_x0002_');
        assert.strictEqual(rows[12].A.rawTextXml, '_x005F_x005F_x000D_');
        assert.strictEqual(rows[13].A.rawTextXml, '_x005F_x0001_x005F_x0002_x000D_');
        assert.strictEqual(rows[8].A.preserveSpace, true);
        assert.strictEqual(rows[9].A.preserveSpace, true);

        for (let i = 0; i < cases.length; i++) {
            assert.strictEqual(rows[i + 1].A.text, cases[i], `round-trip mismatch at case ${i}`);
        }
    });

    test('unpaired UTF-16 surrogates and Excel size limits are rejected', async () => {
        const wb = newWorkbook();
        await assert.rejects(
            () => wb.addSheet('BadUtf16', ['s'], [['\uD800']]),
            (err) => err instanceof TypeError && /BadUtf16/.test(err.message) && /row 2/i.test(err.message)
        );
        await assert.rejects(
            () => wb.addSheet('BadUtf16', ['s'], [['\uDC00']]),
            TypeError
        );
        await assert.rejects(
            () => wb.addSheet('TooLong', ['s'], [['x'.repeat(32768)]]),
            (err) => err instanceof RangeError && /32767/.test(err.message)
        );
        await assert.rejects(
            () => wb.addSheet('TooWide', null, [new Array(16385).fill(1)]),
            (err) => err instanceof RangeError && /16384/.test(err.message)
        );
    });

    test('empty rows, headers: null, headers: [] and section titles/headers edge cases work cleanly', async () => {
        const wb = newWorkbook();
        await wb.addSheet('NoHeaderNull', null, [[], [null, undefined], [1, 2]]);
        await wb.addSheet('NoHeaderEmpty', [], [[10, 20]]);
        await wb.addSheetWithSections('Sections', [
            { title: '', headers: [], rows: [['r1']] },
            { title: 0, headers: ['H'], rows: [['r2']] },
            { rows: [['r3']] },
        ]);

        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'empty rows and headers');
        const archive = await readArchive(buffer);

        const s0 = archive.sheetData[0];
        assert.strictEqual(s0.rows.length, 3);
        assert.deepStrictEqual(s0.rows[0], {});
        assert.deepStrictEqual(s0.rows[1], {});
        assert.strictEqual(s0.rows[2].A.raw, '1');
        assert.match(s0.xml, /<row r="1"\/>/);
        assert.ok(!/spans=/.test(s0.xml), 'spans attribute should be omitted');

        const s1 = archive.sheetData[1];
        assert.strictEqual(s1.rows.length, 1);
        assert.strictEqual(s1.rows[0].A.raw, '10');

        const s2 = archive.sheetData[2];
        assert.strictEqual(s2.rows[0].A.text, '');
        assert.strictEqual(s2.rows[1].A.text, 'r1');
        // 2 empty spacer rows between section 1 and 2
        assert.deepStrictEqual(s2.rows[2], {});
        assert.deepStrictEqual(s2.rows[3], {});
        assert.strictEqual(s2.rows[4].A.raw, '0');
        assert.strictEqual(s2.rows[5].A.text, 'H');
        assert.strictEqual(s2.rows[6].A.text, 'r2');
        assert.strictEqual(s2.rows[9].A.text, 'Section 3');
        assert.strictEqual(s2.rows[10].A.text, 'r3');
    });

    test('invalid section title and sparse sections array are rejected', async () => {
        const wb = newWorkbook();
        await assert.rejects(
            () => wb.addSheetWithSections('BadTitle', [{ title: Infinity, rows: [[1]] }]),
            (err) => err instanceof TypeError && /Infinity/.test(err.message)
        );
        const sparse = [];
        sparse[1] = { title: 'Second', rows: [[1]] };
        await assert.rejects(
            () => wb.addSheetWithSections('Sparse', sparse),
            (err) => err instanceof TypeError && /section 1/i.test(err.message)
        );
    });

    test('multi-column sheet (30+ columns) emits valid AA, AB, AD references', async () => {
        const wb = newWorkbook();
        const headers = Array.from({ length: 32 }, (_, i) => `H${i + 1}`);
        const row = Array.from({ length: 32 }, (_, i) => i + 1);
        await wb.addSheet('Wide', headers, [row]);

        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, '32 columns');
        const archive = await readArchive(buffer);
        assert.strictEqual(archive.sheetData[0].rows[0].AA.text, 'H27');
        assert.strictEqual(archive.sheetData[0].rows[1].AA.raw, '27');
        assert.strictEqual(archive.sheetData[0].rows[1].AB.raw, '28');
        assert.strictEqual(archive.sheetData[0].rows[1].AD.raw, '30');
        assert.strictEqual(archive.sheetData[0].rows[1].AF.raw, '32');
    });

    test('a row that is not an array is rejected rather than dropped', async () => {
        const wb = newWorkbook();
        await assert.rejects(
            () => wb.addSheet('S', ['a', 'b'], [[1, 2], { a: 1, b: 2 }]),
            /row 3/
        );
    });

    test('row count means data rows for every add method', async () => {
        const wb = newWorkbook();
        const simple = await wb.addSheet('A', ['h1', 'h2'], [[1, 2], [3, 4]]);
        assert.strictEqual(simple.rowCount, 2);

        const sectioned = await wb.addSheetWithSections('B', [
            { title: 'T', headers: ['h'], rows: [[1], [2]] },
            { title: 'U', headers: ['h'], rows: [[3]] },
        ]);
        assert.strictEqual(sectioned.rowCount, 3);

        async function* gen() {
            yield [1];
            yield [2];
        }
        const iterated = await wb.addSheetFromIterator('C', ['h'], gen());
        assert.strictEqual(iterated.rowCount, 2);
    });

    test('sheet info reports comparable counts', async () => {
        const wb = newWorkbook();
        await wb.addSheet('A', ['h1', 'h2'], [[1, 2], [3, 4]]);
        await wb.addSheetWithSections('B', [{ title: 'T', headers: ['h'], rows: [[1]] }]);
        const info = Object.fromEntries(wb.getSheets().map((s) => [s.name, s.rowCount]));
        assert.strictEqual(info.A, 2);
        assert.strictEqual(info.B, 1);
    });

    test('a rejected value is not counted as a written row', async () => {
        const wb = newWorkbook();
        await assert.rejects(() => wb.addSheet('S', ['a'], [[1], [2], [NaN]]));
        assert.deepStrictEqual(wb.getSheets(), []);
    });
});

// ---------------------------------------------------------------------------
// Progress callback
// ---------------------------------------------------------------------------

describe('progress callback', () => {
    test('fires on every add method', async () => {
        const simple = newWorkbook();
        const a = [];
        await simple.addSheet('A', ['h'], [[1], [2], [3]], { onProgress: (...args) => a.push(args) });
        assert.ok(a.length > 0, 'addSheet never called onProgress');

        const sectioned = newWorkbook();
        const b = [];
        await sectioned.addSheetWithSections(
            'B',
            [{ title: 'T', headers: ['h'], rows: [[1]] }],
            { onProgress: (...args) => b.push(args) }
        );
        assert.ok(b.length > 0, 'addSheetWithSections never called onProgress');

        const iterated = newWorkbook();
        const c = [];
        await iterated.addSheetFromIterator('C', ['h'], (async function* () {
            yield [1];
        })(), { onProgress: (...args) => c.push(args) });
        assert.ok(c.length > 0, 'addSheetFromIterator never called onProgress');
    });

    test('the total is passed whenever it is knowable', async () => {
        const wb = newWorkbook();
        const seen = [];
        await wb.addSheet('A', ['h'], [[1], [2], [3]], { onProgress: (...a) => seen.push(a) });
        assert.ok(seen.length > 0, 'onProgress never fired');
        for (const [current, total] of seen) {
            assert.strictEqual(total, 3, 'known total must be passed');
            assert.ok(current >= 1 && current <= 3);
        }
    });

    test('an unknown total degrades to a running count', async () => {
        const wb = newWorkbook();
        const seen = [];
        await wb.addSheetFromIterator(
            'A',
            ['h'],
            (async function* () {
                for (let i = 0; i < 3; i++) yield [i];
            })(),
            { onProgress: (...a) => seen.push(a) }
        );
        assert.ok(seen.length > 0);
        for (const [current, total] of seen) {
            assert.strictEqual(total, undefined);
            assert.ok(Number.isInteger(current) && current >= 1);
        }
    });

    test('the cadence is configurable and iterators do not fire an extra row-1 callback', async () => {
        const wb = newWorkbook();
        let count = 0;
        await wb.addSheet('A', ['h'], Array.from({ length: 100 }, (_, i) => [i]), {
            progressInterval: 10,
            onProgress: () => count++,
        });
        assert.strictEqual(count, 10);

        const seen = [];
        await wb.addSheetFromIterator(
            'Iter',
            ['h'],
            (async function* () {
                for (let i = 0; i < 50; i++) yield [i];
            })(),
            {
                progressInterval: 10,
                onProgress: (completed, total) => seen.push([completed, total]),
            }
        );
        assert.deepStrictEqual(seen, [
            [10, undefined],
            [20, undefined],
            [30, undefined],
            [40, undefined],
            [50, undefined],
        ]);
    });

    test('a throwing callback surfaces instead of being swallowed', async () => {
        const wb = newWorkbook();
        await assert.rejects(
            () =>
                wb.addSheet('A', ['h'], Array.from({ length: 50 }, (_, i) => [i]), {
                    progressInterval: 1,
                    onProgress: () => {
                        throw new Error('ui exploded');
                    },
                }),
            /ui exploded/
        );
    });
});

// ---------------------------------------------------------------------------
// Streaming & end-to-end memory ceiling
// ---------------------------------------------------------------------------

describe('streaming', () => {
    test('a generator is accepted by the array-based add method', async () => {
        function* gen() {
            for (let i = 0; i < 2000; i++) yield [i, `row ${i}`];
        }
        const wb = newWorkbook();
        const result = await wb.addSheet('Lazy', ['id', 'label'], gen());
        assert.strictEqual(result.rowCount, 2000);
        const archive = await readArchive(await wb.saveAsBuffer());
        assert.strictEqual(archive.sheetData[0].rows.length, 2001);
    });

    test('end-to-end 120K-row export including save() stays within tight heap ceiling', async () => {
        const wb = newWorkbook({ compressionLevel: 1 });
        const rows = 120000;
        if (global.gc) global.gc();
        const before = process.memoryUsage().heapUsed;
        await wb.addSheet(
            'Huge',
            ['id', 'label'],
            (function* () {
                for (let i = 0; i < rows; i++) yield [i, `row ${i}`];
            })()
        );
        const outPath = path.join(scratch(), 'huge.xlsx');
        const saved = await wb.save(outPath);
        const growth = process.memoryUsage().heapUsed - before;

        assert.strictEqual(saved.sheetCount, 1);
        assert.ok(saved.fileSize > 100000);
        assert.ok(growth < 100 * 1024 * 1024, `heap grew by ${Math.round(growth / 1e6)}MB`);
    });
});

// ---------------------------------------------------------------------------
// Options, temp directory ownership, cleanup
// ---------------------------------------------------------------------------

describe('options and temp directory', () => {
    test('a compression level of zero means no compression', async () => {
        const zero = newWorkbook({ compressionLevel: 0 });
        await zero.addSheet('S', ['a'], compressible(200, 'z'));
        const noCompression = (await zero.saveAsBuffer()).length;

        const high = newWorkbook({ compressionLevel: 9 });
        await high.addSheet('S', ['a'], compressible(200, 'z'));
        const compressed = (await high.saveAsBuffer()).length;

        assert.ok(
            noCompression > compressed * 2,
            `level 0 (${noCompression}B) should be far larger than level 9 (${compressed}B)`
        );
    });

    test('invalid constructor options are rejected', () => {
        assert.throws(() => new StreamingWorkbook(null), TypeError);
        assert.throws(() => new StreamingWorkbook([]), TypeError);
        assert.throws(() => new StreamingWorkbook(new Date()), TypeError);
        assert.throws(() => new StreamingWorkbook(/re/), TypeError);
        assert.throws(() => new StreamingWorkbook(new Map()), TypeError);
        assert.throws(() => new StreamingWorkbook(new Set()), TypeError);
        assert.throws(() => new StreamingWorkbook({ tempDir: 123 }), TypeError);
        assert.throws(() => new StreamingWorkbook({ tempDir: '   ' }), RangeError);
        assert.throws(() => new StreamingWorkbook({ cleanupOnSave: 'false' }), TypeError);
        assert.throws(() => new StreamingWorkbook({ cleanupOnSave: 1 }), TypeError);
        assert.throws(() => new StreamingWorkbook({ compressionLevel: null }), RangeError);
        assert.throws(() => new StreamingWorkbook({ compressionLevel: Symbol('x') }), RangeError);
        assert.throws(
            () => new StreamingWorkbook({ tempDir: scratch(), compressionLevel: 12 }),
            /12.*0.*9|0.*and.*9/
        );
        assert.throws(
            () => new StreamingWorkbook({ tempDir: scratch(), compressionLevel: -1 }),
            /-1/
        );
    });

    test('bad sheet options, headers or rows fail before creating any temp files', async () => {
        const tempDir = path.join(scratch(), 'no-orphans');
        const wb = new StreamingWorkbook({ tempDir });

        await assert.rejects(() => wb.addSheet('S', ['a'], [[1]], null), TypeError);
        await assert.rejects(() => wb.addSheet('S', ['a'], [[1]], new Date()), TypeError);
        await assert.rejects(() => wb.addSheet('S', ['a'], [[1]], new Map()), TypeError);
        await assert.rejects(() => wb.addSheet('S', ['a'], [[1]], { progressInterval: 0 }), RangeError);
        await assert.rejects(() => wb.addSheet('S', ['a'], [[1]], { progressInterval: null }), RangeError);
        await assert.rejects(() => wb.addSheet('S', ['a'], [[1]], { progressInterval: Symbol('x') }), RangeError);
        await assert.rejects(() => wb.addSheet('S', ['a'], [[1]], { onProgress: 'nope' }), TypeError);
        await assert.rejects(() => wb.addSheet('S', 'not-array', [[1]]), TypeError);
        await assert.rejects(() => wb.addSheet('S', ['a'], 123), TypeError);

        assert.strictEqual(fs.existsSync(tempDir), false, 'tempDir should not even be created on setup failure');
    });

    test('a caller-supplied empty temp directory survives saving', async () => {
        const tempDir = path.join(scratch(), 'mine');
        fs.mkdirSync(tempDir, { recursive: true });
        const wb = new StreamingWorkbook({ tempDir });
        await wb.addSheet('S', ['a'], [[1]]);
        await wb.saveAsBuffer();
        assert.ok(fs.existsSync(tempDir), 'library removed a directory it was given');
    });

    test('a caller-supplied temp directory with unrelated content survives untouched', async () => {
        const tempDir = path.join(scratch(), 'mine');
        fs.mkdirSync(tempDir, { recursive: true });
        const precious = path.join(tempDir, 'keep.txt');
        fs.writeFileSync(precious, 'do not delete');
        const wb = new StreamingWorkbook({ tempDir });
        await wb.addSheet('S', ['a'], [[1]]);
        await wb.saveAsBuffer();
        assert.ok(fs.existsSync(precious));
    });

    test('the default temp location is not inside the working directory', () => {
        const wb = new StreamingWorkbook();
        const cwd = path.resolve(process.cwd());
        const temp = path.resolve(wb.options.tempDir);
        assert.ok(!temp.startsWith(cwd + path.sep), `default temp dir is inside cwd: ${temp}`);
    });

    test('a library-created temp directory is removed when it ends up empty', async () => {
        const wb = new StreamingWorkbook();
        const tempDir = wb.options.tempDir;
        await wb.addSheet('S', ['a'], [[1]]);
        await wb.saveAsBuffer();
        assert.ok(!fs.existsSync(tempDir), 'library-created empty temp dir should be cleaned up');
    });

    test('temp file paths are reachable when cleanup is off', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('S', ['a'], [[1]]);
        await wb.saveAsBuffer();
        const files = wb.getTempFiles();
        assert.ok(files.length > 0, 'no temp file paths exposed');
        for (const f of files) {
            assert.ok(fs.existsSync(f), `${f} reported but does not exist`);
        }
    });
});

// ---------------------------------------------------------------------------
// Failure paths & deadlock freedom
// ---------------------------------------------------------------------------

describe('failure paths', () => {
    test('a failed add leaves no temp file behind', async () => {
        const tempDir = path.join(scratch(), 'tmp');
        const wb = new StreamingWorkbook({ tempDir });
        await assert.rejects(() =>
            wb.addSheet('S', ['a', 'b'], Array.from({ length: 500 }, (_, i) => (i === 400 ? [i, NaN] : [i, i])))
        );
        assert.deepStrictEqual(fs.readdirSync(tempDir), [], 'orphan temp file left behind');
    });

    test('a failed add records nothing', async () => {
        const wb = newWorkbook();
        await assert.rejects(() => wb.addSheet('Good', ['a'], [[1]]).then(() => wb.addSheet('Bad', ['a'], [[NaN]])));
        assert.deepStrictEqual(
            wb.getSheets().map((s) => s.name),
            ['Good']
        );
    });

    test('an iterator error rejects the add and records nothing', async () => {
        const wb = newWorkbook();
        await assert.rejects(
            () =>
                wb.addSheetFromIterator('S', ['a'], (async function* () {
                    yield [1];
                    throw new Error('source exploded');
                })()),
            /source exploded/
        );
        assert.deepStrictEqual(wb.getSheets(), []);
    });

    test('the iterator method rejects rather than hanging on a setup failure', async () => {
        const wb = newWorkbook();
        const result = await Promise.race([
            wb
                .addSheetFromIterator('S', ['a'], (async function* () {
                    yield [1];
                })(), { progressInterval: -1 })
                .then(() => 'resolved', (e) => `rejected: ${e.message}`),
            new Promise((r) => setTimeout(() => r('HUNG'), 2000)),
        ]);
        assert.notStrictEqual(result, 'HUNG', 'the promise never settled');
    });

    test('read-only tempDir rejects without deadlocking even past stream highWaterMark', async (t) => {
        if (process.platform === 'win32' || (typeof process.getuid === 'function' && process.getuid() === 0)) {
            t.skip('chmod 0o555 does not block writes for root or on Windows');
            return;
        }
        const roDir = path.join(scratch(), 'readonly');
        fs.mkdirSync(roDir, { recursive: true });
        fs.chmodSync(roDir, 0o555);
        try {
            const wb = new StreamingWorkbook({ tempDir: roDir });
            const bigRows = Array.from({ length: 5000 }, (_, i) => [i, 'x'.repeat(100)]);
            const outcome = await Promise.race([
                wb.addSheet('Fail', ['id', 'payload'], bigRows).then(
                    () => 'resolved',
                    (err) => ({ code: err.code, message: err.message })
                ),
                new Promise((r) => setTimeout(() => r('DEADLOCK'), 3000)),
            ]);
            assert.notStrictEqual(outcome, 'DEADLOCK', 'stream error caused backpressure deadlock');
            assert.notStrictEqual(outcome, 'resolved');
            assert.strictEqual(outcome.code, 'EACCES');
        } finally {
            fs.chmodSync(roDir, 0o755);
        }
    });
});

// ---------------------------------------------------------------------------
// Content types & ZIP64 & CRC32
// ---------------------------------------------------------------------------

describe('content types and ZIP64', () => {
    test('every part in the output has a declared content type', async () => {
        const wb = newWorkbook();
        await wb.addSheet('One', ['a'], [[1]]);
        await wb.addSheet('Two', ['a'], [[2]]);
        await assertValid(await wb.saveAsBuffer(), 'content types');
    });

    test('the output stays valid across sheet counts', async () => {
        for (const count of [1, 2, 12]) {
            const wb = newWorkbook();
            for (let i = 0; i < count; i++) await wb.addSheet(`S${i}`, ['a'], [[i]]);
            await assertValid(await wb.saveAsBuffer(), `${count} sheets`);
        }
    });

    test('the styles relationship does not collide with a sheet relationship', async () => {
        const wb = newWorkbook();
        for (let i = 0; i < 3; i++) await wb.addSheet(`S${i}`, ['a'], [[i]]);
        const archive = await readArchive(await wb.saveAsBuffer());
        const targets = [...archive.relationships.values()];
        assert.strictEqual(new Set(targets).size, targets.length, `collision: ${targets}`);
    });

    test('spacer rows between sections are clean self-closing empty rows without spans', async () => {
        const wb = newWorkbook();
        await wb.addSheetWithSections('S', [
            { title: 'A', headers: ['h'], rows: [[1]] },
            { title: 'B', headers: ['h'], rows: [[2]] },
            { title: 'C', headers: ['h'], rows: [[3]] },
        ]);
        const buffer = await wb.saveAsBuffer();
        await assertValid(buffer, 'section spacers');
        const archive = await readArchive(buffer);
        assert.ok(!/spans=/.test(archive.sheetData[0].xml));
    });

    test('JS CRC32 fallback matches native CRC32 across single and chunked inputs', () => {
        const payload = Buffer.from('xlsx-stream-workbook ZIP64 CRC32 verification payload 🚀', 'utf8');
        assert.strictEqual(crc32Js(payload), crc32(payload));
        const part1 = payload.subarray(0, 17);
        const part2 = payload.subarray(17);
        assert.strictEqual(crc32Js(part2, crc32Js(part1)), crc32(payload));
    });

    test('ZIP64 headers and EOCD64/Locator encode cleanly and round-trip through JSZip', async () => {
        const sample = {
            nameBuf: Buffer.from('xl/worksheets/sheet1.xml', 'utf8'),
            compressionMethod: 8,
            dosTime: 0,
            dosDate: 0x0021,
            crc32: 0x12345678,
            compressedSize: 0x1_0000_0005n,
            uncompressedSize: 0x2_0000_0009n,
            localHeaderOffset: 0x1_5000_0000n,
        };

        const lfh = buildLocalFileHeader(sample);
        assert.strictEqual(lfh.readUInt32LE(0), 0x04034b50);
        assert.strictEqual(lfh.readUInt16LE(4), 45);
        assert.strictEqual(lfh.readUInt32LE(18), 0xffffffff);
        assert.strictEqual(lfh.readUInt32LE(22), 0xffffffff);
        assert.strictEqual(lfh.readUInt16LE(28), 20);
        const lfhExtraOff = 30 + sample.nameBuf.length;
        assert.strictEqual(lfh.readUInt16LE(lfhExtraOff), 0x0001);
        assert.strictEqual(lfh.readUInt16LE(lfhExtraOff + 2), 16);
        assert.strictEqual(lfh.readBigUInt64LE(lfhExtraOff + 4), sample.uncompressedSize);
        assert.strictEqual(lfh.readBigUInt64LE(lfhExtraOff + 12), sample.compressedSize);

        const cdh = buildCentralDirectoryHeader(sample);
        assert.strictEqual(cdh.readUInt32LE(0), 0x02014b50);
        assert.strictEqual(cdh.readUInt16LE(6), 45);
        assert.strictEqual(cdh.readUInt32LE(20), 0xffffffff);
        assert.strictEqual(cdh.readUInt32LE(24), 0xffffffff);
        assert.strictEqual(cdh.readUInt32LE(42), 0xffffffff);
        const cdhExtraOff = 46 + sample.nameBuf.length;
        assert.strictEqual(cdh.readUInt16LE(cdhExtraOff), 0x0001);
        assert.strictEqual(cdh.readUInt16LE(cdhExtraOff + 2), 24);
        assert.strictEqual(cdh.readBigUInt64LE(cdhExtraOff + 4), sample.uncompressedSize);
        assert.strictEqual(cdh.readBigUInt64LE(cdhExtraOff + 12), sample.compressedSize);
        assert.strictEqual(cdh.readBigUInt64LE(cdhExtraOff + 20), sample.localHeaderOffset);

        const eocdBuf = buildEndOfCentralDirectory(70000, 0x1_0000_0000n, 0x2_0000_0000n);
        assert.strictEqual(eocdBuf.readUInt32LE(0), 0x06064b50);
        assert.strictEqual(eocdBuf.readBigUInt64LE(24), 70000n);
        assert.strictEqual(eocdBuf.readUInt32LE(56), 0x07064b50);
        assert.strictEqual(eocdBuf.readBigUInt64LE(56 + 8), 0x3_0000_0000n);
        assert.strictEqual(eocdBuf.readUInt32LE(76), 0x06054b50);
        assert.strictEqual(eocdBuf.readUInt16LE(76 + 8), 0xffff);
        assert.strictEqual(eocdBuf.readUInt32LE(76 + 12), 0xffffffff);
        assert.strictEqual(eocdBuf.readUInt32LE(76 + 16), 0xffffffff);

        // Build a real .xlsx buffer forcing ZIP64 structures via low threshold and verify JSZip reads it.
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('Zip64Sheet', ['K', 'V'], [['hello', 123], ['world', 456]]);
        const zip64Buf = await writeArchiveToBuffer(wb._orderedSheets(), 6, { limit32: 50n, limit16: 2 });
        assert.ok(zip64Buf.includes(Buffer.from([0x50, 0x4b, 0x06, 0x06])), 'ZIP64 EOCD signature missing');
        assert.ok(zip64Buf.includes(Buffer.from([0x50, 0x4b, 0x06, 0x07])), 'ZIP64 Locator signature missing');
        await assertValid(zip64Buf, 'ZIP64 round-trip');
        const parsed = await readArchive(zip64Buf);
        assert.strictEqual(parsed.sheetData[0].rows[1].A.text, 'hello');
        assert.strictEqual(parsed.sheetData[0].rows[2].B.raw, '456');
        await wb.cleanup();
    });
});

// ---------------------------------------------------------------------------
// Output shapes
// ---------------------------------------------------------------------------

describe('output shapes', () => {
    test('saving as a buffer and then to a file works when cleanup is off', async () => {
        const wb = newWorkbook({ cleanupOnSave: false });
        await wb.addSheet('S', ['a'], [[1]]);
        const buffer = await wb.saveAsBuffer();
        const file = await wb.save(path.join(scratch(), 'after-buffer.xlsx'));
        await assertValid(buffer, 'buffer');
        await assertValid(fs.readFileSync(file.filePath), 'file after buffer');
    });

    test('an empty workbook cannot be saved', async () => {
        const wb = newWorkbook();
        await assert.rejects(() => wb.save(path.join(scratch(), 'x.xlsx')), /No sheets/);
        await assert.rejects(() => wb.saveAsBuffer(), /No sheets/);
    });
});

// ---------------------------------------------------------------------------
// Published types & ESM interop
// ---------------------------------------------------------------------------

const repoRoot = path.join(__dirname, '..');
const consumerOut = path.join(repoRoot, 'types-out');
let cachedConsumer = null;

function emitConsumer() {
    if (cachedConsumer) return cachedConsumer;
    if (!roots.includes(consumerOut)) roots.push(consumerOut);
    fs.rmSync(consumerOut, { recursive: true, force: true });
    const tsc = path.join(path.dirname(require.resolve('typescript/package.json')), 'bin', 'tsc');
    execFileSync(
        process.execPath,
        [
            tsc,
            '-p', path.join(repoRoot, 'tsconfig.json'),
            '--noEmit', 'false',
            '--outDir', consumerOut,
            '--rootDir', path.join(repoRoot, 'types')
        ],
        { cwd: repoRoot, stdio: 'pipe' }
    );
    const consumerJs = path.join(consumerOut, 'consumer.js');
    delete require.cache[require.resolve(consumerJs)];
    cachedConsumer = require(consumerJs);
    return cachedConsumer;
}

describe('published types and ESM interop', () => {
    test('a default import resolves to the class, not the module object', () => {
        const consumer = emitConsumer();
        assert.strictEqual(typeof consumer.StreamingWorkbookDefault, 'function');
        assert.strictEqual(consumer.StreamingWorkbookDefault, consumer.StreamingWorkbook);
        assert.strictEqual(consumer.StreamingWorkbook, require('../index'));
    });

    test('every import style resolves to the same class', () => {
        const entry = require('../index');
        assert.strictEqual(typeof entry, 'function', 'module value should be the class');
        assert.strictEqual(entry.StreamingWorkbook, entry);
        assert.strictEqual(entry.default, entry);
        assert.strictEqual(entry.name, 'StreamingWorkbook');
    });

    test('native Node ESM (.mjs) resolves both default and named imports', () => {
        const mjsFile = path.join(scratch(), 'check-esm.mjs');
        const indexUrl = pathToFileURL(path.resolve(__dirname, '../index.js')).href;
        fs.writeFileSync(
            mjsFile,
            `import DefaultWB, { StreamingWorkbook } from ${JSON.stringify(indexUrl)};\n` +
            `if (typeof DefaultWB !== 'function') throw new Error('default import is not a function');\n` +
            `if (DefaultWB !== StreamingWorkbook) throw new Error('default !== named');\n` +
            `const wb = new StreamingWorkbook();\n` +
            `await wb.addSheet('ESM', ['a'], [[1]]);\n` +
            `const buf = await wb.saveAsBuffer();\n` +
            `if (!(buf instanceof Uint8Array) || buf.length === 0) throw new Error('empty buffer');\n`
        );
        execFileSync(process.execPath, [mjsFile], { stdio: 'pipe' });
    });

    test('the consumer runs end to end through the typed API', async () => {
        const consumer = emitConsumer();
        const dir = scratch();
        const result = await consumer.run(path.join(dir, 'tmp'), path.join(dir, 'consumer-out.xlsx'));

        assert.deepStrictEqual(
            result.sheets.map((s) => `${s.name}=${s.rowCount}`),
            ['Plain=2', 'Lazy=3', 'Headerless=2', 'Streamed=2', 'Report=3'],
            'rowCount is data rows only, for every add method'
        );
        assert.ok(result.bytes instanceof Uint8Array, 'saveAsBuffer must resolve without @types/node');
        assert.ok(result.size > 0);
        assert.strictEqual(result.files.length, 5, 'getTempFiles must reach every intermediate file');
        assert.strictEqual(result.altered, false, 'no consumer sheet name needed changing');
        assert.strictEqual(result.progressCalls, 2, 'SheetOptions progress callback fired cleanly');
        await assertValid(Buffer.from(result.bytes), 'typed consumer output');
    });
});
