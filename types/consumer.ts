/**
 * Sample consumer for the published type definitions.
 *
 * This file is compiled by `npm run typecheck` but never shipped. It exists so
 * that a declaration narrowing what the implementation accepts fails the build
 * instead of reaching a consumer, and so the emitted JavaScript can prove that
 * both import styles resolve to the class at runtime rather than only in types.
 *
 * It deliberately imports nothing from Node, so the project needs no
 * `@types/node` to check its own public surface.
 */

import StreamingWorkbookDefault, { StreamingWorkbook } from '../index';
import type {
    AddSheetResult,
    CellValue,
    SaveResult,
    Section,
    SheetInfo,
    SheetOptions,
    WorkbookOptions
} from '../index';

function* rows(): Generator<readonly CellValue[]> {
    for (let i = 0; i < 3; i++) {
        yield [i, `row ${i}`, i % 2 === 0, new Date(Date.UTC(2025, 0, i + 1)), null, undefined];
    }
}

async function* streamed(): AsyncGenerator<readonly number[]> {
    for (let i = 0; i < 2; i++) yield [i];
}

export async function run(
    tempDir: string,
    outPath: string
): Promise<{
    sheets: SheetInfo[];
    files: string[];
    size: number;
    bytes: Uint8Array;
    altered: boolean;
    progressCalls: number;
}> {
    const options: WorkbookOptions = {
        tempDir,
        cleanupOnSave: false,
        compressionLevel: 6
    };

    let progressCalls = 0;
    const sheetOptions: SheetOptions = {
        progressInterval: 2,
        onProgress: (_completed: number, _total?: number) => {
            progressCalls++;
        }
    };

    const workbook = new StreamingWorkbook(options);

    const readonlyHeaders: readonly CellValue[] = ['id', 'active', 'created'] as const;
    const readonlyRows: readonly (readonly CellValue[])[] = [
        [1, true, new Date(Date.UTC(2025, 0, 1))],
        [2, false, null]
    ] as const;

    const plain: AddSheetResult = await workbook.addSheet('Plain', readonlyHeaders, readonlyRows, sheetOptions);
    const lazy: AddSheetResult = await workbook.addSheet('Lazy', ['id', 'label', 'flag', 'when'], rows());
    const headerlessAsync: AddSheetResult = await workbook.addSheet('Headerless', null, streamed());
    const iterated: AddSheetResult = await workbook.addSheetFromIterator('Streamed', ['id'], streamed(), sheetOptions);

    const sections: readonly Section[] = [
        { title: 'First', headers: ['h'], rows: [[1]] },
        { title: 0, headers: ['h'], rows: [[2]] },
        { rows: [[3]] }
    ] as const;
    const sectioned: AddSheetResult = await workbook.addSheetWithSections('Report', sections);

    const results: AddSheetResult[] = [plain, lazy, headerlessAsync, iterated, sectioned];
    const altered: boolean = results.some((result) => result.nameChanged);

    const sheets: SheetInfo[] = workbook.getSheets();
    const files: string[] = workbook.getTempFiles();

    const bytes: Uint8Array = await workbook.saveAsBuffer();
    const saved: SaveResult = await workbook.save(outPath);

    await workbook.cleanup();

    return { sheets, files, size: saved.fileSize, bytes, altered, progressCalls };
}

export { StreamingWorkbook, StreamingWorkbookDefault };
