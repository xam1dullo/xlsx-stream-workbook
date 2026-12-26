'use strict';

/**
 * Streams one worksheet's OOXML directly through raw DEFLATE (or uncompressed)
 * into an intermediate file while computing its exact CRC32 and byte sizes.
 */

const fs = require('fs');
const zlib = require('zlib');

const PROGRESS_INTERVAL = 1000;
const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const MAX_STRING_LENGTH = 32767;
const FLUSH_THRESHOLD = 32768;
const EXCEL_EPOCH_OFFSET = 25569;
const EXCEL_MAX_SERIAL = 2958466;
const MS_PER_DAY = 86400000;

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const SHEET_OPEN =
    `${XML_HEADER}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`;
const SHEET_CLOSE = '</sheetData></worksheet>';

const SURROGATE_RE = /[\uD800-\uDFFF]/;
const XSTRING_LITERAL_RE = /_x(?=[0-9A-Fa-f]{4}(?:_|[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]))/g;
const XML_ILLEGAL_RE = /[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]/g;
const XML_TEXT_ESCAPE_RE = /[&<>]/g;
const PRESERVE_SPACE_RE = /^\s|\s$|[\r\n\t]/;

const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
        let c = i;
        for (let bit = 0; bit < 8; bit++) {
            c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
        }
        table[i] = c >>> 0;
    }
    return table;
})();

const crc32Js = (buf, previous = 0) => {
    let crc = (previous ^ 0xffffffff) >>> 0;
    for (let i = 0; i < buf.length; i++) {
        crc = CRC_TABLE[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
};

const crc32 = typeof zlib.crc32 === 'function'
    ? (buf, previous = 0) => zlib.crc32(buf, previous) >>> 0
    : crc32Js;

const computeColumnName = (index) => {
    let name = '';
    let n = index + 1;
    while (n > 0) {
        const remainder = (n - 1) % 26;
        name = String.fromCharCode(65 + remainder) + name;
        n = Math.floor((n - 1) / 26);
    }
    return name;
};

const COLUMN_CACHE = Array.from({ length: 256 }, (_, i) => computeColumnName(i));
const columnName = (index) => (index < COLUMN_CACHE.length ? COLUMN_CACHE[index] : computeColumnName(index));

const describe = (value) => {
    if (value === null) return 'null';
    if (value === undefined) return 'undefined';
    if (Array.isArray(value)) return 'an array';
    if (typeof value === 'object') return 'an object';
    return `a ${typeof value}`;
};

const isPlainObject = (value) => {
    if (value === null || typeof value !== 'object') return false;
    const proto = Object.getPrototypeOf(value);
    return proto === Object.prototype || proto === null;
};

const formatValue = (value) => {
    if (typeof value === 'symbol') return value.toString();
    try {
        return String(value);
    } catch {
        return Object.prototype.toString.call(value);
    }
};

const hasLoneSurrogate = (str) => {
    for (let i = 0; i < str.length; i++) {
        const code = str.charCodeAt(i);
        if (code >= 0xd800 && code <= 0xdbff) {
            const next = i + 1 < str.length ? str.charCodeAt(i + 1) : 0;
            if (next < 0xdc00 || next > 0xdfff) return true;
            i++;
        } else if (code >= 0xdc00 && code <= 0xdfff) {
            return true;
        }
    }
    return false;
};

const escapeXstring = (str) =>
    str
        .replace(XSTRING_LITERAL_RE, '_x005F_x')
        .replace(XML_ILLEGAL_RE, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);

const encodeXstring = (str) =>
    escapeXstring(str).replace(XML_TEXT_ESCAPE_RE, (ch) => (ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : '&gt;'));

const serializeCell = (value, sheetName, rowNumber, colIndex) => {
    if (value === null || value === undefined) return '';

    const col = columnName(colIndex);
    const ref = `${col}${rowNumber}`;
    const type = typeof value;

    if (type === 'string') {
        if (value.length > MAX_STRING_LENGTH) {
            throw new RangeError(
                `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
                `string length ${value.length} exceeds Excel limit of ${MAX_STRING_LENGTH}`
            );
        }
        if (SURROGATE_RE.test(value) && hasLoneSurrogate(value)) {
            throw new TypeError(
                `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
                'unpaired UTF-16 surrogate cannot be written to an Excel file'
            );
        }
        const escaped = encodeXstring(value);
        const spaceAttr = PRESERVE_SPACE_RE.test(value) ? ' xml:space="preserve"' : '';
        return `<c r="${ref}" t="inlineStr"><is><t${spaceAttr}>${escaped}</t></is></c>`;
    }

    if (type === 'number') {
        if (!Number.isFinite(value)) {
            throw new TypeError(
                `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
                `${value} cannot be written to an Excel file`
            );
        }
        const n = value === 0 ? 0 : value;
        return `<c r="${ref}" t="n"><v>${n}</v></c>`;
    }

    if (type === 'boolean') {
        return `<c r="${ref}" t="b"><v>${value ? 1 : 0}</v></c>`;
    }

    if (value instanceof Date || Object.prototype.toString.call(value) === '[object Date]') {
        let ts;
        try {
            ts = Date.prototype.getTime.call(value);
        } catch {
            throw new TypeError(
                `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
                'a Date-like object cannot be written to an Excel file'
            );
        }
        if (!Number.isFinite(ts)) {
            throw new TypeError(
                `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
                'Invalid Date cannot be written to an Excel file'
            );
        }
        let serial = ts / MS_PER_DAY + EXCEL_EPOCH_OFFSET;
        if (serial < 61) serial -= 1;
        if (serial < 1) {
            throw new RangeError(
                `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
                'dates before 1900-01-01 cannot be written to an Excel file'
            );
        }
        if (serial >= EXCEL_MAX_SERIAL) {
            throw new RangeError(
                `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
                'dates after 9999-12-31 cannot be written to an Excel file'
            );
        }
        return `<c r="${ref}" t="n" s="1"><v>${serial}</v></c>`;
    }

    throw new TypeError(
        `Invalid value at sheet "${sheetName}", row ${rowNumber}, column ${col}: ` +
        `a ${type} cannot be written to an Excel file`
    );
};

const serializeRow = (row, sheetName, rowNumber) => {
    if (rowNumber > MAX_ROWS) {
        throw new RangeError(`Sheet "${sheetName}" exceeds Excel limit of ${MAX_ROWS} rows`);
    }
    if (!Array.isArray(row)) {
        throw new TypeError(
            `Invalid row ${rowNumber} in sheet "${sheetName}": expected an array, received ${describe(row)}`
        );
    }
    if (row.length > MAX_COLS) {
        throw new RangeError(
            `Invalid row ${rowNumber} in sheet "${sheetName}": column count ${row.length} exceeds Excel limit of ${MAX_COLS}`
        );
    }

    let cells = '';
    for (let i = 0; i < row.length; i++) {
        cells += serializeCell(row[i], sheetName, rowNumber, i);
    }
    return cells.length === 0 ? `<row r="${rowNumber}"/>` : `<row r="${rowNumber}">${cells}</row>`;
};

const serializeEmptyRow = (sheetName, rowNumber) => {
    if (rowNumber > MAX_ROWS) {
        throw new RangeError(`Sheet "${sheetName}" exceeds Excel limit of ${MAX_ROWS} rows`);
    }
    return `<row r="${rowNumber}"/>`;
};

const validateOptions = (options) => {
    if (options === undefined) {
        return { interval: PROGRESS_INTERVAL, onProgress: undefined };
    }
    if (!isPlainObject(options)) {
        throw new TypeError(`Invalid sheet options: expected a plain object, received ${describe(options)}`);
    }
    const interval = options.progressInterval === undefined ? PROGRESS_INTERVAL : options.progressInterval;
    if (!Number.isInteger(interval) || interval < 1) {
        throw new RangeError(
            `progressInterval must be a positive integer, received ${formatValue(options.progressInterval)}`
        );
    }
    const onProgress = options.onProgress;
    if (onProgress !== undefined && typeof onProgress !== 'function') {
        throw new TypeError(`onProgress must be a function, received ${describe(onProgress)}`);
    }
    return { interval, onProgress };
};

const validateTabularArgs = (sheetName, headers, rows, options) => {
    const validatedOptions = validateOptions(options);
    if (headers !== null && !Array.isArray(headers)) {
        throw new TypeError(
            `Invalid headers for sheet "${sheetName}": expected an array or null, received ${describe(headers)}`
        );
    }
    const isIterable =
        rows !== null &&
        (typeof rows === 'object' || typeof rows === 'function') &&
        (typeof rows[Symbol.asyncIterator] === 'function' || typeof rows[Symbol.iterator] === 'function');
    if (!isIterable) {
        throw new TypeError(
            `Invalid rows for sheet "${sheetName}": expected an iterable or async iterable, received ${describe(rows)}`
        );
    }
    return validatedOptions;
};

const validateSectionedArgs = (sheetName, sections, options) => {
    const validatedOptions = validateOptions(options);
    if (!Array.isArray(sections)) {
        throw new TypeError(
            `Invalid sections for sheet "${sheetName}": expected an array, received ${describe(sections)}`
        );
    }
    let total = 0;
    for (let i = 0; i < sections.length; i++) {
        const at = `section ${i + 1} of sheet "${sheetName}"`;
        const section = sections[i];
        if (!(i in sections) || !section || typeof section !== 'object' || Array.isArray(section)) {
            throw new TypeError(`Invalid ${at}: expected an object, received ${describe(section)}`);
        }
        for (const field of ['headers', 'rows']) {
            if (section[field] !== undefined && !Array.isArray(section[field])) {
                throw new TypeError(
                    `Invalid ${field} in ${at}: expected an array, received ${describe(section[field])}`
                );
            }
        }
        if (section.rows) total += section.rows.length;
    }
    return { ...validatedOptions, total };
};

const createSheetSink = (filePath, compressionLevel) => {
    const method = compressionLevel === 0 ? 0 : 8;
    const writeStream = fs.createWriteStream(filePath);
    const deflate = method === 8 ? zlib.createDeflateRaw({ level: compressionLevel }) : null;
    const input = deflate || writeStream;

    let crc = 0;
    let uncompressedSize = 0n;
    let compressedSize = 0n;
    let streamError = null;
    let closed = false;
    let finished = false;
    let drainWaiter = null;

    const wakeDrain = (err) => {
        if (!drainWaiter) return;
        const waiter = drainWaiter;
        drainWaiter = null;
        if (err) waiter.reject(err);
        else waiter.resolve();
    };

    let resolveFinish;
    let rejectFinish;
    const finishPromise = new Promise((resolve, reject) => {
        resolveFinish = resolve;
        rejectFinish = reject;
    });
    finishPromise.catch(() => {});

    const closePromise = new Promise((resolve) => {
        writeStream.once('close', () => {
            closed = true;
            resolve();
        });
    });

    const onError = (err) => {
        if (!streamError) streamError = err;
        if (deflate && !deflate.destroyed) deflate.destroy();
        if (!writeStream.destroyed) writeStream.destroy();
        wakeDrain(streamError);
        rejectFinish(streamError);
    };

    writeStream.on('error', onError);
    writeStream.on('finish', () => {
        finished = true;
        resolveFinish();
    });
    writeStream.on('close', () => {
        if (!finished && !streamError) {
            onError(new Error('Output stream closed prematurely'));
        }
    });

    if (deflate) {
        deflate.on('error', onError);
        deflate.on('close', () => {
            if (!deflate.readableEnded && !streamError) {
                onError(new Error('Compression stream closed prematurely'));
            }
        });
        deflate.pipe(writeStream);
        deflate.on('data', (chunk) => {
            compressedSize += BigInt(chunk.length);
        });
    }

    input.on('drain', () => wakeDrain(null));

    let pending = '';

    const flushBuffer = async () => {
        if (streamError) throw streamError;
        if (pending.length === 0) return;

        const buf = Buffer.from(pending, 'utf8');
        pending = '';
        crc = crc32(buf, crc);
        uncompressedSize += BigInt(buf.length);
        if (method === 0) compressedSize += BigInt(buf.length);

        if (!input.write(buf)) {
            if (streamError) throw streamError;
            await new Promise((resolve, reject) => {
                if (streamError) return reject(streamError);
                if (closed && !finished) return reject(new Error('Output stream closed prematurely'));
                drainWaiter = { resolve, reject };
            });
        }
    };

    const push = async (xml) => {
        if (streamError) throw streamError;
        pending += xml;
        if (pending.length >= FLUSH_THRESHOLD) {
            await flushBuffer();
        }
    };

    const end = async () => {
        await flushBuffer();
        if (streamError) throw streamError;
        input.end();
        await finishPromise;
        await closePromise;
        if (streamError) throw streamError;
        return {
            crc32: crc >>> 0,
            uncompressedSize,
            compressedSize,
            compressionMethod: method
        };
    };

    const abort = async () => {
        if (deflate && !deflate.destroyed) deflate.destroy();
        if (!writeStream.destroyed) writeStream.destroy();
        if (!closed) await closePromise;
    };

    return { push, end, abort };
};

const reportProgress = (state, final = false) => {
    const { onProgress, interval, total } = state;
    if (!onProgress || state.rowCount === 0) return;
    if (state.rowCount === state.reported) return;

    const onBoundary = state.rowCount % interval === 0;
    if (onBoundary || final) {
        state.reported = state.rowCount;
        if (total !== undefined) onProgress(state.rowCount, total);
        else onProgress(state.rowCount);
    }
};

const writeTabular = async (filePath, sheetName, headers, rows, options, compressionLevel = 6) => {
    const { interval, onProgress } = validateTabularArgs(sheetName, headers, rows, options);
    const total = Array.isArray(rows) ? rows.length : undefined;
    const state = { rowNumber: 0, rowCount: 0, reported: 0, total, interval, onProgress };
    const sink = createSheetSink(filePath, compressionLevel);

    try {
        await sink.push(SHEET_OPEN);

        if (headers !== null && headers.length > 0) {
            const rowNumber = state.rowNumber + 1;
            await sink.push(serializeRow(headers, sheetName, rowNumber));
            state.rowNumber = rowNumber;
        }

        for await (const row of rows) {
            const rowNumber = state.rowNumber + 1;
            await sink.push(serializeRow(row, sheetName, rowNumber));
            state.rowNumber = rowNumber;
            state.rowCount++;
            reportProgress(state);
        }

        reportProgress(state, true);
        await sink.push(SHEET_CLOSE);
        const stats = await sink.end();
        return { rowCount: state.rowCount, ...stats };
    } catch (err) {
        await sink.abort();
        throw err;
    }
};

const writeSectioned = async (filePath, sheetName, sections, options, compressionLevel = 6) => {
    const { interval, onProgress, total } = validateSectionedArgs(sheetName, sections, options);
    const state = { rowNumber: 0, rowCount: 0, reported: 0, total, interval, onProgress };
    const sink = createSheetSink(filePath, compressionLevel);

    try {
        await sink.push(SHEET_OPEN);

        for (let index = 0; index < sections.length; index++) {
            const section = sections[index];
            const title = section.title === undefined ? `Section ${index + 1}` : section.title;

            let rowNumber = state.rowNumber + 1;
            await sink.push(serializeRow([title], sheetName, rowNumber));
            state.rowNumber = rowNumber;

            if (section.headers !== undefined && section.headers.length > 0) {
                rowNumber = state.rowNumber + 1;
                await sink.push(serializeRow(section.headers, sheetName, rowNumber));
                state.rowNumber = rowNumber;
            }

            const sectionRows = section.rows || [];
            for (let r = 0; r < sectionRows.length; r++) {
                rowNumber = state.rowNumber + 1;
                await sink.push(serializeRow(sectionRows[r], sheetName, rowNumber));
                state.rowNumber = rowNumber;
                state.rowCount++;
                reportProgress(state);
            }

            if (index < sections.length - 1) {
                rowNumber = state.rowNumber + 1;
                await sink.push(serializeEmptyRow(sheetName, rowNumber));
                state.rowNumber = rowNumber;

                rowNumber = state.rowNumber + 1;
                await sink.push(serializeEmptyRow(sheetName, rowNumber));
                state.rowNumber = rowNumber;
            }
        }

        reportProgress(state, true);
        await sink.push(SHEET_CLOSE);
        const stats = await sink.end();
        return { rowCount: state.rowCount, ...stats };
    } catch (err) {
        await sink.abort();
        throw err;
    }
};

module.exports = {
    writeTabular,
    writeSectioned,
    validateTabularArgs,
    validateSectionedArgs,
    escapeXstring,
    crc32,
    crc32Js
};
