'use strict';

/**
 * xlsx-stream-workbook
 * Zero-dependency streaming Excel workbook writer with multiple worksheets
 * and ZIP64 support.
 *
 * @author Khamidullo Khudoyberdiev
 * @license MIT
 */

const crypto = require('crypto');
const fsp = require('fs/promises');
const os = require('os');
const path = require('path');
const { threadId } = require('worker_threads');

const { writeArchiveToFile, writeArchiveToBuffer } = require('./archive');
const {
    writeTabular,
    writeSectioned,
    validateTabularArgs,
    validateSectionedArgs
} = require('./sheet-writer');

const RELEASE_MESSAGE =
    'The intermediate files for this workbook were released, so it can no longer be saved or ' +
    'extended. Build a new StreamingWorkbook, or pass cleanupOnSave: false and call cleanup() ' +
    'when you are finished.';

const MAX_SHEETS = 32767;
const SURROGATE_RE = /[\uD800-\uDFFF]/;

let instanceCounter = 0;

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

const stripLoneSurrogates = (str) => {
    if (!SURROGATE_RE.test(str)) return str;
    let out = '';
    for (let i = 0; i < str.length; i++) {
        const code = str.charCodeAt(i);
        if (code >= 0xd800 && code <= 0xdbff) {
            const next = i + 1 < str.length ? str.charCodeAt(i + 1) : 0;
            if (next >= 0xdc00 && next <= 0xdfff) {
                out += str[i] + str[i + 1];
                i++;
            }
        } else if (code < 0xdc00 || code > 0xdfff) {
            out += str[i];
        }
    }
    return out;
};

const truncateUtf16Safe = (str, maxLen) => {
    if (str.length <= maxLen) return str;
    if (maxLen <= 0) return '';
    let end = maxLen;
    const lastCode = str.charCodeAt(end - 1);
    if (lastCode >= 0xd800 && lastCode <= 0xdbff) {
        end -= 1;
    }
    return str.slice(0, end);
};

const fixEdgeApostrophes = (str) => {
    let out = str;
    if (out.startsWith("'")) out = `_${out.slice(1)}`;
    if (out.endsWith("'")) out = `${out.slice(0, -1)}_`;
    return out;
};

/**
 * Create Excel files with multiple sheets. Sheets are streamed to compressed
 * intermediate files as they are added, then streamed straight into the final
 * ZIP/ZIP64 package at save time with constant memory.
 */
class StreamingWorkbook {
    /**
     * @param {Object} [options]
     * @param {string} [options.tempDir] - Where intermediate files go. Defaults to a
     *   unique directory under the OS temp location. A directory supplied here is
     *   never removed by this library.
     * @param {boolean} [options.cleanupOnSave=true] - Release the intermediate
     *   files after a successful save. With this on, a workbook can only be saved once.
     * @param {number} [options.compressionLevel=6] - ZIP level 0-9, where 0 stores
     *   without compressing.
     * @throws {TypeError} if options is not a plain object or tempDir is not a string
     * @throws {RangeError} if compressionLevel is not an integer between 0 and 9 or tempDir is empty
     */
    constructor(options) {
        if (options !== undefined && !isPlainObject(options)) {
            throw new TypeError(`Invalid workbook options: expected a plain object, received ${describe(options)}`);
        }
        const opts = options === undefined ? {} : options;

        if (opts.tempDir !== undefined) {
            if (typeof opts.tempDir !== 'string') {
                throw new TypeError(`tempDir must be a non-empty string, received ${describe(opts.tempDir)}`);
            }
            if (opts.tempDir.trim().length === 0) {
                throw new RangeError('tempDir must be a non-empty string');
            }
        }

        if (opts.cleanupOnSave !== undefined && typeof opts.cleanupOnSave !== 'boolean') {
            throw new TypeError(`cleanupOnSave must be a boolean, received ${describe(opts.cleanupOnSave)}`);
        }

        const level = opts.compressionLevel === undefined ? 6 : opts.compressionLevel;
        if (!Number.isInteger(level) || level < 0 || level > 9) {
            throw new RangeError(`compressionLevel must be an integer between 0 and 9, received ${formatValue(level)}`);
        }

        this._instanceId = ++instanceCounter;
        this._tag = `${process.pid}-${threadId}-${this._instanceId}-${crypto.randomBytes(4).toString('hex')}`;
        this._ownsTempDir = opts.tempDir === undefined;

        this.options = {
            tempDir: opts.tempDir ?? path.join(os.tmpdir(), `xlsx-stream-workbook-${this._tag}`),
            cleanupOnSave: opts.cleanupOnSave ?? true,
            compressionLevel: level
        };

        this._sheetCounter = 0;
        this._initialised = false;
        this._inFlightAdds = 0;
        this._saving = false;
        this._released = false;
        this._releasePromise = null;
        this._usedNames = new Set();
        this._slots = [];
        this.tempFiles = [];
    }

    get sheets() {
        return this._orderedSheets();
    }

    /**
     * @param {string} sheetName
     * @param {Array|null} headers
     * @param {Iterable<Array>|AsyncIterable<Array>} rows
     * @param {Object} [options]
     */
    addSheet(sheetName, headers, rows, options) {
        return this._addSheet('tabular', sheetName, headers, rows, options);
    }

    /**
     * Write several titled sections into one sheet, stacked vertically. `rowCount`
     * reports data rows only, not titles, headers or the spacers between sections.
     */
    addSheetWithSections(sheetName, sections, options) {
        return this._addSheet('sections', sheetName, null, sections, options);
    }

    /**
     * Write rows from an iterable or async iterable.
     */
    addSheetFromIterator(sheetName, headers, rowIterator, options) {
        return this._addSheet('tabular', sheetName, headers, rowIterator, options);
    }

    /** Missing parent directories are created. Writes atomically via a sibling temp file. */
    async save(outputPath) {
        const sheets = this._assertCanSave();
        if (typeof outputPath !== 'string') {
            throw new TypeError(`outputPath must be a non-empty string, received ${describe(outputPath)}`);
        }
        if (outputPath.trim().length === 0) {
            throw new RangeError('outputPath must be a non-empty string');
        }

        this._saving = true;
        let absolutePath;
        let bytesWritten;
        try {
            absolutePath = path.resolve(outputPath);
            await fsp.mkdir(path.dirname(absolutePath), { recursive: true });
            ({ bytesWritten } = await writeArchiveToFile(
                sheets,
                absolutePath,
                this.options.compressionLevel
            ));
            if (this.options.cleanupOnSave) {
                await this._releaseFiles();
            }
        } finally {
            this._saving = false;
        }

        return {
            filePath: absolutePath,
            fileSize: bytesWritten,
            sheetCount: sheets.length
        };
    }

    async saveAsBuffer() {
        const sheets = this._assertCanSave();

        this._saving = true;
        try {
            const buffer = await writeArchiveToBuffer(sheets, this.options.compressionLevel);
            if (this.options.cleanupOnSave) {
                await this._releaseFiles();
            }
            return buffer;
        } finally {
            this._saving = false;
        }
    }

    /** `rowCount` is data rows, so counts are comparable across the add methods. */
    getSheets() {
        return this._orderedSheets().map((sheet) => ({ name: sheet.name, rowCount: sheet.rowCount }));
    }

    /**
     * The intermediate files this workbook created. Reach for this when
     * `cleanupOnSave` is false; the caller owns their lifetime once returned.
     */
    getTempFiles() {
        return [...this.tempFiles];
    }

    /** Releases the intermediate files. The workbook cannot be saved or extended afterwards. */
    async cleanup() {
        if (this._saving) {
            throw new Error('Cannot cleanup while a save is in progress');
        }
        if (this._inFlightAdds > 0) {
            throw new Error('Cannot cleanup while sheets are still being added');
        }
        if (this._releasePromise) {
            return this._releasePromise;
        }
        if (this._released) return;
        return this._releaseFiles();
    }

    async _addSheet(kind, sheetName, headers, payload, options) {
        if (this._released) throw new Error(RELEASE_MESSAGE);
        if (this._saving) throw new Error('Cannot add a sheet while the workbook is being saved');
        if (this._usedNames.size >= MAX_SHEETS) {
            throw new RangeError(`Workbook exceeds maximum of ${MAX_SHEETS} sheets`);
        }

        const { name, changed } = this._resolveSheetName(sheetName);
        if (kind === 'sections') {
            validateSectionedArgs(name, payload, options);
        } else {
            validateTabularArgs(name, headers, payload, options);
        }

        // Everything up to the first await stays synchronous so parallel adds reserve
        // their slot in call order and lifecycle guards observe in-flight work immediately.
        const tempFilePath = this._nextTempPath();
        const slot = { sheet: null };
        this._slots.push(slot);
        this._usedNames.add(name.toLowerCase());
        this._inFlightAdds++;

        const startTime = Date.now();
        let meta;
        try {
            await this._init();
            meta = kind === 'sections'
                ? await writeSectioned(tempFilePath, name, payload, options, this.options.compressionLevel)
                : await writeTabular(tempFilePath, name, headers, payload, options, this.options.compressionLevel);
        } catch (err) {
            const idx = this._slots.indexOf(slot);
            if (idx !== -1) this._slots.splice(idx, 1);
            this._usedNames.delete(name.toLowerCase());
            await this._discardTempFile(tempFilePath);
            throw err;
        } finally {
            this._inFlightAdds--;
        }

        slot.sheet = { name, filePath: tempFilePath, ...meta };
        this.tempFiles.push(tempFilePath);

        return {
            rowCount: meta.rowCount,
            duration: Date.now() - startTime,
            name,
            nameChanged: changed
        };
    }

    _orderedSheets() {
        const result = [];
        for (let i = 0; i < this._slots.length; i++) {
            if (this._slots[i].sheet) result.push(this._slots[i].sheet);
        }
        return result;
    }

    _assertCanSave() {
        if (this._released) throw new Error(RELEASE_MESSAGE);
        if (this._saving) throw new Error('A save is already in progress for this workbook');
        if (this._inFlightAdds > 0) throw new Error('Cannot save while sheets are still being added');
        const sheets = this._orderedSheets();
        if (sheets.length === 0) throw new Error('No sheets added to workbook');
        return sheets;
    }

    async _init() {
        if (!this._initialised) {
            await fsp.mkdir(this.options.tempDir, { recursive: true });
            this._initialised = true;
        }
    }

    _nextTempPath() {
        return path.join(this.options.tempDir, `sheet_${this._tag}_${this._sheetCounter++}.bin`);
    }

    _resolveSheetName(name) {
        let raw;
        if (name == null) {
            raw = '';
        } else if (typeof name === 'string') {
            raw = name;
        } else if (typeof name === 'symbol') {
            throw new TypeError('Invalid sheet name: a symbol cannot be converted to a string');
        } else {
            try {
                raw = String(name);
            } catch {
                throw new TypeError(`Invalid sheet name: ${describe(name)} cannot be converted to a string`);
            }
        }

        const normalised = this._sanitizeSheetName(raw);
        const changed = typeof name !== 'string' || normalised !== raw;

        if (!this._usedNames.has(normalised.toLowerCase())) {
            return { name: normalised, changed };
        }

        for (let suffix = 2; ; suffix++) {
            const tail = `_${suffix}`;
            const prefix = truncateUtf16Safe(normalised, 31 - tail.length);
            const candidate = fixEdgeApostrophes(`${prefix}${tail}`);
            if (!this._usedNames.has(candidate.toLowerCase())) {
                return { name: candidate, changed: true };
            }
        }
    }

    _sanitizeSheetName(raw) {
        let safe = stripLoneSurrogates(raw)
            .replace(/[\u0000-\u001f\u007f\uFFFE\uFFFF]/g, '')
            .replace(/[\\\/?*:[\]]/g, '_')
            .trim();

        safe = fixEdgeApostrophes(safe);
        safe = truncateUtf16Safe(safe, 31);
        safe = fixEdgeApostrophes(safe);

        if (!safe) safe = 'Sheet';
        if (safe.toLowerCase() === 'history') safe = 'History_';

        return safe;
    }

    async _discardTempFile(filePath) {
        try {
            await fsp.unlink(filePath);
        } catch {
            // The file may never have been created; nothing to remove.
        }
    }

    _releaseFiles() {
        if (this._releasePromise) return this._releasePromise;

        // Mark released synchronously before awaiting unlink so no concurrent call
        // can sneak in while files are being removed.
        this._released = true;
        const files = this.tempFiles;
        this.tempFiles = [];

        this._releasePromise = (async () => {
            for (const filePath of files) {
                try {
                    await fsp.unlink(filePath);
                } catch {
                    // A locked or already-removed file must not mask cleanup.
                }
            }

            if (!this._ownsTempDir) return;
            try {
                if ((await fsp.readdir(this.options.tempDir)).length === 0) {
                    await fsp.rmdir(this.options.tempDir);
                }
            } catch {
                // Already gone, or never created.
            }
        })();

        return this._releasePromise;
    }
}

module.exports = StreamingWorkbook;
