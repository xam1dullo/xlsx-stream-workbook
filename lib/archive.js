'use strict';

/**
 * Zero-dependency streaming OOXML + ZIP/ZIP64 archiver.
 *
 * Package XML parts are generated on the fly and each pre-compressed worksheet
 * file is copied straight from disk into the ZIP stream without decompressing
 * or buffering the workbook in memory.
 */

const crypto = require('crypto');
const fs = require('fs');
const fsp = require('fs/promises');
const path = require('path');
const zlib = require('zlib');

const { crc32, escapeXstring } = require('./sheet-writer');

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const CONTENT_TYPE_WORKBOOK =
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const CONTENT_TYPE_STYLES =
    'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const CONTENT_TYPE_WORKSHEET =
    'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';

const REL_OFFICE_DOC =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const REL_WORKSHEET =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const REL_STYLES =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';

const SIG_LFH = 0x04034b50;
const SIG_CDH = 0x02014b50;
const SIG_EOCD64 = 0x06064b50;
const SIG_EOCD64_LOCATOR = 0x07064b50;
const SIG_EOCD = 0x06054b50;

const GPBF_UTF8 = 0x0800;
const ZIP64_EXTRA_ID = 0x0001;
const DEFAULT_LIMIT_32 = 0xffffffffn;
const DEFAULT_LIMIT_16 = 0xffff;
const STREAM_CHUNK_SIZE = 65536;

const STYLES_XML =
    `${XML_HEADER}\n` +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>\n' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>\n' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>\n' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>\n' +
    '<cellXfs count="2">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '</cellXfs>\n' +
    '</styleSheet>';

const ROOT_RELS_XML =
    `${XML_HEADER}\n` +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n' +
    `<Relationship Id="rId1" Type="${REL_OFFICE_DOC}" Target="xl/workbook.xml"/>\n` +
    '</Relationships>';

const escapeXml = (str) =>
    String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');

const buildPackageXmlParts = (sheets) => {
    const sheetEntries = [];
    const relEntries = [];
    const overrides = [
        ['/xl/workbook.xml', CONTENT_TYPE_WORKBOOK],
        ['/xl/styles.xml', CONTENT_TYPE_STYLES]
    ];

    for (let i = 0; i < sheets.length; i++) {
        const sheetId = i + 1;
        const fileName = `sheet${sheetId}.xml`;
        sheetEntries.push(
            `<sheet name="${escapeXml(escapeXstring(sheets[i].name))}" sheetId="${sheetId}" r:id="rId${sheetId}"/>`
        );
        relEntries.push(
            `<Relationship Id="rId${sheetId}" Type="${REL_WORKSHEET}" Target="worksheets/${fileName}"/>`
        );
        overrides.push([`/xl/worksheets/${fileName}`, CONTENT_TYPE_WORKSHEET]);
    }

    const stylesRelId = `rId${sheets.length + 1}`;
    const contentTypesXml =
        `${XML_HEADER}\n` +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n' +
        overrides
            .map(([part, type]) => `<Override PartName="${escapeXml(part)}" ContentType="${type}"/>`)
            .join('\n') +
        '\n</Types>';

    const workbookXml =
        `${XML_HEADER}\n` +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n' +
        `<sheets>${sheetEntries.join('')}</sheets>\n` +
        '</workbook>';

    const workbookRelsXml =
        `${XML_HEADER}\n` +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n' +
        `${relEntries.join('\n')}\n` +
        `<Relationship Id="${stylesRelId}" Type="${REL_STYLES}" Target="styles.xml"/>\n` +
        '</Relationships>';

    return [
        ['[Content_Types].xml', contentTypesXml],
        ['_rels/.rels', ROOT_RELS_XML],
        ['xl/workbook.xml', workbookXml],
        ['xl/_rels/workbook.xml.rels', workbookRelsXml],
        ['xl/styles.xml', STYLES_XML]
    ];
};

const dosDateTime = (date = new Date()) => {
    const year = Math.min(2107, Math.max(1980, date.getFullYear()));
    const month = date.getMonth() + 1;
    const day = date.getDate();
    const hours = date.getHours();
    const minutes = date.getMinutes();
    const seconds = Math.floor(date.getSeconds() / 2);

    return {
        dosTime: (hours << 11) | (minutes << 5) | seconds,
        dosDate: ((year - 1980) << 9) | (month << 5) | day
    };
};

const buildLocalFileHeader = (entry, limit32 = DEFAULT_LIMIT_32) => {
    const needsZip64Size = entry.uncompressedSize >= limit32 || entry.compressedSize >= limit32;
    const versionNeeded = needsZip64Size ? 45 : 20;
    const extraLen = needsZip64Size ? 20 : 0;
    const buf = Buffer.allocUnsafe(30 + entry.nameBuf.length + extraLen);

    buf.writeUInt32LE(SIG_LFH, 0);
    buf.writeUInt16LE(versionNeeded, 4);
    buf.writeUInt16LE(GPBF_UTF8, 6);
    buf.writeUInt16LE(entry.compressionMethod, 8);
    buf.writeUInt16LE(entry.dosTime, 10);
    buf.writeUInt16LE(entry.dosDate, 12);
    buf.writeUInt32LE(entry.crc32 >>> 0, 14);
    buf.writeUInt32LE(needsZip64Size ? 0xffffffff : Number(entry.compressedSize), 18);
    buf.writeUInt32LE(needsZip64Size ? 0xffffffff : Number(entry.uncompressedSize), 22);
    buf.writeUInt16LE(entry.nameBuf.length, 26);
    buf.writeUInt16LE(extraLen, 28);
    entry.nameBuf.copy(buf, 30);

    if (needsZip64Size) {
        const extraOffset = 30 + entry.nameBuf.length;
        buf.writeUInt16LE(ZIP64_EXTRA_ID, extraOffset);
        buf.writeUInt16LE(16, extraOffset + 2);
        buf.writeBigUInt64LE(entry.uncompressedSize, extraOffset + 4);
        buf.writeBigUInt64LE(entry.compressedSize, extraOffset + 12);
    }

    return buf;
};

const buildCentralDirectoryHeader = (entry, limit32 = DEFAULT_LIMIT_32) => {
    const needUncomp64 = entry.uncompressedSize >= limit32;
    const needComp64 = entry.compressedSize >= limit32;
    const needOffset64 = entry.localHeaderOffset >= limit32;

    const zip64Fields = [];
    if (needUncomp64) zip64Fields.push(entry.uncompressedSize);
    if (needComp64) zip64Fields.push(entry.compressedSize);
    if (needOffset64) zip64Fields.push(entry.localHeaderOffset);

    const hasZip64 = zip64Fields.length > 0;
    const versionNeeded = hasZip64 ? 45 : 20;
    const extraDataLen = zip64Fields.length * 8;
    const extraLen = hasZip64 ? 4 + extraDataLen : 0;
    const buf = Buffer.allocUnsafe(46 + entry.nameBuf.length + extraLen);

    buf.writeUInt32LE(SIG_CDH, 0);
    buf.writeUInt16LE(versionNeeded, 4);
    buf.writeUInt16LE(versionNeeded, 6);
    buf.writeUInt16LE(GPBF_UTF8, 8);
    buf.writeUInt16LE(entry.compressionMethod, 10);
    buf.writeUInt16LE(entry.dosTime, 12);
    buf.writeUInt16LE(entry.dosDate, 14);
    buf.writeUInt32LE(entry.crc32 >>> 0, 16);
    buf.writeUInt32LE(needComp64 ? 0xffffffff : Number(entry.compressedSize), 20);
    buf.writeUInt32LE(needUncomp64 ? 0xffffffff : Number(entry.uncompressedSize), 24);
    buf.writeUInt16LE(entry.nameBuf.length, 28);
    buf.writeUInt16LE(extraLen, 30);
    buf.writeUInt16LE(0, 32);
    buf.writeUInt16LE(0, 34);
    buf.writeUInt16LE(0, 36);
    buf.writeUInt32LE(0, 38);
    buf.writeUInt32LE(needOffset64 ? 0xffffffff : Number(entry.localHeaderOffset), 42);
    entry.nameBuf.copy(buf, 46);

    if (hasZip64) {
        let pos = 46 + entry.nameBuf.length;
        buf.writeUInt16LE(ZIP64_EXTRA_ID, pos);
        buf.writeUInt16LE(extraDataLen, pos + 2);
        pos += 4;
        for (const field of zip64Fields) {
            buf.writeBigUInt64LE(field, pos);
            pos += 8;
        }
    }

    return buf;
};

const buildEndOfCentralDirectory = (
    entryCount,
    cdSize,
    cdOffset,
    limit32 = DEFAULT_LIMIT_32,
    limit16 = DEFAULT_LIMIT_16
) => {
    const countOverflow = entryCount >= limit16;
    const sizeOverflow = cdSize >= limit32;
    const offsetOverflow = cdOffset >= limit32;
    const needZip64 = countOverflow || sizeOverflow || offsetOverflow;

    const totalSize = (needZip64 ? 56 + 20 : 0) + 22;
    const buf = Buffer.allocUnsafe(totalSize);
    let pos = 0;

    if (needZip64) {
        const eocd64Offset = cdOffset + cdSize;

        buf.writeUInt32LE(SIG_EOCD64, pos);
        buf.writeBigUInt64LE(44n, pos + 4);
        buf.writeUInt16LE(45, pos + 12);
        buf.writeUInt16LE(45, pos + 14);
        buf.writeUInt32LE(0, pos + 16);
        buf.writeUInt32LE(0, pos + 20);
        buf.writeBigUInt64LE(BigInt(entryCount), pos + 24);
        buf.writeBigUInt64LE(BigInt(entryCount), pos + 32);
        buf.writeBigUInt64LE(cdSize, pos + 40);
        buf.writeBigUInt64LE(cdOffset, pos + 48);
        pos += 56;

        buf.writeUInt32LE(SIG_EOCD64_LOCATOR, pos);
        buf.writeUInt32LE(0, pos + 4);
        buf.writeBigUInt64LE(eocd64Offset, pos + 8);
        buf.writeUInt32LE(1, pos + 16);
        pos += 20;
    }

    buf.writeUInt32LE(SIG_EOCD, pos);
    buf.writeUInt16LE(0, pos + 4);
    buf.writeUInt16LE(0, pos + 6);
    buf.writeUInt16LE(countOverflow ? 0xffff : entryCount, pos + 8);
    buf.writeUInt16LE(countOverflow ? 0xffff : entryCount, pos + 10);
    buf.writeUInt32LE(sizeOverflow ? 0xffffffff : Number(cdSize), pos + 12);
    buf.writeUInt32LE(offsetOverflow ? 0xffffffff : Number(cdOffset), pos + 16);
    buf.writeUInt16LE(0, pos + 20);

    return buf;
};

const streamArchive = async (sheets, compressionLevel, writeChunk, zipOptions = {}) => {
    const limit32 = zipOptions.limit32 ?? DEFAULT_LIMIT_32;
    const limit16 = zipOptions.limit16 ?? DEFAULT_LIMIT_16;
    const { dosTime, dosDate } = dosDateTime();

    const centralEntries = [];
    let offset = 0n;

    for (const [partName, xml] of buildPackageXmlParts(sheets)) {
        const raw = Buffer.from(xml, 'utf8');
        const crc = crc32(raw);
        const method = compressionLevel === 0 ? 0 : 8;
        const payload = method === 8 ? zlib.deflateRawSync(raw, { level: compressionLevel }) : raw;

        const record = {
            nameBuf: Buffer.from(partName, 'utf8'),
            compressionMethod: method,
            dosTime,
            dosDate,
            crc32: crc,
            compressedSize: BigInt(payload.length),
            uncompressedSize: BigInt(raw.length),
            localHeaderOffset: offset
        };

        const lfh = buildLocalFileHeader(record, limit32);
        await writeChunk(lfh);
        await writeChunk(payload);
        offset += BigInt(lfh.length + payload.length);
        centralEntries.push(record);
    }

    for (let i = 0; i < sheets.length; i++) {
        const sheet = sheets[i];
        const partName = `xl/worksheets/sheet${i + 1}.xml`;
        const record = {
            nameBuf: Buffer.from(partName, 'utf8'),
            compressionMethod: sheet.compressionMethod,
            dosTime,
            dosDate,
            crc32: sheet.crc32,
            compressedSize: sheet.compressedSize,
            uncompressedSize: sheet.uncompressedSize,
            localHeaderOffset: offset
        };

        const lfh = buildLocalFileHeader(record, limit32);
        await writeChunk(lfh);
        offset += BigInt(lfh.length);

        let streamedBytes = 0n;
        const readStream = fs.createReadStream(sheet.filePath, { highWaterMark: STREAM_CHUNK_SIZE });
        try {
            for await (const chunk of readStream) {
                streamedBytes += BigInt(chunk.length);
                await writeChunk(chunk);
            }
        } finally {
            if (!readStream.destroyed) readStream.destroy();
        }

        if (streamedBytes !== sheet.compressedSize) {
            throw new Error(
                `Intermediate file for sheet "${sheet.name}" changed size while saving ` +
                `(expected ${sheet.compressedSize} bytes, read ${streamedBytes} bytes)`
            );
        }

        offset += streamedBytes;
        centralEntries.push(record);
    }

    const cdOffset = offset;
    for (const record of centralEntries) {
        const cdh = buildCentralDirectoryHeader(record, limit32);
        await writeChunk(cdh);
        offset += BigInt(cdh.length);
    }

    const cdSize = offset - cdOffset;
    const eocd = buildEndOfCentralDirectory(centralEntries.length, cdSize, cdOffset, limit32, limit16);
    await writeChunk(eocd);
    offset += BigInt(eocd.length);

    return { bytesWritten: Number(offset) };
};

const createFileWriter = (filePath) => {
    const out = fs.createWriteStream(filePath);
    let streamError = null;
    let finished = false;
    let closed = false;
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
        out.once('close', () => {
            closed = true;
            resolve();
        });
    });

    const onError = (err) => {
        if (!streamError) streamError = err;
        if (!out.destroyed) out.destroy();
        wakeDrain(streamError);
        rejectFinish(streamError);
    };

    out.on('error', onError);
    out.on('finish', () => {
        finished = true;
        resolveFinish();
    });
    out.on('close', () => {
        if (!finished && !streamError) {
            onError(new Error('Archive output stream closed prematurely'));
        }
    });
    out.on('drain', () => wakeDrain(null));

    const writeChunk = async (buf) => {
        if (streamError) throw streamError;
        if (!out.write(buf)) {
            if (streamError) throw streamError;
            await new Promise((resolve, reject) => {
                if (streamError) return reject(streamError);
                if (closed && !finished) return reject(new Error('Archive output stream closed prematurely'));
                drainWaiter = { resolve, reject };
            });
        }
    };

    const end = async () => {
        if (streamError) throw streamError;
        out.end();
        await finishPromise;
        await closePromise;
        if (streamError) throw streamError;
    };

    const abort = async () => {
        if (!out.destroyed) out.destroy();
        if (!closed) await closePromise;
    };

    return { writeChunk, end, abort };
};

const writeArchiveToFile = async (sheets, outputPath, compressionLevel, zipOptions) => {
    const dir = path.dirname(outputPath);
    const tmpPath = path.join(dir, `.xsw-${process.pid}-${crypto.randomBytes(6).toString('hex')}.tmp`);
    const writer = createFileWriter(tmpPath);

    try {
        const result = await streamArchive(sheets, compressionLevel, writer.writeChunk, zipOptions);
        await writer.end();
        await fsp.rename(tmpPath, outputPath);
        return result;
    } catch (err) {
        await writer.abort();
        try {
            await fsp.unlink(tmpPath);
        } catch {
            // Temp file may never have been created or was already removed.
        }
        throw err;
    }
};

const writeArchiveToBuffer = async (sheets, compressionLevel, zipOptions) => {
    const chunks = [];
    await streamArchive(
        sheets,
        compressionLevel,
        (buf) => {
            chunks.push(buf);
        },
        zipOptions
    );
    return Buffer.concat(chunks);
};

module.exports = {
    writeArchiveToFile,
    writeArchiveToBuffer,
    buildLocalFileHeader,
    buildCentralDirectoryHeader,
    buildEndOfCentralDirectory
};
