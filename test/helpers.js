'use strict';

const JSZip = require('jszip');

/**
 * Test-only helpers that read a produced archive back through the same
 * surface a spreadsheet consumer would use. Nothing here is shipped.
 */

const ILLEGAL_XML_CHAR_RE = /[\x00-\x08\x0b\x0c\x0e-\x1f\uFFFE\uFFFF]/;

const unescapeXml = (s) =>
    s
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&');

const decodeXstring = (s) =>
    unescapeXml(s).replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex) =>
        String.fromCharCode(parseInt(hex, 16))
    );

const parseAttr = (tag, attr) => {
    const match = tag.match(new RegExp(`\\b${attr}="([^"]*)"`));
    return match ? match[1] : undefined;
};

const parseDeclaredSheets = (workbookXml) =>
    [...workbookXml.matchAll(/<sheet\b[^>]*>/g)].map((m) => {
        const tag = m[0];
        const rawName = parseAttr(tag, 'name');
        const rawSheetId = parseAttr(tag, 'sheetId');
        const relId = parseAttr(tag, 'r:id');
        return {
            name: rawName !== undefined ? decodeXstring(rawName) : undefined,
            sheetId: rawSheetId !== undefined ? Number(rawSheetId) : undefined,
            relId
        };
    });

const parseRelationships = (relsXml) =>
    [...relsXml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => {
        const tag = m[0];
        return {
            id: parseAttr(tag, 'Id'),
            type: parseAttr(tag, 'Type'),
            target: parseAttr(tag, 'Target')
        };
    });

const parseWorksheetRows = (xml) => {
    const rows = [];
    for (const rowMatch of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
        const rowAttrs = rowMatch[1];
        const rowInner = rowMatch[2] || '';
        const rowNumber = Number(parseAttr(rowAttrs, 'r'));
        const cells = {};

        for (const cellMatch of rowInner.matchAll(
            /<c\s+r="([A-Z]+)(\d+)"([^>]*)(?:\/>|>([\s\S]*?)<\/c>)/g
        )) {
            const col = cellMatch[1];
            const attrs = cellMatch[3];
            const inner = cellMatch[4];
            const isText = /\bt="inlineStr"/.test(attrs);
            const isBool = /\bt="b"/.test(attrs);
            const styleAttr = parseAttr(attrs, 's');
            const v = inner === undefined ? undefined : (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
            const tMatch = inner === undefined ? null : inner.match(/<t(?:\s+([^>]*))?>([\s\S]*?)<\/t>/);
            const tAttrs = tMatch ? tMatch[1] || '' : '';
            const tRaw = tMatch ? tMatch[2] : undefined;

            cells[col] = {
                raw: v !== undefined ? unescapeXml(v) : undefined,
                text: tRaw !== undefined ? decodeXstring(tRaw) : undefined,
                rawTextXml: tRaw,
                numeric: !isText && !isBool,
                boolean: isBool ? v === '1' : undefined,
                style: styleAttr !== undefined ? Number(styleAttr) : undefined,
                preserveSpace: /xml:space="preserve"/.test(tAttrs)
            };
        }

        Object.defineProperty(cells, '_rowNumber', { value: rowNumber, enumerable: false });
        rows.push(cells);
    }
    return rows;
};

/** Parse a produced .xlsx buffer into a plain, assertable shape. */
async function readArchive(buffer) {
    const zip = await JSZip.loadAsync(buffer);
    const parts = Object.keys(zip.files).filter((f) => !zip.files[f].dir);

    const readPart = async (name) => {
        const entry = zip.file(name);
        if (!entry) throw new Error(`part missing from archive: ${name}`);
        return entry.async('string');
    };

    const workbookXml = await readPart('xl/workbook.xml');
    const declaredSheets = parseDeclaredSheets(workbookXml);

    const relsXml = await readPart('xl/_rels/workbook.xml.rels');
    const relationshipList = parseRelationships(relsXml);
    const relationships = new Map(relationshipList.map((r) => [r.id, r.target]));

    const sheetData = [];
    for (const sheet of declaredSheets) {
        const target = relationships.get(sheet.relId);
        if (!target) throw new Error(`sheet "${sheet.name}" references unknown ${sheet.relId}`);
        const partName = `xl/${target.replace(/^\/?/, '')}`;
        const xml = await readPart(partName);
        const rows = parseWorksheetRows(xml);
        sheetData.push({ name: sheet.name, partName, xml, rows });
    }

    return { parts, declaredSheets, relationships, relationshipList, sheetData, zip };
}

/**
 * Assert the invariants a strict OOXML consumer checks. Returns a list of
 * violations rather than throwing, so a test can report all of them at once.
 */
async function validateArchive(buffer) {
    const violations = [];
    let zip;
    try {
        zip = await JSZip.loadAsync(buffer);
    } catch (err) {
        return [`archive is unreadable: ${err.message}`];
    }

    const parts = Object.keys(zip.files).filter((f) => !zip.files[f].dir);

    const rootRelsEntry = zip.file('_rels/.rels');
    if (!rootRelsEntry) {
        violations.push('missing _rels/.rels');
    } else {
        const rootRelsXml = await rootRelsEntry.async('string');
        if (ILLEGAL_XML_CHAR_RE.test(rootRelsXml)) {
            violations.push('_rels/.rels contains an illegal XML 1.0 character');
        }
        const rootRels = parseRelationships(rootRelsXml);
        if (!rootRels.some((r) => r.target === 'xl/workbook.xml')) {
            violations.push('_rels/.rels does not point to xl/workbook.xml');
        }
    }

    const wbEntry = zip.file('xl/workbook.xml');
    const relsEntry = zip.file('xl/_rels/workbook.xml.rels');
    let declaredSheets = [];
    const relationships = new Map();

    if (!wbEntry) {
        violations.push('missing xl/workbook.xml');
    } else {
        const workbookXml = await wbEntry.async('string');
        if (ILLEGAL_XML_CHAR_RE.test(workbookXml)) {
            violations.push('xl/workbook.xml contains an illegal XML 1.0 character');
        }
        declaredSheets = parseDeclaredSheets(workbookXml);
        const seenSheetIds = new Set();
        for (const sheet of declaredSheets) {
            if (!Number.isInteger(sheet.sheetId) || sheet.sheetId < 1) {
                violations.push(`declared sheet "${sheet.name}" has invalid sheetId ${sheet.sheetId}`);
            } else if (seenSheetIds.has(sheet.sheetId)) {
                violations.push(`duplicate sheetId ${sheet.sheetId}`);
            } else {
                seenSheetIds.add(sheet.sheetId);
            }
        }
    }

    if (!relsEntry) {
        violations.push('missing xl/_rels/workbook.xml.rels');
    } else {
        const relsXml = await relsEntry.async('string');
        if (ILLEGAL_XML_CHAR_RE.test(relsXml)) {
            violations.push('xl/_rels/workbook.xml.rels contains an illegal XML 1.0 character');
        }
        const relList = parseRelationships(relsXml);
        for (const rel of relList) {
            if (relationships.has(rel.id)) {
                violations.push(`duplicate relationship id ${rel.id} in xl/_rels/workbook.xml.rels`);
            } else {
                relationships.set(rel.id, rel.target);
            }
        }
    }

    for (const sheet of declaredSheets) {
        const target = relationships.get(sheet.relId);
        if (!target) {
            violations.push(`declared sheet "${sheet.name}" has no resolvable relationship ${sheet.relId}`);
            continue;
        }
        const partName = `xl/${target.replace(/^\/?/, '')}`;
        const partEntry = zip.file(partName);
        if (!partEntry) {
            violations.push(`declared sheet "${sheet.name}" resolves to missing part ${partName}`);
            continue;
        }
        const xml = await partEntry.async('string');
        if (ILLEGAL_XML_CHAR_RE.test(xml)) {
            violations.push(`sheet "${sheet.name}" XML contains an illegal XML 1.0 character`);
        }
        for (const m of xml.matchAll(/<t(?:\s+[^>]*)?>([\s\S]*?)<\/t>/g)) {
            if (/\r/.test(m[1])) {
                violations.push(`sheet "${sheet.name}" cell text contains a raw carriage return`);
            }
        }
        for (const m of xml.matchAll(/<v>([^<]*)<\/v>/g)) {
            if (m[1] === 'NaN' || m[1] === 'Infinity' || m[1] === '-Infinity') {
                violations.push(`sheet "${sheet.name}" contains non-finite numeric value <v>${m[1]}</v>`);
            }
        }
        for (const m of xml.matchAll(/<row\b[^>]*\bspans="(\d+):(\d+)"/g)) {
            if (Number(m[1]) > Number(m[2])) {
                violations.push(
                    `sheet "${sheet.name}" has a row with an inverted spans range ${m[1]}:${m[2]}`
                );
            }
        }
    }

    const stylesEntry = zip.file('xl/styles.xml');
    if (!stylesEntry) {
        violations.push('missing xl/styles.xml');
    } else {
        const stylesXml = await stylesEntry.async('string');
        if (ILLEGAL_XML_CHAR_RE.test(stylesXml)) {
            violations.push('xl/styles.xml contains an illegal XML 1.0 character');
        }
        if (!/patternType="none"/.test(stylesXml) || !/patternType="gray125"/.test(stylesXml)) {
            violations.push('xl/styles.xml is missing mandatory none and gray125 fills');
        }
        if (![...relationships.values()].includes('styles.xml')) {
            violations.push('xl/_rels/workbook.xml.rels does not reference styles.xml');
        }
    }

    const ctEntry = zip.file('[Content_Types].xml');
    if (!ctEntry) {
        violations.push('missing [Content_Types].xml');
    } else {
        const ctXml = await ctEntry.async('string');
        if (ILLEGAL_XML_CHAR_RE.test(ctXml)) {
            violations.push('[Content_Types].xml contains an illegal XML 1.0 character');
        }
        const defaults = new Set(
            [...ctXml.matchAll(/<Default\s+Extension="([^"]*)"/g)].map((m) => m[1].toLowerCase())
        );
        const overrides = new Set(
            [...ctXml.matchAll(/<Override\s+PartName="([^"]*)"/g)].map((m) => unescapeXml(m[1]))
        );
        for (const part of parts) {
            if (part === '[Content_Types].xml') continue;
            const ext = (part.split('.').pop() || '').toLowerCase();
            if (ext === 'rels') {
                if (!defaults.has('rels') && !overrides.has(`/${part}`)) {
                    violations.push(`part ${part} has no declared content type`);
                }
            } else if (!overrides.has(`/${part}`)) {
                violations.push(`part ${part} has no declared content type override`);
            }
        }
    }

    return violations;
}

/**
 * Compressible content, so a compression level difference is measurable.
 * High-entropy and deterministic: a long run of identical characters deflates
 * to almost nothing at any level, which hides the difference entirely.
 */
const compressible = (cells, label) => {
    let seed = 0x2f6e2b1;
    const alphabet = 'abcdefghijklmnopqrstuvwxyz0123456789';
    const token = () => {
        let out = '';
        for (let i = 0; i < 64; i++) {
            seed = (seed * 1103515245 + 12345) & 0x7fffffff;
            out += alphabet[seed % alphabet.length];
        }
        return out;
    };
    return Array.from({ length: cells }, (_, i) => [`${label}-${i}-${token()}`, i]);
};

module.exports = { readArchive, validateArchive, compressible, unescapeXml, decodeXstring };
