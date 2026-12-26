# OOXML (SpreadsheetML) package structure

Primary-source research into the internal structure of an `.xlsx` package, and the gap between
what the spec requires and what `xlsx-stream-workbook` actually emits.

The reader is deciding whether to trust the merge diagram and the README section describing it.
So this document separates three things and never blurs them:

| Label | Meaning |
| --- | --- |
| **Verified** | Read directly out of an archive this library produced, or out of its writer/archiver source. Reproducible. |
| **Required** | Normative `shall` in ECMA-376, or a documented Microsoft deviation in [MS-OI29500]. Cited. |
| **Unverified** | Believed to cause a specific behaviour, but no primary source found. Treated as folklore. |

`test/helpers.js` states the project's own position in its header comment and it is the right one:
its assertions "are on a subset of the format specification, not the whole of it." Nothing below
should be read as a claim that the test suite covers these rules.

---

## 1. Part inventory

### 1.1 The spec's minimum

ECMA-376 Part 1 §12.2 *Package Structure* gives a worked example titled "the minimal conformant
SpreadsheetML package." It contains exactly five items and no more:

```
/[Content_Types].xml
/_rels/.rels
/workbook.xml
/_rels/workbook.xml.rels
/sheet1.xml
```

The normative sentence in §12.2 is: "A SpreadsheetML package shall contain a package-relationship
item and a content-type item. The package-relationship item shall have implicit relationships with
targets of the following type: One Workbook part (§12.3.23)." Optional extras permitted at package
level: Digital Signature Origin (§15.2.7), File Property parts (§15.2.12), Thumbnail (§15.2.16).

**Required.** No Styles part, no Shared String Table, no Theme part in the minimum. Note also that
part names are the format designer's choice — the §12.2 example puts the parts at the package root,
while the three-sheet example later in the same clause uses `/xl/…`. Both are legal; see Part 2
§6.2.2 for part-name syntax.

### 1.2 The real part list in this codebase

**Verified** from the v2.0.0 streaming writer (`lib/sheet-writer.js` + `lib/archive.js`, zero runtime dependencies):

| Part | Produced by | Declared content type |
| --- | --- | --- |
| `[Content_Types].xml` | `lib/archive.js` → `buildPackageXmlParts()` | *not a part* (see below) |
| `_rels/.rels` | `lib/archive.js` → `ROOT_RELS_XML` | *(no Override)* falls back to `Default Extension="rels"` |
| `xl/_rels/workbook.xml.rels` | `lib/archive.js` → `buildPackageXmlParts()` | *(no Override)* falls back to `Default Extension="rels"` |
| `xl/workbook.xml` | `lib/archive.js` → `buildPackageXmlParts()` | `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml` |
| `xl/styles.xml` | `lib/archive.js` → `STYLES_XML` | `application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml` |
| `xl/worksheets/sheet1.xml` | streamed directly from raw `.bin` intermediate 1 | `application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml` |
| `xl/worksheets/sheet2.xml` | streamed directly from raw `.bin` intermediate 2 | `application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml` |

**Verified** — parts that are *not* emitted, and why that is fine:

| Absent part | Spec status | Note |
| --- | --- | --- |
| `xl/sharedStrings.xml` | Permitted, not required | Part 1 §12.3.15 says "A package shall contain **exactly one** Shared String Table part" — that is a conditional requirement, only biting if the part exists. `lib/sheet-writer.js` never emits it (uses inline strings, §5). |
| `xl/theme/theme1.xml` | **Zero or one**, per Part 1 §14.2.7 | Absent. `STYLES_XML` declares a minimal `<font><sz val="11"/><name val="Calibri"/></font>` with no dangling `<color theme="1"/>` or `<scheme val="minor"/>` references, plus both mandatory fills (`none` and `gray125`) and general/date `cellXfs`. |
| `docProps/core.xml`, `docProps/app.xml` | Optional (Part 1 §12.2, Part 2 §8) | Absent. Consequence: no document title/author metadata. |
| `xl/calcChain.xml` | Optional | Absent; no formulas are emitted. |

### 1.3 ZIP directory entries

**Verified.** The v2.0.0 streaming ZIP/ZIP64 writer emits file entries only — zero directory entries — and uses ZIP64 headers/EOCD64 automatically above 4 GiB or 65,535 entries.

**Required.** Part 2 §7.3.5: "The names of all ZIP items shall be mapped to logical item names, **except for items that do not represent files**." Omitting directory entries matches both OPC and the minimal §12.2 example.

---

## 2. The relationship graph

Part 2 §6.5.1: relationships are the indirection that makes part references "directly discoverable
without looking at the part contents." §6.5.2.2: "The name of a package Relationships part shall be
`/_rels/.rels`." §6.5.2.3: a part Relationships part's name is the source part's name with `_rels/`
inserted before the last segment and `.rels` appended.

**Verified** chain, in resolution order, for `test1_basic.xlsx`:

1. `/_rels/.rels` → `xl/workbook.xml`
   - Id `rId1`
   - Type `http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`
2. `/xl/_rels/workbook.xml.rels` → `xl/worksheets/sheet1.xml`
   - Id `rId1`
   - Type `http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`
3. `/xl/_rels/workbook.xml.rels` → `xl/worksheets/sheet2.xml`
   - Id `rId2`
   - Type `http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`
4. `/xl/_rels/workbook.xml.rels` → `xl/styles.xml`
   - Id `rId3`
   - Type `http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`

**Required** — step 1 is mandatory: Part 1 §12.3.23, "A package shall contain exactly one Workbook
part, and that part shall be the target of a relationship in the package-relationship item."

**Required** — steps 2–3: Part 1 §12.3.24, "A package shall contain exactly one Worksheet part per
worksheet, and those parts shall be the target of an **explicit** relationship from the Workbook
part. Specifically, the `id` attribute on the `sheet` element shall reference the desired worksheet
part." Worksheet relationships are explicit — the `r:id` is written into the XML, and Excel needs it
to find the part.

**Required** — step 4: Part 1 §12.3.20, "A package shall contain no more than one Styles part, and
that part shall be the target of an **implicit** relationship from the Workbook (§12.3.23) part."
Implicit means the consumer infers the target from the relationship *type*; no `r:id` appears in
`workbook.xml`.

**Required** — the Styles relationship is placed at `rId{sheetCount + 1}`, past all sheet ids, so it
can never collide with a worksheet's `r:id`. In `test1_basic.xlsx`: sheets take `rId1`/`rId2`, styles
take `rId3`.

Relationship type URIs, for reference:

| Type | Emitted by | Source |
| --- | --- | --- |
| `…/officeDocument/2006/relationships/officeDocument` | `lib/archive.js` `REL_OFFICE_DOC` | Part 1 §12.3.23 |
| `…/officeDocument/2006/relationships/worksheet` | `lib/archive.js` `REL_WORKSHEET` | Part 1 §12.3.24 |
| `…/officeDocument/2006/relationships/styles` | `lib/archive.js` `REL_STYLES` | Part 1 §12.3.20 |
| `…/officeDocument/2006/relationships/sharedStrings` | *not emitted* | Part 1 §12.3.15 |
| `…/officeDocument/2006/relationships/theme` | *not emitted* | Part 1 §14.2.7 |

**Noteworthy for the diagram.** Part 1 §12.3.23 ends with a catch-all prohibition: "A Workbook part
shall not have implicit or explicit relationships to any other part defined by ECMA-376," beyond the
permitted lists. The merge emits exactly worksheet (explicit) + styles (implicit). No relationship
out of the worksheet part itself — which is consistent with Part 1 §12.3.24, which permits comments,
pivots, printer settings, query tables and tables from a worksheet, none of which this library writes.

**Namespace caveat.** ECMA-376 5th edition restates the relationship types under the Strict
namespace `http://purl.oclc.org/ooxml/officeDocument/relationships/…`. What is on disk is the
**Transitional** form, `http://schemas.openxmlformats.org/officeDocument/2006/relationships/…`, and
so is the markup namespace `http://schemas.openxmlformats.org/spreadsheetml/2006/main`. This is the
form Excel and this library produce. Both are conformant; they are different conformance
classes. Do not let a diagram show the `purl.oclc.org` URIs as if they were the ones in the file.

---

## 3. Content types

### 3.1 Exact media type strings

**Verified** from `lib/archive.js` (`buildPackageXmlParts()`):

```xml
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Override PartName="/xl/workbook.xml"           ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/styles.xml"             ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml"  ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml"  ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
```

Required media types, Part 1 §12.3.23 / §12.3.24 / §12.3.20 / §12.3.15 and §14.2.7:

| Part type | Media type |
| --- | --- |
| Workbook | `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml` |
| Worksheet | `application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml` |
| Styles | `application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml` |
| Shared String Table | `application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml` |
| Theme | `application/vnd.openxmlformats-officedocument.theme+xml` |
| Relationships part | `application/vnd.openxmlformats-package.relationships+xml` (Part 2 §6.5.2.1) |
| Core Properties | `application/vnd.openxmlformats-package.core-properties+xml` (Part 2 Annex E) |
| Media Types stream | none — see below |

`[Content_Types].xml` is **not a part**. Part 2 §7.2.3.1: "The Media Types stream shall not represent a
part. This stream shall not be URI-addressable." Part 2 §7.3.7: in ZIP files it is stored in the item
named `[Content_Types].xml`. A diagram that lists it in the part inventory is wrong, even though every
tool will happily print it next to the parts.

### 3.2 Does anything emit or rely on the generic `xml` Default?

**Verified: no.** v2.0.0 omits `<Default Extension="xml"/>` completely. Every non-`.rels` part has its
own explicit `Override`, and the only parts resolving through a `Default` are the two `.rels` files,
which is strictly enforced by `test/helpers.js`.

**Required** — and this is the interesting part, because the two rules point opposite ways:

- Part 2 §7.2.3.2.1: "For all parts of the package other than Relationships parts, the Media Types
  stream shall specify either: One matching `Default` element, or One matching `Override` element, or
  Both a matching `Default` element and a matching `Override` element, in which case, the `Override`
  element takes precedence." So *at the OPC layer*, a worksheet covered **only** by
  `Default Extension="xml" ContentType="application/xml"` is **conformant**. The generic `xml`
  Default is not itself a violation.
- Part 1 §12.2's minimal example declares no `Default Extension="xml"` at all, and every part's media
  type is normative in §12.3. So a SpreadsheetML package that leaves a part on the generic fallback is
  *technically* OPC-conformant while being *semantically* untyped for a SpreadsheetML consumer.

**This is the gap that matters.** "Spec-legal at the OPC layer" and "Excel will not offer to repair"
are different questions, and the second is a Microsoft implementation behaviour that neither ECMA-376
nor [MS-OI29500] documents. `lib/archive.js` resolves it the safe way: it refuses to write rather than
emit a part it has no media type for, and it emits an explicit `Override` for every shipped part. That
is stricter than §7.2.3.2.1 requires, and deliberately so.

### 3.3 Other Part 2 constraints on the stream

- §7.2.3.2.1: "There shall not be more than one `Default` element for any given extension, and there
  shall not be more than one `Override` element for any given part name." — satisfied.
- §7.2.3.2.1: "The order of `Default` and `Override` elements in the Media Types stream shall not be
  significant." — satisfied.
- §7.2.5(a): XML in OPC-defined streams "shall be encoded using either UTF-8 or UTF-16." — all parts
  are written as UTF-8 strings with `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`.
- §7.2.5(b): "DTD declarations shall not be used." — none are.
- §7.3.6: "ZIP-based packages shall not use compression algorithms except DEFLATE." — `lib/sheet-writer.js`
  and `lib/archive.js` use raw DEFLATE (method `8`, levels 1–9) via `node:zlib`, or STORE (method `0`)
  when `compressionLevel: 0`.

---

## 4. Why Excel offers to repair

The four faults this repo has already hit, and what primary sources say about each. **This is the
section where verified and required diverge most sharply, and the diagram must not blur them.**

### 4.1 A declared sheet whose relationship resolves to no part

**Required.** Part 1 §12.3.24: worksheet parts "shall be the target of an explicit relationship from
the Workbook part. Specifically, the `id` attribute on the `sheet` element shall reference the desired
worksheet part." A `sheet` element naming an `r:id` that is absent from `xl/_rels/workbook.xml.rels`,
or whose `Target` names a ZIP item that does not exist, violates this directly. It is a **spec
violation**, not folklore.

This is enforced structurally in `lib/archive.js` (every `<sheet>` entry is emitted in lockstep with
its `workbook.xml.rels` relationship and streamed worksheet part), and verified in `test/helpers.js`
`validateArchive()` (`declared sheet "…" resolves to missing part …`).

### 4.2 A part with a generic instead of specific content type

**Split verdict, and this is the one to be careful about in the README.**

- **OPC layer: not a violation.** Part 2 §7.2.3.2.1 explicitly permits a matching `Default` to stand
  in for an `Override` (§3.2 above).
- **SpreadsheetML layer: the media type is normative.** Part 1 §12.3.24 gives the Worksheet part's
  content type as `…spreadsheetml.worksheet+xml`, full stop. A part called `xl/worksheets/sheet3.xml`
  typed as `application/xml` is not a Worksheet part.
- **Excel's behaviour: [unverified].** No clause in ECMA-376, and no section in [MS-OI29500] (whose
  index contains no entry for the Media Types stream, `Default`, or `Override`), states that Excel
  rejects such a file. This library's test suite treats it as a violation
  (`part … has no declared content type`), and the choice to keep it that way is defensible — but the
  claim should be written as "Excel repairs these", not "the spec forbids them".

If the diagram needs a one-line rule, the honest one is: *every part a SpreadsheetML consumer must
recognise needs its specific `Override`; the generic `xml` Default is an OPC-legal shortcut that
this library never takes.*

### 4.3 Inverted `spans` ranges on a row

**Verified (v2.0.0).** `lib/sheet-writer.js` omits the `spans` attribute completely (permitted by
ECMA-376 Part 1 §18.3.1.73, which marks it "purely optional. … Not writing the span value at all is
also allowed"). Empty data rows and section spacers emit clean self-closing `<row r="N"/>` elements,
eliminating both the historical `spans="1:0"` trigger and synthetic `['']` spacer cells.

### 4.4 A non-finite number in a numeric cell value

**Verified.** `lib/sheet-writer.js` `serializeCell()` rejects `NaN`, `Infinity`, and `-Infinity` with
`TypeError` naming sheet, row, and column, and normalizes `-0` to `0`. `test/helpers.js` scans for
`<v>NaN</v>` / `<v>Infinity</v>` / `<v>-Infinity</v>`.

**Required: schema-valid, semantically undefined.** The `v` element's type is `ST_Xstring` (Part 1
Annex A.6.9, shared with `c` §18.3.1.4), i.e. a string. `<v>NaN</v>` is a perfectly good string.
The *cell* is declared `t="n"`, and `ST_CellType` (§18.18.11) defines `n` as "Cell containing a
number." A consumer that honours `t="n"` is entitled to attempt a numeric parse and fail.

### 4.5 One more that is not folklore

**Required, and worth adding to the diagram** because a merge is exactly where it goes wrong: Part 2
§6.5.2.1, "There shall be no relationships from or to a Relationships part." A worksheet that
legitimately had, say, a printer settings part would need its own `_rels` entry — and the merge
currently carries no per-sheet `_rels` directory. It is correct today only because nothing writes
worksheet relationships. Worth a "this breaks if we ever add X" note.

---

## 5. Shared strings

### 5.1 What the part is

**Required.** Part 1 §12.3.15: "An instance of this part type contains one occurrence of each unique
string that occurs on **all worksheets in a workbook**." And: "A package shall contain **exactly
one** Shared String Table part, and that part shall be the target of an implicit relationship from
the Workbook part." Root element `sst` (§18.4.9, 5th ed; §18.2.30 in the 1st/2nd ed), a sequence of
`si` items. Cells then hold a *zero-based index* into that one table: `ST_CellType` value `s` means
"Cell containing a shared string."

### 5.2 Why per-sheet indices cannot be concatenated

The indices are positional into a single ordered list. If sheet A's table is `[X, Y]` and sheet B's
is `[Y, Z]`, then B's cell that holds local index `0` (`Y`) would read the wrong string if B's `<v>0</v>`
were copied into a table where `X` occupies slot 0.

Concretely: concatenating `A ++ B` gives `[X, Y, Y, Z]`. B's references are unchanged (`0` → now
`X`, which is wrong) unless every B reference is shifted by `|A| = 2`. Shifting is the only
mechanical fix, and it is the option this library rejects.

Correct approaches, in order of preference:

1. **Do not produce one.** Write inline strings. See §5.3.
2. **Deduplicate into one table.** Build a global table, rewrite every `t="s"` cell's `<v>` to the
   global index. Requires a full parse of every worksheet part and unbounded memory for the table —
   the opposite of this library's streaming design.
3. **Concatenate with an index shift.** Same memory cost as (2) minus the dedup, still unbounded, and
   `uniqueCount`/`count` must be recomputed.

### 5.3 Inline strings, native booleans, and `ST_Xstring` in v2.0.0

**Verified** in `lib/sheet-writer.js`:

- Strings emit `<c r="A1" t="inlineStr"><is><t>John Doe</t></is></c>` (adding `xml:space="preserve"`
  for leading/trailing whitespace or `\r`/`\n`/`\t`), with ECMA-376 §22.9.2.19 `ST_Xstring` escaping
  for XML 1.0 illegal control characters, `\r` (`_x000D_`), and overlapping literal `_xHHHH_` sequences.
- Booleans emit native Excel boolean cells `<c r="A2" t="b"><v>1</v></c>` / `<v>0</v>` (§18.18.11).
- Numbers emit `<c r="A3" t="n"><v>42</v></c>`, and `Date` values emit `<c r="A4" t="n" s="1"><v>serial</v></c>`
  using the Excel 1900 date serial (with the 1900 leap-year adjustment for dates before `1900-03-01`
  and bounds checking for `1900-01-01` through `9999-12-31`).

Implications for the merge, all favourable:

- Worksheet parts are **self-contained**. No cross-part index rewriting is needed, which is why
  `lib/archive.js` streams pre-compressed `.bin` worksheets directly into the ZIP/ZIP64 output with
  zero decompression or recompression.
- The bytes are larger than a shared-string table would be for highly repetitive data. That is the
  entire trade, paid knowingly for constant O(1) memory.

---

## 6. Minimal worksheet header (no MCE extensions)

In v2.0.0, `lib/sheet-writer.js` emits the minimal Transitional SpreadsheetML root:

```xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>...</sheetData></worksheet>
```

No `x14ac:dyDescent` extension attributes or `mc:Ignorable` declarations are emitted, keeping every
worksheet strictly within the core ECMA-376 Part 1 schema.

---

## 7. `isolatedDeclarations` / declaration emit

Not applicable. `tsconfig.json` sets `"noEmit": true` and includes only `index.d.ts` and
`types/**/*.ts`; `lib/` and `test/` are not type-checked, let alone emitted. No TypeScript compiler
setting participates in producing the `.xlsx` byte stream, so nothing in the OOXML package structure
above turns on it. Recorded here only so the omission is visibly deliberate.

---

## 8. Spec-required vs. verified: the gap

| Concern | Spec says | This codebase | Gap |
| --- | --- | --- | --- |
| Package relationship item → Workbook | **Required** (Part 1 §12.3.23) | Present, `rId1` | none |
| Sheet `r:id` → Worksheet part | **Required**, explicit (Part 1 §12.3.24) | Present, `rId1`…`rIdN` | none |
| ≤1 Styles part, implicit from Workbook | **Required if present** (Part 1 §12.3.20) | One, `rId{N+1}` | none |
| `sheets` element present in `workbook` | **Required** — `minOccurs="1"` (Part 1 Annex A.2, `CT_Workbook`) | Present | none |
| Other `workbook` children | All optional (`fileVersion`, `bookViews`, `calcPr`, `workbookPr`) | All omitted | none; the merged `workbook.xml` is minimal but conformant |
| Media type for every non-`.rels` part | OPC: `Default` **or** `Override` (§7.2.3.2.1). SpreadsheetML: specific type normative (§12.3) | Explicit `Override` for all | Stricter than OPC requires. Deliberate. |
| `Default Extension="xml"` present | Not prohibited; absent from the §12.2 minimal example | Omitted | none |
| ZIP directory entries | Not parts (Part 2 §7.3.5) | Omitted (file entries only) | none |
| No theme part | **Zero or one** (Part 1 §14.2.7) | Zero; `styles.xml` has no `theme` / `scheme` refs | none |
| No shared strings | Permitted; §12.3.15 bites only if present | Absent, inline strings instead | none — the design choice that makes O(1) streaming merge safe |
| `spans` attribute | **Optional** (§18.3.1.73) | Omitted; empty rows emit `<row r="N"/>` | none |
| Non-finite `<v>` with `t="n"` | Schema-valid (`ST_Xstring`); `t="n"` promises a number (§18.18.11) | Rejected at the call | **[unverified]** Excel behaviour, sound derivation |
| Native booleans | `t="b"` with `<v>1</v>` / `<v>0</v>` (§18.18.11) | Emitted natively | none |
| No relationships from/to a `.rels` part | **Forbidden** (Part 2 §6.5.2.1) | None today | Would break silently if worksheet rels were ever added |

---

## 9. Sources

**Normative specifications** (primary; text extracted from the official ECMA PDFs, clause numbers
from the 5th editions unless noted):

- ECMA-376 Part 1, *Fundamentals and Markup Language Reference*, 5th ed., December 2016 —
  <https://ecma-international.org/wp-content/uploads/ECMA-376-1_5th_edition_december_2016.zip>
  — §12.2, §12.3.15, §12.3.20, §12.3.23, §12.3.24, §14.2.7, §18.2.20, §18.3.1.4, §18.3.1.73,
  §18.4.9, §18.18.11; Annex A.2 (`sml.xsd`; also distributed inside the same archive as
  `OfficeOpenXML-XMLSchema-Strict.zip`)
- ECMA-376 Part 2, *Open Packaging Conventions*, 5th ed., December 2021 —
  <https://ecma-international.org/wp-content/uploads/ECMA-376-2_5th_edition_december_2021.zip>
  — §6.2.2, §6.2.3, §6.2.5, §6.5.1, §6.5.2, §7.2.3, §7.3.1–§7.3.7; Annex E
- ECMA-376 Part 3, *Markup Compatibility and Extensibility*, 5th ed., December 2015 —
  <https://ecma-international.org/wp-content/uploads/ECMA-376-3_5th_edition_december_2015.zip>
  — §3.1, §3.7, §7.2, §9.1, §9.2

**Microsoft implementation notes** (primary; documents Office's deviations from ECMA-376):

- [MS-OI29500], *Office Implementation Information for ECMA-376 Standards Support* — index
  <https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a9247126-8b23-4297-b15b-fef61d56a43d>
  — consulted specifically to test whether `spans` is documented; **it is not**, and there is no
  entry for the Media Types stream, `Default`, `Override`, or the shared string table
- [MS-OI29500] Part 1 Section 18.3.1.4, `c` (Cell) —
  <https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2fd4e47f-0965-4c60-95bd-cff980b6c325>
  — documents Office's stricter rules for `@cm`, `@vm`, `@s`
- [MS-OI29500] Part 1 Section 18.2.20, `sheets` (Sheets) —
  <https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c9766f83-abdd-4351-aeff-90859c90c9f7>
  — "Excel limits the occurrences of this element to 32767"
- Open Packaging Conventions Fundamentals (archived Windows SDK docs) —
  <https://learn.microsoft.com/en-us/previous-versions/windows/desktop/opc/open-packaging-conventions-overview>
  — corroborating conceptual overview; cited for nothing normative

**This repository** (the v2.0.0 writer, archiver, and generated archives):

- `lib/archive.js`, `lib/sheet-writer.js`, `lib/StreamingWorkbook.js`
- `test/helpers.js`, `test/test.js` (round-trip verified with `jszip` devDependency and Info-ZIP `unzip -t`)

**Not used:** blog posts, tutorials, Stack Overflow, or any other secondary source. Where a claim
could not be traced to one of the above it is labelled **[unverified]** and appears nowhere else in
this document as though it were fact.
