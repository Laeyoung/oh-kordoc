# DOCX Parser Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add DOCX (Office Open XML) format support to kordoc, enabling `parse()` to auto-detect and convert DOCX files to Markdown via the existing IR pipeline.

**Architecture:** HWPX parser clone-and-adapt approach. New `src/docx/parser.ts` handles ZIP+XML parsing with OOXML namespaces. Format detection extended via ZIP Central Directory scanning. All integration points (MCP, CLI, watch) updated.

**Tech Stack:** JSZip (existing), @xmldom/xmldom (existing), Node.js zlib (built-in). No new dependencies.

**Spec:** `docs/superpowers/specs/2026-03-30-docx-parser-design.md`

---

### Task 1: FileType Extension + stripDtd Export

**Files:**
- Modify: `src/types.ts:151`
- Modify: `src/hwpx/parser.ts:125`
- Test: `tests/detect.test.ts`

- [ ] **Step 1: Add "docx" to FileType union**

In `src/types.ts`, change line 151:

```typescript
export type FileType = "hwpx" | "hwp" | "pdf" | "docx" | "unknown"
```

- [ ] **Step 2: Export stripDtd from HWPX parser**

In `src/hwpx/parser.ts`, change line 125 from:

```typescript
function stripDtd(xml: string): string {
```

to:

```typescript
export function stripDtd(xml: string): string {
```

- [ ] **Step 3: Run existing tests to confirm no regressions**

Run: `node --import tsx --test tests/detect.test.ts tests/precheck-zip.test.ts tests/integration.test.ts`
Expected: All existing tests PASS (FileType union change has no runtime impact; stripDtd export is additive).

- [ ] **Step 4: Commit**

```bash
git add src/types.ts src/hwpx/parser.ts
git commit -m "chore: add 'docx' to FileType union, export stripDtd from HWPX parser"
```

---

### Task 2: ZIP Central Directory Scanner + Format Detection

**Files:**
- Modify: `src/detect.ts`
- Test: `tests/detect.test.ts`

- [ ] **Step 1: Write failing tests for DOCX detection**

Add to `tests/detect.test.ts`. First add `import JSZip from "jszip"` to the file's import block at the top (alongside existing imports). Then append this test block:

```typescript
// 파일 상단 import 블록에 추가:
// import JSZip from "jszip"

describe("DOCX detection", () => {
  it("detects DOCX ZIP with [Content_Types].xml + word/", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file("word/document.xml", '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body></w:body></w:document>')
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    assert.equal(detectFormat(buf), "docx")
  })

  it("falls back to hwpx for ZIP without word/", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", "<Types/>")
    zip.file("xl/workbook.xml", "<workbook/>")
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    assert.equal(detectFormat(buf), "hwpx")
  })

  it("falls back to hwpx for HWPX ZIP", async () => {
    const zip = new JSZip()
    zip.file("Contents/content.hpf", "<package/>")
    zip.file("Contents/section0.xml", "<sec/>")
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    assert.equal(detectFormat(buf), "hwpx")
  })

  it("falls back to hwpx when CD scan fails on tiny buffer", () => {
    const buf = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0]).buffer
    assert.equal(detectFormat(buf), "hwpx")
  })
})
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --import tsx --test tests/detect.test.ts`
Expected: New DOCX tests FAIL (detectFormat returns "hwpx" for all ZIPs).

- [ ] **Step 3: Implement scanZipCentralDirectory and update detectFormat**

Replace `src/detect.ts` with:

```typescript
/** 매직 바이트 + ZIP CD 기반 파일 포맷 감지 */

import type { FileType } from "./types.js"

/** 매직 바이트 뷰 생성 (복사 없이 view) */
function magicBytes(buffer: ArrayBuffer): Uint8Array {
  return new Uint8Array(buffer, 0, Math.min(4, buffer.byteLength))
}

/** ZIP (PK\x03\x04) 매직바이트 검사 */
export function isHwpxFile(buffer: ArrayBuffer): boolean {
  const b = magicBytes(buffer)
  return b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04
}

/** DOCX 감지 — ZIP 매직바이트 + CD에서 [Content_Types].xml과 word/ 존재 확인 */
export function isDocxFile(buffer: ArrayBuffer): boolean {
  if (!isHwpxFile(buffer)) return false
  const names = scanZipCentralDirectory(buffer)
  return hasDocxSignature(names)
}

/** HWP 5.x (OLE2 바이너리 한컴 문서): \xD0\xCF\x11\xE0 */
export function isOldHwpFile(buffer: ArrayBuffer): boolean {
  const b = magicBytes(buffer)
  return b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0
}

/** PDF 문서: %PDF */
export function isPdfFile(buffer: ArrayBuffer): boolean {
  const b = magicBytes(buffer)
  return b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46
}

/** 버퍼로부터 파일 포맷 감지 */
export function detectFormat(buffer: ArrayBuffer): FileType {
  if (buffer.byteLength < 4) return "unknown"
  if (isHwpxFile(buffer)) {
    const names = scanZipCentralDirectory(buffer)
    if (hasDocxSignature(names)) return "docx"
    return "hwpx"
  }
  if (isOldHwpFile(buffer)) return "hwp"
  if (isPdfFile(buffer)) return "pdf"
  return "unknown"
}

/** DOCX 판별: [Content_Types].xml (대소문자 무시) + word/ 접두사 엔트리 존재 */
function hasDocxSignature(names: string[]): boolean {
  let hasContentTypes = false
  let hasWord = false
  for (const name of names) {
    if (name.toLowerCase() === "[content_types].xml") hasContentTypes = true
    if (name.toLowerCase().startsWith("word/")) hasWord = true
    if (hasContentTypes && hasWord) return true
  }
  return false
}

/**
 * ZIP Central Directory에서 파일명 목록만 동기 추출.
 * EOCD → CD offset → CD 엔트리 순회. 실패 시 빈 배열 반환.
 */
function scanZipCentralDirectory(buffer: ArrayBuffer): string[] {
  try {
    const data = new DataView(buffer)
    const len = buffer.byteLength
    if (len < 22) return []

    // EOCD 시그니처 탐색 (뒤에서부터)
    const searchStart = Math.max(0, len - 22 - 65535)
    let eocdOffset = -1
    for (let i = len - 22; i >= searchStart; i--) {
      if (data.getUint32(i, true) === 0x06054b50) { eocdOffset = i; break }
    }
    if (eocdOffset < 0) return []

    const entryCount = data.getUint16(eocdOffset + 10, true)
    const cdSize = data.getUint32(eocdOffset + 12, true)
    const cdOffset = data.getUint32(eocdOffset + 16, true)

    if (cdOffset + cdSize > len) return []

    // CD 엔트리에서 파일명 추출
    const names: string[] = []
    let pos = cdOffset
    for (let i = 0; i < entryCount && pos + 46 <= cdOffset + cdSize; i++) {
      if (data.getUint32(pos, true) !== 0x02014b50) break
      const nameLen = data.getUint16(pos + 28, true)
      const extraLen = data.getUint16(pos + 30, true)
      const commentLen = data.getUint16(pos + 32, true)

      if (pos + 46 + nameLen > len) break
      const nameBytes = new Uint8Array(buffer, pos + 46, nameLen)
      const name = new TextDecoder().decode(nameBytes)
      names.push(name)

      pos += 46 + nameLen + extraLen + commentLen
    }

    return names
  } catch {
    return []
  }
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --import tsx --test tests/detect.test.ts`
Expected: ALL tests PASS (including existing HWP, PDF tests).

- [ ] **Step 5: Commit**

```bash
git add src/detect.ts tests/detect.test.ts
git commit -m "feat: ZIP CD scan for DOCX vs HWPX detection"
```

---

### Task 3: DOCX Parser — Core Framework + Paragraphs

**Files:**
- Create: `src/docx/parser.ts`
- Test: `tests/docx.test.ts`

- [ ] **Step 1: Write failing test for basic paragraph parsing**

Create `tests/docx.test.ts`:

```typescript
import { describe, it } from "node:test"
import assert from "node:assert/strict"
import JSZip from "jszip"
import { parseDocxDocument } from "../src/docx/parser.js"

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`

const EMPTY_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>
`

async function makeDocxZip(documentXml: string, extras?: Record<string, string>): Promise<ArrayBuffer> {
  const zip = new JSZip()
  zip.file("[Content_Types].xml", CONTENT_TYPES)
  zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
  zip.file("word/document.xml", documentXml)
  if (extras) {
    for (const [path, content] of Object.entries(extras)) {
      zip.file(path, content)
    }
  }
  return zip.generateAsync({ type: "arraybuffer" })
}

function wrapBody(bodyContent: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>${bodyContent}</w:body>
</w:document>`
}

describe("DOCX parser — paragraphs", () => {
  it("extracts plain paragraph text", async () => {
    const xml = wrapBody(`
      <w:p><w:r><w:t>Hello World</w:t></w:r></w:p>
      <w:p><w:r><w:t>Second paragraph</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("Hello World"))
    assert.ok(result.markdown.includes("Second paragraph"))
    assert.equal(result.blocks.length, 2)
    assert.equal(result.blocks[0].type, "paragraph")
    assert.equal(result.blocks[0].text, "Hello World")
  })

  it("handles empty paragraph (no runs)", async () => {
    const xml = wrapBody(`
      <w:p><w:r><w:t>Before</w:t></w:r></w:p>
      <w:p><w:pPr/></w:p>
      <w:p><w:r><w:t>After</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.ok(!result.markdown.includes("\n\n\n"))
  })

  it("preserves xml:space whitespace", async () => {
    const xml = wrapBody(`
      <w:p>
        <w:r><w:t xml:space="preserve">Hello </w:t></w:r>
        <w:r><w:t>World</w:t></w:r>
      </w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.ok(result.blocks[0].text?.includes("Hello World"))
  })

  it("handles special run elements (br, tab)", async () => {
    const xml = wrapBody(`
      <w:p>
        <w:r><w:t>Line1</w:t></w:r>
        <w:r><w:br/></w:r>
        <w:r><w:t>Line2</w:t></w:r>
        <w:r><w:tab/></w:r>
        <w:r><w:t>Tabbed</w:t></w:r>
      </w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.ok(result.blocks[0].text?.includes("Line1\nLine2"))
    assert.ok(result.blocks[0].text?.includes("Tabbed"))
  })

  it("handles page break br separately from line break", async () => {
    const xml = wrapBody(`
      <w:p>
        <w:r><w:t>Before</w:t></w:r>
        <w:r><w:br w:type="page"/></w:r>
        <w:r><w:t>After</w:t></w:r>
      </w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    // page break should not produce a simple \n like line break
    assert.ok(result.blocks.length >= 1)
  })

  it("parses document without w: namespace prefix", async () => {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <body><p><r><t>No prefix</t></r></p></body>
</document>`
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.ok(result.blocks.some(b => b.text?.includes("No prefix")))
  })

  it("throws on missing word/document.xml", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", CONTENT_TYPES)
    zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    await assert.rejects(() => parseDocxDocument(buf), { name: "KordocError" })
  })
})
```

- [ ] **Step 2: Run test to verify it fails**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: FAIL (module not found).

- [ ] **Step 3: Implement core DOCX parser framework**

Create `src/docx/parser.ts` with: ZIP loading, security checks, XML namespace helpers, paragraph/run text extraction, and the main `parseDocxDocument()` function. This is the largest step (~300 lines for the core framework).

Key implementation points:
- Import `JSZip`, `DOMParser` from `@xmldom/xmldom`, `precheckZipSize` and `stripDtd` from `../hwpx/parser.js`
- Import `blocksToMarkdown`, `buildTable`, `convertTableToText`, `MAX_COLS`, `MAX_ROWS` from `../table/builder.js`
- Import `KordocError`, `isPathTraversal` from `../utils.js`
- Import `parsePageRange` from `../page-range.js`
- Implement `getElements(parent, tagAliases)` for namespace fallback
- Implement `extractRunText(run)` handling `w:t`, `w:br`, `w:tab`, `w:noBreakHyphen`, `w:softHyphen`
- Implement `extractParagraphText(p, relsMap)` combining runs + hyperlinks + footnote refs
- Implement `parseDocxDocument(buffer, options)` with ZIP unpack → body traversal → IRBlock[] → markdown
- Implement `extractDocxMetadataOnly(buffer)` for lightweight MCP metadata extraction
- Constants: `MAX_DECOMPRESS_SIZE = 100 * 1024 * 1024`, `MAX_ZIP_ENTRIES = 500`

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: All 5 paragraph tests PASS.

- [ ] **Step 5: Commit**

```bash
git add src/docx/parser.ts tests/docx.test.ts
git commit -m "feat: DOCX parser core — paragraph extraction with run elements"
```

---

### Task 4: DOCX Parser — Headings (Style + Font Size)

**Files:**
- Modify: `src/docx/parser.ts`
- Modify: `tests/docx.test.ts`

- [ ] **Step 1: Write failing tests for heading detection**

Add to `tests/docx.test.ts`:

```typescript
describe("DOCX parser — headings", () => {
  it("detects heading via pStyle", async () => {
    const xml = wrapBody(`
      <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
        <w:r><w:t>Title</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
        <w:r><w:t>Subtitle</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].type, "heading")
    assert.equal(result.blocks[0].level, 1)
    assert.equal(result.blocks[1].type, "heading")
    assert.equal(result.blocks[1].level, 2)
  })

  it("detects heading via font size ratio", async () => {
    const stylesXml = `<?xml version="1.0"?>
    <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:styleId="Big">
        <w:rPr><w:sz w:val="48"/></w:rPr>
      </w:style>
      <w:style w:type="paragraph" w:styleId="Normal">
        <w:rPr><w:sz w:val="24"/></w:rPr>
      </w:style>
    </w:styles>`
    const xml = wrapBody(`
      <w:p><w:pPr><w:pStyle w:val="Big"/></w:pPr>
        <w:r><w:t>Big Heading</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>
        <w:r><w:t>Normal text</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>
        <w:r><w:t>More text</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/styles.xml": stylesXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].type, "heading")
    assert.ok(result.blocks[0].level! <= 2)
  })

  it("builds outline from headings", async () => {
    const xml = wrapBody(`
      <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
        <w:r><w:t>Chapter 1</w:t></w:r></w:p>
      <w:p><w:r><w:t>Body text</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.ok(result.outline)
    assert.equal(result.outline!.length, 1)
    assert.equal(result.outline![0].text, "Chapter 1")
    assert.equal(result.outline![0].level, 1)
  })
})
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: Heading tests FAIL.

- [ ] **Step 3: Add heading detection to parser**

In `src/docx/parser.ts`, implement:
- `parseDocxStyles(zip)` — read `word/styles.xml`, extract style→heading level mapping and style→fontSize mapping
- `detectDocxHeadings(blocks, styleMap)` — font-size-ratio heading detection (1.5x→H1, 1.3x→H2, 1.15x→H3)
- Update paragraph processing to check `w:pPr/w:pStyle` for HeadingN styles
- Build outline from heading blocks at the end of `parseDocxDocument()`

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: All PASS.

- [ ] **Step 5: Commit**

```bash
git add src/docx/parser.ts tests/docx.test.ts
git commit -m "feat: DOCX heading detection — style-based + font-size ratio"
```

---

### Task 5: DOCX Parser — Tables (3-Stage Processing)

**Files:**
- Modify: `src/docx/parser.ts`
- Modify: `tests/docx.test.ts`

- [ ] **Step 1: Write failing tests for table parsing**

Add to `tests/docx.test.ts`:

```typescript
describe("DOCX parser — tables", () => {
  it("parses basic 2x2 table", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
        <w:tr>
          <w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")
    assert.ok(tbl?.table)
    assert.equal(tbl!.table!.rows, 2)
    assert.equal(tbl!.table!.cols, 2)
    assert.equal(tbl!.table!.cells[0][0].text, "A1")
  })

  it("handles colSpan via gridSpan", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr>
          <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Merged</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")!.table!
    assert.equal(tbl.cols, 3)
    assert.equal(tbl.cells[0][0].colSpan, 2)
    assert.equal(tbl.cells[0][0].text, "Merged")
  })

  it("handles rowSpan via vMerge", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
        <w:tr>
          <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")!.table!
    assert.equal(tbl.cells[0][0].rowSpan, 2)
    assert.equal(tbl.cells[0][0].text, "Span")
  })

  it("falls back when tblGrid is missing", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")!.table!
    assert.equal(tbl.cols, 2)
  })

  it("handles vMerge restart without continue = rowSpan 1", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
        <w:tr>
          <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Solo</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Next</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")!.table!
    assert.equal(tbl.cells[0][0].rowSpan, 1)
    assert.equal(tbl.cells[0][0].text, "Solo")
  })

  it("ignores orphaned vMerge continue without restart", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
        <w:tr>
          <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>Orphan</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")!.table!
    assert.equal(tbl.rows, 1)
  })

  it("clamps gridSpan exceeding numGridCols", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr>
          <w:tc><w:tcPr><w:gridSpan w:val="5"/></w:tcPr><w:p><w:r><w:t>Wide</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")
    assert.ok(tbl)
  })

  it("converts nested table to text", async () => {
    const xml = wrapBody(`
      <w:tbl>
        <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
        <w:tr>
          <w:tc>
            <w:tbl>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:p><w:r><w:t>Nested</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
          </w:tc>
        </w:tr>
      </w:tbl>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    const tbl = result.blocks.find(b => b.type === "table")!.table!
    assert.ok(tbl.cells[0][0].text.includes("Nested"))
  })
})
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: Table tests FAIL.

- [ ] **Step 3: Implement 3-stage table processing**

In `src/docx/parser.ts`, implement:
- `parseTable(tblElement, relsMap)` — 3-stage: tblGrid → vMerge map → CellContext[][] → buildTable()
- `getGridColCount(tbl)` — read `w:tblGrid/w:gridCol` count, fallback to max gridSpan sum
- `buildVMergeMap(rows, numGridCols)` — Pass 1: track mergeStarts/mergeCounts per column
- `buildCellRows(rows, vMergeMap, numGridCols, relsMap)` — Pass 2: construct CellContext[][]
- Handle nested `w:tbl` inside `w:tc` via `convertTableToText()`
- Add table block creation to body traversal in `parseDocxDocument()`

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: All PASS.

- [ ] **Step 5: Commit**

```bash
git add src/docx/parser.ts tests/docx.test.ts
git commit -m "feat: DOCX table parsing — 3-stage gridSpan/vMerge processing"
```

---

### Task 6: DOCX Parser — Lists, Hyperlinks, Footnotes

**Files:**
- Modify: `src/docx/parser.ts`
- Modify: `tests/docx.test.ts`

- [ ] **Step 1: Write failing tests for lists, hyperlinks, footnotes**

Add to `tests/docx.test.ts`:

```typescript
describe("DOCX parser — lists", () => {
  it("detects ordered list (decimal)", async () => {
    const numberingXml = `<?xml version="1.0"?>
    <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`
    const xml = wrapBody(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>First item</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/numbering.xml": numberingXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].type, "list")
    assert.equal(result.blocks[0].listType, "ordered")
  })

  it("detects Korean ganada as ordered", async () => {
    const numberingXml = `<?xml version="1.0"?>
    <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="ganada"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`
    const xml = wrapBody(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>가 항목</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/numbering.xml": numberingXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].listType, "ordered")
  })

  it("detects unordered list (bullet)", async () => {
    const numberingXml = `<?xml version="1.0"?>
    <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`
    const xml = wrapBody(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>Bullet item</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/numbering.xml": numberingXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].type, "list")
    assert.equal(result.blocks[0].listType, "unordered")
  })

  it("falls back when numId not found in numbering.xml", async () => {
    const numberingXml = `<?xml version="1.0"?>
    <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`
    const xml = wrapBody(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="99"/></w:numPr></w:pPr>
        <w:r><w:t>Unknown numId</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/numbering.xml": numberingXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].type, "list")
    assert.equal(result.blocks[0].listType, "unordered")
  })

  it("handles nested list (ilvl > 0)", async () => {
    const numberingXml = `<?xml version="1.0"?>
    <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>
        <w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`
    const xml = wrapBody(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>Parent</w:t></w:r></w:p>
      <w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>Child</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/numbering.xml": numberingXml })
    const result = await parseDocxDocument(buf)
    assert.ok(result.blocks.length >= 1)
    assert.equal(result.blocks[0].type, "list")
  })

  it("numFmt=none produces paragraph, not list", async () => {
    const numberingXml = `<?xml version="1.0"?>
    <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0"><w:numFmt w:val="none"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
    </w:numbering>`
    const xml = wrapBody(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>Indented only</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/numbering.xml": numberingXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].type, "paragraph")
  })

  it("falls back to unordered when numbering.xml missing", async () => {
    const xml = wrapBody(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="99"/></w:numPr></w:pPr>
        <w:r><w:t>Item</w:t></w:r></w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].type, "list")
    assert.equal(result.blocks[0].listType, "unordered")
  })
})

describe("DOCX parser — hyperlinks + footnotes", () => {
  it("resolves external hyperlink via rels", async () => {
    const rels = `<?xml version="1.0"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
    </Relationships>`
    const xml = wrapBody(`
      <w:p><w:hyperlink r:id="rId1"><w:r><w:t>Link text</w:t></w:r></w:hyperlink></w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/_rels/document.xml.rels": rels })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].href, "https://example.com")
    assert.ok(result.blocks[0].text?.includes("Link text"))
  })

  it("internal anchor has no href", async () => {
    const xml = wrapBody(`
      <w:p><w:hyperlink w:anchor="bookmark1"><w:r><w:t>Internal</w:t></w:r></w:hyperlink></w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].href, undefined)
    assert.ok(result.blocks[0].text?.includes("Internal"))
  })

  it("extracts footnote reference", async () => {
    const footnotesXml = `<?xml version="1.0"?>
    <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:footnote w:id="1"><w:p><w:r><w:t>Footnote text here</w:t></w:r></w:p></w:footnote>
    </w:footnotes>`
    const xml = wrapBody(`
      <w:p>
        <w:r><w:t>Main text</w:t></w:r>
        <w:r><w:footnoteReference w:id="1"/></w:r>
      </w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/footnotes.xml": footnotesXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].footnoteText, "Footnote text here")
  })

  it("extracts endnote reference", async () => {
    const endnotesXml = `<?xml version="1.0"?>
    <w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:endnote w:id="1"><w:p><w:r><w:t>Endnote text</w:t></w:r></w:p></w:endnote>
    </w:endnotes>`
    const xml = wrapBody(`
      <w:p>
        <w:r><w:t>Main</w:t></w:r>
        <w:r><w:endnoteReference w:id="1"/></w:r>
      </w:p>
    `)
    const buf = await makeDocxZip(xml, { "word/endnotes.xml": endnotesXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].footnoteText, "Endnote text")
  })

  it("resolves rId from correct part rels (no collision)", async () => {
    const docRels = `<?xml version="1.0"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://doc-link.com" TargetMode="External"/>
    </Relationships>`
    const fnRels = `<?xml version="1.0"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://footnote-link.com" TargetMode="External"/>
    </Relationships>`
    const footnotesXml = `<?xml version="1.0"?>
    <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <w:footnote w:id="1"><w:p><w:hyperlink r:id="rId1"><w:r><w:t>FN link</w:t></w:r></w:hyperlink></w:p></w:footnote>
    </w:footnotes>`
    const xml = wrapBody(`
      <w:p>
        <w:hyperlink r:id="rId1"><w:r><w:t>Doc link</w:t></w:r></w:hyperlink>
        <w:r><w:footnoteReference w:id="1"/></w:r>
      </w:p>
    `)
    const buf = await makeDocxZip(xml, {
      "word/_rels/document.xml.rels": docRels,
      "word/_rels/footnotes.xml.rels": fnRels,
      "word/footnotes.xml": footnotesXml,
    })
    const result = await parseDocxDocument(buf)
    // 문서 본문: rId1 → doc-link.com (document.xml.rels에서 해석)
    assert.equal(result.blocks[0].href, "https://doc-link.com")
    // 각주 내 하이퍼링크: 같은 rId1이지만 → footnote-link.com (footnotes.xml.rels에서 해석)
    // footnoteText에 각주 내 링크 텍스트가 포함됨을 검증
    assert.ok(result.blocks[0].footnoteText?.includes("FN link"))
  })

  it("handles missing rId gracefully (no href)", async () => {
    const xml = wrapBody(`
      <w:p><w:hyperlink r:id="rId999"><w:r><w:t>Broken link</w:t></w:r></w:hyperlink></w:p>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.equal(result.blocks[0].href, undefined)
    assert.ok(result.blocks[0].text?.includes("Broken link"))
  })
})
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: List/hyperlink/footnote tests FAIL.

- [ ] **Step 3: Implement lists, hyperlinks, footnotes**

In `src/docx/parser.ts`, implement:
- `parseNumberingMap(zip)` — read `word/numbering.xml`, build numId+ilvl → listType map
- `ORDERED_NUMFMTS` set including all Korean values (ganada, chosung, koreanDigital, koreanCounting, koreanLegal, koreanDigital2)
- `UNORDERED_NUMFMTS` set (bullet, numberInDash)
- `parseRelsMap(zip, path)` — generic function to parse any `.rels` file into `Map<rId, url>`
- `parseFootnotes(zip, relsMap)` — read `word/footnotes.xml` + `word/endnotes.xml`
- Update paragraph processing for `w:numPr`, `w:hyperlink`, `w:footnoteReference`, `w:endnoteReference`

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: All PASS.

- [ ] **Step 5: Commit**

```bash
git add src/docx/parser.ts tests/docx.test.ts
git commit -m "feat: DOCX lists (Korean numFmt), hyperlinks, footnotes"
```

---

### Task 7: DOCX Parser — Metadata + Sections + Security

**Files:**
- Modify: `src/docx/parser.ts`
- Modify: `tests/docx.test.ts`

- [ ] **Step 1: Write failing tests**

Add to `tests/docx.test.ts`:

```typescript
describe("DOCX parser — metadata", () => {
  it("extracts Dublin Core metadata", async () => {
    const coreXml = `<?xml version="1.0"?>
    <cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                       xmlns:dc="http://purl.org/dc/elements/1.1/"
                       xmlns:dcterms="http://purl.org/dc/terms/">
      <dc:title>Test Document</dc:title>
      <dc:creator>Kim</dc:creator>
      <dcterms:created>2026-01-15T10:00:00Z</dcterms:created>
    </cp:coreProperties>`
    const xml = wrapBody(`<w:p><w:r><w:t>Content</w:t></w:r></w:p>`)
    const buf = await makeDocxZip(xml, { "docProps/core.xml": coreXml })
    const result = await parseDocxDocument(buf)
    assert.equal(result.metadata?.title, "Test Document")
    assert.equal(result.metadata?.author, "Kim")
    assert.ok(result.metadata?.createdAt?.includes("2026"))
  })

  it("returns empty metadata when docProps/core.xml missing", async () => {
    const xml = wrapBody(`<w:p><w:r><w:t>Content</w:t></w:r></w:p>`)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.equal(result.metadata?.title, undefined)
  })
})

describe("DOCX parser — sections", () => {
  it("detects mid-document section break in pPr", async () => {
    const xml = wrapBody(`
      <w:p><w:r><w:t>Section 1 content</w:t></w:r>
        <w:pPr><w:sectPr/></w:pPr></w:p>
      <w:p><w:r><w:t>Section 2 content</w:t></w:r></w:p>
      <w:sectPr/>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.equal(result.metadata?.pageCount, 2)
    assert.ok(result.markdown.includes("Section 1"))
    assert.ok(result.markdown.includes("Section 2"))
  })

  it("filters by pages option", async () => {
    const xml = wrapBody(`
      <w:p><w:r><w:t>Section 1</w:t></w:r>
        <w:pPr><w:sectPr/></w:pPr></w:p>
      <w:p><w:r><w:t>Section 2</w:t></w:r></w:p>
      <w:sectPr/>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf, { pages: "2" })
    assert.ok(!result.markdown.includes("Section 1"))
    assert.ok(result.markdown.includes("Section 2"))
  })

  it("single section document with pages=1 returns all content", async () => {
    const xml = wrapBody(`
      <w:p><w:r><w:t>Only section</w:t></w:r></w:p>
      <w:sectPr/>
    `)
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf, { pages: "1" })
    assert.ok(result.markdown.includes("Only section"))
  })
})

describe("DOCX parser — isDocxFile", () => {
  it("returns true for valid DOCX", async () => {
    const { isDocxFile } = await import("../src/detect.js")
    const xml = wrapBody(`<w:p><w:r><w:t>Test</w:t></w:r></w:p>`)
    const buf = await makeDocxZip(xml)
    assert.equal(isDocxFile(buf), true)
  })

  it("returns false for HWPX ZIP", async () => {
    const { isDocxFile } = await import("../src/detect.js")
    const zip = new JSZip()
    zip.file("Contents/content.hpf", "<package/>")
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    assert.equal(isDocxFile(buf), false)
  })
})

describe("DOCX parser — security", () => {
  it("rejects ZIP bomb", async () => {
    // 빈 ZIP에 huge uncompressed size 선언은 precheckZipSize에서 잡힘
    // 실제 테스트: 엔트리 수 초과
    const zip = new JSZip()
    zip.file("[Content_Types].xml", CONTENT_TYPES)
    zip.file("word/document.xml", wrapBody("<w:p/>"))
    zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
    for (let i = 0; i < 501; i++) {
      zip.file(`word/junk${i}.xml`, "<x/>")
    }
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    await assert.rejects(() => parseDocxDocument(buf), /ZIP 엔트리 수 초과/)
  })

  it("strips DOCTYPE for XXE prevention", async () => {
    const xml = `<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe "pwned">]>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body>
    </w:document>`
    const buf = await makeDocxZip(xml)
    const result = await parseDocxDocument(buf)
    assert.ok(!result.markdown.includes("pwned"))
  })

  it("blocks path traversal in ZIP entry names", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", CONTENT_TYPES)
    zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
    zip.file("word/document.xml", wrapBody(`<w:p><w:r><w:t>OK</w:t></w:r></w:p>`))
    zip.file("word/../../../etc/passwd", "malicious")
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    // parseDocxDocument should either skip the traversal entry or complete without exposing it
    const result = await parseDocxDocument(buf)
    assert.ok(!result.markdown.includes("malicious"))
  })

  it("rejects excessive cumulative decompression", async () => {
    // Create a DOCX where a single XML entry is very large when decompressed
    const zip = new JSZip()
    zip.file("[Content_Types].xml", CONTENT_TYPES)
    zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
    // 101MB of repeated text to exceed MAX_DECOMPRESS_SIZE (100MB)
    const huge = "<w:t>" + "A".repeat(101 * 1024 * 1024) + "</w:t>"
    zip.file("word/document.xml", wrapBody(`<w:p><w:r>${huge}</w:r></w:p>`))
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    await assert.rejects(() => parseDocxDocument(buf), /크기 초과/)
  })
})
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: Metadata/section/security tests FAIL.

- [ ] **Step 3: Implement metadata, sections, security**

In `src/docx/parser.ts`, implement:
- `extractDocxMetadata(zip)` — read `docProps/core.xml` Dublin Core (reuse HWPX's DC namespace pattern)
- Section tracking: detect `w:pPr/w:sectPr` during body traversal, count sections, apply pageFilter
- `extractDocxMetadataOnly(buffer)` — lightweight export for MCP `parse_metadata`
- Security: `precheckZipSize()` call at start, `stripDtd()` on all XML strings, entry count validation post-load, cumulative decompression tracking

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --import tsx --test tests/docx.test.ts`
Expected: All PASS.

- [ ] **Step 5: Commit**

```bash
git add src/docx/parser.ts tests/docx.test.ts
git commit -m "feat: DOCX metadata, section filtering, security checks"
```

---

### Task 8: Integration — index.ts, CLI, Watch

**Files:**
- Modify: `src/index.ts`
- Modify: `src/cli.ts`
- Modify: `src/watch.ts`
- Modify: `tests/integration.test.ts`

- [ ] **Step 1: Write failing integration test**

Add to `tests/integration.test.ts`. First add `parseDocx` to the existing import from `"../src/index.js"` at the top of the file (line 14: `import { parse, parseHwpx, parseHwp, parsePdf, detectFormat } from "../src/index.js"` → add `parseDocx`). Then append this test block:

```typescript
// 기존 import 수정 (파일 상단 line 14):
// import { parse, parseHwpx, parseHwp, parsePdf, parseDocx, detectFormat } from "../src/index.js"

describe("DOCX integration", () => {
  it("parse() auto-detects DOCX", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file("word/_rels/document.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
    zip.file("word/document.xml", '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>DOCX test</w:t></w:r></w:p></w:body></w:document>')
    const buf = await zip.generateAsync({ type: "arraybuffer" })

    const result = await parse(buf)
    assert.equal(result.success, true)
    assert.equal(result.fileType, "docx")
    if (result.success) {
      assert.ok(result.markdown.includes("DOCX test"))
    }
  })

  it("parseDocx() works directly", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file("word/_rels/document.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
    zip.file("word/document.xml", '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Direct call</w:t></w:r></w:p></w:body></w:document>')
    const buf = await zip.generateAsync({ type: "arraybuffer" })

    const result = await parseDocx(buf)
    assert.equal(result.success, true)
    assert.equal(result.fileType, "docx")
  })

  it("markdown output includes headings, tables, and lists", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file("word/_rels/document.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
    zip.file("word/document.xml", `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
      <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>My Title</w:t></w:r></w:p>
      <w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
        <w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>
      </w:tbl>
      <w:p><w:r><w:t>Body text</w:t></w:r></w:p>
    </w:body></w:document>`)
    const buf = await zip.generateAsync({ type: "arraybuffer" })

    const result = await parse(buf)
    assert.equal(result.success, true)
    if (result.success) {
      assert.ok(result.markdown.includes("My Title"))
      assert.ok(result.markdown.includes("A"))
      assert.ok(result.blocks.some(b => b.type === "heading"))
      assert.ok(result.blocks.some(b => b.type === "table"))
    }
  })

  // 로컬 실제 DOCX 파일 테스트 (있으면 실행, 없으면 skip)
  const docxFixturePath = resolve(dirname(fileURLToPath(import.meta.url)), "fixtures/sample.docx")
  const hasDocxFixture = existsSync(docxFixturePath)

  ;(hasDocxFixture ? it : it.skip)("parses real DOCX file", async () => {
    const buf = readFileSync(docxFixturePath)
    const result = await parse(toArrayBuffer(buf))
    assert.equal(result.success, true)
    assert.equal(result.fileType, "docx")
    if (result.success) {
      assert.ok(result.markdown.length > 0)
      assert.ok(result.blocks.length > 0)
    }
  })
})
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --import tsx --test tests/integration.test.ts`
Expected: DOCX integration tests FAIL (parseDocx not exported).

- [ ] **Step 3: Update index.ts**

In `src/index.ts`:
- Add `import { parseDocxDocument } from "./docx/parser.js"`
- Add `case "docx": return parseDocx(buffer, options)` in parse() switch
- Add `parseDocx()` function (same pattern as `parseHwpx()`)
- Update re-export: `export { detectFormat, isHwpxFile, isOldHwpFile, isPdfFile, isDocxFile } from "./detect.js"`

- [ ] **Step 4: Update cli.ts**

In `src/cli.ts`:
- Line 13: `.description("모두 파싱해버리겠다 — HWP, HWPX, PDF, DOCX → Markdown")`
- Line 15: `.argument("<files...>", "변환할 파일 경로 (HWP, HWPX, PDF, DOCX)")`

- [ ] **Step 5: Update watch.ts**

In `src/watch.ts`, line 9:

```typescript
const SUPPORTED_EXTENSIONS = new Set([".hwp", ".hwpx", ".pdf", ".docx"])
```

- [ ] **Step 6: Run all tests**

Run: `node --import tsx --test tests/*.test.ts`
Expected: All PASS (including integration + all regressions).

- [ ] **Step 7: Commit**

```bash
git add src/index.ts src/cli.ts src/watch.ts tests/integration.test.ts
git commit -m "feat: integrate DOCX parser into index/CLI/watch"
```

---

### Task 9: Integration — MCP Server (8 Change Points)

**Files:**
- Modify: `src/mcp.ts`

- [ ] **Step 1: Apply all 8 MCP change points**

In `src/mcp.ts`:

1. Line 15 — `ALLOWED_EXTENSIONS`:
```typescript
const ALLOWED_EXTENSIONS = new Set([".hwp", ".hwpx", ".pdf", ".docx"])
```

2. Line 50 — `parse_document` description:
```typescript
"한국 문서 파일(HWP, HWPX, PDF, DOCX)을 마크다운으로 변환합니다. 파일 경로를 입력하면 포맷을 자동 감지하여 텍스트를 추출합니다."
```

3. Line 52 — `parse_document` file_path param:
```typescript
z.string().min(1).describe("파싱할 문서 파일의 절대 경로 (HWP, HWPX, PDF, DOCX)")
```

4. Line 114 — `detect_format` description:
```typescript
"파일의 포맷을 매직 바이트로 감지합니다 (hwpx, hwp, pdf, docx, unknown)."
```

5. Lines 118-141 — `detect_format` handler: **전체 교체** (기존 16바이트 읽기 → 전체 파일 읽기):
```typescript
async ({ file_path }) => {
  try {
    const resolved = safePath(file_path)
    const fileSize = statSync(resolved).size
    if (fileSize > MAX_FILE_SIZE) {
      return { content: [{ type: "text", text: `파일이 너무 큽니다: ${(fileSize / 1024 / 1024).toFixed(1)}MB` }], isError: true }
    }
    // ZIP 감지를 위해 전체 파일 읽기 (CD가 파일 끝에 위치)
    const buf = readFileSync(resolved)
    const buffer = toArrayBuffer(buf)
    const format = detectFormat(buffer)
    return { content: [{ type: "text", text: `${file_path}: ${format}` }] }
  } catch (err) {
    return { content: [{ type: "text", text: `오류: ${sanitizeError(err)}` }], isError: true }
  }
}
```

6. `parse_metadata` switch — `default:` 앞에 **삽입** (line 168 앞, 기존 case들 유지):
```typescript
case "docx":
  metadata = await extractDocxMetadataOnly(buffer)
  break
```
Add import at top: `import { extractDocxMetadataOnly } from "./docx/parser.js"`

7. Line 191 — `parse_pages` description:
```typescript
"문서의 특정 페이지/섹션 범위만 파싱합니다. PDF는 정확한 페이지, HWP/HWPX/DOCX는 섹션 단위 근사치입니다."
```

8. Line 299 — `compare_documents` description:
```typescript
"두 한국 문서 파일을 비교하여 추가/삭제/변경된 블록을 표시합니다. 신구대조표 생성에 활용됩니다. 크로스 포맷(HWP↔HWPX↔DOCX) 비교 가능."
```

- [ ] **Step 2: Run all tests**

Run: `node --import tsx --test tests/*.test.ts`
Expected: All PASS.

- [ ] **Step 3: Commit**

```bash
git add src/mcp.ts
git commit -m "feat: update MCP server for DOCX support (8 change points)"
```

---

### Task 10: Fixture Generation + Final Verification

**Files:**
- Modify: `tests/fixtures/generate.ts`
- Create: `tests/fixtures/dummy.docx`

- [ ] **Step 1: Add DOCX generation to generate.ts**

Add to `tests/fixtures/generate.ts`:

```typescript
async function generateDocx() {
  const zip = new JSZip()

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>서면자문 의견서</w:t></w:r></w:p>
    <w:p><w:r><w:t>본 의견서는 테스트 목적으로 작성된 더미 DOCX 문서입니다.</w:t></w:r></w:p>
    <w:tbl>
      <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
      <w:tr>
        <w:tc><w:p><w:r><w:t>항목</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>내용</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>자문위원</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>홍길동</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>해당 사업은 적정하게 추진되고 있습니다.</w:t></w:r></w:p>
    <w:sectPr/>
  </w:body>
</w:document>`

  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>
`

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/">
  <dc:title>서면자문 의견서</dc:title>
  <dc:creator>홍길동</dc:creator>
  <dcterms:created>2026-03-30T09:00:00Z</dcterms:created>
</cp:coreProperties>`

  zip.file("[Content_Types].xml", contentTypes)
  zip.file("word/document.xml", documentXml)
  zip.file("word/_rels/document.xml.rels", rels)
  zip.file("docProps/core.xml", coreXml)

  const buf = await zip.generateAsync({ type: "nodebuffer" })
  writeFileSync(resolve(__dirname, "dummy.docx"), buf)
  console.log("generated: dummy.docx")
}
```

Update the bottom of the file:

```typescript
async function main() {
  await generateHwpx()
  await generateDocx()
}
main()
```

- [ ] **Step 2: Generate fixture**

Run: `npx tsx tests/fixtures/generate.ts`
Expected: `generated: dummy.hwpx` and `generated: dummy.docx` printed.

- [ ] **Step 3: Run full test suite**

Run: `node --import tsx --test tests/*.test.ts`
Expected: ALL tests PASS.

- [ ] **Step 4: Build**

Run: `npm run build`
Expected: Build succeeds with no errors.

- [ ] **Step 5: Commit**

```bash
git add tests/fixtures/generate.ts tests/fixtures/dummy.docx
git commit -m "feat: add dummy.docx fixture for CI integration tests"
```

---

### Task 11: Final Build Verification + Cleanup

**Files:**
- None (verification only)

- [ ] **Step 1: Run full test suite**

Run: `npm test`
Expected: All tests pass on Node.js current version.

- [ ] **Step 2: Build**

Run: `npm run build`
Expected: Clean build, `dist/` contains updated outputs.

- [ ] **Step 3: Verify CLI works with DOCX**

Run: `echo "Test" | npx tsx src/cli.ts tests/fixtures/dummy.docx`
Expected: Markdown output containing "서면자문 의견서" and table.

- [ ] **Step 4: Final commit (if any cleanup needed)**

```bash
git add -A
git commit -m "chore: final verification and cleanup for DOCX support"
```
