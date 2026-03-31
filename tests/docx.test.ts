/**
 * DOCX 파서 단위 테스트 — 합성 DOCX ZIP으로 전 기능 검증
 */

import { describe, it } from "node:test"
import assert from "node:assert/strict"
import JSZip from "jszip"
import { parseDocxDocument, extractDocxMetadataOnly } from "../src/docx/parser.js"
import { isDocxFile } from "../src/detect.js"

// ─── 헬퍼: 유효한 DOCX ZIP 생성 ─────────────────────────

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`

const EMPTY_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>`

interface DocxFiles {
  documentXml?: string
  stylesXml?: string
  numberingXml?: string
  coreXml?: string
  documentRels?: string
  footnotesXml?: string
  endnotesXml?: string
  footnotesRels?: string
  endnotesRels?: string
}

async function makeDocxZip(files: DocxFiles): Promise<ArrayBuffer> {
  const zip = new JSZip()
  zip.file("[Content_Types].xml", CONTENT_TYPES_XML)
  zip.file("word/_rels/document.xml.rels", files.documentRels || EMPTY_RELS)

  if (files.documentXml !== undefined) {
    zip.file("word/document.xml", files.documentXml)
  }
  if (files.stylesXml) {
    zip.file("word/styles.xml", files.stylesXml)
  }
  if (files.numberingXml) {
    zip.file("word/numbering.xml", files.numberingXml)
  }
  if (files.coreXml) {
    zip.file("docProps/core.xml", files.coreXml)
  }
  if (files.footnotesXml) {
    zip.file("word/footnotes.xml", files.footnotesXml)
  }
  if (files.endnotesXml) {
    zip.file("word/endnotes.xml", files.endnotesXml)
  }
  if (files.footnotesRels) {
    zip.file("word/_rels/footnotes.xml.rels", files.footnotesRels)
  }
  if (files.endnotesRels) {
    zip.file("word/_rels/endnotes.xml.rels", files.endnotesRels)
  }

  return await zip.generateAsync({ type: "arraybuffer" })
}

function wrapBody(bodyContent: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyContent}
  </w:body>
</w:document>`
}

// ═══════════════════════════════════════════════════════
// 단락 (Paragraphs)
// ═══════════════════════════════════════════════════════

describe("DOCX 단락", () => {
  it("기본 텍스트 추출", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>대한민국 헌법 제1조</w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("대한민국 헌법 제1조"))
    assert.ok(result.blocks.length >= 1)
    assert.equal(result.blocks[0].type, "paragraph")
  })

  it("빈 <w:p> (run 없음) 무시", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>첫 줄</w:t></w:r></w:p>
        <w:p></w:p>
        <w:p><w:r><w:t>마지막 줄</w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("첫 줄"))
    assert.ok(result.markdown.includes("마지막 줄"))
    // 빈 단락이 삼중 줄바꿈 만들지 않음
    assert.ok(!result.markdown.includes("\n\n\n"))
  })

  it("xml:space='preserve' 공백 보존", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t xml:space="preserve"> 앞뒤 공백 </w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    // 최종 trim 후에도 텍스트 추출됨
    assert.ok(result.blocks[0].text?.includes("앞뒤 공백"))
  })

  it("<w:br/> → 줄바꿈", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>첫째줄</w:t><w:br/><w:t>둘째줄</w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.blocks[0].text?.includes("첫째줄"))
    assert.ok(result.blocks[0].text?.includes("둘째줄"))
  })

  it("<w:tab/> → 공백", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>앞</w:t><w:tab/><w:t>뒤</w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.blocks[0].text?.includes("앞 뒤") || result.blocks[0].text?.includes("앞  뒤"))
  })

  it("<w:br w:type='page'/> → 줄바꿈 처리", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>페이지1</w:t><w:br w:type="page"/><w:t>페이지2</w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.blocks[0].text?.includes("페이지1"))
    assert.ok(result.blocks[0].text?.includes("페이지2"))
  })

  it("네임스페이스 fallback (w: 접두사 없는 경우)", async () => {
    const buf = await makeDocxZip({
      documentXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <body>
    <p><r><t>네임스페이스 없는 텍스트</t></r></p>
  </body>
</document>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("네임스페이스 없는 텍스트"))
  })

  it("document.xml 미존재 → KordocError", async () => {
    const zip = new JSZip()
    zip.file("[Content_Types].xml", CONTENT_TYPES_XML)
    zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
    // word/document.xml 없음
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    await assert.rejects(
      () => parseDocxDocument(buf),
      (err: Error) => {
        assert.ok(err.message.includes("document.xml"))
        return true
      },
    )
  })
})

// ═══════════════════════════════════════════════════════
// 헤딩 (Headings)
// ═══════════════════════════════════════════════════════

describe("DOCX 헤딩", () => {
  it("스타일 기반 Heading1~3", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>제1장</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>제1절</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>제1조</w:t></w:r></w:p>
      `),
      stylesXml: `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/></w:style>
</w:styles>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("# 제1장"))
    assert.ok(result.markdown.includes("## 제1절"))
    assert.ok(result.markdown.includes("### 제1조"))

    // outline 확인
    assert.ok(result.outline)
    assert.equal(result.outline!.length, 3)
    assert.equal(result.outline![0].level, 1)
    assert.equal(result.outline![0].text, "제1장")
  })

  it("폰트 크기 비율 기반 헤딩 감지", async () => {
    // 기본 본문 크기: 20pt (대다수), 큰 제목: 32pt (ratio=1.6→H1), 중간: 26pt (1.3→H2)
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:rPr><w:sz w:val="64"/></w:rPr><w:t>큰 제목</w:t></w:r></w:p>
        <w:p><w:r><w:rPr><w:sz w:val="52"/></w:rPr><w:t>중간 제목</w:t></w:r></w:p>
        <w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>본문1</w:t></w:r></w:p>
        <w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>본문2</w:t></w:r></w:p>
        <w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>본문3</w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("# 큰 제목"))
    assert.ok(result.markdown.includes("## 중간 제목"))
  })

  it("outline 구축", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>서론</w:t></w:r></w:p>
        <w:p><w:r><w:t>본문 텍스트</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>세부 사항</w:t></w:r></w:p>
      `),
      stylesXml: `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>
</w:styles>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.outline)
    assert.equal(result.outline!.length, 2)
    assert.equal(result.outline![0].text, "서론")
    assert.equal(result.outline![1].text, "세부 사항")
  })
})

// ═══════════════════════════════════════════════════════
// 테이블 (Tables)
// ═══════════════════════════════════════════════════════

describe("DOCX 테이블", () => {
  it("기본 2x2 테이블", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tblGrid><w:gridCol w:w="5000"/><w:gridCol w:w="5000"/></w:tblGrid>
          <w:tr>
            <w:tc><w:p><w:r><w:t>이름</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>나이</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>홍길동</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>30</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("| 이름 | 나이 |"))
    assert.ok(result.markdown.includes("| 홍길동 | 30 |"))

    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
    assert.equal(tableBlock!.table!.rows, 2)
    assert.equal(tableBlock!.table!.cols, 2)
  })

  it("colSpan (gridSpan) 처리", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>
          <w:tr>
            <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>병합됨</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
    assert.equal(tableBlock!.table!.cols, 3)
    assert.equal(tableBlock!.table!.cells[0][0].colSpan, 2)
    assert.equal(tableBlock!.table!.cells[0][0].text, "병합됨")
  })

  it("rowSpan (vMerge restart/continue) 처리", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>
          <w:tr>
            <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>병합셀</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
    assert.equal(tableBlock!.table!.cells[0][0].text, "병합셀")
    assert.equal(tableBlock!.table!.cells[0][0].rowSpan, 2)
  })

  it("tblGrid fallback (tblGrid 미존재)", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tr>
            <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
    assert.equal(tableBlock!.table!.cols, 2)
  })

  it("vMerge restart 후 continue 없음 → rowSpan=1", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>
          <w:tr>
            <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
    // restart 후 다음 행에 continue가 아닌 일반 셀 → rowSpan=1
    assert.equal(tableBlock!.table!.cells[0][0].rowSpan, 1)
  })

  it("orphaned continue (선행 restart 없음) → 무시", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>
          <w:tr>
            <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    // orphaned continue는 무시됨 → 파싱 성공
    assert.ok(result.blocks.length >= 1)
    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
  })

  it("clampSpan: gridSpan 초과 시 클램핑", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>
          <w:tr>
            <w:tc><w:tcPr><w:gridSpan w:val="999"/></w:tcPr><w:p><w:r><w:t>넓은 셀</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
    // clampSpan이 MAX_COLS 이하로 제한
    assert.ok(tableBlock!.table!.cells[0][0].colSpan <= 200)
  })

  it("중첩 테이블 → 텍스트 변환", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:tbl>
          <w:tblGrid><w:gridCol/></w:tblGrid>
          <w:tr>
            <w:tc>
              <w:p><w:r><w:t>외부 셀</w:t></w:r></w:p>
              <w:tbl>
                <w:tr>
                  <w:tc><w:p><w:r><w:t>내부A</w:t></w:r></w:p></w:tc>
                  <w:tc><w:p><w:r><w:t>내부B</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
            </w:tc>
          </w:tr>
        </w:tbl>
      `),
    })
    const result = await parseDocxDocument(buf)
    const tableBlock = result.blocks.find(b => b.type === "table")
    assert.ok(tableBlock)
    // 중첩 테이블 텍스트가 부모 셀에 포함
    const cellText = tableBlock!.table!.cells[0][0].text
    assert.ok(cellText.includes("내부A"))
    assert.ok(cellText.includes("내부B"))
  })
})

// ═══════════════════════════════════════════════════════
// 리스트 (Lists)
// ═══════════════════════════════════════════════════════

describe("DOCX 리스트", () => {
  const NUMBERING_XML = `<?xml version="1.0" encoding="UTF-8"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>
    <w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="2">
    <w:lvl w:ilvl="0"><w:numFmt w:val="ganada"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="3">
    <w:lvl w:ilvl="0"><w:numFmt w:val="none"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
  <w:num w:numId="4"><w:abstractNumId w:val="3"/></w:num>
</w:numbering>`

  it("decimal ordered 리스트", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:numPr><w:numId w:val="1"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>첫 번째 항목</w:t></w:r></w:p>
        <w:p><w:pPr><w:numPr><w:numId w:val="1"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>두 번째 항목</w:t></w:r></w:p>
      `),
      numberingXml: NUMBERING_XML,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("1. 첫 번째 항목"))
    assert.ok(result.markdown.includes("1. 두 번째 항목"))

    const listBlocks = result.blocks.filter(b => b.type === "list")
    assert.equal(listBlocks.length, 2)
    assert.equal(listBlocks[0].listType, "ordered")
  })

  it("ganada 한국어 ordered 리스트", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:numPr><w:numId w:val="3"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>가나다 항목</w:t></w:r></w:p>
      `),
      numberingXml: NUMBERING_XML,
    })
    const result = await parseDocxDocument(buf)
    const listBlocks = result.blocks.filter(b => b.type === "list")
    assert.equal(listBlocks.length, 1)
    assert.equal(listBlocks[0].listType, "ordered")
  })

  it("bullet unordered 리스트", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:numPr><w:numId w:val="2"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>총알 항목</w:t></w:r></w:p>
      `),
      numberingXml: NUMBERING_XML,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("- 총알 항목"))
    const listBlocks = result.blocks.filter(b => b.type === "list")
    assert.equal(listBlocks[0].listType, "unordered")
  })

  it("numFmt=none → paragraph 타입", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:numPr><w:numId w:val="4"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>리스트 아님</w:t></w:r></w:p>
      `),
      numberingXml: NUMBERING_XML,
    })
    const result = await parseDocxDocument(buf)
    const blocks = result.blocks.filter(b => b.text?.includes("리스트 아님"))
    assert.ok(blocks.length > 0)
    assert.equal(blocks[0].type, "paragraph")
  })

  it("numbering.xml 없을 때 fallback → unordered", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:numPr><w:numId w:val="1"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>기본 리스트</w:t></w:r></w:p>
      `),
      // numberingXml 없음
    })
    const result = await parseDocxDocument(buf)
    const listBlocks = result.blocks.filter(b => b.type === "list")
    assert.equal(listBlocks.length, 1)
    assert.equal(listBlocks[0].listType, "unordered")
  })

  it("알 수 없는 numId → fallback unordered", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:numPr><w:numId w:val="999"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>미지의 리스트</w:t></w:r></w:p>
      `),
      numberingXml: NUMBERING_XML,
    })
    const result = await parseDocxDocument(buf)
    const listBlocks = result.blocks.filter(b => b.type === "list")
    assert.equal(listBlocks.length, 1)
    assert.equal(listBlocks[0].listType, "unordered")
  })

  it("중첩 리스트 (ilvl > 0)", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:pPr><w:numPr><w:numId w:val="1"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          <w:r><w:t>상위 항목</w:t></w:r></w:p>
        <w:p><w:pPr><w:numPr><w:numId w:val="1"/><w:ilvl w:val="1"/></w:numPr></w:pPr>
          <w:r><w:t>하위 항목</w:t></w:r></w:p>
      `),
      numberingXml: NUMBERING_XML,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("상위 항목"))
    assert.ok(result.markdown.includes("하위 항목"))
    // ilvl > 0 아이템도 독립 list 블록으로 존재
    const listBlocks = result.blocks.filter(b => b.type === "list")
    assert.ok(listBlocks.length >= 2, "상위 + 하위 리스트 블록 모두 존재")
  })
})

// ═══════════════════════════════════════════════════════
// 하이퍼링크 + 각주/미주
// ═══════════════════════════════════════════════════════

describe("DOCX 하이퍼링크 & 각주", () => {
  it("외부 하이퍼링크 (r:id → href)", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p>
          <w:hyperlink r:id="rId1">
            <w:r><w:t>링크 텍스트</w:t></w:r>
          </w:hyperlink>
        </w:p>
      `),
      documentRels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
    Target="https://example.com" TargetMode="External"/>
</Relationships>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("[링크 텍스트](https://example.com)"))
  })

  it("내부 앵커 → 텍스트만, href 없음", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p>
          <w:hyperlink w:anchor="bookmark1">
            <w:r><w:t>내부 참조</w:t></w:r>
          </w:hyperlink>
        </w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("내부 참조"))
    // href 없으므로 마크다운 링크 형식 아님
    assert.ok(!result.markdown.includes("[내부 참조]"))
  })

  it("r:id가 rels에 없음 → href 없이 텍스트만", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p>
          <w:hyperlink r:id="rId999">
            <w:r><w:t>끊어진 링크</w:t></w:r>
          </w:hyperlink>
        </w:p>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("끊어진 링크"))
    assert.ok(!result.markdown.includes("[끊어진 링크]"))
  })

  it("각주 참조 → footnoteText", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p>
          <w:r><w:t>본문 텍스트</w:t></w:r>
          <w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>
            <w:footnoteReference w:id="1"/>
          </w:r>
        </w:p>
      `),
      footnotesXml: `<?xml version="1.0" encoding="UTF-8"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:t></w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="1">
    <w:p><w:r><w:t>각주 내용입니다</w:t></w:r></w:p>
  </w:footnote>
</w:footnotes>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("본문 텍스트"))
    assert.ok(result.markdown.includes("(주: 각주 내용입니다)"))
  })

  it("미주(endnote) 참조 → footnoteText", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p>
          <w:r><w:t>미주 본문</w:t></w:r>
          <w:r><w:endnoteReference w:id="1"/></w:r>
        </w:p>
      `),
      endnotesXml: `<?xml version="1.0" encoding="UTF-8"?>
<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:t></w:t></w:r></w:p></w:endnote>
  <w:endnote w:id="1">
    <w:p><w:r><w:t>미주 내용입니다</w:t></w:r></w:p>
  </w:endnote>
</w:endnotes>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("미주 본문"))
    assert.ok(result.markdown.includes("(주: 미주 내용입니다)"))
  })

  it("rId 충돌: doc rels vs footnote rels에서 동일 rId → 다른 URL", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p>
          <w:hyperlink r:id="rId1">
            <w:r><w:t>본문 링크</w:t></w:r>
          </w:hyperlink>
        </w:p>
        <w:p>
          <w:r><w:t>각주 참조</w:t></w:r>
          <w:r><w:footnoteReference w:id="1"/></w:r>
        </w:p>
      `),
      documentRels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
    Target="https://doc-link.com" TargetMode="External"/>
</Relationships>`,
      footnotesXml: `<?xml version="1.0" encoding="UTF-8"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:footnote w:id="1">
    <w:p>
      <w:hyperlink r:id="rId1">
        <w:r><w:t>각주 링크</w:t></w:r>
      </w:hyperlink>
    </w:p>
  </w:footnote>
</w:footnotes>`,
      footnotesRels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
    Target="https://footnote-link.com" TargetMode="External"/>
</Relationships>`,
    })
    const result = await parseDocxDocument(buf)
    // 본문 하이퍼링크는 doc rels 사용
    assert.ok(result.markdown.includes("[본문 링크](https://doc-link.com)"))
    // 각주 텍스트에 각주 링크 텍스트 포함
    assert.ok(result.markdown.includes("각주 링크"))
  })
})

// ═══════════════════════════════════════════════════════
// 메타데이터
// ═══════════════════════════════════════════════════════

describe("DOCX 메타데이터", () => {
  it("Dublin Core 메타데이터 추출", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`<w:p><w:r><w:t>내용</w:t></w:r></w:p>`),
      coreXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/">
  <dc:title>테스트 문서</dc:title>
  <dc:creator>홍길동</dc:creator>
  <dcterms:created>2024-01-15T09:00:00Z</dcterms:created>
  <dcterms:modified>2024-02-20T14:30:00Z</dcterms:modified>
  <dc:description>설명입니다</dc:description>
  <cp:keywords>한국어, 문서, 테스트</cp:keywords>
</cp:coreProperties>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.metadata)
    assert.equal(result.metadata!.title, "테스트 문서")
    assert.equal(result.metadata!.author, "홍길동")
    assert.equal(result.metadata!.createdAt, "2024-01-15T09:00:00Z")
    assert.equal(result.metadata!.modifiedAt, "2024-02-20T14:30:00Z")
    assert.equal(result.metadata!.description, "설명입니다")
    assert.deepEqual(result.metadata!.keywords, ["한국어", "문서", "테스트"])
  })

  it("core.xml 미존재 → 메타데이터 빈 객체, 에러 없음", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`<w:p><w:r><w:t>내용</w:t></w:r></w:p>`),
      // coreXml 없음
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.metadata)
    assert.equal(result.metadata!.title, undefined)
  })

  it("extractDocxMetadataOnly 함수", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`<w:p><w:r><w:t>내용</w:t></w:r></w:p>`),
      coreXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>메타 전용</dc:title>
  <dc:creator>작성자</dc:creator>
</cp:coreProperties>`,
    })
    const metadata = await extractDocxMetadataOnly(buf)
    assert.equal(metadata.title, "메타 전용")
    assert.equal(metadata.author, "작성자")
  })
})

// ═══════════════════════════════════════════════════════
// 섹션 (Sections)
// ═══════════════════════════════════════════════════════

describe("DOCX 섹션", () => {
  it("중간 섹션 (pPr/sectPr) 분리", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>섹션1 내용</w:t></w:r>
          <w:pPr><w:sectPr/></w:pPr>
        </w:p>
        <w:p><w:r><w:t>섹션2 내용</w:t></w:r></w:p>
        <w:sectPr/>
      `),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.metadata)
    assert.equal(result.metadata!.pageCount, 2)
    assert.ok(result.markdown.includes("섹션1 내용"))
    assert.ok(result.markdown.includes("섹션2 내용"))
  })

  it("pages 옵션으로 특정 섹션만 파싱", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>섹션1만</w:t></w:r>
          <w:pPr><w:sectPr/></w:pPr>
        </w:p>
        <w:p><w:r><w:t>섹션2제외</w:t></w:r></w:p>
        <w:sectPr/>
      `),
    })
    const result = await parseDocxDocument(buf, { pages: [1] })
    assert.ok(result.markdown.includes("섹션1만"))
    assert.ok(!result.markdown.includes("섹션2제외"))
  })

  it("섹션 구분 없는 문서 + pages='1' → 전체 내용 반환", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`
        <w:p><w:r><w:t>전체 내용</w:t></w:r></w:p>
      `),
    })
    const result = await parseDocxDocument(buf, { pages: "1" })
    assert.ok(result.markdown.includes("전체 내용"))
  })
})

// ═══════════════════════════════════════════════════════
// 보안 (Security)
// ═══════════════════════════════════════════════════════

describe("DOCX 보안", () => {
  it("ZIP bomb 감지 (엔트리 수 초과)", async () => {
    // 500개 이상의 엔트리를 가진 ZIP 생성
    const zip = new JSZip()
    zip.file("[Content_Types].xml", CONTENT_TYPES_XML)
    zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
    zip.file("word/document.xml", wrapBody(`<w:p><w:r><w:t>test</w:t></w:r></w:p>`))
    // 501개 더미 파일 추가 (총 504개 > 500)
    for (let i = 0; i < 501; i++) {
      zip.file(`dummy/file${i}.txt`, "x")
    }
    const buf = await zip.generateAsync({ type: "arraybuffer" })

    await assert.rejects(
      () => parseDocxDocument(buf),
      (err: Error) => {
        assert.ok(err.message.includes("엔트리 수 초과") || err.message.includes("ZIP bomb"))
        return true
      },
    )
  })

  it("경로 순회 방지 (path traversal)", async () => {
    // isPathTraversal이 차단하는 경로가 있는 파일
    // parseDocxDocument 내부의 safeReadText가 isPathTraversal을 호출
    // 정상적인 DOCX 파일로 테스트 (경로 순회 파일은 무시됨)
    const zip = new JSZip()
    zip.file("[Content_Types].xml", CONTENT_TYPES_XML)
    zip.file("word/_rels/document.xml.rels", EMPTY_RELS)
    zip.file("word/document.xml", wrapBody(`<w:p><w:r><w:t>안전</w:t></w:r></w:p>`))
    // 경로 순회 파일 추가 (파서가 이를 무시해야 함)
    zip.file("../../../etc/passwd", "root:x:0:0")
    const buf = await zip.generateAsync({ type: "arraybuffer" })

    // 파서가 경로 순회 파일을 무시하고 정상 파싱
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("안전"))
  })

  it("XXE 방어 (DOCTYPE 포함 XML)", async () => {
    const buf = await makeDocxZip({
      documentXml: `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE doc SYSTEM "evil.dtd">
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>안전한 텍스트</w:t></w:r></w:p>
  </w:body>
</w:document>`,
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("안전한 텍스트"))
    assert.ok(!result.markdown.includes("DOCTYPE"))
  })

  it("대용량 누적 압축 해제 제한", async () => {
    // 이 테스트는 개념적 검증 — 실제로 100MB를 생성하진 않음
    // 정상 파일에서 누적 추적이 작동하는지 확인
    const buf = await makeDocxZip({
      documentXml: wrapBody(`<w:p><w:r><w:t>정상 파일</w:t></w:r></w:p>`),
    })
    const result = await parseDocxDocument(buf)
    assert.ok(result.markdown.includes("정상 파일"))
  })
})

// ═══════════════════════════════════════════════════════
// isDocxFile 감지
// ═══════════════════════════════════════════════════════

describe("isDocxFile 감지", () => {
  it("DOCX ZIP → true", async () => {
    const buf = await makeDocxZip({
      documentXml: wrapBody(`<w:p><w:r><w:t>test</w:t></w:r></w:p>`),
    })
    assert.equal(isDocxFile(buf), true)
  })

  it("HWPX ZIP → false", async () => {
    const zip = new JSZip()
    zip.file("Contents/content.hpf", `<?xml version="1.0"?><opf:package xmlns:opf="http://www.idpf.org/2007/opf"><opf:manifest><opf:item id="s0" href="section0.xml" media-type="application/xml"/></opf:manifest><opf:spine><opf:itemref idref="s0"/></opf:spine></opf:package>`)
    zip.file("Contents/section0.xml", `<?xml version="1.0"?><hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2016/HwpMl"><hp:p xmlns:hp="http://www.hancom.co.kr/hwpml/2016/HwpMl"><hp:run><hp:t>test</hp:t></hp:run></hp:p></hs:sec>`)
    const buf = await zip.generateAsync({ type: "arraybuffer" })
    assert.equal(isDocxFile(buf), false)
  })
})
