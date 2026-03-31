/**
 * DOCX 파서 — Office Open XML (ECMA-376) 문서를 IRBlock[]으로 변환
 *
 * HWPX 파서의 ZIP+XML 패턴을 따르되, OOXML 네임스페이스와 요소명 사용.
 * 새 npm 의존성 없이 기존 JSZip + @xmldom/xmldom으로 구현.
 */

import JSZip from "jszip"
import { DOMParser } from "@xmldom/xmldom"
import { buildTable, convertTableToText, blocksToMarkdown, MAX_COLS, MAX_ROWS } from "../table/builder.js"
import type {
  CellContext, IRBlock, DocumentMetadata, InternalParseResult,
  ParseOptions, ParseWarning, OutlineItem, InlineStyle,
} from "../types.js"
import { KordocError, isPathTraversal } from "../utils.js"
import { precheckZipSize, stripDtd } from "../hwpx/parser.js"
import { parsePageRange } from "../page-range.js"

/** 압축 해제 최대 크기 (100MB) — ZIP bomb 방지 */
const MAX_DECOMPRESS_SIZE = 100 * 1024 * 1024
/** ZIP 엔트리 수 상한 */
const MAX_ZIP_ENTRIES = 500

/** colSpan/rowSpan을 안전한 범위로 클램핑 */
function clampSpan(val: number, max: number): number {
  return Math.max(1, Math.min(val, max))
}

// ─── OOXML 번호 매기기 포맷 분류 ────────────────────────

const ORDERED_NUMFMTS = new Set([
  "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter",
  "ganada", "chosung", "koreanDigital", "koreanCounting", "koreanLegal",
  "koreanDigital2", "decimalFullWidth", "decimalHalfWidth",
  "ordinal", "cardinalText", "ordinalText",
])

const UNORDERED_NUMFMTS = new Set(["bullet", "numberInDash"])

// ─── XML 네임스페이스 fallback 헬퍼 ────────────────────

/** 여러 태그 이름 후보에서 요소를 찾는 헬퍼 (네임스페이스 fallback) */
function getElements(parent: Element | Document, tagAliases: string[]): Element[] {
  for (const tag of tagAliases) {
    const els = parent.getElementsByTagName(tag)
    if (els.length > 0) return Array.from(els) as Element[]
  }
  return []
}

/** 직접 자식 요소만 찾기 (getElementsByTagName과 달리 깊이 1만) */
function getDirectChildren(parent: Element, tagAliases: string[]): Element[] {
  const results: Element[] = []
  const children = parent.childNodes
  if (!children) return results
  for (let i = 0; i < children.length; i++) {
    const child = children[i] as Element
    if (child.nodeType !== 1) continue
    const tag = child.tagName || child.localName || ""
    const localTag = tag.replace(/^[^:]+:/, "")
    for (const alias of tagAliases) {
      const aliasLocal = alias.replace(/^[^:]+:/, "")
      if (tag === alias || localTag === aliasLocal) {
        results.push(child)
        break
      }
    }
  }
  return results
}

/** 첫 번째 매칭 자식 요소 반환 */
function getFirstChild(parent: Element, tagAliases: string[]): Element | null {
  const children = parent.childNodes
  if (!children) return null
  for (let i = 0; i < children.length; i++) {
    const child = children[i] as Element
    if (child.nodeType !== 1) continue
    const tag = child.tagName || child.localName || ""
    const localTag = tag.replace(/^[^:]+:/, "")
    for (const alias of tagAliases) {
      const aliasLocal = alias.replace(/^[^:]+:/, "")
      if (tag === alias || localTag === aliasLocal) return child
    }
  }
  return null
}

// ─── 스타일 맵 타입 ─────────────────────────────────────

interface DocxStyleInfo {
  headingLevel?: number
  fontSize?: number  // pt
  bold?: boolean
  italic?: boolean
}

type StyleMap = Map<string, DocxStyleInfo>

/** numId+ilvl → listType */
type NumberingMap = Map<string, "ordered" | "unordered" | "none">

/** rId → target URL */
type RelsMap = Map<string, string>

// ─── 메인 파서 함수 ─────────────────────────────────────

export async function parseDocxDocument(
  buffer: ArrayBuffer,
  options?: ParseOptions,
): Promise<InternalParseResult> {
  // ZIP bomb 사전 검증
  const precheck = precheckZipSize(buffer)
  if (precheck.totalUncompressed > MAX_DECOMPRESS_SIZE) {
    throw new KordocError("ZIP 비압축 크기 초과 (ZIP bomb 의심)")
  }
  if (precheck.entryCount > MAX_ZIP_ENTRIES) {
    throw new KordocError("ZIP 엔트리 수 초과 (ZIP bomb 의심)")
  }

  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(buffer)
  } catch {
    throw new KordocError("DOCX ZIP을 열 수 없습니다")
  }

  // loadAsync 후 실제 엔트리 수 검증
  const actualEntryCount = Object.keys(zip.files).length
  if (actualEntryCount > MAX_ZIP_ENTRIES) {
    throw new KordocError("ZIP 엔트리 수 초과 (ZIP bomb 의심)")
  }

  let totalDecompressed = 0

  // 안전한 파일 읽기 헬퍼
  const safeReadText = async (path: string): Promise<string | null> => {
    const file = zip.file(path)
    if (!file) return null
    // 경로 순회 방지
    if (isPathTraversal(path)) return null
    const text = await file.async("text")
    totalDecompressed += text.length * 2
    if (totalDecompressed > MAX_DECOMPRESS_SIZE) {
      throw new KordocError("ZIP 압축 해제 크기 초과 (ZIP bomb 의심)")
    }
    return stripDtd(text)
  }

  const warnings: ParseWarning[] = []

  // 1. 메타데이터 추출 (best-effort)
  const metadata: DocumentMetadata = {}
  await extractDocxMetadata(safeReadText, metadata)

  // 2. 스타일 맵 구축
  const styleMap = await buildStyleMap(safeReadText)

  // 3. 번호매기기 맵 구축
  const numberingMap = await buildNumberingMap(safeReadText)

  // 4. 관계 맵 구축 (파트별)
  const documentRels = await buildRelsMap(safeReadText, "word/_rels/document.xml.rels")
  const footnotesRels = await buildRelsMap(safeReadText, "word/_rels/footnotes.xml.rels")
  const endnotesRels = await buildRelsMap(safeReadText, "word/_rels/endnotes.xml.rels")

  // 5. 각주/미주 맵 구축
  const footnotesMap = await buildNotesMap(safeReadText, "word/footnotes.xml", footnotesRels)
  const endnotesMap = await buildNotesMap(safeReadText, "word/endnotes.xml", endnotesRels)

  // 6. 본문 파싱
  const docXml = await safeReadText("word/document.xml")
  if (!docXml) {
    throw new KordocError("DOCX에서 word/document.xml을 찾을 수 없습니다")
  }

  const parser = new DOMParser()
  const doc = parser.parseFromString(docXml, "text/xml")
  if (!doc.documentElement) {
    throw new KordocError("DOCX document.xml 파싱 실패")
  }

  // <w:body> 찾기
  const bodies = getElements(doc.documentElement, ["w:body", "body"])
  const body = bodies[0]
  if (!body) {
    throw new KordocError("DOCX에서 body를 찾을 수 없습니다")
  }

  // 섹션 분리 + 본문 순회
  const ctx: DocxParseContext = {
    styleMap,
    numberingMap,
    documentRels,
    footnotesMap,
    endnotesMap,
    warnings,
  }

  const { blocks: allBlocks, sectionCount } = parseDocxBody(body, ctx)
  metadata.pageCount = sectionCount

  // 페이지 범위 필터링
  const pageFilter = options?.pages ? parsePageRange(options.pages, sectionCount) : null
  let blocks: IRBlock[]
  if (pageFilter) {
    blocks = allBlocks.filter(b => !b.pageNumber || pageFilter.has(b.pageNumber))
  } else {
    blocks = allBlocks
  }

  // 폰트 크기 비율 기반 헤딩 감지
  detectFontSizeHeadings(blocks)

  // outline 구축
  const outline: OutlineItem[] = blocks
    .filter(b => b.type === "heading" && b.level && b.text)
    .map(b => ({ level: b.level!, text: b.text!, pageNumber: b.pageNumber }))

  const markdown = blocksToMarkdown(blocks)
  return {
    markdown,
    blocks,
    metadata,
    outline: outline.length > 0 ? outline : undefined,
    warnings: warnings.length > 0 ? warnings : undefined,
  }
}

/** 메타데이터만 추출 (전체 파싱 없이) */
export async function extractDocxMetadataOnly(buffer: ArrayBuffer): Promise<DocumentMetadata> {
  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(buffer)
  } catch {
    throw new KordocError("DOCX ZIP을 열 수 없습니다")
  }

  const metadata: DocumentMetadata = {}
  const safeReadText = async (path: string): Promise<string | null> => {
    const file = zip.file(path)
    if (!file) return null
    return stripDtd(await file.async("text"))
  }
  await extractDocxMetadata(safeReadText, metadata)
  return metadata
}

// ─── 메타데이터 추출 ────────────────────────────────────

async function extractDocxMetadata(
  readText: (path: string) => Promise<string | null>,
  metadata: DocumentMetadata,
): Promise<void> {
  try {
    const xml = await readText("docProps/core.xml")
    if (!xml) return

    const parser = new DOMParser()
    const doc = parser.parseFromString(xml, "text/xml")
    if (!doc.documentElement) return

    const getText = (tagNames: string[]): string | undefined => {
      for (const tag of tagNames) {
        const els = doc.getElementsByTagName(tag)
        if (els.length > 0) {
          const text = els[0].textContent?.trim()
          if (text) return text
        }
      }
      return undefined
    }

    metadata.title = getText(["dc:title", "title"])
    metadata.author = getText(["dc:creator", "creator", "cp:lastModifiedBy"])
    metadata.createdAt = getText(["dcterms:created", "created"])
    metadata.modifiedAt = getText(["dcterms:modified", "modified"])
    metadata.description = getText(["dc:description", "description", "dc:subject", "subject"])

    const keywords = getText(["cp:keywords", "dc:keyword", "keywords"])
    if (keywords) {
      metadata.keywords = keywords.split(/[,;]/).map(k => k.trim()).filter(Boolean)
    }
  } catch {
    // best-effort — 실패해도 에러 없음
  }
}

// ─── 스타일 맵 구축 ─────────────────────────────────────

async function buildStyleMap(
  readText: (path: string) => Promise<string | null>,
): Promise<StyleMap> {
  const map: StyleMap = new Map()

  try {
    const xml = await readText("word/styles.xml")
    if (!xml) return map

    const parser = new DOMParser()
    const doc = parser.parseFromString(xml, "text/xml")
    if (!doc.documentElement) return map

    const styles = getElements(doc.documentElement, ["w:style", "style"])
    for (const style of styles) {
      const styleId = style.getAttribute("w:styleId") || style.getAttribute("styleId") || ""
      if (!styleId) continue

      const info: DocxStyleInfo = {}

      // 헤딩 레벨 감지: styleId가 "Heading1", "Heading2" 등 패턴
      const headingMatch = styleId.match(/^[Hh]eading(\d+)$/)
      if (headingMatch) {
        info.headingLevel = parseInt(headingMatch[1], 10)
      }

      // 이름 기반 헤딩 감지 (비영어 styleId)
      if (!info.headingLevel) {
        const nameEl = getFirstChild(style, ["w:name", "name"])
        const nameVal = nameEl?.getAttribute("w:val") || nameEl?.getAttribute("val") || ""
        const nameHeadingMatch = nameVal.match(/^heading\s*(\d+)$/i)
        if (nameHeadingMatch) {
          info.headingLevel = parseInt(nameHeadingMatch[1], 10)
        }
      }

      // 폰트 크기: <w:rPr>/<w:sz w:val="..."/> (반 포인트 단위)
      const rPr = getFirstChild(style, ["w:rPr", "rPr"])
      if (rPr) {
        const sz = getFirstChild(rPr, ["w:sz", "sz"])
        const szVal = sz?.getAttribute("w:val") || sz?.getAttribute("val")
        if (szVal) {
          info.fontSize = parseInt(szVal, 10) / 2  // 반 포인트 → pt
        }

        const bold = getFirstChild(rPr, ["w:b", "b"])
        if (bold) {
          const bVal = bold.getAttribute("w:val") || bold.getAttribute("val")
          info.bold = bVal !== "0" && bVal !== "false"
        }

        const italic = getFirstChild(rPr, ["w:i", "i"])
        if (italic) {
          const iVal = italic.getAttribute("w:val") || italic.getAttribute("val")
          info.italic = iVal !== "0" && iVal !== "false"
        }
      }

      map.set(styleId, info)
    }
  } catch {
    // best-effort
  }

  return map
}

// ─── 번호매기기 맵 구축 ──────────────────────────────────

async function buildNumberingMap(
  readText: (path: string) => Promise<string | null>,
): Promise<NumberingMap> {
  const map: NumberingMap = new Map()

  try {
    const xml = await readText("word/numbering.xml")
    if (!xml) return map

    const parser = new DOMParser()
    const doc = parser.parseFromString(xml, "text/xml")
    if (!doc.documentElement) return map

    // abstractNum 맵: abstractNumId → { ilvl → numFmt }
    const abstractMap = new Map<string, Map<string, string>>()
    const abstractNums = getElements(doc.documentElement, ["w:abstractNum", "abstractNum"])
    for (const an of abstractNums) {
      const anId = an.getAttribute("w:abstractNumId") || an.getAttribute("abstractNumId") || ""
      if (!anId) continue
      const lvlMap = new Map<string, string>()
      const lvls = getDirectChildren(an, ["w:lvl", "lvl"])
      for (const lvl of lvls) {
        const ilvl = lvl.getAttribute("w:ilvl") || lvl.getAttribute("ilvl") || "0"
        const numFmtEl = getFirstChild(lvl, ["w:numFmt", "numFmt"])
        const numFmt = numFmtEl?.getAttribute("w:val") || numFmtEl?.getAttribute("val") || ""
        lvlMap.set(ilvl, numFmt)
      }
      abstractMap.set(anId, lvlMap)
    }

    // num → abstractNumId 매핑
    const nums = getElements(doc.documentElement, ["w:num", "num"])
    for (const num of nums) {
      const numId = num.getAttribute("w:numId") || num.getAttribute("numId") || ""
      if (!numId) continue
      const abstractNumIdRef = getFirstChild(num, ["w:abstractNumId", "abstractNumId"])
      const abstractNumId = abstractNumIdRef?.getAttribute("w:val") || abstractNumIdRef?.getAttribute("val") || ""

      const lvlMap = abstractMap.get(abstractNumId)
      if (!lvlMap) continue

      for (const [ilvl, numFmt] of lvlMap) {
        const key = `${numId}:${ilvl}`
        if (numFmt === "none") {
          map.set(key, "none")
        } else if (ORDERED_NUMFMTS.has(numFmt)) {
          map.set(key, "ordered")
        } else if (UNORDERED_NUMFMTS.has(numFmt)) {
          map.set(key, "unordered")
        } else {
          // 알 수 없는 numFmt → unordered 기본값
          map.set(key, "unordered")
        }
      }
    }
  } catch {
    // best-effort — 파일 없거나 파싱 실패 시 빈 맵
  }

  return map
}

// ─── 관계 맵 구축 ───────────────────────────────────────

async function buildRelsMap(
  readText: (path: string) => Promise<string | null>,
  relsPath: string,
): Promise<RelsMap> {
  const map: RelsMap = new Map()

  try {
    const xml = await readText(relsPath)
    if (!xml) return map

    const parser = new DOMParser()
    const doc = parser.parseFromString(xml, "text/xml")
    if (!doc.documentElement) return map

    const rels = getElements(doc.documentElement, ["Relationship"])
    for (const rel of rels) {
      const id = rel.getAttribute("Id") || ""
      const target = rel.getAttribute("Target") || ""
      const targetMode = rel.getAttribute("TargetMode") || ""
      // 외부 링크만 href로 사용 (External 또는 http로 시작)
      if (targetMode === "External" || target.startsWith("http://") || target.startsWith("https://")) {
        map.set(id, target)
      }
    }
  } catch {
    // best-effort
  }

  return map
}

// ─── 각주/미주 맵 구축 ──────────────────────────────────

async function buildNotesMap(
  readText: (path: string) => Promise<string | null>,
  notesPath: string,
  notesRels: RelsMap,
): Promise<Map<string, string>> {
  const map = new Map<string, string>()

  try {
    const xml = await readText(notesPath)
    if (!xml) return map

    const parser = new DOMParser()
    const doc = parser.parseFromString(xml, "text/xml")
    if (!doc.documentElement) return map

    // footnote 또는 endnote 요소 탐색
    const isFootnote = notesPath.includes("footnote")
    const noteTag = isFootnote ? ["w:footnote", "footnote"] : ["w:endnote", "endnote"]
    const notes = getElements(doc.documentElement, noteTag)

    for (const note of notes) {
      const id = note.getAttribute("w:id") || note.getAttribute("id") || ""
      // type="separator" 또는 type="continuationSeparator"는 무시
      const noteType = note.getAttribute("w:type") || note.getAttribute("type") || ""
      if (noteType === "separator" || noteType === "continuationSeparator") continue

      const text = extractNoteText(note, notesRels)
      if (text) map.set(id, text)
    }
  } catch {
    // best-effort
  }

  return map
}

/** 각주/미주 노트 요소에서 텍스트 추출 (내부 하이퍼링크 처리 포함) */
function extractNoteText(note: Element, rels: RelsMap): string {
  let result = ""
  const paragraphs = getDirectChildren(note, ["w:p", "p"])
  for (const p of paragraphs) {
    const text = extractRunText(p, rels)
    if (text) result += (result ? " " : "") + text
  }
  return result.trim()
}

// ─── 본문 파싱 ──────────────────────────────────────────

interface DocxParseContext {
  styleMap: StyleMap
  numberingMap: NumberingMap
  documentRels: RelsMap
  footnotesMap: Map<string, string>
  endnotesMap: Map<string, string>
  warnings: ParseWarning[]
}

interface DocxBodyResult {
  blocks: IRBlock[]
  sectionCount: number
}

function parseDocxBody(body: Element, ctx: DocxParseContext): DocxBodyResult {
  const blocks: IRBlock[] = []
  let currentSection = 1

  const children = body.childNodes
  if (!children) return { blocks, sectionCount: 1 }

  for (let i = 0; i < children.length; i++) {
    const child = children[i] as Element
    if (child.nodeType !== 1) continue

    const tag = child.tagName || child.localName || ""
    const localTag = tag.replace(/^[^:]+:/, "")

    if (localTag === "p") {
      // 단락 내 sectPr 확인 (중간 섹션 구분)
      const hasSectPr = checkParagraphSectPr(child)

      const block = parseParagraph(child, ctx, currentSection)
      if (block) blocks.push(block)

      if (hasSectPr) {
        currentSection++
      }
    } else if (localTag === "tbl") {
      const tableBlock = parseTable(child, ctx, currentSection)
      if (tableBlock) blocks.push(tableBlock)
    } else if (localTag === "sectPr") {
      // 최종 섹션 (body 직접 자식) — sectionCount에 포함되지만 별도 처리 불필요
    }
  }

  return { blocks, sectionCount: currentSection }
}

/** 단락 내 pPr/sectPr 존재 여부 확인 */
function checkParagraphSectPr(para: Element): boolean {
  const pPr = getFirstChild(para, ["w:pPr", "pPr"])
  if (!pPr) return false
  const sectPr = getFirstChild(pPr, ["w:sectPr", "sectPr"])
  return sectPr !== null
}

// ─── 단락 파싱 ──────────────────────────────────────────

function parseParagraph(
  para: Element,
  ctx: DocxParseContext,
  sectionNum: number,
): IRBlock | null {
  const pPr = getFirstChild(para, ["w:pPr", "pPr"])

  // 스타일 기반 헤딩 감지
  let headingLevel: number | undefined
  let styleFontSize: number | undefined
  let styleBold: boolean | undefined
  let styleItalic: boolean | undefined

  if (pPr) {
    const pStyle = getFirstChild(pPr, ["w:pStyle", "pStyle"])
    const styleVal = pStyle?.getAttribute("w:val") || pStyle?.getAttribute("val") || ""
    if (styleVal) {
      const styleInfo = ctx.styleMap.get(styleVal)
      if (styleInfo?.headingLevel) {
        headingLevel = styleInfo.headingLevel
      }
      if (styleInfo?.fontSize) styleFontSize = styleInfo.fontSize
      if (styleInfo?.bold) styleBold = true
      if (styleInfo?.italic) styleItalic = true
    }
  }

  // 리스트 감지
  let listType: "ordered" | "unordered" | undefined
  let listIlvl = 0
  if (pPr) {
    const numPr = getFirstChild(pPr, ["w:numPr", "numPr"])
    if (numPr) {
      const numIdEl = getFirstChild(numPr, ["w:numId", "numId"])
      const ilvlEl = getFirstChild(numPr, ["w:ilvl", "ilvl"])
      const numId = numIdEl?.getAttribute("w:val") || numIdEl?.getAttribute("val") || ""
      const ilvl = ilvlEl?.getAttribute("w:val") || ilvlEl?.getAttribute("val") || "0"
      listIlvl = parseInt(ilvl, 10) || 0

      if (numId && numId !== "0") {
        const key = `${numId}:${ilvl}`
        const numType = ctx.numberingMap.get(key)
        if (numType === "none") {
          // numFmt=none → 리스트 아님, 일반 paragraph
          listType = undefined
        } else if (numType) {
          listType = numType
        } else {
          // 키를 찾지 못한 경우: numId만으로 ilvl=0 시도
          const fallbackKey = `${numId}:0`
          const fallbackType = ctx.numberingMap.get(fallbackKey)
          if (fallbackType === "none") {
            listType = undefined
          } else if (fallbackType) {
            listType = fallbackType
          } else {
            // numbering.xml에 없는 numId → 기본 unordered
            listType = "unordered"
          }
        }
      }
    }
  }

  // run 텍스트 추출
  const { text, href, footnoteText, runFontSize, runBold, runItalic } =
    extractParagraphContent(para, ctx)

  if (!text) return null

  // 인라인 스타일 결정 (run에서 직접 추출한 것 우선, 스타일맵 fallback)
  const fontSize = runFontSize || styleFontSize
  const bold = runBold || styleBold
  const italic = runItalic || styleItalic

  let style: InlineStyle | undefined
  if (fontSize || bold || italic) {
    style = {}
    if (fontSize) style.fontSize = fontSize
    if (bold) style.bold = true
    if (italic) style.italic = true
  }

  // 헤딩 블록
  if (headingLevel) {
    return {
      type: "heading",
      text,
      level: headingLevel,
      pageNumber: sectionNum,
      style,
    }
  }

  // 리스트 블록
  if (listType) {
    const block: IRBlock = {
      type: "list",
      text,
      listType,
      pageNumber: sectionNum,
    }
    if (style) block.style = style
    if (listIlvl > 0) {
      // 중첩 리스트 아이템 — children 배열로 표현
      block.children = [{ type: "list", text, listType }]
    }
    if (href) block.href = href
    if (footnoteText) block.footnoteText = footnoteText
    return block
  }

  // 일반 단락
  const block: IRBlock = {
    type: "paragraph",
    text,
    pageNumber: sectionNum,
  }
  if (style) block.style = style
  if (href) block.href = href
  if (footnoteText) block.footnoteText = footnoteText
  return block
}

// ─── run 텍스트 추출 ─────────────────────────────────────

interface ParagraphContent {
  text: string
  href?: string
  footnoteText?: string
  runFontSize?: number
  runBold?: boolean
  runItalic?: boolean
}

function extractParagraphContent(para: Element, ctx: DocxParseContext): ParagraphContent {
  let text = ""
  let href: string | undefined
  let footnoteText: string | undefined
  let runFontSize: number | undefined
  let runBold: boolean | undefined
  let runItalic: boolean | undefined
  // 폰트 크기 빈도 추적 (dominant style)
  const fontSizeFreq = new Map<number, number>()

  const children = para.childNodes
  if (!children) return { text: "" }

  for (let i = 0; i < children.length; i++) {
    const child = children[i] as Element
    if (child.nodeType !== 1) continue

    const tag = child.tagName || child.localName || ""
    const localTag = tag.replace(/^[^:]+:/, "")

    switch (localTag) {
      case "r": {
        // run 요소
        const runResult = processRun(child)
        text += runResult.text

        // run의 스타일 정보 수집
        if (runResult.fontSize) {
          fontSizeFreq.set(runResult.fontSize, (fontSizeFreq.get(runResult.fontSize) || 0) + 1)
        }
        if (runResult.bold) runBold = true
        if (runResult.italic) runItalic = true
        break
      }

      case "hyperlink": {
        // 하이퍼링크
        const rId = child.getAttribute("r:id") || child.getAttribute("id") || ""
        const anchor = child.getAttribute("w:anchor") || child.getAttribute("anchor") || ""

        const linkText = extractRunText(child, ctx.documentRels)
        text += linkText

        if (rId && !anchor) {
          const url = ctx.documentRels.get(rId)
          if (url) href = url
        }
        // anchor만 있으면 텍스트만 (href 없음)
        break
      }

      case "bookmarkStart":
      case "bookmarkEnd":
      case "proofErr":
        break

      default:
        break
    }

    // 각주/미주 참조 확인 (run 내부에 있을 수 있음)
    const fnRefs = getElements(child, ["w:footnoteReference", "footnoteReference"])
    for (const fnRef of fnRefs) {
      const fnId = fnRef.getAttribute("w:id") || fnRef.getAttribute("id") || ""
      const fnText = ctx.footnotesMap.get(fnId)
      if (fnText) footnoteText = (footnoteText ? footnoteText + "; " : "") + fnText
    }

    const enRefs = getElements(child, ["w:endnoteReference", "endnoteReference"])
    for (const enRef of enRefs) {
      const enId = enRef.getAttribute("w:id") || enRef.getAttribute("id") || ""
      const enText = ctx.endnotesMap.get(enId)
      if (enText) footnoteText = (footnoteText ? footnoteText + "; " : "") + enText
    }
  }

  // dominant font size 결정
  let maxCount = 0
  for (const [size, count] of fontSizeFreq) {
    if (count > maxCount) {
      maxCount = count
      runFontSize = size
    }
  }

  const cleanText = text.replace(/[ \t]+/g, " ").trim()
  return { text: cleanText, href, footnoteText, runFontSize, runBold, runItalic }
}

interface RunResult {
  text: string
  fontSize?: number
  bold?: boolean
  italic?: boolean
}

function processRun(run: Element): RunResult {
  let text = ""
  let fontSize: number | undefined
  let bold: boolean | undefined
  let italic: boolean | undefined

  // rPr (run properties) 추출
  const rPr = getFirstChild(run, ["w:rPr", "rPr"])
  if (rPr) {
    const sz = getFirstChild(rPr, ["w:sz", "sz"])
    const szVal = sz?.getAttribute("w:val") || sz?.getAttribute("val")
    if (szVal) fontSize = parseInt(szVal, 10) / 2

    const b = getFirstChild(rPr, ["w:b", "b"])
    if (b) {
      const bVal = b.getAttribute("w:val") || b.getAttribute("val")
      bold = bVal !== "0" && bVal !== "false"
    }

    const i = getFirstChild(rPr, ["w:i", "i"])
    if (i) {
      const iVal = i.getAttribute("w:val") || i.getAttribute("val")
      italic = iVal !== "0" && iVal !== "false"
    }
  }

  // 자식 요소 순회
  const children = run.childNodes
  if (children) {
    for (let j = 0; j < children.length; j++) {
      const el = children[j] as Element
      if (el.nodeType !== 1) continue

      const tag = el.tagName || el.localName || ""
      const localTag = tag.replace(/^[^:]+:/, "")

      switch (localTag) {
        case "t":
          text += el.textContent || ""
          break
        case "br": {
          const brType = el.getAttribute("w:type") || el.getAttribute("type") || ""
          if (brType === "page") {
            // 페이지 브레이크 → 특수 마커 (섹션 경계에서 처리)
            text += "\n"
          } else {
            text += "\n"
          }
          break
        }
        case "tab":
          text += " "
          break
        case "noBreakHyphen":
          text += "-"
          break
        case "softHyphen":
          // 무시
          break
        case "sym": {
          // best-effort 유니코드 매핑
          const charCode = el.getAttribute("w:char") || el.getAttribute("char") || ""
          if (charCode) {
            try {
              const code = parseInt(charCode, 16)
              if (code > 0 && code < 0x10ffff) {
                text += String.fromCodePoint(code)
              }
            } catch {
              // 무시
            }
          }
          break
        }
        case "rPr":
          // 이미 위에서 처리
          break
        default:
          break
      }
    }
  }

  return { text, fontSize, bold, italic }
}

/** 요소 내부의 모든 run 텍스트를 추출 (하이퍼링크 내부 등) */
function extractRunText(parent: Element, rels: RelsMap): string {
  let text = ""
  const children = parent.childNodes
  if (!children) return text

  for (let i = 0; i < children.length; i++) {
    const child = children[i] as Element
    if (child.nodeType !== 1) continue

    const tag = child.tagName || child.localName || ""
    const localTag = tag.replace(/^[^:]+:/, "")

    if (localTag === "r") {
      const runResult = processRun(child)
      text += runResult.text
    } else if (localTag === "hyperlink") {
      // 중첩 하이퍼링크 (재귀)
      text += extractRunText(child, rels)
    }
  }

  return text
}

// ─── 테이블 파싱 (3단계) ─────────────────────────────────

function parseTable(
  tblEl: Element,
  ctx: DocxParseContext,
  sectionNum: number,
): IRBlock | null {
  // Stage 1: tblGrid에서 열 수 확인
  let numGridCols = 0
  const tblGrid = getFirstChild(tblEl, ["w:tblGrid", "tblGrid"])
  if (tblGrid) {
    const gridCols = getDirectChildren(tblGrid, ["w:gridCol", "gridCol"])
    numGridCols = gridCols.length
  }

  // 모든 행 수집
  const trs = getDirectChildren(tblEl, ["w:tr", "tr"])
  if (trs.length === 0) return null

  // tblGrid fallback: 각 행의 gridSpan 합계 최대값
  if (numGridCols === 0) {
    for (const tr of trs) {
      const tcs = getDirectChildren(tr, ["w:tc", "tc"])
      let spanSum = 0
      for (const tc of tcs) {
        const tcPr = getFirstChild(tc, ["w:tcPr", "tcPr"])
        const gridSpanEl = tcPr ? getFirstChild(tcPr, ["w:gridSpan", "gridSpan"]) : null
        const gs = gridSpanEl?.getAttribute("w:val") || gridSpanEl?.getAttribute("val") || "1"
        spanSum += parseInt(gs, 10) || 1
      }
      if (spanSum > numGridCols) numGridCols = spanSum
    }
  }

  if (numGridCols === 0) numGridCols = 1

  // Stage 2: vMerge 맵 구축
  // mergeStarts[col] = 시작 행 인덱스
  // mergeCounts[col] = continue 횟수
  const mergeStarts = new Map<number, number>()
  const mergeCounts = new Map<number, number>()

  for (let rowIdx = 0; rowIdx < trs.length; rowIdx++) {
    const tcs = getDirectChildren(trs[rowIdx], ["w:tc", "tc"])
    let colIdx = 0

    for (const tc of tcs) {
      if (colIdx >= numGridCols) break

      const tcPr = getFirstChild(tc, ["w:tcPr", "tcPr"])
      const gridSpanEl = tcPr ? getFirstChild(tcPr, ["w:gridSpan", "gridSpan"]) : null
      const gridSpan = parseInt(gridSpanEl?.getAttribute("w:val") || gridSpanEl?.getAttribute("val") || "1", 10) || 1

      const vMerge = tcPr ? getFirstChild(tcPr, ["w:vMerge", "vMerge"]) : null
      if (vMerge) {
        const vMergeVal = vMerge.getAttribute("w:val") || vMerge.getAttribute("val") || ""
        if (vMergeVal === "restart") {
          mergeStarts.set(colIdx, rowIdx)
          mergeCounts.set(colIdx, 0)
        } else {
          // continue (val 없음 또는 "continue")
          if (mergeStarts.has(colIdx)) {
            mergeCounts.set(colIdx, (mergeCounts.get(colIdx) || 0) + 1)
          }
          // orphaned continue (선행 restart 없음) → 무시
        }
      } else {
        // vMerge 없음 → 병합 아님. 해당 열의 merge state 리셋
        mergeStarts.delete(colIdx)
        mergeCounts.delete(colIdx)
      }

      colIdx += gridSpan
    }
  }

  // Stage 3: CellContext[][] 구축
  const rows: CellContext[][] = []

  // restart 시작 위치 → rowSpan 결정을 위한 맵 재구축
  const restartMap = new Map<string, number>() // "row:col" → rowSpan
  const restartStarts2 = new Map<number, number>()
  const restartCounts2 = new Map<number, number>()

  for (let rowIdx = 0; rowIdx < trs.length; rowIdx++) {
    const tcs = getDirectChildren(trs[rowIdx], ["w:tc", "tc"])
    let colIdx = 0

    for (const tc of tcs) {
      if (colIdx >= numGridCols) break

      const tcPr = getFirstChild(tc, ["w:tcPr", "tcPr"])
      const gridSpanEl = tcPr ? getFirstChild(tcPr, ["w:gridSpan", "gridSpan"]) : null
      const gridSpan = parseInt(gridSpanEl?.getAttribute("w:val") || gridSpanEl?.getAttribute("val") || "1", 10) || 1

      const vMerge = tcPr ? getFirstChild(tcPr, ["w:vMerge", "vMerge"]) : null
      if (vMerge) {
        const vMergeVal = vMerge.getAttribute("w:val") || vMerge.getAttribute("val") || ""
        if (vMergeVal === "restart") {
          restartStarts2.set(colIdx, rowIdx)
          restartCounts2.set(colIdx, 0)
        } else {
          if (restartStarts2.has(colIdx)) {
            restartCounts2.set(colIdx, (restartCounts2.get(colIdx) || 0) + 1)
          }
        }
      } else {
        // finalize 이전 merge group
        if (restartStarts2.has(colIdx)) {
          const startRow = restartStarts2.get(colIdx)!
          const count = restartCounts2.get(colIdx) || 0
          restartMap.set(`${startRow}:${colIdx}`, count + 1)
        }
        restartStarts2.delete(colIdx)
        restartCounts2.delete(colIdx)
      }

      colIdx += gridSpan
    }
  }
  // finalize remaining merges
  for (const [colIdx, startRow] of restartStarts2) {
    const count = restartCounts2.get(colIdx) || 0
    restartMap.set(`${startRow}:${colIdx}`, count + 1)
  }

  // 실제 CellContext 구축
  for (let rowIdx = 0; rowIdx < trs.length; rowIdx++) {
    const row: CellContext[] = []
    const tcs = getDirectChildren(trs[rowIdx], ["w:tc", "tc"])
    let colIdx = 0

    for (const tc of tcs) {
      if (colIdx >= numGridCols) break

      const tcPr = getFirstChild(tc, ["w:tcPr", "tcPr"])
      const gridSpanEl = tcPr ? getFirstChild(tcPr, ["w:gridSpan", "gridSpan"]) : null
      const gridSpan = parseInt(gridSpanEl?.getAttribute("w:val") || gridSpanEl?.getAttribute("val") || "1", 10) || 1

      const vMerge = tcPr ? getFirstChild(tcPr, ["w:vMerge", "vMerge"]) : null
      const isVMergeContinue = vMerge !== null &&
        (vMerge.getAttribute("w:val") || vMerge.getAttribute("val") || "") !== "restart"

      if (isVMergeContinue) {
        // continue 셀 → skip (buildTable이 rowSpan 처리)
        colIdx += gridSpan
        continue
      }

      // 셀 텍스트 추출
      let cellText = ""
      const cellParagraphs = getDirectChildren(tc, ["w:p", "p"])
      for (const cp of cellParagraphs) {
        const pText = extractRunText(cp, ctx.documentRels)
        if (pText) cellText += (cellText ? "\n" : "") + pText
      }

      // 중첩 테이블 → 텍스트 변환
      const nestedTables = getDirectChildren(tc, ["w:tbl", "tbl"])
      for (const nt of nestedTables) {
        const nestedRows = parseNestedTableRows(nt, ctx)
        if (nestedRows.length > 0) {
          const nestedText = convertTableToText(nestedRows)
          if (nestedText) cellText += (cellText ? "\n" : "") + nestedText
        }
      }

      // rowSpan 결정
      const key = `${rowIdx}:${colIdx}`
      const rowSpan = restartMap.get(key) || 1

      row.push({
        text: cellText.trim(),
        colSpan: clampSpan(gridSpan, MAX_COLS),
        rowSpan: clampSpan(rowSpan, MAX_ROWS),
      })

      colIdx += gridSpan
    }

    if (row.length > 0) rows.push(row)
  }

  if (rows.length === 0) return null

  return {
    type: "table",
    table: buildTable(rows),
    pageNumber: sectionNum,
  }
}

/** 중첩 테이블의 행을 CellContext[][]로 파싱 */
function parseNestedTableRows(tblEl: Element, ctx: DocxParseContext): CellContext[][] {
  const rows: CellContext[][] = []
  const trs = getDirectChildren(tblEl, ["w:tr", "tr"])

  for (const tr of trs) {
    const row: CellContext[] = []
    const tcs = getDirectChildren(tr, ["w:tc", "tc"])

    for (const tc of tcs) {
      let cellText = ""
      const cellParagraphs = getDirectChildren(tc, ["w:p", "p"])
      for (const cp of cellParagraphs) {
        const pText = extractRunText(cp, ctx.documentRels)
        if (pText) cellText += (cellText ? "\n" : "") + pText
      }
      row.push({ text: cellText.trim(), colSpan: 1, rowSpan: 1 })
    }

    if (row.length > 0) rows.push(row)
  }

  return rows
}

// ─── 폰트 크기 비율 기반 헤딩 감지 ──────────────────────

function detectFontSizeHeadings(blocks: IRBlock[]): void {
  // 본문 폰트 크기 결정 (최빈값)
  let baseFontSize = 0
  const sizeFreq = new Map<number, number>()
  for (const b of blocks) {
    if (b.style?.fontSize) {
      sizeFreq.set(b.style.fontSize, (sizeFreq.get(b.style.fontSize) || 0) + 1)
    }
  }
  let maxCount = 0
  for (const [size, count] of sizeFreq) {
    if (count > maxCount) { maxCount = count; baseFontSize = size }
  }

  for (const block of blocks) {
    if (block.type !== "paragraph" || !block.text) continue
    // 이미 헤딩인 블록은 건너뜀
    if (block.type === "heading") continue
    const text = block.text.trim()
    if (text.length === 0 || text.length > 200 || /^\d+$/.test(text)) continue

    let level = 0

    if (baseFontSize > 0 && block.style?.fontSize) {
      const ratio = block.style.fontSize / baseFontSize
      if (ratio >= 1.5) level = 1
      else if (ratio >= 1.3) level = 2
      else if (ratio >= 1.15) level = 3
    }

    // "제N조/장/절" 패턴
    if (/^제\d+[조장절편]/.test(text) && text.length <= 50) {
      if (level === 0) level = 3
    }

    if (level > 0) {
      block.type = "heading"
      block.level = level
    }
  }
}
