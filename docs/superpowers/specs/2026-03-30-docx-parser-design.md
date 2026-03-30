# DOCX Parser Design Spec

**Date**: 2026-03-30
**Status**: Approved
**Scope**: DOCX (Office Open XML) format support for kordoc

## Overview

kordoc에 DOCX 포맷 지원을 추가한다. 기존 IR 파이프라인(`IRBlock[] → blocksToMarkdown()`)을 활용하며, HWPX 파서의 ZIP+XML 패턴을 따른다. 새 npm 의존성 추가 없이 기존 JSZip + @xmldom/xmldom으로 구현한다.

## Requirements

### 파싱 범위 (Core)

- 단락, 헤딩 (스타일 기반 + 폰트 크기 비율), 리스트 (ordered/unordered)
- 테이블 (colSpan via gridSpan, rowSpan via vMerge, tblGrid 기반 열 정의)
- 하이퍼링크 (외부 링크만 href, 내부 앵커는 텍스트만)
- 각주/미주
- 볼드/이탤릭 (dominant style, 기존 파서 일관성 유지)
- 메타데이터 (Dublin Core: title, author, createdAt 등)

### 범위 밖

- 이미지 바이너리 추출
- 목차(TOC), 텍스트 박스, 차트, SmartArt
- Run 단위 인라인 마크다운 포매팅 (기존 파서와 일관성 위해 제외)

## Architecture

### 접근법

HWPX 파서(`src/hwpx/parser.ts`) 구조를 따라가되, XML 네임스페이스와 요소명만 OOXML 스펙으로 교체 (접근법 A: 클론 & 적응). 공통 로직 추출 리팩토링은 향후 별도 PR로 진행.

### 파일 구조

```
신규:
  src/docx/parser.ts        — DOCX 파서 (~500-600줄)

수정:
  src/types.ts              — FileType에 "docx" 추가 (1줄)
  src/detect.ts             — ZIP CD 스캔 + DOCX 판별 (~40줄 추가)
  src/index.ts              — parseDocx 함수 + switch 분기 (~15줄 추가)
  src/mcp.ts                — ALLOWED_EXTENSIONS에 .docx (1줄)
  src/cli.ts                — description 업데이트 (2줄)
  src/hwpx/parser.ts        — precheckZipSize, stripDtd export 추가 (2줄)
```

## Section 1: Format Detection

### FileType 확장

```typescript
// src/types.ts
export type FileType = "hwpx" | "hwp" | "pdf" | "docx" | "unknown"
```

### detectFormat() 변경

현재: `PK\x03\x04` → 무조건 "hwpx"
변경: `PK\x03\x04` → ZIP CD 동기 스캔 → DOCX vs HWPX 구분

```
magicBytes → PK\x03\x04 → scanZipCentralDirectory(buffer)
  ├── "[Content_Types].xml" + "word/" 존재 → "docx"
  └── 그 외 → "hwpx" (기존 동작 유지)
```

`scanZipCentralDirectory()`: ZIP 끝에서 EOCD 찾기 → CD offset → CD 순회하며 파일명만 추출. 동기 함수. HWPX `precheckZipSize()`의 CD 파싱 로직 기반.

DOCX 판별: `[Content_Types].xml`(대소문자 무시) + `word/`로 시작하는 엔트리 존재.

하위호환: `isHwpxFile()`은 기존 시그니처·동작 그대로 유지 (ZIP 매직바이트 체크). 이름 변경하지 않음. 새로 `isDocxFile(buffer)` 추가 — 내부에서 `isHwpxFile()` + CD 스캔을 수행하므로, 단독 사용보다 `detectFormat()` 사용 권장.

CD 스캔 실패 시 graceful fallback → "hwpx" (기존 동작).

## Section 2: DOCX Parser

### 시그니처

```typescript
// src/docx/parser.ts
export async function parseDocxDocument(
  buffer: ArrayBuffer,
  options?: ParseOptions
): Promise<InternalParseResult>
```

### 파싱 대상 파일

```
DOCX (ZIP)
├── docProps/core.xml            ← 1) 메타데이터 (Dublin Core)
├── word/
│   ├── styles.xml               ← 2) 스타일 맵 (헤딩, 폰트 크기)
│   ├── numbering.xml            ← 3) 번호매기기 정의 (선택적)
│   ├── _rels/document.xml.rels  ← 4) 관계 맵 (하이퍼링크 URL)
│   ├── footnotes.xml            ← 5) 각주 텍스트
│   ├── endnotes.xml             ← 5) 미주 텍스트
│   └── document.xml             ← 6) 본문 파싱 (핵심)
```

### XML 네임스페이스 전략

모든 요소 접근 시 접두사 fallback 배열 사용:

```typescript
const WP_TAGS = { p: ["w:p", "p"], tbl: ["w:tbl", "tbl"], tr: ["w:tr", "tr"], ... }

function getElements(parent: Element, tagAliases: string[]): Element[] {
  for (const tag of tagAliases) {
    const els = parent.getElementsByTagName(tag)
    if (els.length > 0) return Array.from(els) as Element[]
  }
  return []
}
```

### 파싱 파이프라인

```
1. ZIP 해제 (JSZip + 보안 검증)
2. docProps/core.xml → DocumentMetadata (DC 네임스페이스)
3. word/styles.xml → 스타일 맵
   - <w:style w:styleId="Heading1" w:type="paragraph"> → 헤딩 레벨 매핑
   - <w:rPr>의 w:sz (반 포인트 단위, /2 = pt) → 폰트 크기
4. word/numbering.xml → 번호매기기 맵 (선택적)
   - numId + ilvl → numFmt (decimal→ordered, bullet→unordered)
   - 파일 없음 또는 실패 → 기본 "unordered"
5. word/_rels/document.xml.rels → 관계 맵 (rId → URL)
6. word/footnotes.xml, endnotes.xml → 각주/미주 맵 (id → text)
7. word/document.xml → <w:body> 순회
   - <w:p> → 단락/헤딩/리스트 IRBlock
   - <w:tbl> → 테이블 IRBlock
   - <w:sectPr> → 섹션 경계 (pages 옵션용)
8. 스타일 기반 헤딩 감지 (기존 HWPX 패턴: 폰트 크기 비율)
9. outline 구축 + blocksToMarkdown()
```

### Run 텍스트 추출

단락 내 `<w:r>` 순회 시 `<w:t>` 외 특수 요소 처리:

| DOCX 요소 | 변환 |
|-----------|------|
| `<w:t>` | 텍스트 (`xml:space="preserve"` 시 공백 보존) |
| `<w:br/>` | `\n` |
| `<w:br w:type="page"/>` | 섹션 구분 마커 |
| `<w:tab/>` | 공백 |
| `<w:noBreakHyphen/>` | `-` |
| `<w:softHyphen/>` | 무시 |
| `<w:sym/>` | best-effort 유니코드 매핑, 실패 시 무시 |

인라인 스타일: dominant style만 IRBlock.style에 기록 (기존 파서 일관성 유지).

### OOXML 요소 → IRBlock 매핑

| OOXML 요소 | IRBlock 변환 |
|-----------|-------------|
| `<w:p>` + `<w:pStyle w:val="Heading1">` | `type: "heading", level: 1` |
| `<w:p>` + `<w:numPr>` | `type: "list", listType: ordered/unordered` |
| `<w:p>` (일반) | `type: "paragraph"` |
| `<w:tbl>` → `<w:tr>` → `<w:tc>` | `type: "table"` (buildTable 사용) |
| `<w:hyperlink r:id="rId5">` | `href: relsMap.get("rId5")` |
| `<w:hyperlink w:anchor="x">` | 텍스트만 추출, href 없음 |
| `<w:footnoteReference w:id="2">` | `footnoteText: footnotesMap.get("2")` |

### 테이블 처리 (3단계)

**단계 1 — 그리드 정의 읽기:**

`<w:tblGrid>`의 `<w:gridCol>` 개수 → 기준 열 수 (numGridCols)

**단계 2 — vMerge 맵 구축 (Pass 1):**

모든 `<w:tr>` 순회. 열 인덱스를 gridSpan 누적으로 추적.
- `vMerge val="restart"` → mergeStarts[col] = currentRow
- `vMerge` (val 없음) → mergeCounts[col]++
- vMerge 없음 → mergeStarts[col] 리셋

**단계 3 — CellContext[][] 구축 (Pass 2):**

각 `<w:tc>`:
- colSpan = `w:gridSpan` val (기본값 1), clampSpan(val, MAX_COLS)
- rowSpan = restart 셀이면 mergeCounts[col] + 1, 계속 셀이면 skip
- text = 셀 내 `<w:p>` 텍스트 연결
- 중첩 `<w:tbl>` 발견 → convertTableToText()로 텍스트화

→ buildTable() 호출 (table/builder.ts 재사용)

### 다중 섹션 & pages 옵션

`<w:body>` 순회 중 `<w:sectPr>` 발견 → sectionIndex++. pageFilter 범위 밖이면 해당 섹션 블록 skip. 마지막 `<w:sectPr>`은 `<w:body>` 직접 자식. metadata.pageCount = 총 섹션 수.

### 보안 검증

HWPX에서 export할 공유 함수:
- `precheckZipSize()` → HWPX parser.ts에서 export 추가
- `stripDtd()` → HWPX parser.ts에서 export 추가

기존 export 함수:
- `isPathTraversal()` — utils.ts
- `KordocError` — utils.ts

동일 상수: MAX_DECOMPRESS_SIZE=100MB, MAX_ZIP_ENTRIES=500

## Section 3: Integration Points

### src/index.ts

```typescript
import { parseDocxDocument } from "./docx/parser.js"

// parse() switch에 "docx" 분기 추가
case "docx": return parseDocx(buffer, options)

// parseDocx 함수 추가 (parseHwpx와 동일 패턴)
export async function parseDocx(buffer: ArrayBuffer, options?: ParseOptions): Promise<ParseResult> {
  try {
    const { markdown, blocks, metadata, outline, warnings } = await parseDocxDocument(buffer, options)
    return { success: true, fileType: "docx", markdown, blocks, metadata, outline, warnings }
  } catch (err) {
    return { success: false, fileType: "docx", error: err instanceof Error ? err.message : "DOCX 파싱 실패", code: classifyError(err) }
  }
}
```

### src/mcp.ts

```typescript
const ALLOWED_EXTENSIONS = new Set([".hwp", ".hwpx", ".pdf", ".docx"])
```

### src/cli.ts

```typescript
.description("모두 파싱해버리겠다 — HWP, HWPX, PDF, DOCX → Markdown")
.argument("<files...>", "변환할 파일 경로 (HWP, HWPX, PDF, DOCX)")
```

## Section 4: Test Strategy

### 합성 DOCX 픽스처

기존 `tests/fixtures/generate.ts`에 DOCX 생성 로직 추가. JSZip으로 최소 유효 DOCX를 프로그래밍적으로 생성. CI에서 외부 파일 없이 실행 가능.

### 테스트 파일

```
tests/
├── docx.test.ts              — DOCX 파서 단위 테스트 (신규)
├── detect.test.ts            — 기존 + DOCX 감지 케이스 추가
├── integration.test.ts       — 기존 + DOCX 통합 테스트 추가
└── fixtures/
    ├── dummy.docx            — 신규 (프로그래밍적 생성)
    └── generate.ts           — 기존 + DOCX 생성 로직 추가
```

### docx.test.ts 테스트 케이스

**기본 파싱:**
- 단락 텍스트 추출 정확성
- 헤딩 감지 (스타일 기반 Heading1~3)
- 폰트 크기 비율 기반 헤딩 감지 (스타일 미지정 시)
- 메타데이터 추출 (title, author, createdAt)
- outline 구축 검증

**테이블:**
- 기본 2x3 테이블 → IRTable 구조
- colSpan (w:gridSpan) 처리
- rowSpan (w:vMerge restart/continue) 처리
- w:tblGrid 기반 열 수 확정
- 중첩 테이블 → 텍스트 변환

**리스트:**
- ordered 리스트 (numFmt=decimal)
- unordered 리스트 (numFmt=bullet)
- numbering.xml 없을 때 fallback
- 중첩 리스트 (ilvl > 0)

**인라인 요소:**
- 하이퍼링크 (외부 r:id → href)
- 하이퍼링크 (내부 anchor → 텍스트만)
- 각주/미주 참조 → footnoteText
- xml:space="preserve" 공백 보존
- w:br, w:tab 등 특수 요소

**다중 섹션:**
- w:sectPr 기반 섹션 분리
- pages 옵션으로 특정 섹션만 파싱

**보안:**
- ZIP bomb 감지
- 경로 순회 차단
- XXE 방어 (DOCTYPE 포함 XML)
- 대용량 누적 압축 해제 제한

### detect.test.ts 추가 케이스

- DOCX ZIP → detectFormat() === "docx"
- HWPX ZIP → detectFormat() === "hwpx" (기존 동작 불변)
- [Content_Types].xml + word/ → "docx"
- [Content_Types].xml만 있고 word/ 없음 → "hwpx" (fallback)
- CD 파싱 실패 시 → "hwpx" (graceful fallback)

### integration.test.ts 추가 케이스

- parse(docxBuffer) → success === true
- 마크다운 출력에 헤딩, 테이블, 리스트 포함 검증
- JSON 출력 (blocks 구조) 검증
- 로컬 실제 DOCX 파일 테스트 (있으면 실행, 없으면 skip)

### 리그레션 확인

- detect.test.ts: 기존 HWPX 감지 테스트 통과
- integration.test.ts: 기존 HWPX 파싱 테스트 통과
- precheck-zip.test.ts: precheckZipSize export 변경 후 통과
