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
  src/docx/parser.ts        — DOCX 파서 (~500-700줄)

수정:
  src/types.ts              — FileType에 "docx" 추가 (1줄)
  src/detect.ts             — ZIP CD 스캔 + DOCX 판별 (~40줄 추가)
  src/index.ts              — parseDocx 함수 + switch 분기 + re-exports (~20줄 추가)
  src/mcp.ts                — ALLOWED_EXTENSIONS, 도구 설명 문자열, parse_metadata switch (~15줄)
  src/cli.ts                — description 업데이트 (2줄)
  src/watch.ts              — SUPPORTED_EXTENSIONS에 .docx (1줄)
  src/hwpx/parser.ts        — stripDtd export 추가 (1줄, precheckZipSize는 이미 export됨)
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
  ├── CD 스캔 실패 → "hwpx" (기존 동작 유지)
  └── 그 외 ZIP (XLSX, PPTX, ODT 등) → "hwpx" (기존 동작 유지)
```

**기존 동작 유지에 대한 참고**: 현재 `isHwpxFile()`은 ZIP 매직바이트만 검사하므로, XLSX/PPTX 등 모든 ZIP이 이미 "hwpx"로 감지된다. CD 스캔 도입 후에도 DOCX만 분리하고, 나머지 ZIP은 기존과 동일하게 "hwpx"로 fallback한다. 이는 기존 동작의 회귀가 아닌 유지이다. 향후 XLSX/PPTX 등을 정확히 구분하려면 추가 CD 마커 검사가 필요하지만, 현재 범위 밖이다.

`scanZipCentralDirectory()`: ZIP 끝에서 EOCD 찾기 → CD offset → CD 순회하며 파일명만 추출. 동기 함수. HWPX `precheckZipSize()`의 CD 파싱 로직 기반.

DOCX 판별: `[Content_Types].xml`(대소문자 무시) + `word/`로 시작하는 엔트리 존재.

하위호환: `isHwpxFile()`은 기존 시그니처·동작 그대로 유지 (ZIP 매직바이트 체크). 이름 변경하지 않음. 새로 `isDocxFile(buffer)` 추가 — 내부에서 `isHwpxFile()` + CD 스캔을 수행하므로, 단독 사용보다 `detectFormat()` 사용 권장. `isDocxFile`은 `index.ts`에서 re-export (기존 `isHwpxFile`, `isOldHwpFile`, `isPdfFile` 패턴과 일치).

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
├── docProps/core.xml                ← 1) 메타데이터 (Dublin Core)
├── word/
│   ├── styles.xml                   ← 2) 스타일 맵 (헤딩, 폰트 크기)
│   ├── numbering.xml                ← 3) 번호매기기 정의 (선택적)
│   ├── _rels/document.xml.rels      ← 4a) 본문 관계 맵 (하이퍼링크 URL)
│   ├── _rels/footnotes.xml.rels     ← 4b) 각주 관계 맵 (선택적)
│   ├── _rels/endnotes.xml.rels      ← 4c) 미주 관계 맵 (선택적)
│   ├── footnotes.xml                ← 5) 각주 텍스트
│   ├── endnotes.xml                 ← 5) 미주 텍스트
│   └── document.xml                 ← 6) 본문 파싱 (핵심)
```

**관계 맵 주의**: OPC 스펙에 따라 각 파트(.xml)는 고유한 .rels 파일을 가진다. rId는 파트 로컬이므로 동일한 rId가 document.xml.rels와 footnotes.xml.rels에서 다른 URL을 가리킬 수 있다. 각주/미주 내 하이퍼링크를 올바르게 해석하려면 해당 파트의 .rels를 참조해야 한다.

**범위 밖 .rels 파일**: `word/_rels/header*.xml.rels`, `word/_rels/footer*.xml.rels` 등도 OPC 상 존재하지만, 헤더/푸터 콘텐츠 추출이 현재 범위 밖이므로 의도적으로 제외한다. 향후 헤더/푸터 지원 시 해당 .rels도 추가해야 한다.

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
   - numId + ilvl → numFmt → listType 매핑:
     - ordered: decimal, upperRoman, lowerRoman, upperLetter, lowerLetter,
       ganada, chosung, koreanDigital, koreanCounting, koreanLegal, koreanDigital2,
       decimalFullWidth, decimalHalfWidth, ordinal, cardinalText, ordinalText 등
     - unordered: bullet, numberInDash
     - none: 리스트 마커 없음 → type: "paragraph"로 처리 (들여쓰기만, 리스트 아님)
   - 파일 없음 또는 실패 → 기본 "unordered"
5. 관계 맵 구축 (파트별 독립):
   - word/_rels/document.xml.rels → documentRels (본문 하이퍼링크)
   - word/_rels/footnotes.xml.rels → footnotesRels (각주 하이퍼링크, 선택적)
   - word/_rels/endnotes.xml.rels → endnotesRels (미주 하이퍼링크, 선택적)
6. word/footnotes.xml, endnotes.xml → 각주/미주 맵 (id → text)
   - 각주/미주 내 하이퍼링크는 해당 파트의 rels로 해석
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

`<w:tblGrid>`의 `<w:gridCol>` 개수 → 기준 열 수 (numGridCols). `<w:tblGridChange>` 자식은 무시 (변경추적 요소).

**Fallback**: `<w:tblGrid>` 미존재 시, 모든 행의 `<w:tc>` gridSpan 합계 중 최대값을 numGridCols로 사용.

**단계 2 — vMerge 맵 구축 (Pass 1):**

모든 `<w:tr>` 순회. 열 인덱스를 gridSpan 누적으로 추적 (각 행 시작 시 0으로 리셋).

vMerge 해석 (ECMA-376 §17.4.84):
- `<w:vMerge w:val="restart"/>` → 새 병합 그룹 시작. mergeStarts[col] = currentRow
- `<w:vMerge/>` (val 없음, 기본값 "continue") → 병합 계속. mergeCounts[col]++
- `<w:vMerge>` 요소 자체가 없음 → 병합 아님. mergeStarts[col] 리셋

엣지 케이스:
- restart 후 continue 없음 → rowSpan = 1 (정상, 단일 행 셀)
- continue가 선행 restart 없이 등장 → 무시 (단일 행으로 처리)
- gridSpan이 numGridCols 초과 → clampSpan 적용

**단계 3 — CellContext[][] 구축 (Pass 2):**

각 `<w:tc>`:
- colSpan = `<w:tcPr>/<w:gridSpan>` val (기본값 1), clampSpan(val, MAX_COLS)
- rowSpan = restart 셀이면 mergeCounts[col] + 1, 계속 셀이면 skip
- text = 셀 내 `<w:p>` 텍스트 연결
- 중첩 `<w:tbl>` 발견 → convertTableToText()로 텍스트화

→ buildTable() 호출 (table/builder.ts 재사용)

### 다중 섹션 & pages 옵션

DOCX 섹션 구분은 두 위치에서 발생한다:

1. **중간 섹션**: `<w:p>/<w:pPr>/<w:sectPr>` — 단락의 pPr 안에 위치. 해당 단락이 섹션의 마지막 단락.
2. **최종 섹션**: `<w:body>/<w:sectPr>` — body 직접 자식. 문서의 마지막 섹션 속성.

`<w:body>` 자식을 순회하면서:
- `<w:p>` 내 `<w:pPr>/<w:sectPr>` 발견 → sectionIndex++ (이 단락까지가 해당 섹션)
- 모든 순회 완료 후 → 마지막 `<w:body>/<w:sectPr>`이 최종 섹션

pageFilter 범위 밖이면 해당 섹션 블록 skip. metadata.pageCount = 총 섹션 수.

### 보안 검증

HWPX에서 공유할 함수:
- `precheckZipSize()` — 이미 export됨 (`@internal 테스트 전용` 라벨이지만 기술적 제약 없음)
- `stripDtd()` → HWPX parser.ts에서 export 키워드 추가 필요 (현재 미export)

`scanZipCentralDirectory()`와 `precheckZipSize()`의 관계: `scanZipCentralDirectory()`는 `detect.ts`에 신규 구현하되, EOCD/CD 파싱 로직은 `precheckZipSize()`를 import하지 않고 독립적으로 작성. 이유: detect.ts → hwpx/parser.ts 의존은 아키텍처상 부자연스럽고, CD에서 필요한 정보(파일명 목록)가 precheckZipSize(누적 크기/엔트리 수)와 다름.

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

// Re-exports에 isDocxFile 추가 (기존 isHwpxFile, isOldHwpFile, isPdfFile 패턴)
export { detectFormat, isHwpxFile, isOldHwpFile, isPdfFile, isDocxFile } from "./detect.js"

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

변경 지점 (6곳):

1. `ALLOWED_EXTENSIONS`에 `.docx` 추가 — 이 변경은 모든 MCP 도구(`parse_document`, `detect_format`, `parse_metadata`, `parse_pages`, `parse_table`, `compare_documents`, `parse_form`)의 공통 게이트인 `safePath()`에 영향. `.docx`가 없으면 모든 도구에서 확장자 에러 발생
2. `parse_document` 도구 설명 문자열에 "DOCX" 추가 (description + file_path 파라미터 설명)
3. `detect_format` 도구 설명에 "docx" 반환값 추가
4. `parse_metadata` switch에 `case "docx":` 분기 추가 → `extractDocxMetadataOnly()` 호출
5. `compare_documents` 도구 설명에 "DOCX" 추가
6. `parse_pages` 도구 설명에 "DOCX는 섹션 단위 근사치" 추가 (현재 HWP/HWPX만 명시)

**`detect_format` MCP 도구의 16바이트 읽기 문제**: 현재 MCP의 `detect_format`은 파일 첫 16바이트만 읽어 `detectFormat()`에 전달한다. ZIP CD 스캔은 파일 끝(EOCD)이 필요하므로, 16바이트 버퍼로는 DOCX를 감지할 수 없다 (graceful fallback → "hwpx"). 해결: `detect_format` MCP 도구에서 ZIP 매직바이트 감지 시 파일 끝 64KB를 추가로 읽어 CD 스캔을 수행하도록 변경. 또는 전체 버퍼를 읽고 `detectFormat()`에 전달.

**`extractDocxMetadataOnly()`**: DOCX ZIP에서 `docProps/core.xml`만 읽어 메타데이터를 반환하는 경량 함수. `src/docx/parser.ts`에서 export.

### src/cli.ts

```typescript
.description("모두 파싱해버리겠다 — HWP, HWPX, PDF, DOCX → Markdown")
.argument("<files...>", "변환할 파일 경로 (HWP, HWPX, PDF, DOCX)")
```

### src/watch.ts

```typescript
// SUPPORTED_EXTENSIONS에 .docx 추가
const SUPPORTED_EXTENSIONS = new Set([".hwp", ".hwpx", ".pdf", ".docx"])
```

## Section 4: Test Strategy

### 합성 DOCX 픽스처

**두 가지 방식 병용** (기존 HWPX 테스트 패턴 준수):

1. **`tests/fixtures/generate.ts`** — `dummy.docx` 커밋용 생성. CI 스모크 테스트용.
2. **`docx.test.ts` 내 `makeDocxZip()` 인라인 헬퍼** — 테스트별 맞춤 XML 구성. 기존 `makeHwpxZip()` 패턴 준수.

**최소 유효 DOCX 파일 세트** (감지 + 파싱 모두 작동하려면):
- `[Content_Types].xml` — DOCX 감지 필수. 최소 `word/document.xml` Override 포함
- `word/document.xml` — 본문
- `word/_rels/document.xml.rels` — 관계

`[Content_Types].xml` 최소 내용:
```xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
```

### 테스트 파일

```
tests/
├── docx.test.ts              — DOCX 파서 단위 테스트 (신규, makeDocxZip 헬퍼 포함)
├── detect.test.ts            — 기존 + DOCX 감지 케이스 추가
├── integration.test.ts       — 기존 + DOCX 통합 테스트 추가
└── fixtures/
    ├── dummy.docx            — 신규 (프로그래밍적 생성)
    └── generate.ts           — 기존 + DOCX 생성 로직 추가
```

### docx.test.ts 테스트 케이스

**기본 파싱:**
- 단락 텍스트 추출 정확성
- 빈 `<w:p>` (run 없음) → 빈 줄 처리 (삼중 개행 방지)
- 헤딩 감지 (스타일 기반 Heading1~3)
- 폰트 크기 비율 기반 헤딩 감지 (스타일 미지정 시)
- 메타데이터 추출 (title, author, createdAt)
- docProps/core.xml 미존재 시 → 메타데이터 빈 객체, 에러 없음
- metadata.pageCount === 섹션 수 (다중 섹션 문서에서 검증)
- outline 구축 검증
- word/document.xml 미존재 시 → KordocError (NO_SECTIONS 에러 코드)

**테이블:**
- 기본 2x3 테이블 → IRTable 구조
- colSpan (w:gridSpan) 처리
- rowSpan (w:vMerge restart/continue) 처리
- vMerge restart 후 continue 없음 → rowSpan=1 (단일 행)
- vMerge continue가 선행 restart 없이 등장 → 무시
- w:tblGrid 기반 열 수 확정
- w:tblGrid 미존재 시 → gridSpan 합계 최대값 fallback
- gridSpan이 numGridCols 초과 시 → clampSpan 적용
- 중첩 테이블 → 텍스트 변환

**리스트:**
- ordered 리스트 (numFmt=decimal)
- ordered 리스트 — 한국어 (numFmt=ganada, chosung, koreanDigital)
- unordered 리스트 (numFmt=bullet)
- numFmt=none → 리스트 마커 없이 paragraph 타입 (들여쓰기만)
- numbering.xml 없을 때 fallback
- numId가 numbering.xml에 없는 ID 참조 → fallback
- 중첩 리스트 (ilvl > 0)

**인라인 요소:**
- 하이퍼링크 (외부 r:id → href)
- 하이퍼링크 (내부 anchor → 텍스트만)
- 하이퍼링크 r:id가 rels에 없음 → href 없이 텍스트만
- 각주 참조 → footnoteText
- 미주(endnote) 참조 → footnoteText (별도 테스트)
- 각주 내 하이퍼링크 → footnotes.xml.rels에서 해석
- rId 충돌: document.xml.rels와 footnotes.xml.rels에서 동일 rId가 다른 URL → 각각 올바른 URL 해석
- xml:space="preserve" 공백 보존
- `<w:br/>` → `\n`, `<w:br w:type="page"/>` → 페이지 구분 (별도 테스트)
- `<w:tab/>` → 공백
- XML 네임스페이스 fallback (w: 접두사 없는 경우)

**다중 섹션:**
- w:pPr/w:sectPr 기반 중간 섹션 분리 (body 직접 자식 아님)
- w:body/w:sectPr로 최종 섹션
- pages 옵션으로 특정 섹션만 파싱
- 섹션 구분 없는 문서 + pages="1" → 전체 내용 반환

**보안:**
- ZIP bomb 감지 (parseDocxDocument 경유)
- 경로 순회 차단 (parseDocxDocument 경유)
- XXE 방어 (DOCTYPE 포함 XML)
- 대용량 누적 압축 해제 제한

### detect.test.ts 추가 케이스

- DOCX ZIP → detectFormat() === "docx"
- HWPX ZIP → detectFormat() === "hwpx" (기존 동작 불변)
- [Content_Types].xml + word/ → "docx"
- [Content_Types].xml만 있고 word/ 없음 → "hwpx" (fallback)
- CD 파싱 실패 시 → "hwpx" (graceful fallback) — 기존 8바이트 매직 테스트와 별도 명시

**isDocxFile() 테스트 위치**: `isDocxFile()`은 전체 ZIP 버퍼(CD 포함)가 필요하므로, JSZip 의존이 있는 `docx.test.ts`에 배치. `detect.test.ts`는 기존 패턴(raw byte array)을 유지하고, `detectFormat()` 통합 테스트만 추가.

### integration.test.ts 추가 케이스

- parse(docxBuffer) → success === true, fileType === "docx"
- parseDocx(docxBuffer) → 직접 호출 테스트 (감지 우회)
- 마크다운 출력에 헤딩, 테이블, 리스트 포함 검증
- JSON 출력 (blocks 구조) 검증
- 로컬 실제 DOCX 파일 테스트 (있으면 실행, 없으면 skip)

### 리그레션 확인

- detect.test.ts: 기존 HWPX 감지 테스트 통과 (CD fallback 경로 포함)
- integration.test.ts: 기존 HWPX 파싱 테스트 통과
- precheck-zip.test.ts: precheckZipSize import 경로 불변 확인
