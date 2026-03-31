# feat: DOCX (Office Open XML) 포맷 지원 추가

## Summary

kordoc에 DOCX(Office Open XML) 포맷 파싱을 추가합니다. 기존 IR 파이프라인(`IRBlock[] → blocksToMarkdown()`)을 활용하며, HWPX 파서의 ZIP+XML 패턴을 따릅니다. 새 npm 의존성 추가 없이 기존 JSZip + @xmldom/xmldom만으로 구현되었습니다.

```
parse(docxBuffer) → detectFormat() → "docx" → parseDocxDocument() → IRBlock[] → Markdown
```

## Changes

### 신규 파일

| 파일 | LOC | 역할 |
|------|-----|------|
| `src/docx/parser.ts` | 1,149 | DOCX 파서 전체 파이프라인 |
| `tests/docx.test.ts` | 916 | 44개 단위 테스트 |
| `tests/fixtures/dummy.docx` | (binary) | CI용 합성 DOCX 픽스처 |

### 수정 파일 (8개)

| 파일 | 변경 내용 |
|------|----------|
| `src/types.ts` | `FileType`에 `"docx"` 추가 |
| `src/detect.ts` | ZIP Central Directory 스캔으로 DOCX/HWPX 구분 (`scanZipCentralDirectory`, `isDocxFile`) |
| `src/index.ts` | `parseDocx()` 함수, switch 분기, `isDocxFile` re-export |
| `src/mcp.ts` | 8개 변경점: ALLOWED_EXTENSIONS, 도구 설명, detect_format 전체 파일 읽기, parse_metadata switch |
| `src/cli.ts` | description에 DOCX 추가 |
| `src/watch.ts` | SUPPORTED_EXTENSIONS에 `.docx` 추가 |
| `src/hwpx/parser.ts` | `stripDtd()` export 추가 (1줄) |
| `tests/integration.test.ts` | DOCX 통합 테스트 4개 추가 |
| `tests/detect.test.ts` | DOCX 감지 테스트 4개 추가 |
| `tests/fixtures/generate.ts` | `generateDocx()` 추가 |

### 총 변경량

- **+2,431줄** / -33줄 (15 files changed)
- 테스트: 173개 → **227개** (+54개, 0 failures)

## Features

### 파싱 지원 범위

- **단락** — 텍스트 추출, `xml:space="preserve"` 공백 보존, 특수 요소(`<w:br/>`, `<w:tab/>`, `<w:noBreakHyphen/>`)
- **헤딩** — 스타일 기반(`Heading1`~`Heading6`) + 폰트 크기 비율(1.5x→H1, 1.3x→H2, 1.15x→H3)
- **테이블** — 3단계 처리: `<w:tblGrid>` 열 정의 → vMerge 맵(colSpan/rowSpan) → `CellContext[][]` → `buildTable()`
- **리스트** — ordered/unordered + 한국어 numFmt(`ganada`, `chosung`, `koreanDigital`, `koreanCounting`, `koreanLegal`, `koreanDigital2`), `numFmt=none` → 일반 단락
- **하이퍼링크** — 외부 링크(`r:id` → rels), 내부 앵커(텍스트만), 누락 rId 방어
- **각주/미주** — 파트별 `.rels` 독립 해석 (rId 충돌 방지)
- **메타데이터** — Dublin Core(`docProps/core.xml`): title, author, createdAt, modifiedAt, description, keywords
- **섹션 필터링** — `<w:pPr>/<w:sectPr>` 중간 섹션 + `<w:body>/<w:sectPr>` 최종 섹션, `pages` 옵션 지원
- **XML 네임스페이스 fallback** — `w:` 접두사 없는 DOCX도 파싱 가능

### 포맷 감지

기존 `detectFormat()`이 모든 ZIP을 `"hwpx"`로 반환하던 동작을 개선:

```
PK\x03\x04 → ZIP Central Directory 동기 스캔
  ├── [Content_Types].xml + word/ 존재 → "docx"
  └── 그 외 → "hwpx" (기존 동작 유지)
```

### 보안

| 방어 계층 | 적용 대상 |
|-----------|----------|
| ZIP bomb 사전 차단 (`precheckZipSize`) | `parseDocxDocument` + `extractDocxMetadataOnly` |
| 엔트리 수 제한 (MAX_ZIP_ENTRIES=500) | 양쪽 모두 |
| 누적 압축 해제 크기 제한 (100MB) | 양쪽 모두 |
| XXE/Billion Laughs (`stripDtd`) | 모든 XML 문자열 |
| 경로 순회 (`isPathTraversal`) | ZIP 엔트리 이름 |

### MCP 서버 통합

8개 변경점 적용:
1. `ALLOWED_EXTENSIONS`에 `.docx`
2. `parse_document` 도구 설명
3. `parse_document` file_path 파라미터 설명
4. `detect_format` 도구 설명 + 전체 파일 읽기 (16바이트 → full buffer)
5. `parse_metadata` switch에 `case "docx"` + `extractDocxMetadataOnly`
6. `parse_pages` 도구 설명
7. `compare_documents` 도구 설명

## Design Documents

- 설계 스펙: `docs/superpowers/specs/2026-03-30-docx-parser-design.md`
- 구현 계획: `docs/superpowers/plans/2026-03-30-docx-parser.md`

에이전트 팀 리뷰 6회차(스펙) + 5회차(계획) + 4회차(구현)를 거쳐 총 **62개 이슈**를 사전 발견 및 수정했습니다.

## Test Plan

- [ ] `npm test` — 227개 테스트 전체 통과 (기존 173 + 신규 54)
- [ ] `npm run build` — ESM + CJS + DTS 빌드 성공
- [ ] `npx kordoc tests/fixtures/dummy.docx` — DOCX 마크다운 출력 확인
- [ ] 기존 HWP/HWPX/PDF 테스트 리그레션 없음
- [ ] MCP `detect_format` — DOCX 파일에 "docx" 반환 확인
- [ ] MCP `parse_metadata` — DOCX 메타데이터 추출 확인
- [ ] CLI watch 모드 — `.docx` 파일 자동 변환 확인
