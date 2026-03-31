# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 프로젝트 개요

**kordoc** — 한국 공문서(HWP 5.x, HWPX, PDF, DOCX)를 마크다운으로 변환하는 파서 라이브러리.
npm 패키지로 배포되며, 3가지 인터페이스 제공: 라이브러리 API, CLI(`kordoc`), MCP 서버(`kordoc-mcp`).
Node.js >=18 필요. CI: Node 18/20/22 matrix (GitHub Actions, push/PR to main).

## 빌드 & 개발

```bash
npm run build          # tsup으로 ESM+CJS 듀얼 빌드 → dist/
npm run dev            # watch 모드
npm test               # node:test 기반 (19개 파일, node --import tsx --test tests/*.test.ts)
npm run prepublishOnly # 배포 전: test → build 순 실행 (자동)
npx tsx tests/fixtures/generate.ts  # CI용 더미 fixture 재생성
```

ESLint, Prettier 미설정 상태. 테스트는 Node.js 내장 `node:test` + `node:assert/strict` 사용.

## 아키텍처

### 파싱 파이프라인

모든 포맷은 **IRBlock[]** (Intermediate Representation)으로 변환 후 마크다운 생성:

```
Buffer → detectFormat() [매직바이트 + ZIP CD 스캔] → 포맷별 파서 → IRBlock[] → blocksToMarkdown() → Markdown
```

### 핵심 모듈 구조

| 모듈 | 역할 |
|------|------|
| `src/index.ts` | 메인 API (`parse`, `parseHwpx`, `parseHwp`, `parsePdf`, `parseDocx`) |
| `src/types.ts` | IR 타입 (`IRBlock`, `IRTable`, `IRCell`, `ParseResult`) |
| `src/detect.ts` | 매직바이트 + ZIP CD 스캔 포맷 감지 (`detectFormat`, `isDocxFile`) |
| `src/hwpx/parser.ts` | HWPX(ZIP+XML) 파싱, 깨진 ZIP 복구 |
| `src/hwp5/parser.ts` | HWP 5.x(OLE2) 바이너리 파싱 |
| `src/hwp5/record.ts` | 레코드 리더, UTF-16LE, zlib 압축해제 |
| `src/pdf/parser.ts` | PDF 텍스트 추출, Y좌표 라인 그룹핑, 한국어 특수 테이블 감지 |
| `src/pdf/cluster-detector.ts` | 클러스터 기반 테이블 감지 (선 없는 PDF용) |
| `src/docx/parser.ts` | DOCX(OOXML ZIP+XML) 파싱, 3단계 테이블, 한국어 리스트 |
| `src/table/builder.ts` | 2-pass 그리드 테이블 빌더 + 마크다운 변환 |
| `src/utils.ts` | `KordocError`, `sanitizeError`, `classifyError`, `toArrayBuffer`, `isPathTraversal` |
| `src/page-range.ts` | 페이지 범위 파싱 (`"1-3,5"` → `Set<number>`) |
| `src/form/recognize.ts` | 양식 필드 인식 (`extractFormFields`) — label-value 패턴 |
| `src/diff/compare.ts` | 문서 비교 엔진 (`compare`, `diffBlocks`) — LCS 기반, 크로스 포맷 |
| `src/diff/text-diff.ts` | 텍스트 유사도 (`normalizedSimilarity`) |
| `src/ocr/provider.ts` | OCR 브릿지 — 사용자 `OcrProvider` 주입, `canvas` 선택적 의존 |
| `src/watch.ts` | 디렉토리 감시 모드 — 500ms 디바운스, Webhook 알림 |
| `src/hwpx/generator.ts` | Markdown → HWPX 역변환 (`markdownToHwpx`) |
| `src/pdf/line-detector.ts` | 선 기반 테이블 감지 (PDF 그래픽 연산자 분석) |
| `src/cli.ts` | Commander 기반 CLI |
| `src/mcp.ts` | MCP 서버 (Claude/Cursor 연동) |

### 주요 설계 결정

- **IR 패턴**: 파서가 직접 마크다운을 생성하지 않고, `IRBlock[]`로 정규화 후 `blocksToMarkdown()`에서 일괄 변환
- **2-pass 테이블**: Pass 1에서 colSpan/rowSpan 고려한 그리드 크기 계산, Pass 2에서 셀 배치
- **깨진 ZIP 복구**: HWPX Central Directory 손상 시 Local File Header(PK\x03\x04) 직접 스캔
- **pdfjs-dist 외부 의존**: `external`로 번들에서 제외, 사용자가 선택적 설치. cfb는 `noExternal`로 번들에 포함
- **HWP5 레코드 구조**: 4바이트 헤더(tagId 10bit, level 10bit, size 12bit), FLAG_COMPRESSED 시 inflateRawSync
- **DOCX 포맷 감지**: ZIP 매직바이트만으로 HWPX와 구분 불가 → ZIP Central Directory에서 `[Content_Types].xml` + `word/` 존재 여부로 판별
- **DOCX 네임스페이스 fallback**: `["w:p", "p"]` 배열로 접두사 유무 모두 처리 (일부 도구가 w: 접두사 생략)
- **DOCX 테이블 3단계**: tblGrid 열 정의 → vMerge 맵(restart/continue) → CellContext[][] → buildTable()
- **DOCX per-part .rels**: OPC 스펙에 따라 rId는 파트 로컬. document.xml.rels와 footnotes.xml.rels에서 같은 rId가 다른 URL을 가리킬 수 있음
- **ErrorCode 분류**: `KordocError` 메시지 패턴 매칭으로 `ENCRYPTED`/`ZIP_BOMB`/`IMAGE_BASED_PDF` 등 반환 (`classifyError`)
- **LCS diff 보호**: 블록 수 곱이 10,000,000 초과 시 인덱스 기반 fallbackAlign으로 전환
- **`__KORDOC_VERSION__`**: tsup `define`으로 빌드 타임 주입 → `utils.ts`의 `VERSION` 상수

### 빌드 설정 (tsup)

두 개의 빌드 파이프라인:
1. **라이브러리** (`src/index.ts`): ESM + CJS, dts 생성, `pdfjs-dist` external / `cfb` bundled
2. **바이너리** (`src/cli.ts`, `src/mcp.ts`): ESM only, shebang 자동 삽입

## 코드 작성 시 주의

- `IRBlock` 타입 변경 시 모든 파서(hwpx, hwp5, pdf, docx)와 `table/builder.ts`에 영향
- HWP5 파서에서 21개 제어 문자 처리 로직 주의 (`record.ts`)
- PDF 파서의 Y좌표 그룹핑은 2px tolerance, 갭 감지는 15px(탭)/3px(공백)
- `parse()` 함수는 `detectFormat()` 결과로 자동 분기 — 새 포맷 추가 시 여기에 분기 추가
- DOCX 파서에서 `precheckZipSize`와 `stripDtd`는 `hwpx/parser.ts`에서 import (공유 함수)
- DOCX `w:sz` 값은 반 포인트 단위 (val="24" → 12pt). HWPX는 centi-pt (/100)
- MCP `detect_format`은 전체 파일을 읽음 (ZIP CD가 파일 끝에 위치하므로 16바이트로 불충분)
- 새 모듈에서 내부 에러는 반드시 `KordocError`로 throw — MCP `sanitizeError`가 `instanceof`로 판별
- 보안 상수(파일 500MB, ZIP 100MB/500엔트리, HWP5 500K레코드, PDF 5K페이지, 테이블 200열/10K행)는 각 파서에 하드코딩 — 변경 시 `SECURITY.md` 동기화
- `extractFormFields`는 후처리 단계 — `IRBlock[]` 입력, `FormResult` 반환 (파싱과 독립)
