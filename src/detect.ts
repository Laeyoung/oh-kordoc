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
