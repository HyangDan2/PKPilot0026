/** 참고 파일을 화면 문서와 따로 연다. 원본 바이트는 이 탭 안에만 있고 읽기 함수만 쓴다. */
import { probeFormat } from '@pkpilot0026/xlsx';

import type { HostDocument } from '../lib/document-host';
import { openOfficeDocument } from '../lib/office';

export async function openReference(fileName: string, bytes: Uint8Array): Promise<HostDocument> {
  const { format } = probeFormat(bytes, fileName);
  if (format === 'docx' || format === 'pptx') {
    const office = await openOfficeDocument(bytes, fileName, format);
    return {
      kind: format,
      fileName,
      office,
      revision: () => office.revision(),
      execute: (id, request) => office.execute(id, request),
      ...(office.readMediaPart === undefined ? {} : { readMediaPart: (partName: string) => office.readMediaPart!(partName) }),
    };
  }
  if (format !== 'xlsx') throw new Error('XLSX, DOCX, PPTX 파일만 붙일 수 있습니다.');
  const { XlsxDocument } = await import('@pkpilot0026/xlsx/session');
  const doc = XlsxDocument.open(bytes);
  return {
    kind: 'xlsx', fileName,
    revision: () => doc.revision.revision,
    execute: (functionId, request) => doc.execute({ functionId, request }),
    readMediaPart: (partName: string) => doc.readMediaPart(partName),
  };
}
