/**
 * 포맷 식별자와 컨테이너 메타데이터.
 *
 * WO-0000A Gate A0 산출물 — `packages/contracts`의 유일한 포맷 정의 지점이다.
 * 다른 패키지는 포맷 문자열을 직접 쓰지 말고 이 타입을 쓴다.
 */

/** R1.0이 다루는 오피스 포맷 식별자. */
export type DocumentFormat = 'xlsx' | 'pptx' | 'docx';

/** `DocumentFormat`의 별칭 — WBS·워크오더 문구(`DocumentType`)와의 호환용. */
export type DocumentType = DocumentFormat;

/** 포맷별 기본 컨테이너·미디어 타입 메타데이터. */
export interface FormatDescriptor {
  readonly format: DocumentFormat;
  /** OPC 컨테이너 확장자 (예: `.xlsx`). */
  readonly extension: `.${DocumentFormat}`;
  /** IANA 미디어 타입. */
  readonly mediaType: string;
  /** OPC 패키지의 main part 경로. 포맷 판별의 1차 단서. */
  readonly mainPart: string;
}

export const FORMAT_DESCRIPTORS: Readonly<Record<DocumentFormat, FormatDescriptor>> = {
  xlsx: {
    format: 'xlsx',
    extension: '.xlsx',
    mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    mainPart: 'xl/workbook.xml',
  },
  pptx: {
    format: 'pptx',
    extension: '.pptx',
    mediaType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    mainPart: 'ppt/presentation.xml',
  },
  docx: {
    format: 'docx',
    extension: '.docx',
    mediaType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    mainPart: 'word/document.xml',
  },
};

/**
 * 계약 전체의 의미 버전. 비호환 변경은 PO 판단 대상(WO 3.3).
 *
 * 0.4.0(WO-0003A): 전부 **추가**다 — `CommandResult`, Transaction/History 타입,
 * `ObjectKind` 4종, 참조 수명주기 상태, 배치 요약, 적합성 검사 4건.
 * 0.5.0(WO-0005A): 전부 **추가**다 — 런타임 어댑터 계약(`RuntimeAdapter`·`RuntimeErrorReport`),
 * Headless 실행 보고(`HeadlessInvocationResult`·`HeadlessPlanResult`), 패리티 관측
 * (`ParityObservation`), 함수 스키마 manifest(`FormatFunctionManifest`).
 * 기존 함수 시그니처·입력 스키마는 변하지 않았다.
 * 1.0.0(WO-0006A): **동결**이다 — R1.0 RC에서 계약을 동결했다(`freeze.ts`).
 * 0.5.0 대비 시그니처·스키마 변화는 0건이고, `freeze.ts`(동결 기록)만 추가됐다.
 * 이 값 이후의 변경은 결함 교정 및 PO 승인 범위로 제한한다.
 * 1.1.0(R1.1, 승인 `#issuecomment-7887858525`): 전부 **추가**다 — 기존 77개 함수 ID·필수
 * 필드·출력·오류 코드·리비전·ref 형식은 불변. 신규 26개 함수(PPTX +6 · DOCX +3 · XLSX +17,
 * 합계 103)와 DOCX 편집 6개 함수의 `/input@2`(`oneOf` 주소형/ref형, `@1` 바이트 불변),
 * `OfficeCommand.history?`·`HistoryOptions`·히스토리 선택 메타데이터, `CONTRACT_FREEZE_HISTORY`
 * (R1.0 동결 보존)·`CONTRACT_AMENDMENTS`를 더한다. 후보 고정 전까지 `CONTRACT_FREEZE.status`는
 * `'amending'`이다.
 * 1.2.0(R1.2, 승인 `#issuecomment-7933052514`): 전부 **추가**다 — 기존 103개 함수 ID·필수 필드·
 * 입력 스키마·오류 코드·리비전·ref 형식은 불변. 신규 3개 함수(`pptx.render.inspect` ·
 * `docx.render.inspect` · `xlsx.styles.compact`, 합계 106 = PPTX 47 · DOCX 38 · XLSX 21),
 * `xlsx.sheet.rename` 출력의 선택 필드 `rewritten`, PPTX 그룹 3함수(`setGeometry`·`setZOrder`·
 * `duplicate`)의 지원 대상 확장(스키마 무변경)을 더한다. R1.2-RC1 후보 고정 전까지
 * `CONTRACT_FREEZE.status`는 `'amending'`이다.
 * 1.3.0(R1.3, WO-PK0026-R13-0001 §1 / issue #76): 전부 **추가**다 — 기존 106개 함수 ID·필수 필드·
 * 입력 스키마·오류 코드·리비전·ref 형식은 불변. 신규 12개 함수(PPTX +4: `pptx.shape.add` ·
 * `pptx.shape.setFill` · `pptx.shape.setLine` · `pptx.text.format`, DOCX +4:
 * `docx.paragraph.format` · `docx.pageBreak.insert` · `docx.table.insertColumn` ·
 * `docx.table.deleteColumn`, XLSX +4: `xlsx.rows.insert` · `xlsx.rows.delete` ·
 * `xlsx.cols.insert` · `xlsx.cols.delete`, 합계 118 = PPTX 51 · DOCX 42 · XLSX 25)을 더한다.
 * R1.3-RC1 후보 고정 전까지 `CONTRACT_FREEZE.status`는 `'amending'`이다.
 */
export const CONTRACT_VERSION = '1.3.0' as const;

/** 문자열이 R1.0 지원 포맷인지 좁힌다. */
export function isDocumentFormat(value: string): value is DocumentFormat {
  return value === 'xlsx' || value === 'pptx' || value === 'docx';
}
