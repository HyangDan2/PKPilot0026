/**
 * 서식 패치 출처 표식 — `xlsx.range.style`가 만든 `CellStyle` 객체가 **어느 시트·셀 주소**에
 * 적용된 패치인지 기억한다(WeakMap, 직렬화·모델 스키마에 아무것도 추가하지 않는다).
 *
 * 저장 시 시트 XML의 원본 `s="N"`(원본 xf 인덱스)에서 비대상 서식을 원문 보존한 파생 xf를 만들려면
 * "이 셀은 같은 주소에서 서식 패치만 맞은 셀"임이 확실해야 한다. 행·열 삽입/삭제처럼 셀이 다른
 * 주소로 옮겨진 경우에는 주소의 원본 `s`가 다른 셀의 것이라 복제하면 안 되므로, 표식이 없는(또는
 * 주소가 다른) 셀은 기존 모델 값 기반 경로로 처리한다.
 */
import type { CellStyle } from '../model.js';

export interface StylePatchOrigin {
  readonly sheet: string;
  readonly address: string;
}

const ORIGINS = new WeakMap<CellStyle, StylePatchOrigin>();

/** `xlsx.range.style` 등 같은 셀에 서식 패치를 적용한 결과 서식을 표시한다. */
export function markStylePatchOrigin(style: CellStyle | undefined, sheet: string, address: string): void {
  if (style === undefined) return;
  ORIGINS.set(style, { sheet, address });
}

/** 서식 패치 출처(없으면 `undefined`). */
export function stylePatchOriginOf(style: CellStyle | undefined): StylePatchOrigin | undefined {
  return style === undefined ? undefined : ORIGINS.get(style);
}
