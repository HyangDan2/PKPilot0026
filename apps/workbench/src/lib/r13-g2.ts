/**
 * R1.3 Gate 2 — 파일 메뉴·XLSX 행·열 거절 안내의 순수 헬퍼(React·DOM 비의존, Vitest 검증).
 */

/** `다른 이름으로 저장` 제안 파일명 — 확장자 앞에 " (사본)"을 끼운다. */
export function suggestSaveAsName(fileName: string): string {
  const dot = fileName.lastIndexOf('.');
  if (dot <= 0) return `${fileName} (사본)`;
  return `${fileName.slice(0, dot)} (사본)${fileName.slice(dot)}`;
}

/** 엔진 실패 결과에서 안내 문구가 쓰는 부분만. */
export interface EngineFailureLike {
  readonly code: string;
  readonly message: string;
  readonly details?: Readonly<Record<string, unknown>> | null;
}

/**
 * `xlsx.rows.*` · `xlsx.cols.*` 거절 안내.
 *
 * 엔진은 안전하게 왕복할 수 없는 경우 문서를 바꾸지 않고 `UNSUPPORTED_FEATURE`로 거절하며,
 * `details.reason`(unsupported-sheet-feature · unsupported-cross-sheet-reference ·
 * unsupported-formula-reference)으로 사유를 구분한다. UI는 그 사유를 그대로 드러내고
 * "문서는 바뀌지 않았습니다"를 함께 알린다(성공처럼 보이게 하지 않는다).
 */
export function describeStructureShiftFailure(error: EngineFailureLike, label: string): string {
  const rawReason = error.details?.['reason'];
  const reason = typeof rawReason === 'string' && rawReason !== '' ? rawReason : null;
  if (error.code === 'UNSUPPORTED_FEATURE') {
    if (reason === 'unsupported-formula-reference') {
      return `행·열 이동을 거절했습니다(${label}) — 수식 참조를 안전하게 해석할 수 없습니다. [reason: unsupported-formula-reference] 문서는 바뀌지 않았습니다.`;
    }
    if (reason === 'unsupported-cross-sheet-reference') {
      return `행·열 이동을 거절했습니다(${label}) — 다른 시트·개체가 이 시트를 참조합니다. [reason: unsupported-cross-sheet-reference] 문서는 바뀌지 않았습니다.`;
    }
    if (reason === 'unsupported-sheet-feature') {
      return `행·열 이동을 거절했습니다(${label}) — 이 시트에는 표·조건부 서식 등 보존 객체가 있습니다. [reason: unsupported-sheet-feature] 문서는 바뀌지 않았습니다.`;
    }
    return `행·열 이동을 거절했습니다(${label}) — ${error.message}${reason === null ? '' : ` [reason: ${reason}]`} 문서는 바뀌지 않았습니다.`;
  }
  return `${label} 실패: ${error.code} — ${error.message}`;
}

/**
 * `xlsx.range.style` 거절 안내.
 *
 * 엔진은 원본 서식을 안전하게 보존할 수 없는 경우(기울기 채움 위 채움 패치 등) 문서를 바꾸지 않고
 * `UNSUPPORTED_FEATURE`로 거절하며 `details.reason`(gradient-fill-patch 등)으로 사유를 구분한다.
 * UI는 그 사유를 그대로 드러내고 "문서는 바뀌지 않았습니다"를 함께 알린다(성공처럼 보이게 하지 않는다).
 */
export function describeRangeStyleFailure(error: EngineFailureLike, label: string): string {
  const rawReason = error.details?.['reason'];
  const reason = typeof rawReason === 'string' && rawReason !== '' ? rawReason : null;
  if (error.code === 'UNSUPPORTED_FEATURE') {
    if (reason === 'gradient-fill-patch') {
      return `서식 적용을 거절했습니다(${label}) — 기울기 채움(gradientFill) 등 모델이 지원하지 않는 채움 위에 채움색 패치를 적용하면 원본 채움이 사라집니다. [reason: gradient-fill-patch] 문서는 바뀌지 않았습니다.`;
    }
    return `서식 적용을 거절했습니다(${label}) — ${error.message}${reason === null ? '' : ` [reason: ${reason}]`} 문서는 바뀌지 않았습니다.`;
  }
  return `서식 적용 실패(${label}): ${error.code} — ${error.message}`;
}
