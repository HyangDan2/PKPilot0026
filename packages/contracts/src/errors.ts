/**
 * 오류 계약 — 모든 엔진·모든 런타임이 같은 코드를 쓴다.
 *
 * 불변식:
 *  1. 실패는 성공 응답으로 바꾸지 않는다.
 *  2. `documentUnchanged: true`인 코드는 파트를 한 바이트도 기록하지 않았다는 뜻이다.
 *  3. `recoverable: true`인 코드는 같은 리비전으로 요청을 고쳐 재시도할 수 있다.
 */

export type ErrorCode =
  | 'INVALID_PACKAGE'
  | 'INVALID_REQUEST'
  | 'PART_NOT_FOUND'
  | 'TARGET_NOT_FOUND'
  | 'AMBIGUOUS_TARGET'
  | 'UNSUPPORTED_VALUE'
  | 'UNSUPPORTED_FEATURE'
  | 'BATCH_CONFLICT'
  | 'STALE_REVISION'
  | 'LIMIT_EXCEEDED'
  | 'INTERNAL';

export interface ErrorDefinition {
  code: ErrorCode;
  /** 요청을 고쳐 같은 리비전으로 재시도할 수 있는가. */
  recoverable: boolean;
  /** 실패 시 패키지가 원본 그대로인가(부분 쓰기 없음). */
  documentUnchanged: boolean;
  summary: string;
}

export interface ErrorContract {
  codes: ErrorDefinition[];
  invariants: string[];
}

export const COMMON_ERROR_CODES: readonly ErrorDefinition[] = [
  {
    code: 'INVALID_PACKAGE',
    recoverable: false,
    documentUnchanged: true,
    summary: 'ZIP/OPC 구조가 깨졌거나 필수 파트가 없다.',
  },
  {
    code: 'INVALID_REQUEST',
    recoverable: true,
    documentUnchanged: true,
    summary: '요청이 입력 JSON Schema를 만족하지 않는다.',
  },
  {
    code: 'PART_NOT_FOUND',
    recoverable: true,
    documentUnchanged: true,
    summary: '지목한 파트가 이 패키지에 없다.',
  },
  {
    code: 'TARGET_NOT_FOUND',
    recoverable: true,
    documentUnchanged: true,
    summary: '로케이터가 해당 리비전에서 객체를 찾지 못했다.',
  },
  {
    code: 'AMBIGUOUS_TARGET',
    recoverable: true,
    documentUnchanged: true,
    summary: '로케이터가 둘 이상을 가리킨다. 구분 필드를 추가해야 한다.',
  },
  {
    code: 'UNSUPPORTED_VALUE',
    recoverable: true,
    documentUnchanged: true,
    summary: '값을 OOXML로 표현할 수 없다(예: 제어 문자, 길이 초과).',
  },
  {
    code: 'UNSUPPORTED_FEATURE',
    recoverable: false,
    documentUnchanged: true,
    summary: '이 엔진 버전이 모델링하지 않는 기능이 필요하다.',
  },
  {
    code: 'BATCH_CONFLICT',
    recoverable: true,
    documentUnchanged: true,
    summary: '배치 안의 두 명령이 같은 객체(또는 같은 파트)를 건드린다.',
  },
  {
    code: 'STALE_REVISION',
    recoverable: true,
    documentUnchanged: true,
    summary: '호출자가 읽은 뒤 문서나 객체가 바뀌었다.',
  },
  {
    code: 'LIMIT_EXCEEDED',
    recoverable: false,
    documentUnchanged: true,
    summary: '페이로드·파트 수·크기 한도를 넘었다.',
  },
  {
    code: 'INTERNAL',
    recoverable: false,
    documentUnchanged: true,
    summary: '엔진 내부 실패. 패키지는 롤백되고 그대로 보고된다.',
  },
];

const ERROR_INDEX: Readonly<Record<ErrorCode, ErrorDefinition>> = Object.fromEntries(
  COMMON_ERROR_CODES.map((definition) => [definition.code, definition]),
) as Record<ErrorCode, ErrorDefinition>;

export function errorDefinition(code: ErrorCode): ErrorDefinition {
  return ERROR_INDEX[code];
}

export function isErrorCode(value: string): value is ErrorCode {
  return Object.prototype.hasOwnProperty.call(ERROR_INDEX, value);
}

/** 오류 계약의 불변식 — 테스트가 이 문장들을 실제 동작에 매핑한다. */
export const ERROR_INVARIANTS: readonly string[] = [
  '실패 응답에는 문서 바이트를 싣지 않는다(부분 쓰기 노출 금지).',
  '실패 시 내보낸 바이트는 입력 바이트와 같다.',
  '같은 코드는 pptx·docx·xlsx 어댑터에서 같은 의미를 갖는다.',
  '복구 불가 코드는 재시도 안내를 하지 않는다.',
];

/** 엔진이 던지지 않고 돌려주는 구조화 오류. */
export interface OperationError {
  code: ErrorCode;
  message: string;
  /** 문제가 된 OPC 파트 (없으면 패키지 수준). */
  partName?: string;
  /** 문제가 된 객체 — `ObjectIdentity`와 같은 모양. */
  object?: {
    partName: string;
    kind: string;
    locator: Readonly<Record<string, string | number | boolean>>;
    objectId?: string;
  };
  recoverable: boolean;
  /** Workbench가 그대로 보여줄 수 있는 기계 판독 상세. */
  details?: Record<string, unknown>;
}
