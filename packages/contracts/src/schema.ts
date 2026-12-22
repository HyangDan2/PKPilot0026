/**
 * 함수 입출력 스키마 (JSON Schema 부분집합).
 *
 * 엔진은 요청을 **쓰기 전에** 이 스키마로 검증한다(CC-02). 스키마에 없는 필드는
 * `additionalProperties: false`일 때 거부된다. 전체 JSON Schema 스펙을 재구현하지
 * 않고, 계약서에 필요한 키워드만 지원한다.
 */

export type JsonSchemaType =
  | 'object'
  | 'array'
  | 'string'
  | 'number'
  | 'integer'
  | 'boolean'
  | 'null';

export interface JsonSchema {
  /**
   * 타입. `oneOf`만으로 타입을 표현하는 스키마는 생략할 수 있다(WO-0003A 추가).
   * 생략하면 `oneOf`/`const`/`enum` 판정만 한다.
   */
  type?: JsonSchemaType;
  title?: string;
  description?: string;
  properties?: Record<string, JsonSchema>;
  required?: string[];
  items?: JsonSchema;
  minItems?: number;
  maxItems?: number;
  /** 배열 항목 유일성 힌트(R1.2 additive — 검증기는 현재 별도 강제하지 않는다). */
  uniqueItems?: boolean;
  enum?: readonly (string | number | boolean)[];
  const?: string | number | boolean;
  minimum?: number;
  maximum?: number;
  minLength?: number;
  maxLength?: number;
  pattern?: string;
  additionalProperties?: boolean | JsonSchema;
  oneOf?: JsonSchema[];
  default?: unknown;
}

export interface InputSchema {
  /** 검증기 식별자. 레지스트리의 `SCHEMAS` 키와 같다(예: `pptx.text.set/input@1`). */
  schemaId: string;
  schema: JsonSchema;
  /** 요청은 쓰기 전에 거부되고, 부분 적용되지 않는다. */
  validationMode: 'strict';
  maxPayloadBytes?: number;
}

export interface OutputSchema {
  schemaId: string;
  schema: JsonSchema;
  /** 출력은 문서 바이트와 구조화 메타데이터의 쌍이며, 맨 blob이 아니다. */
  returnsDocument: boolean;
}

/** 스키마 검증 결과 — 엔진이 `INVALID_REQUEST` 대신 구조화 오류로 돌려준다. */
export interface SchemaViolation {
  path: string;
  message: string;
}

export interface SchemaValidationResult {
  ok: boolean;
  violations: SchemaViolation[];
}
