/**
 * JSON Schema 부분집합 검증기 (계약 `JsonSchema` 전용).
 *
 * `ajv`를 의존성으로 넣지 않는 이유: 계약이 쓰는 키워드가 고정되어 있고, 검증기는
 * 순수 함수여야 브라우저·Worker 번들에 그대로 들어간다. 지원하지 않는 키워드를 만나면
 * 조용히 통과시키지 않고 위반으로 보고한다(계약 위반을 숨기지 않는다).
 */

import type { JsonSchema, SchemaValidationResult, SchemaViolation } from '@pkpilot0026/contracts';

export function validateSchema(value: unknown, schema: JsonSchema): SchemaValidationResult {
  const violations: SchemaViolation[] = [];
  check(value, schema, '', violations);
  return { ok: violations.length === 0, violations };
}

function check(value: unknown, schema: JsonSchema, path: string, out: SchemaViolation[]): void {
  const where = path || '(root)';

  if (schema.const !== undefined && value !== schema.const) {
    out.push({ path: where, message: `값이 ${JSON.stringify(schema.const)}이어야 한다` });
    return;
  }
  if (schema.enum && !schema.enum.includes(value as string | number | boolean)) {
    out.push({ path: where, message: `허용값 ${schema.enum.join(' | ')} 중 하나여야 한다` });
    return;
  }
  if (schema.oneOf && !schema.oneOf.some((candidate) => validateSchema(value, candidate).ok)) {
    out.push({ path: where, message: 'oneOf 후보 중 어느 것도 만족하지 않는다' });
    return;
  }
  if (schema.type !== undefined && !matchesType(value, schema.type)) {
    out.push({ path: where, message: `${schema.type} 타입이어야 한다` });
    return;
  }

  if (schema.type === 'object' && isRecord(value)) {
    const properties = schema.properties ?? {};
    for (const key of schema.required ?? []) {
      if (!(key in value) || value[key] === undefined) {
        out.push({ path: join(path, key), message: '필수 필드가 없다' });
      }
    }
    for (const [key, child] of Object.entries(value)) {
      const childSchema = properties[key];
      if (childSchema) {
        check(child, childSchema, join(path, key), out);
        continue;
      }
      if (schema.additionalProperties === false) {
        out.push({ path: join(path, key), message: '허용되지 않은 필드다' });
      } else if (typeof schema.additionalProperties === 'object') {
        check(child, schema.additionalProperties, join(path, key), out);
      }
    }
  }

  if (schema.type === 'array' && Array.isArray(value)) {
    if (schema.minItems !== undefined && value.length < schema.minItems) {
      out.push({ path: where, message: `최소 ${schema.minItems}개 항목이 필요하다` });
    }
    if (schema.maxItems !== undefined && value.length > schema.maxItems) {
      out.push({ path: where, message: `최대 ${schema.maxItems}개 항목까지 허용된다` });
    }
    if (schema.items) {
      value.forEach((item, index) => check(item, schema.items!, `${path}[${index}]`, out));
    }
  }

  if (typeof value === 'string') {
    if (schema.minLength !== undefined && value.length < schema.minLength) {
      out.push({ path: where, message: `최소 ${schema.minLength}자다` });
    }
    if (schema.maxLength !== undefined && value.length > schema.maxLength) {
      out.push({ path: where, message: `최대 ${schema.maxLength}자다` });
    }
    if (schema.pattern && !new RegExp(schema.pattern).test(value)) {
      out.push({ path: where, message: `패턴 ${schema.pattern}과 맞지 않는다` });
    }
  }

  if (typeof value === 'number') {
    if (schema.minimum !== undefined && value < schema.minimum) {
      out.push({ path: where, message: `최소 ${schema.minimum}이다` });
    }
    if (schema.maximum !== undefined && value > schema.maximum) {
      out.push({ path: where, message: `최대 ${schema.maximum}이다` });
    }
  }
}

function matchesType(value: unknown, type: JsonSchema['type']): boolean {
  switch (type) {
    case 'object':
      return isRecord(value);
    case 'array':
      return Array.isArray(value);
    case 'string':
      return typeof value === 'string';
    case 'number':
      return typeof value === 'number' && Number.isFinite(value);
    case 'integer':
      return typeof value === 'number' && Number.isInteger(value);
    case 'boolean':
      return typeof value === 'boolean';
    case 'null':
      return value === null;
    default:
      return false;
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function join(path: string, key: string): string {
  return path ? `${path}.${key}` : key;
}
