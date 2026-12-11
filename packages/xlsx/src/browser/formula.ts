/**
 * 수식 계산 — Gate B1 부분집합.
 *
 * 범위: 사칙연산(+ - * / ^)·퍼센트·문자열 연결(&)·비교·괄호와
 * `SUM AVERAGE COUNT COUNTA MIN MAX PRODUCT ABS ROUND` 함수.
 * 셀 참조(A1, $B$2)와 범위(A1:B3)를 지원한다.
 *
 * 전체 재계산 엔진(배열 수식·교차 시트·휘발성 함수)은 Gate A0 코어 범위이며,
 * 여기서는 워크벤치 미리보기와 저장 시 캐시 값 채우기에 필요한 만큼만 구현한다.
 * 계산할 수 없는 수식은 `ok: false`로 돌려주고 기존 캐시 값을 건드리지 않는다.
 */
import { parseCellAddress } from '../address.js';
import { isFormula } from '../model.js';
import type { CellScalar, Sheet, Workbook } from '../model.js';

export type FormulaValue = number | string | boolean | null;

export interface FormulaResult {
  readonly ok: boolean;
  readonly value: FormulaValue;
  readonly error?: 'unsupported' | 'circular' | 'div0' | 'bad-ref' | 'syntax';
  readonly message?: string;
}

/* ── 토큰 ──────────────────────────────────────────────────────────── */

type TokenKind = 'number' | 'string' | 'ref' | 'range' | 'ident' | 'op' | 'lparen' | 'rparen' | 'comma';

interface Token {
  readonly kind: TokenKind;
  readonly text: string;
  readonly value?: number;
}

const REF_PATTERN = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})/;

/** 이 계산기가 지원하는 함수 목록(명령·UI가 그대로 노출한다). */
export const SUPPORTED_FUNCTIONS = [
  'SUM',
  'AVERAGE',
  'COUNT',
  'COUNTA',
  'MIN',
  'MAX',
  'PRODUCT',
  'ABS',
  'ROUND',
] as const;

export function tokenizeFormula(input: string): Token[] {
  const tokens: Token[] = [];
  let rest = input.trim();
  while (rest.length > 0) {
    const space = /^\s+/.exec(rest);
    if (space !== null) {
      rest = rest.slice(space[0].length);
      continue;
    }
    const number = /^\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/.exec(rest);
    if (number !== null) {
      tokens.push({ kind: 'number', text: number[0], value: Number(number[0]) });
      rest = rest.slice(number[0].length);
      continue;
    }
    const quoted = /^"((?:[^"]|"")*)"/.exec(rest);
    if (quoted !== null) {
      tokens.push({ kind: 'string', text: (quoted[1] ?? '').replace(/""/g, '"') });
      rest = rest.slice(quoted[0].length);
      continue;
    }
    const reference = REF_PATTERN.exec(rest);
    if (reference !== null) {
      const referenceText = reference[0];
      const after = rest.slice(referenceText.length);
      const rangeMatch = /^:\$?([A-Za-z]{1,3})\$?(\d{1,7})/.exec(after);
      if (rangeMatch !== null) {
        tokens.push({ kind: 'range', text: `${referenceText}:${rangeMatch[0].slice(1)}` });
        rest = rest.slice(referenceText.length + rangeMatch[0].length);
        continue;
      }
      // `LOG10(` 처럼 숫자로 끝나는 함수 이름은 참조가 아니다.
      const nextChar = after.charAt(0);
      if (nextChar !== '(' && !/[A-Za-z0-9_.]/.test(nextChar)) {
        tokens.push({ kind: 'ref', text: referenceText });
        rest = after;
        continue;
      }
    }
    const operator = /^(<=|>=|<>|[+\-*/^%&=<>])/.exec(rest);
    if (operator !== null) {
      tokens.push({ kind: 'op', text: operator[0] });
      rest = rest.slice(operator[0].length);
      continue;
    }
    if (rest.startsWith('(')) {
      tokens.push({ kind: 'lparen', text: '(' });
      rest = rest.slice(1);
      continue;
    }
    if (rest.startsWith(')')) {
      tokens.push({ kind: 'rparen', text: ')' });
      rest = rest.slice(1);
      continue;
    }
    if (rest.startsWith(',') || rest.startsWith(';')) {
      tokens.push({ kind: 'comma', text: ',' });
      rest = rest.slice(1);
      continue;
    }
    const ident = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(rest);
    if (ident !== null) {
      tokens.push({ kind: 'ident', text: ident[0] });
      rest = rest.slice(ident[0].length);
      continue;
    }
    throw new FormulaSyntaxError(`해석할 수 없는 문자: ${rest.slice(0, 4)}`);
  }
  return tokens;
}

export class FormulaSyntaxError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'FormulaSyntaxError';
  }
}

/* ── AST ───────────────────────────────────────────────────────────── */

type Node =
  | { kind: 'literal'; value: FormulaValue }
  | { kind: 'ref'; row: number; column: number }
  | { kind: 'range'; from: { row: number; column: number }; to: { row: number; column: number } }
  | { kind: 'unary'; op: '-' | '+'; operand: Node }
  | { kind: 'percent'; operand: Node }
  | { kind: 'binary'; op: string; left: Node; right: Node }
  | { kind: 'call'; name: string; args: Node[] };

class Parser {
  readonly #tokens: Token[];
  #index = 0;

  constructor(tokens: Token[]) {
    this.#tokens = tokens;
  }

  #peek(): Token | undefined {
    return this.#tokens[this.#index];
  }

  #next(): Token | undefined {
    const token = this.#tokens[this.#index];
    this.#index += 1;
    return token;
  }

  #expect(kind: TokenKind, what: string): Token {
    const token = this.#next();
    if (token === undefined || token.kind !== kind) {
      throw new FormulaSyntaxError(`${what} 이(가) 필요합니다.`);
    }
    return token;
  }

  parse(): Node {
    const node = this.#comparison();
    if (this.#index < this.#tokens.length) {
      throw new FormulaSyntaxError('수식 끝에 남는 토큰이 있습니다.');
    }
    return node;
  }

  #comparison(): Node {
    let left = this.#concat();
    for (;;) {
      const token = this.#peek();
      if (token?.kind !== 'op' || !['=', '<>', '<', '>', '<=', '>='].includes(token.text)) return left;
      this.#next();
      const right = this.#concat();
      left = { kind: 'binary', op: token.text, left, right };
    }
  }

  #concat(): Node {
    let left = this.#additive();
    for (;;) {
      const token = this.#peek();
      if (token?.kind !== 'op' || token.text !== '&') return left;
      this.#next();
      const right = this.#additive();
      left = { kind: 'binary', op: '&', left, right };
    }
  }

  #additive(): Node {
    let left = this.#multiplicative();
    for (;;) {
      const token = this.#peek();
      if (token?.kind !== 'op' || (token.text !== '+' && token.text !== '-')) return left;
      this.#next();
      const right = this.#multiplicative();
      left = { kind: 'binary', op: token.text, left, right };
    }
  }

  #multiplicative(): Node {
    let left = this.#unary();
    for (;;) {
      const token = this.#peek();
      if (token?.kind !== 'op' || (token.text !== '*' && token.text !== '/')) return left;
      this.#next();
      const right = this.#unary();
      left = { kind: 'binary', op: token.text, left, right };
    }
  }

  #unary(): Node {
    const token = this.#peek();
    if (token?.kind === 'op' && (token.text === '-' || token.text === '+')) {
      this.#next();
      return { kind: 'unary', op: token.text, operand: this.#unary() };
    }
    return this.#power();
  }

  #power(): Node {
    const base = this.#postfix();
    const token = this.#peek();
    if (token?.kind === 'op' && token.text === '^') {
      this.#next();
      const exponent = this.#unary();
      return { kind: 'binary', op: '^', left: base, right: exponent };
    }
    return base;
  }

  #postfix(): Node {
    let node = this.#primary();
    for (;;) {
      const token = this.#peek();
      if (token?.kind !== 'op' || token.text !== '%') return node;
      this.#next();
      node = { kind: 'percent', operand: node };
    }
  }

  #primary(): Node {
    const token = this.#next();
    if (token === undefined) throw new FormulaSyntaxError('수식이 비어 있습니다.');
    switch (token.kind) {
      case 'number':
        return { kind: 'literal', value: token.value ?? 0 };
      case 'string':
        return { kind: 'literal', value: token.text };
      case 'ref':
        return { kind: 'ref', ...parseCellAddress(token.text) };
      case 'range': {
        const [from, to] = token.text.split(':');
        if (from === undefined || to === undefined) throw new FormulaSyntaxError('범위 형식이 잘못되었습니다.');
        return { kind: 'range', from: parseCellAddress(from), to: parseCellAddress(to) };
      }
      case 'lparen': {
        const node = this.#comparison();
        this.#expect('rparen', '닫는 괄호');
        return node;
      }
      case 'ident': {
        const upper = token.text.toUpperCase();
        if (upper === 'TRUE') return { kind: 'literal', value: true };
        if (upper === 'FALSE') return { kind: 'literal', value: false };
        this.#expect('lparen', `${upper} 함수의 여는 괄호`);
        const args: Node[] = [];
        if (this.#peek()?.kind === 'rparen') {
          this.#next();
          return { kind: 'call', name: upper, args };
        }
        for (;;) {
          args.push(this.#comparison());
          const next = this.#next();
          if (next?.kind === 'rparen') break;
          if (next?.kind !== 'comma') throw new FormulaSyntaxError('함수 인자 구분자가 필요합니다.');
        }
        return { kind: 'call', name: upper, args };
      }
      default:
        throw new FormulaSyntaxError(`예상하지 못한 토큰: ${token.text}`);
    }
  }
}

/* ── 평가 ──────────────────────────────────────────────────────────── */

export interface EvaluationContext {
  /** 셀 값 조회(모델 값). */
  readonly cellValue: (row: number, column: number) => FormulaValue;
}

interface Scalarish {
  readonly kind: 'scalar';
  readonly value: FormulaValue;
}

interface RangeValue {
  readonly kind: 'range';
  readonly from: { row: number; column: number };
  readonly to: { row: number; column: number };
}

type EvalValue = Scalarish | RangeValue;

function toNumber(value: FormulaValue): number {
  if (typeof value === 'number') return value;
  if (typeof value === 'boolean') return value ? 1 : 0;
  if (typeof value === 'string') {
    const trimmed = value.trim();
    if (trimmed === '') return 0;
    const numeric = Number(trimmed);
    return Number.isFinite(numeric) ? numeric : 0;
  }
  return 0;
}

function toText(value: FormulaValue): string {
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function flatten(
  values: readonly EvalValue[],
  context: EvaluationContext,
): FormulaValue[] {
  const out: FormulaValue[] = [];
  for (const value of values) {
    if (value.kind === 'scalar') {
      out.push(value.value);
      continue;
    }
    for (let row = value.from.row; row <= value.to.row; row += 1) {
      for (let column = value.from.column; column <= value.to.column; column += 1) {
        out.push(context.cellValue(row, column));
      }
    }
  }
  return out;
}

function numbersOf(values: readonly FormulaValue[]): number[] {
  const out: number[] = [];
  for (const value of values) {
    if (typeof value === 'number') out.push(value);
  }
  return out;
}

class Evaluator {
  readonly #context: EvaluationContext;

  constructor(context: EvaluationContext) {
    this.#context = context;
  }

  evaluate(node: Node): EvalValue {
    switch (node.kind) {
      case 'literal':
        return { kind: 'scalar', value: node.value };
      case 'ref':
        return { kind: 'scalar', value: this.#context.cellValue(node.row, node.column) };
      case 'range':
        return { kind: 'range', from: node.from, to: node.to };
      case 'unary': {
        const operand = this.#scalar(node.operand);
        const numeric = toNumber(operand);
        return { kind: 'scalar', value: node.op === '-' ? -numeric : numeric };
      }
      case 'percent':
        return { kind: 'scalar', value: toNumber(this.#scalar(node.operand)) / 100 };
      case 'binary':
        return { kind: 'scalar', value: this.#binary(node) };
      case 'call':
        return { kind: 'scalar', value: this.#call(node) };
    }
  }

  #scalar(node: Node): FormulaValue {
    const value = this.evaluate(node);
    if (value.kind === 'range') {
      throw new FormulaSyntaxError('범위는 함수 인자로만 쓸 수 있습니다.');
    }
    return value.value;
  }

  #binary(node: Extract<Node, { kind: 'binary' }>): FormulaValue {
    const left = this.#scalar(node.left);
    const right = this.#scalar(node.right);
    switch (node.op) {
      case '+':
        return toNumber(left) + toNumber(right);
      case '-':
        return toNumber(left) - toNumber(right);
      case '*':
        return toNumber(left) * toNumber(right);
      case '/': {
        const divisor = toNumber(right);
        if (divisor === 0) throw new FormulaDivideError();
        return toNumber(left) / divisor;
      }
      case '^':
        return toNumber(left) ** toNumber(right);
      case '&':
        return `${toText(left)}${toText(right)}`;
      case '=':
        return compare(left, right) === 0;
      case '<>':
        return compare(left, right) !== 0;
      case '<':
        return compare(left, right) < 0;
      case '>':
        return compare(left, right) > 0;
      case '<=':
        return compare(left, right) <= 0;
      case '>=':
        return compare(left, right) >= 0;
      default:
        throw new FormulaSyntaxError(`지원하지 않는 연산자: ${node.op}`);
    }
  }

  #call(node: Extract<Node, { kind: 'call' }>): FormulaValue {
    const name = node.name;
    const rangesAndScalars = node.args.map((arg) => this.evaluate(arg));
    const values = flatten(rangesAndScalars, this.#context);
    const numbers = numbersOf(values);

    switch (name) {
      case 'SUM':
        return numbers.reduce((sum, value) => sum + value, 0);
      case 'PRODUCT':
        return numbers.reduce((product, value) => product * value, 1);
      case 'AVERAGE':
        if (numbers.length === 0) throw new FormulaDivideError();
        return numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
      case 'COUNT':
        return numbers.length;
      case 'COUNTA':
        return values.filter((value) => value !== null && value !== '').length;
      case 'MIN':
        return numbers.length === 0 ? 0 : Math.min(...numbers);
      case 'MAX':
        return numbers.length === 0 ? 0 : Math.max(...numbers);
      case 'ABS':
        return Math.abs(toNumber(values[0] ?? 0));
      case 'ROUND': {
        const value = toNumber(values[0] ?? 0);
        const digits = Math.trunc(toNumber(values[1] ?? 0));
        const factor = 10 ** digits;
        return Math.round(value * factor) / factor;
      }
      default:
        throw new FormulaUnsupportedError(name);
    }
  }
}

class FormulaUnsupportedError extends Error {
  readonly functionName: string;
  constructor(name: string) {
    super(`지원하지 않는 함수입니다: ${name}`);
    this.name = 'FormulaUnsupportedError';
    this.functionName = name;
  }
}

class FormulaDivideError extends Error {
  constructor() {
    super('0으로 나눌 수 없습니다.');
    this.name = 'FormulaDivideError';
  }
}

function compare(left: FormulaValue, right: FormulaValue): number {
  if (typeof left === 'number' && typeof right === 'number') return left === right ? 0 : left < right ? -1 : 1;
  const leftText = toText(left);
  const rightText = toText(right);
  return leftText === rightText ? 0 : leftText < rightText ? -1 : 1;
}

/** 수식식을 평가한다(앞의 `=`는 허용). */
export function evaluateFormula(formula: string, context: EvaluationContext): FormulaResult {
  try {
    const tokens = tokenizeFormula(formula.replace(/^=+/, ''));
    if (tokens.length === 0) return { ok: false, value: null, error: 'syntax', message: '수식이 비어 있습니다.' };
    const ast = new Parser(tokens).parse();
    const value = new Evaluator(context).evaluate(ast);
    if (value.kind === 'range') return { ok: false, value: null, error: 'syntax', message: '범위 결과는 표시할 수 없습니다.' };
    return { ok: true, value: value.value };
  } catch (cause) {
    if (cause instanceof FormulaDivideError) {
      return { ok: false, value: null, error: 'div0', message: cause.message };
    }
    if (cause instanceof FormulaUnsupportedError) {
      return { ok: false, value: null, error: 'unsupported', message: cause.message };
    }
    if (cause instanceof FormulaCircularError) {
      return { ok: false, value: null, error: 'circular', message: cause.message };
    }
    if (cause instanceof FormulaSyntaxError) {
      return { ok: false, value: null, error: 'syntax', message: cause.message };
    }
    const message = cause instanceof Error ? cause.message : String(cause);
    return { ok: false, value: null, error: 'syntax', message };
  }
}

/** 시트 기준 셀 값 조회기 — 수식 셀은 재귀 계산한다(순환 참조 감지). */
export function createSheetContext(sheet: Sheet): EvaluationContext {
  const cache = new Map<string, FormulaValue>();
  const visiting = new Set<string>();

  const valueAt = (row: number, column: number): FormulaValue => {
    const key = `${row}:${column}`;
    const cached = cache.get(key);
    if (cached !== undefined) return cached;
    if (visiting.has(key)) throw new FormulaCircularError();
    const cell = sheet.rows[row]?.[column];
    if (cell === undefined) return null;
    const value = cell.value;
    if (!isFormula(value)) return value;
    visiting.add(key);
    try {
      const result = evaluateFormula(value.formula, { cellValue: valueAt });
      if (!result.ok && result.error === 'circular') throw new FormulaCircularError();
      const computed = result.ok ? result.value : (value.result ?? null);
      cache.set(key, computed);
      return computed;
    } finally {
      visiting.delete(key);
    }
  };

  return { cellValue: valueAt };
}

class FormulaCircularError extends Error {
  constructor() {
    super('순환 참조입니다.');
    this.name = 'FormulaCircularError';
  }
}

/** 셀 하나의 표시 값(수식이면 계산). 실패 시 캐시 결과 또는 `null`. */
export function evaluateCell(sheet: Sheet, row: number, column: number): FormulaResult {
  const cell = sheet.rows[row]?.[column];
  if (cell === undefined) return { ok: true, value: null };
  if (!isFormula(cell.value)) return { ok: true, value: cell.value };
  try {
    const result = evaluateFormula(cell.value.formula, createSheetContext(sheet));
    if (result.ok) return result;
    return cell.value.result === undefined
      ? result
      : { ok: false, value: cell.value.result, error: result.error, message: result.message };
  } catch (cause) {
    const message = cause instanceof Error ? cause.message : String(cause);
    return { ok: false, value: cell.value.result ?? null, error: 'circular', message };
  }
}

/**
 * 수식 캐시 값을 다시 채운 워크북을 돌려준다(원본은 바꾸지 않는다).
 * 계산할 수 없는 수식은 기존 캐시 결과를 유지한다.
 */
export function recalculateWorkbook(workbook: Workbook): Workbook {
  return {
    meta: workbook.meta,
    sheets: workbook.sheets.map((sheet) => {
      const context = createSheetContext(sheet);
      return {
        ...sheet,
        rows: sheet.rows.map((row) =>
          row.map((cell) => {
            if (!isFormula(cell.value)) return cell;
            try {
              const result = evaluateFormula(cell.value.formula, context);
              if (!result.ok) return cell;
              return {
                value: { formula: cell.value.formula, result: scalarOfValue(result.value) },
                ...(cell.style === undefined ? {} : { style: cell.style }),
                ...(cell.note === undefined ? {} : { note: cell.note }),
              };
            } catch {
              return cell;
            }
          }),
        ),
      };
    }),
  };
}

function scalarOfValue(value: FormulaValue): CellScalar {
  if (value === null || typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') {
    return value;
  }
  return null;
}
