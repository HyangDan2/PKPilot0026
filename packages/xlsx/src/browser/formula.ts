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
  readonly error?: 'unsupported' | 'circular' | 'div0' | 'bad-ref' | 'syntax' | 'na' | 'value';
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
  'ROUNDUP',
  'ROUNDDOWN',
  'IF',
  'IFERROR',
  'SUMIF',
  'COUNTIF',
  'AVERAGEIF',
  'CONCAT',
  'CONCATENATE',
  'LEFT',
  'RIGHT',
  'MID',
  'LEN',
  'TRIM',
  'UPPER',
  'LOWER',
  'VLOOKUP',
  'INDEX',
  'MATCH',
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

function toBoolean(value: FormulaValue): boolean {
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  if (typeof value === 'string') {
    const upper = value.trim().toUpperCase();
    if (upper === 'TRUE') return true;
    if (upper === 'FALSE' || upper === '') return false;
    const numeric = Number(upper);
    return Number.isFinite(numeric) ? numeric !== 0 : true;
  }
  return false;
}

function wildcardToRegExp(pattern: string): RegExp {
  let regex = '^';
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i]!;
    if (ch === '~' && i + 1 < pattern.length) {
      const next = pattern[i + 1]!;
      if (next === '*' || next === '?' || next === '~') {
        regex += next.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        i += 1;
        continue;
      }
    }
    if (ch === '*') regex += '.*';
    else if (ch === '?') regex += '.';
    else regex += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  regex += '$';
  return new RegExp(regex, 'i');
}

function hasWildcard(pattern: string): boolean {
  for (let i = 0; i < pattern.length; i += 1) {
    if (pattern[i] === '~') {
      i += 1;
      continue;
    }
    if (pattern[i] === '*' || pattern[i] === '?') return true;
  }
  return false;
}

function matchesExactValue(cellValue: FormulaValue, target: FormulaValue): boolean {
  if (typeof target === 'number') {
    return typeof cellValue === 'number' && cellValue === target;
  }
  if (typeof target === 'boolean') {
    return cellValue === target;
  }
  if (target === null) {
    return cellValue === null || cellValue === '';
  }
  if (hasWildcard(target)) {
    return typeof cellValue === 'string' && wildcardToRegExp(target).test(cellValue);
  }
  return typeof cellValue === 'string' && cellValue.toLowerCase() === target.toLowerCase();
}

function matchesCriteria(cellValue: FormulaValue, criteria: FormulaValue): boolean {
  if (criteria === null) return cellValue === null || cellValue === '';
  if (typeof criteria === 'number') {
    if (typeof cellValue === 'number') return cellValue === criteria;
    if (typeof cellValue === 'string' && cellValue.trim() !== '') {
      const n = Number(cellValue.trim());
      return Number.isFinite(n) && n === criteria;
    }
    return false;
  }
  if (typeof criteria === 'boolean') return cellValue === criteria;

  const opMatch = /^(>=|<=|<>|>|<|=)(.*)$/.exec(criteria);
  if (opMatch !== null) {
    const op = opMatch[1]!;
    const raw = opMatch[2]!;
    if (raw === '') {
      const isEmpty = cellValue === null || cellValue === '';
      if (op === '=') return isEmpty;
      if (op === '<>') return !isEmpty;
      return false;
    }
    const trimmed = raw.trim();
    const numTarget = trimmed !== '' ? Number(trimmed) : Number.NaN;
    if (Number.isFinite(numTarget)) {
      if (typeof cellValue !== 'number') return op === '<>';
      switch (op) {
        case '=':
          return cellValue === numTarget;
        case '<>':
          return cellValue !== numTarget;
        case '>':
          return cellValue > numTarget;
        case '<':
          return cellValue < numTarget;
        case '>=':
          return cellValue >= numTarget;
        case '<=':
          return cellValue <= numTarget;
      }
    }
    const cellText = toText(cellValue).toLowerCase();
    const targetText = raw.toLowerCase();
    switch (op) {
      case '=':
        return hasWildcard(raw) ? wildcardToRegExp(raw).test(toText(cellValue)) : cellText === targetText;
      case '<>':
        return hasWildcard(raw) ? !wildcardToRegExp(raw).test(toText(cellValue)) : cellText !== targetText;
      case '>':
        return cellText > targetText;
      case '<':
        return cellText < targetText;
      case '>=':
        return cellText >= targetText;
      case '<=':
        return cellText <= targetText;
    }
  }

  if (hasWildcard(criteria)) {
    return typeof cellValue === 'string' && wildcardToRegExp(criteria).test(cellValue);
  }
  const trimmed = criteria.trim();
  if (trimmed !== '') {
    const numCriteria = Number(trimmed);
    if (Number.isFinite(numCriteria) && typeof cellValue === 'number') {
      return cellValue === numCriteria;
    }
  }
  return toText(cellValue).toLowerCase() === criteria.toLowerCase();
}

function compareCI(left: FormulaValue, right: FormulaValue): number {
  if (typeof left === 'number' && typeof right === 'number') return left === right ? 0 : left < right ? -1 : 1;
  if (typeof left === 'boolean' && typeof right === 'boolean') return left === right ? 0 : left ? 1 : -1;
  const l = toText(left).toLowerCase();
  const r = toText(right).toLowerCase();
  return l === r ? 0 : l < r ? -1 : 1;
}

function roundAwayFromZero(value: number, digits: number): number {
  const factor = 10 ** digits;
  const scaled = Number((Math.abs(value) * factor).toPrecision(15));
  const result = (value < 0 ? -1 : 1) * Math.ceil(scaled) / factor;
  return result === 0 ? 0 : result;
}

function roundTowardZero(value: number, digits: number): number {
  const factor = 10 ** digits;
  const scaled = Number((Math.abs(value) * factor).toPrecision(15));
  const result = (value < 0 ? -1 : 1) * Math.floor(scaled) / factor;
  return result === 0 ? 0 : result;
}

const EXCEL_ERROR_RE = /^#(DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!)$/;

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

    // 지연 평가가 필요한 논리·오류 처리 함수
    if (name === 'IF') {
      if (node.args.length < 2 || node.args.length > 3) {
        throw new FormulaSyntaxError('IF 함수는 2~3개의 인자가 필요합니다.');
      }
      const cond = toBoolean(this.#scalar(node.args[0]!));
      if (cond) return this.#scalar(node.args[1]!);
      return node.args.length >= 3 ? this.#scalar(node.args[2]!) : false;
    }

    if (name === 'IFERROR') {
      if (node.args.length !== 2) {
        throw new FormulaSyntaxError('IFERROR 함수는 2개의 인자가 필요합니다.');
      }
      try {
        const result = this.#scalar(node.args[0]!);
        if (typeof result === 'string' && EXCEL_ERROR_RE.test(result)) {
          return this.#scalar(node.args[1]!);
        }
        return result;
      } catch (cause) {
        if (cause instanceof FormulaUnsupportedError || cause instanceof FormulaCircularError) {
          throw cause;
        }
        return this.#scalar(node.args[1]!);
      }
    }

    // 범위 구조를 직접 해석해야 하는 조건부 집계·조회 함수
    if (name === 'SUMIF' || name === 'COUNTIF' || name === 'AVERAGEIF') {
      const minArgs = name === 'COUNTIF' ? 2 : 2;
      const maxArgs = name === 'COUNTIF' ? 2 : 3;
      if (node.args.length < minArgs || node.args.length > maxArgs) {
        throw new FormulaSyntaxError(`${name} 함수의 인자 수가 올바르지 않습니다.`);
      }
      const rangeVal = this.evaluate(node.args[0]!);
      if (rangeVal.kind !== 'range') {
        throw new FormulaValueError(`${name}의 첫 번째 인자는 범위여야 합니다.`);
      }
      const criteria = this.#scalar(node.args[1]!);
      const sumRange =
        node.args.length >= 3 ? this.evaluate(node.args[2]!) : rangeVal;
      if (sumRange.kind !== 'range') {
        throw new FormulaValueError(`${name}의 세 번째 인자는 범위여야 합니다.`);
      }
      const rowSpan = rangeVal.to.row - rangeVal.from.row;
      const colSpan = rangeVal.to.column - rangeVal.from.column;
      let matchCount = 0;
      let numCount = 0;
      let sum = 0;
      for (let dr = 0; dr <= rowSpan; dr += 1) {
        for (let dc = 0; dc <= colSpan; dc += 1) {
          const cellVal = this.#context.cellValue(rangeVal.from.row + dr, rangeVal.from.column + dc);
          if (!matchesCriteria(cellVal, criteria)) continue;
          matchCount += 1;
          if (name !== 'COUNTIF') {
            const targetVal = this.#context.cellValue(sumRange.from.row + dr, sumRange.from.column + dc);
            if (typeof targetVal === 'number') {
              sum += targetVal;
              numCount += 1;
            }
          }
        }
      }
      if (name === 'COUNTIF') return matchCount;
      if (name === 'SUMIF') return sum;
      if (numCount === 0) throw new FormulaDivideError();
      return sum / numCount;
    }

    if (name === 'VLOOKUP') {
      if (node.args.length < 3 || node.args.length > 4) {
        throw new FormulaSyntaxError('VLOOKUP 함수는 3~4개의 인자가 필요합니다.');
      }
      const lookup = this.#scalar(node.args[0]!);
      const table = this.evaluate(node.args[1]!);
      if (table.kind !== 'range') {
        throw new FormulaValueError('VLOOKUP의 두 번째 인자는 범위여야 합니다.');
      }
      const colIndex = Math.trunc(toNumber(this.#scalar(node.args[2]!)));
      const width = table.to.column - table.from.column + 1;
      if (colIndex < 1 || colIndex > width) {
        throw new FormulaValueError('VLOOKUP 열 번호가 범위를 벗어났습니다.');
      }
      const rangeLookup = node.args.length >= 4 ? toBoolean(this.#scalar(node.args[3]!)) : true;
      const targetCol = table.from.column + colIndex - 1;
      if (!rangeLookup) {
        for (let r = table.from.row; r <= table.to.row; r += 1) {
          const key = this.#context.cellValue(r, table.from.column);
          if (matchesExactValue(key, lookup)) {
            return this.#context.cellValue(r, targetCol);
          }
        }
        throw new FormulaNaError();
      }
      let bestRow = -1;
      for (let r = table.from.row; r <= table.to.row; r += 1) {
        const key = this.#context.cellValue(r, table.from.column);
        if (key === null || typeof key !== typeof lookup) continue;
        const cmp = compareCI(key, lookup);
        if (cmp === 0) return this.#context.cellValue(r, targetCol);
        if (cmp < 0) bestRow = r;
        else break;
      }
      if (bestRow >= 0) return this.#context.cellValue(bestRow, targetCol);
      throw new FormulaNaError();
    }

    if (name === 'MATCH') {
      if (node.args.length < 2 || node.args.length > 3) {
        throw new FormulaSyntaxError('MATCH 함수는 2~3개의 인자가 필요합니다.');
      }
      const lookup = this.#scalar(node.args[0]!);
      const range = this.evaluate(node.args[1]!);
      if (range.kind !== 'range') {
        throw new FormulaValueError('MATCH의 두 번째 인자는 범위여야 합니다.');
      }
      const rows = range.to.row - range.from.row + 1;
      const cols = range.to.column - range.from.column + 1;
      if (rows > 1 && cols > 1) {
        throw new FormulaNaError();
      }
      const matchType = node.args.length >= 3 ? Math.trunc(toNumber(this.#scalar(node.args[2]!))) : 1;
      const cells: FormulaValue[] = [];
      if (rows === 1) {
        for (let c = range.from.column; c <= range.to.column; c += 1) {
          cells.push(this.#context.cellValue(range.from.row, c));
        }
      } else {
        for (let r = range.from.row; r <= range.to.row; r += 1) {
          cells.push(this.#context.cellValue(r, range.from.column));
        }
      }
      if (matchType === 0) {
        for (let i = 0; i < cells.length; i += 1) {
          if (matchesExactValue(cells[i]!, lookup)) return i + 1;
        }
        throw new FormulaNaError();
      }
      if (matchType > 0) {
        let best = -1;
        for (let i = 0; i < cells.length; i += 1) {
          const val = cells[i]!;
          if (val === null || typeof val !== typeof lookup) continue;
          const cmp = compareCI(val, lookup);
          if (cmp <= 0) best = i;
          else break;
        }
        if (best >= 0) return best + 1;
        throw new FormulaNaError();
      }
      let best = -1;
      for (let i = 0; i < cells.length; i += 1) {
        const val = cells[i]!;
        if (val === null || typeof val !== typeof lookup) continue;
        const cmp = compareCI(val, lookup);
        if (cmp >= 0) best = i;
        else break;
      }
      if (best >= 0) return best + 1;
      throw new FormulaNaError();
    }

    if (name === 'INDEX') {
      if (node.args.length < 2 || node.args.length > 3) {
        throw new FormulaSyntaxError('INDEX 함수는 2~3개의 인자가 필요합니다.');
      }
      const range = this.evaluate(node.args[0]!);
      if (range.kind !== 'range') {
        throw new FormulaValueError('INDEX의 첫 번째 인자는 범위여야 합니다.');
      }
      const rows = range.to.row - range.from.row + 1;
      const cols = range.to.column - range.from.column + 1;
      let rowNum = Math.trunc(toNumber(this.#scalar(node.args[1]!)));
      let colNum = node.args.length >= 3 ? Math.trunc(toNumber(this.#scalar(node.args[2]!))) : 0;
      if (node.args.length === 2) {
        if (rows === 1) {
          colNum = rowNum;
          rowNum = 1;
        } else {
          colNum = 1;
        }
      } else {
        if (rowNum === 0) rowNum = 1;
        if (colNum === 0) colNum = 1;
      }
      if (rowNum < 1 || rowNum > rows || colNum < 1 || colNum > cols) {
        throw new FormulaValueError('INDEX 위치가 범위를 벗어났습니다.');
      }
      return this.#context.cellValue(range.from.row + rowNum - 1, range.from.column + colNum - 1);
    }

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
        const result = Math.round(value * factor) / factor;
        return result === 0 ? 0 : result;
      }
      case 'ROUNDUP': {
        const value = toNumber(values[0] ?? 0);
        const digits = Math.trunc(toNumber(values[1] ?? 0));
        return roundAwayFromZero(value, digits);
      }
      case 'ROUNDDOWN': {
        const value = toNumber(values[0] ?? 0);
        const digits = Math.trunc(toNumber(values[1] ?? 0));
        return roundTowardZero(value, digits);
      }
      case 'CONCAT':
      case 'CONCATENATE':
        return values.map((v) => toText(v)).join('');
      case 'LEFT': {
        const text = toText(values[0] ?? '');
        const count = values.length >= 2 ? Math.trunc(toNumber(values[1] ?? 1)) : 1;
        if (count < 0) throw new FormulaValueError('LEFT 길이는 0 이상이어야 합니다.');
        return text.slice(0, count);
      }
      case 'RIGHT': {
        const text = toText(values[0] ?? '');
        const count = values.length >= 2 ? Math.trunc(toNumber(values[1] ?? 1)) : 1;
        if (count < 0) throw new FormulaValueError('RIGHT 길이는 0 이상이어야 합니다.');
        return count === 0 ? '' : text.slice(-count);
      }
      case 'MID': {
        const text = toText(values[0] ?? '');
        const start = Math.trunc(toNumber(values[1] ?? 1));
        const count = Math.trunc(toNumber(values[2] ?? 0));
        if (start < 1 || count < 0) throw new FormulaValueError('MID 인자가 올바르지 않습니다.');
        return text.slice(start - 1, start - 1 + count);
      }
      case 'LEN':
        return toText(values[0] ?? '').length;
      case 'TRIM':
        return toText(values[0] ?? '').trim().replace(/ {2,}/g, ' ');
      case 'UPPER':
        return toText(values[0] ?? '').toUpperCase();
      case 'LOWER':
        return toText(values[0] ?? '').toLowerCase();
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

class FormulaNaError extends Error {
  constructor() {
    super('#N/A');
    this.name = 'FormulaNaError';
  }
}

class FormulaValueError extends Error {
  constructor(message = '#VALUE!') {
    super(message);
    this.name = 'FormulaValueError';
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
    if (cause instanceof FormulaNaError) {
      return { ok: false, value: null, error: 'na', message: cause.message };
    }
    if (cause instanceof FormulaValueError) {
      return { ok: false, value: null, error: 'value', message: cause.message };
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
