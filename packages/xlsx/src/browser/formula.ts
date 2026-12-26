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
  // 기본 집계·수학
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
  // 조건부·다중 조건 집계
  'IF',
  'IFERROR',
  'IFNA',
  'SUMIF',
  'COUNTIF',
  'AVERAGEIF',
  'SUMIFS',
  'COUNTIFS',
  'AVERAGEIFS',
  // 논리·오류 검사
  'AND',
  'OR',
  'NOT',
  'ISBLANK',
  'ISNUMBER',
  'ISTEXT',
  'ISERROR',
  // 조회·참조
  'VLOOKUP',
  'HLOOKUP',
  'XLOOKUP',
  'INDEX',
  'MATCH',
  'CHOOSE',
  // 날짜·시간 (Excel 1900 serial date)
  'DATE',
  'YEAR',
  'MONTH',
  'DAY',
  'TODAY',
  'EOMONTH',
  'EDATE',
  'DATEDIF',
  // 통계·수학 확장
  'MEDIAN',
  'STDEV',
  'STDEV.S',
  'STDEVP',
  'STDEV.P',
  'VAR',
  'VAR.S',
  'RANK',
  'INT',
  'MOD',
  'POWER',
  'SQRT',
  'SIGN',
  'LARGE',
  'SMALL',
  // 텍스트·서식
  'CONCAT',
  'CONCATENATE',
  'LEFT',
  'RIGHT',
  'MID',
  'LEN',
  'TRIM',
  'UPPER',
  'LOWER',
  'TEXT',
  'SUBSTITUTE',
  'FIND',
  'SEARCH',
  'VALUE',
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
  | { kind: 'omitted' }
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
          const upcoming = this.#peek();
          if (upcoming?.kind === 'comma') {
            args.push({ kind: 'omitted' });
            this.#next();
            continue;
          }
          if (upcoming?.kind === 'rparen') {
            args.push({ kind: 'omitted' });
            this.#next();
            break;
          }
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

/* ── Excel 1900 Serial Date Helpers ────────────────────────────────── */

const MS_PER_DAY = 86_400_000;
const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
const EXCEL_LOTUS_CUTOFF_UTC = Date.UTC(1900, 2, 1); // 1900-03-01

function dateToSerial(year: number, month: number, day: number): number {
  const adjustedYear = year >= 0 && year < 1900 ? 1900 + year : year;
  const utc = Date.UTC(adjustedYear, month - 1, day);
  if (!Number.isFinite(utc)) throw new FormulaValueError('유효하지 않은 날짜입니다.');
  let serial = Math.floor((utc - EXCEL_EPOCH_UTC) / MS_PER_DAY);
  // Excel 1900 leap-year bug compatibility: serial 1 = 1900-01-01, serial 59 = 1900-02-28, serial 61 = 1900-03-01
  if (utc < EXCEL_LOTUS_CUTOFF_UTC) {
    serial -= 1;
  }
  if (serial < 0) throw new FormulaValueError('1900년 이전 날짜는 지원하지 않습니다.');
  return serial;
}

function serialToDateParts(serial: number): { year: number; month: number; day: number } {
  const days = Math.floor(serial);
  if (!Number.isFinite(days) || days < 0) {
    throw new FormulaValueError('유효하지 않은 날짜 시리얼입니다.');
  }
  if (days === 0) return { year: 1900, month: 1, day: 0 };
  if (days === 60) return { year: 1900, month: 2, day: 29 };
  const adjustedDays = days < 60 ? days + 1 : days;
  const d = new Date(EXCEL_EPOCH_UTC + adjustedDays * MS_PER_DAY);
  return {
    year: d.getUTCFullYear(),
    month: d.getUTCMonth() + 1,
    day: d.getUTCDate(),
  };
}

function daysInMonthUtc(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function addMonthsToSerial(serial: number, months: number, endOfMonth: boolean): number {
  const { year, month, day } = serialToDateParts(serial);
  const delta = Math.trunc(months);
  const totalMonths = year * 12 + (month - 1) + delta;
  const targetYear = Math.floor(totalMonths / 12);
  const targetMonth = ((totalMonths % 12) + 12) % 12 + 1;
  const maxDay = daysInMonthUtc(targetYear, targetMonth);
  const targetDay = endOfMonth ? maxDay : Math.min(day, maxDay);
  return dateToSerial(targetYear, targetMonth, targetDay);
}

function computeDateDif(startSerial: number, endSerial: number, unitRaw: string): number {
  const s = Math.floor(startSerial);
  const e = Math.floor(endSerial);
  if (s > e) throw new FormulaValueError('DATEDIF 시작일이 종료일보다 늦습니다.');
  const unit = unitRaw.trim().toUpperCase();
  if (unit === 'D') return e - s;
  const start = serialToDateParts(s);
  const end = serialToDateParts(e);
  if (unit === 'Y') {
    let years = end.year - start.year;
    if (end.month < start.month || (end.month === start.month && end.day < start.day)) {
      years -= 1;
    }
    return Math.max(0, years);
  }
  if (unit === 'M') {
    let months = (end.year - start.year) * 12 + (end.month - start.month);
    if (end.day < start.day) months -= 1;
    return Math.max(0, months);
  }
  if (unit === 'YM') {
    let months = end.month - start.month;
    if (end.day < start.day) months -= 1;
    return ((months % 12) + 12) % 12;
  }
  if (unit === 'MD') {
    if (end.day >= start.day) return end.day - start.day;
    const prevMonthYear = end.month === 1 ? end.year - 1 : end.year;
    const prevMonth = end.month === 1 ? 12 : end.month - 1;
    return daysInMonthUtc(prevMonthYear, prevMonth) - start.day + end.day;
  }
  if (unit === 'YD') {
    let anniversaryYear = end.year;
    if (end.month < start.month || (end.month === start.month && end.day < start.day)) {
      anniversaryYear -= 1;
    }
    const maxDay = daysInMonthUtc(anniversaryYear, start.month);
    const annSerial = dateToSerial(anniversaryYear, start.month, Math.min(start.day, maxDay));
    return e - annSerial;
  }
  throw new FormulaValueError(`알 수 없는 DATEDIF 단위입니다: ${unitRaw}`);
}

/* ── TEXT() Basic Formatter ────────────────────────────────────────── */

function formatWithCommas(intPart: string): string {
  const neg = intPart.startsWith('-');
  const digits = neg ? intPart.slice(1) : intPart;
  const grouped = digits.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return neg ? `-${grouped}` : grouped;
}

function formatExcelText(value: FormulaValue, format: string): string {
  const fmt = format.trim();
  if (fmt === '' || fmt === '@') return toText(value);

  // Date format detection (yyyy, yy, mm, dd)
  if (/(?:yyyy|yy|mm|dd)/i.test(fmt) && !/[#0%]/.test(fmt)) {
    const num = toNumber(value);
    const { year, month, day } = serialToDateParts(num);
    const pad2 = (n: number): string => String(n).padStart(2, '0');
    return fmt.replace(/yyyy|yy|mm|m|dd|d/gi, (token) => {
      switch (token.toLowerCase()) {
        case 'yyyy':
          return String(year).padStart(4, '0');
        case 'yy':
          return String(year).slice(-2).padStart(2, '0');
        case 'mm':
          return pad2(month);
        case 'm':
          return String(month);
        case 'dd':
          return pad2(day);
        case 'd':
          return String(day);
        default:
          return token;
      }
    });
  }

  // Numeric & percentage formats (e.g. #,##0, #,##0.00, 0.00, 0%, 0.0%)
  const numFmtMatch = /^([^0#.,%]*?)([#0,]+(?:\.[0#]+)?)(%?)(.*)$/.exec(fmt);
  if (numFmtMatch !== null && typeof value !== 'boolean') {
    const prefix = numFmtMatch[1] ?? '';
    const pattern = numFmtMatch[2] ?? '0';
    const isPercent = numFmtMatch[3] === '%';
    const suffix = numFmtMatch[4] ?? '';
    const rawNum = toNumber(value);
    const scaled = isPercent ? rawNum * 100 : rawNum;
    const dotIdx = pattern.indexOf('.');
    const decimals = dotIdx >= 0 ? pattern.length - dotIdx - 1 : 0;
    const useCommas = pattern.includes(',');
    const fixed = scaled.toFixed(decimals);
    const [intPart = '0', fracPart] = fixed.split('.');
    const formattedInt = useCommas ? formatWithCommas(intPart) : intPart;
    const body = fracPart !== undefined ? `${formattedInt}.${fracPart}` : formattedInt;
    return `${prefix}${body}${isPercent ? '%' : ''}${suffix}`;
  }

  return toText(value);
}

/* ── Wildcard Substring Search (for SEARCH) ────────────────────────── */

function wildcardSearchIndex(pattern: string, text: string, startZeroBased: number): number {
  const sub = text.slice(startZeroBased);
  if (!hasWildcard(pattern)) {
    const idx = sub.toLowerCase().indexOf(pattern.toLowerCase());
    return idx === -1 ? -1 : startZeroBased + idx;
  }
  let regex = '';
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
    if (ch === '*') regex += '.*?';
    else if (ch === '?') regex += '.';
    else regex += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  const match = new RegExp(regex, 'i').exec(sub);
  return match === null ? -1 : startZeroBased + match.index;
}

/* ── Exact Match Without Wildcards (for XLOOKUP match_mode=0) ──────── */

function matchesLiteralExact(cellValue: FormulaValue, target: FormulaValue): boolean {
  if (typeof target === 'number') {
    return typeof cellValue === 'number' && cellValue === target;
  }
  if (typeof target === 'boolean') {
    return cellValue === target;
  }
  if (target === null) {
    return cellValue === null || cellValue === '';
  }
  return typeof cellValue === 'string' && cellValue.toLowerCase() === target.toLowerCase();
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
      case 'omitted':
        return { kind: 'scalar', value: null };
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

    if (name === 'IFNA') {
      if (node.args.length !== 2) {
        throw new FormulaSyntaxError('IFNA 함수는 2개의 인자가 필요합니다.');
      }
      try {
        const result = this.#scalar(node.args[0]!);
        if (result === '#N/A') {
          return this.#scalar(node.args[1]!);
        }
        return result;
      } catch (cause) {
        if (cause instanceof FormulaNaError) {
          return this.#scalar(node.args[1]!);
        }
        throw cause;
      }
    }

    if (name === 'ISERROR') {
      if (node.args.length !== 1) {
        throw new FormulaSyntaxError('ISERROR 함수는 1개의 인자가 필요합니다.');
      }
      try {
        const result = this.#scalar(node.args[0]!);
        return typeof result === 'string' && EXCEL_ERROR_RE.test(result);
      } catch (cause) {
        if (cause instanceof FormulaUnsupportedError || cause instanceof FormulaCircularError) {
          throw cause;
        }
        return true;
      }
    }

    if (name === 'CHOOSE') {
      if (node.args.length < 2) {
        throw new FormulaSyntaxError('CHOOSE 함수는 2개 이상의 인자가 필요합니다.');
      }
      const index = Math.trunc(toNumber(this.#scalar(node.args[0]!)));
      if (index < 1 || index >= node.args.length) {
        throw new FormulaValueError('CHOOSE 인덱스가 범위를 벗어났습니다.');
      }
      return this.#scalar(node.args[index]!);
    }

    if (name === 'SUMIFS' || name === 'COUNTIFS' || name === 'AVERAGEIFS') {
      const hasTargetRange = name !== 'COUNTIFS';
      const minArgs = hasTargetRange ? 3 : 2;
      if (node.args.length < minArgs || (hasTargetRange ? node.args.length % 2 === 0 : node.args.length % 2 !== 0)) {
        throw new FormulaSyntaxError(`${name} 함수의 인자 수가 올바르지 않습니다.`);
      }
      const targetRange = hasTargetRange ? this.evaluate(node.args[0]!) : null;
      if (hasTargetRange && (targetRange === null || targetRange.kind !== 'range')) {
        throw new FormulaValueError(`${name}의 첫 번째 인자는 범위여야 합니다.`);
      }
      const pairs: Array<{ range: RangeValue; criteria: FormulaValue }> = [];
      const startIdx = hasTargetRange ? 1 : 0;
      for (let i = startIdx; i < node.args.length; i += 2) {
        const critRange = this.evaluate(node.args[i]!);
        if (critRange.kind !== 'range') {
          throw new FormulaValueError(`${name}의 조건 범위가 올바르지 않습니다.`);
        }
        const criteria = this.#scalar(node.args[i + 1]!);
        pairs.push({ range: critRange, criteria });
      }
      const refRange = targetRange !== null && targetRange.kind === 'range' ? targetRange : pairs[0]!.range;
      const rowSpan = refRange.to.row - refRange.from.row;
      const colSpan = refRange.to.column - refRange.from.column;
      for (const pair of pairs) {
        if (
          pair.range.to.row - pair.range.from.row !== rowSpan ||
          pair.range.to.column - pair.range.from.column !== colSpan
        ) {
          throw new FormulaValueError(`${name}의 범위 크기가 일치하지 않습니다.`);
        }
      }
      let matchCount = 0;
      let numCount = 0;
      let sum = 0;
      for (let dr = 0; dr <= rowSpan; dr += 1) {
        for (let dc = 0; dc <= colSpan; dc += 1) {
          let allMatch = true;
          for (const pair of pairs) {
            const cellVal = this.#context.cellValue(pair.range.from.row + dr, pair.range.from.column + dc);
            if (!matchesCriteria(cellVal, pair.criteria)) {
              allMatch = false;
              break;
            }
          }
          if (!allMatch) continue;
          matchCount += 1;
          if (hasTargetRange && targetRange !== null && targetRange.kind === 'range') {
            const targetVal = this.#context.cellValue(targetRange.from.row + dr, targetRange.from.column + dc);
            if (typeof targetVal === 'number') {
              sum += targetVal;
              numCount += 1;
            }
          }
        }
      }
      if (name === 'COUNTIFS') return matchCount;
      if (name === 'SUMIFS') return sum;
      if (numCount === 0) throw new FormulaDivideError();
      return sum / numCount;
    }

    if (name === 'HLOOKUP') {
      if (node.args.length < 3 || node.args.length > 4) {
        throw new FormulaSyntaxError('HLOOKUP 함수는 3~4개의 인자가 필요합니다.');
      }
      const lookup = this.#scalar(node.args[0]!);
      const table = this.evaluate(node.args[1]!);
      if (table.kind !== 'range') {
        throw new FormulaValueError('HLOOKUP의 두 번째 인자는 범위여야 합니다.');
      }
      const rowIndex = Math.trunc(toNumber(this.#scalar(node.args[2]!)));
      const height = table.to.row - table.from.row + 1;
      if (rowIndex < 1 || rowIndex > height) {
        throw new FormulaValueError('HLOOKUP 행 번호가 범위를 벗어났습니다.');
      }
      const rangeLookup =
        node.args.length >= 4 && node.args[3]!.kind !== 'omitted'
          ? toBoolean(this.#scalar(node.args[3]!))
          : true;
      const targetRow = table.from.row + rowIndex - 1;
      if (!rangeLookup) {
        for (let c = table.from.column; c <= table.to.column; c += 1) {
          const key = this.#context.cellValue(table.from.row, c);
          if (matchesExactValue(key, lookup)) {
            return this.#context.cellValue(targetRow, c);
          }
        }
        throw new FormulaNaError();
      }
      let bestCol = -1;
      for (let c = table.from.column; c <= table.to.column; c += 1) {
        const key = this.#context.cellValue(table.from.row, c);
        if (key === null || typeof key !== typeof lookup) continue;
        const cmp = compareCI(key, lookup);
        if (cmp === 0) return this.#context.cellValue(targetRow, c);
        if (cmp < 0) bestCol = c;
        else break;
      }
      if (bestCol >= 0) return this.#context.cellValue(targetRow, bestCol);
      throw new FormulaNaError();
    }

    if (name === 'XLOOKUP') {
      if (node.args.length < 3 || node.args.length > 6) {
        throw new FormulaSyntaxError('XLOOKUP 함수는 3~6개의 인자가 필요합니다.');
      }
      const lookup = this.#scalar(node.args[0]!);
      const lookupRange = this.evaluate(node.args[1]!);
      const returnRange = this.evaluate(node.args[2]!);
      if (lookupRange.kind !== 'range' || returnRange.kind !== 'range') {
        throw new FormulaValueError('XLOOKUP의 조회/반환 인자는 범위여야 합니다.');
      }
      const lRows = lookupRange.to.row - lookupRange.from.row + 1;
      const lCols = lookupRange.to.column - lookupRange.from.column + 1;
      if (lRows > 1 && lCols > 1) {
        throw new FormulaValueError('XLOOKUP 조회 범위는 1차원이어야 합니다.');
      }
      const isHorizontal = lRows === 1 && lCols > 1;
      const count = isHorizontal ? lCols : lRows;
      const rRows = returnRange.to.row - returnRange.from.row + 1;
      const rCols = returnRange.to.column - returnRange.from.column + 1;
      if (isHorizontal ? rCols !== count : rRows !== count) {
        throw new FormulaValueError('XLOOKUP 조회 범위와 반환 범위의 크기가 일치하지 않습니다.');
      }
      const matchMode =
        node.args.length >= 5 && node.args[4]!.kind !== 'omitted'
          ? Math.trunc(toNumber(this.#scalar(node.args[4]!)))
          : 0;
      const searchMode =
        node.args.length >= 6 && node.args[5]!.kind !== 'omitted'
          ? Math.trunc(toNumber(this.#scalar(node.args[5]!)))
          : 1;

      const keys: FormulaValue[] = [];
      for (let i = 0; i < count; i += 1) {
        const val = isHorizontal
          ? this.#context.cellValue(lookupRange.from.row, lookupRange.from.column + i)
          : this.#context.cellValue(lookupRange.from.row + i, lookupRange.from.column);
        keys.push(val);
      }

      const reverse = searchMode === -1 || searchMode === -2;
      let foundIdx = -1;

      if (matchMode === 0 || matchMode === 2) {
        const matcher = matchMode === 2 ? matchesExactValue : matchesLiteralExact;
        if (reverse) {
          for (let i = count - 1; i >= 0; i -= 1) {
            if (matcher(keys[i]!, lookup)) {
              foundIdx = i;
              break;
            }
          }
        } else {
          for (let i = 0; i < count; i += 1) {
            if (matcher(keys[i]!, lookup)) {
              foundIdx = i;
              break;
            }
          }
        }
      } else if (matchMode === -1 || matchMode === 1) {
        // Exact match first, otherwise closest smaller (-1) or closest larger (1)
        let bestIdx = -1;
        let bestVal: FormulaValue = null;
        const start = reverse ? count - 1 : 0;
        const step = reverse ? -1 : 1;
        for (let i = start; i >= 0 && i < count; i += step) {
          const val = keys[i]!;
          if (val === null || typeof val !== typeof lookup) continue;
          const cmp = compareCI(val, lookup);
          if (cmp === 0) {
            foundIdx = i;
            break;
          }
          if (matchMode === -1 && cmp < 0) {
            if (bestIdx === -1 || compareCI(val, bestVal) > 0) {
              bestIdx = i;
              bestVal = val;
            }
          } else if (matchMode === 1 && cmp > 0) {
            if (bestIdx === -1 || compareCI(val, bestVal) < 0) {
              bestIdx = i;
              bestVal = val;
            }
          }
        }
        if (foundIdx === -1) foundIdx = bestIdx;
      } else {
        throw new FormulaValueError(`지원하지 않는 XLOOKUP match_mode: ${matchMode}`);
      }

      if (foundIdx === -1) {
        if (node.args.length >= 4 && node.args[3]!.kind !== 'omitted') {
          return this.#scalar(node.args[3]!);
        }
        throw new FormulaNaError();
      }
      return isHorizontal
        ? this.#context.cellValue(returnRange.from.row, returnRange.from.column + foundIdx)
        : this.#context.cellValue(returnRange.from.row + foundIdx, returnRange.from.column);
    }

    if (name === 'RANK') {
      if (node.args.length < 2 || node.args.length > 3) {
        throw new FormulaSyntaxError('RANK 함수는 2~3개의 인자가 필요합니다.');
      }
      const target = toNumber(this.#scalar(node.args[0]!));
      const refVal = this.evaluate(node.args[1]!);
      if (refVal.kind !== 'range') {
        throw new FormulaValueError('RANK의 두 번째 인자는 범위여야 합니다.');
      }
      const order =
        node.args.length >= 3 && node.args[2]!.kind !== 'omitted'
          ? toNumber(this.#scalar(node.args[2]!))
          : 0;
      const refNums = numbersOf(flatten([refVal], this.#context));
      let found = false;
      let betterCount = 0;
      for (const n of refNums) {
        if (n === target) found = true;
        if (order === 0 ? n > target : n < target) {
          betterCount += 1;
        }
      }
      if (!found) throw new FormulaNaError();
      return betterCount + 1;
    }

    if (name === 'LARGE' || name === 'SMALL') {
      if (node.args.length !== 2) {
        throw new FormulaSyntaxError(`${name} 함수는 2개의 인자가 필요합니다.`);
      }
      const arrVal = this.evaluate(node.args[0]!);
      const k = Math.trunc(toNumber(this.#scalar(node.args[1]!)));
      const arrNums = numbersOf(flatten([arrVal], this.#context));
      if (k < 1 || k > arrNums.length) {
        throw new FormulaValueError(`${name} 순위 인자가 범위를 벗어났습니다.`);
      }
      arrNums.sort(name === 'LARGE' ? (a, b) => b - a : (a, b) => a - b);
      return arrNums[k - 1]!;
    }

    if (name === 'AND' || name === 'OR') {
      if (node.args.length === 0) {
        throw new FormulaSyntaxError(`${name} 함수는 1개 이상의 인자가 필요합니다.`);
      }
      const evalArgs = node.args.map((arg) => this.evaluate(arg));
      let seen = 0;
      let result = name === 'AND';
      for (const arg of evalArgs) {
        if (arg.kind === 'scalar') {
          if (arg.value === null) continue;
          seen += 1;
          const b = toBoolean(arg.value);
          result = name === 'AND' ? result && b : result || b;
        } else {
          for (let r = arg.from.row; r <= arg.to.row; r += 1) {
            for (let c = arg.from.column; c <= arg.to.column; c += 1) {
              const v = this.#context.cellValue(r, c);
              if (typeof v === 'boolean' || typeof v === 'number') {
                seen += 1;
                const b = toBoolean(v);
                result = name === 'AND' ? result && b : result || b;
              }
            }
          }
        }
      }
      if (seen === 0) throw new FormulaValueError(`${name}에 평가할 논리값이 없습니다.`);
      return result;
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
      case 'NOT':
        if (values.length !== 1) throw new FormulaSyntaxError('NOT 함수는 1개의 인자가 필요합니다.');
        return !toBoolean(values[0] ?? false);
      case 'ISBLANK':
        if (values.length !== 1) throw new FormulaSyntaxError('ISBLANK 함수는 1개의 인자가 필요합니다.');
        return values[0] === null;
      case 'ISNUMBER':
        if (values.length !== 1) throw new FormulaSyntaxError('ISNUMBER 함수는 1개의 인자가 필요합니다.');
        return typeof values[0] === 'number' && Number.isFinite(values[0]);
      case 'ISTEXT':
        if (values.length !== 1) throw new FormulaSyntaxError('ISTEXT 함수는 1개의 인자가 필요합니다.');
        return typeof values[0] === 'string';
      case 'DATE': {
        if (values.length !== 3) throw new FormulaSyntaxError('DATE 함수는 3개의 인자가 필요합니다.');
        const year = Math.trunc(toNumber(values[0] ?? 0));
        const month = Math.trunc(toNumber(values[1] ?? 1));
        const day = Math.trunc(toNumber(values[2] ?? 1));
        return dateToSerial(year, month, day);
      }
      case 'YEAR': {
        if (values.length !== 1) throw new FormulaSyntaxError('YEAR 함수는 1개의 인자가 필요합니다.');
        return serialToDateParts(toNumber(values[0] ?? 0)).year;
      }
      case 'MONTH': {
        if (values.length !== 1) throw new FormulaSyntaxError('MONTH 함수는 1개의 인자가 필요합니다.');
        return serialToDateParts(toNumber(values[0] ?? 0)).month;
      }
      case 'DAY': {
        if (values.length !== 1) throw new FormulaSyntaxError('DAY 함수는 1개의 인자가 필요합니다.');
        return serialToDateParts(toNumber(values[0] ?? 0)).day;
      }
      case 'TODAY': {
        if (node.args.length !== 0) throw new FormulaSyntaxError('TODAY 함수는 인자를 받지 않습니다.');
        const now = new Date();
        return dateToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
      }
      case 'EOMONTH': {
        if (values.length !== 2) throw new FormulaSyntaxError('EOMONTH 함수는 2개의 인자가 필요합니다.');
        return addMonthsToSerial(toNumber(values[0] ?? 0), toNumber(values[1] ?? 0), true);
      }
      case 'EDATE': {
        if (values.length !== 2) throw new FormulaSyntaxError('EDATE 함수는 2개의 인자가 필요합니다.');
        return addMonthsToSerial(toNumber(values[0] ?? 0), toNumber(values[1] ?? 0), false);
      }
      case 'DATEDIF': {
        if (values.length !== 3) throw new FormulaSyntaxError('DATEDIF 함수는 3개의 인자가 필요합니다.');
        return computeDateDif(toNumber(values[0] ?? 0), toNumber(values[1] ?? 0), toText(values[2] ?? ''));
      }
      case 'MEDIAN': {
        if (numbers.length === 0) throw new FormulaValueError('MEDIAN에 숫자가 없습니다.');
        const sorted = [...numbers].sort((a, b) => a - b);
        const mid = Math.floor(sorted.length / 2);
        return sorted.length % 2 === 1 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2;
      }
      case 'VAR':
      case 'VAR.S': {
        if (numbers.length < 2) throw new FormulaDivideError();
        const mean = numbers.reduce((acc, v) => acc + v, 0) / numbers.length;
        const sqDiff = numbers.reduce((acc, v) => acc + (v - mean) ** 2, 0);
        return sqDiff / (numbers.length - 1);
      }
      case 'STDEV':
      case 'STDEV.S': {
        if (numbers.length < 2) throw new FormulaDivideError();
        const mean = numbers.reduce((acc, v) => acc + v, 0) / numbers.length;
        const sqDiff = numbers.reduce((acc, v) => acc + (v - mean) ** 2, 0);
        return Math.sqrt(sqDiff / (numbers.length - 1));
      }
      case 'STDEVP':
      case 'STDEV.P': {
        if (numbers.length < 1) throw new FormulaDivideError();
        const mean = numbers.reduce((acc, v) => acc + v, 0) / numbers.length;
        const sqDiff = numbers.reduce((acc, v) => acc + (v - mean) ** 2, 0);
        return Math.sqrt(sqDiff / numbers.length);
      }
      case 'INT':
        return Math.floor(toNumber(values[0] ?? 0));
      case 'MOD': {
        const dividend = toNumber(values[0] ?? 0);
        const divisor = toNumber(values[1] ?? 0);
        if (divisor === 0) throw new FormulaDivideError();
        const res = dividend - divisor * Math.floor(dividend / divisor);
        return res === 0 ? 0 : res;
      }
      case 'POWER': {
        const res = toNumber(values[0] ?? 0) ** toNumber(values[1] ?? 0);
        if (!Number.isFinite(res)) throw new FormulaValueError('POWER 결과가 유한하지 않습니다.');
        return res;
      }
      case 'SQRT': {
        const val = toNumber(values[0] ?? 0);
        if (val < 0) throw new FormulaValueError('음수의 제곱근은 계산할 수 없습니다.');
        return Math.sqrt(val);
      }
      case 'SIGN': {
        const s = Math.sign(toNumber(values[0] ?? 0));
        return s === 0 ? 0 : s;
      }
      case 'TEXT': {
        if (values.length !== 2) throw new FormulaSyntaxError('TEXT 함수는 2개의 인자가 필요합니다.');
        return formatExcelText(values[0] ?? null, toText(values[1] ?? ''));
      }
      case 'SUBSTITUTE': {
        if (values.length < 3 || values.length > 4) {
          throw new FormulaSyntaxError('SUBSTITUTE 함수는 3~4개의 인자가 필요합니다.');
        }
        const text = toText(values[0] ?? '');
        const oldText = toText(values[1] ?? '');
        const newText = toText(values[2] ?? '');
        if (oldText === '') return text;
        if (values.length === 3 || node.args[3]?.kind === 'omitted') {
          return text.split(oldText).join(newText);
        }
        const instance = Math.trunc(toNumber(values[3] ?? 0));
        if (instance < 1) throw new FormulaValueError('SUBSTITUTE instance_num은 1 이상이어야 합니다.');
        let occurrence = 0;
        let searchFrom = 0;
        for (;;) {
          const idx = text.indexOf(oldText, searchFrom);
          if (idx === -1) return text;
          occurrence += 1;
          if (occurrence === instance) {
            return text.slice(0, idx) + newText + text.slice(idx + oldText.length);
          }
          searchFrom = idx + oldText.length;
        }
      }
      case 'FIND': {
        if (values.length < 2 || values.length > 3) {
          throw new FormulaSyntaxError('FIND 함수는 2~3개의 인자가 필요합니다.');
        }
        const findText = toText(values[0] ?? '');
        const withinText = toText(values[1] ?? '');
        const startNum =
          values.length >= 3 && node.args[2]?.kind !== 'omitted'
            ? Math.trunc(toNumber(values[2] ?? 1))
            : 1;
        if (startNum < 1 || startNum > withinText.length + 1) {
          throw new FormulaValueError('FIND 시작 위치가 범위를 벗어났습니다.');
        }
        const idx = withinText.indexOf(findText, startNum - 1);
        if (idx === -1) throw new FormulaValueError('FIND 대상을 찾을 수 없습니다.');
        return idx + 1;
      }
      case 'SEARCH': {
        if (values.length < 2 || values.length > 3) {
          throw new FormulaSyntaxError('SEARCH 함수는 2~3개의 인자가 필요합니다.');
        }
        const findText = toText(values[0] ?? '');
        const withinText = toText(values[1] ?? '');
        const startNum =
          values.length >= 3 && node.args[2]?.kind !== 'omitted'
            ? Math.trunc(toNumber(values[2] ?? 1))
            : 1;
        if (startNum < 1 || startNum > withinText.length + 1) {
          throw new FormulaValueError('SEARCH 시작 위치가 범위를 벗어났습니다.');
        }
        const idx = wildcardSearchIndex(findText, withinText, startNum - 1);
        if (idx === -1) throw new FormulaValueError('SEARCH 대상을 찾을 수 없습니다.');
        return idx + 1;
      }
      case 'VALUE': {
        if (values.length !== 1) throw new FormulaSyntaxError('VALUE 함수는 1개의 인자가 필요합니다.');
        const raw = values[0];
        if (typeof raw === 'number') return raw;
        if (typeof raw !== 'string') {
          throw new FormulaValueError('VALUE로 변환할 수 없는 값입니다.');
        }
        const cleaned = raw.trim().replace(/^[$₩€£¥]\s*/, '').replace(/,/g, '');
        if (cleaned === '') throw new FormulaValueError('빈 문자열은 숫자로 변환할 수 없습니다.');
        if (cleaned.endsWith('%')) {
          const num = Number(cleaned.slice(0, -1).trim());
          if (!Number.isFinite(num)) throw new FormulaValueError('VALUE 변환 실패');
          return num / 100;
        }
        const num = Number(cleaned);
        if (!Number.isFinite(num)) throw new FormulaValueError('VALUE 변환 실패');
        return num;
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
