/**
 * 이월(carry-over) 검증 — PO-PKP0026-WO-R10-HOTFIX-A-REV00 의 F8.
 *
 * 감사 F8의 실패는 "패리티·보존 스위트 결과를 501a323에서 이월했는데 그 런타임 목록에
 * Workbench가 포함"된 것이다. `apps/workbench`는 그 사이 약 3,300줄이 바뀌었고 불변
 * 조건은 `apps`를 제외하므로, Workbench 결과는 이월 대상이 아니었다.
 *
 * 그래서 이 모듈은 증빙을 두 부류로 **분리**한다:
 *  - `engine-invariant`: 엔진 바이트만 재는 스위트(보존·xlsx 계약·OSS·엔진 패리티). 이월할 수
 *    있지만 **원본 SHA와 대상 경로 불변 근거(`git diff` 0줄)** 를 함께 남겨야 한다.
 *  - `ui-workbench`: 앱·테스트·스크립트를 지나가는 스위트(vitest·Playwright·build·Workbench 런타임
 *    패리티). **이월 금지** — 후보 커밋에서 다시 재거나 NOT RUN/BLOCKED로 남긴다.
 *
 * 불변 근거를 git으로 다시 계산할 수 있으면(`gitChangedFiles`) 기록과 실제가 같은지 대조하고,
 * 어긋나면 스위트 판정을 `BLOCKED`로 내린다. 기록을 믿고 PASS를 유지하지 않는다.
 */

/** 이월이 허용되는 경로 — 엔진 바이트를 이루는 것들만. `apps`·`tests`·`scripts`는 들어오지 않는다. */
export const ENGINE_PATH_SCOPE = ['packages', 'fixtures', 'package.json', 'package-lock.json', 'tsconfig.base.json'];

/** 이월이 금지되는 경로 — UI/Workbench 결과를 만드는 것들. */
export const UI_PATH_SCOPE = ['apps', 'tests', 'scripts', 'adapters'];

/** 이월 금지 런타임 — Workbench 페이지에서 잰 결과는 UI를 지나간다. */
export const UI_RUNTIMES = ['workbench-page'];

const SHA1 = /^[0-9a-f]{40}$/;
const STATUSES = ['PASS', 'FAIL', 'NOT_RUN', 'BLOCKED'];

function within(scope, allowed) {
  return scope.every((path) => allowed.includes(String(path)));
}

/** 스위트가 어느 부류인지 계산한다 — 선언이 아니라 경로·런타임에서 나온다. */
export function classifySuite(suite) {
  const pathScopes = Array.isArray(suite?.pathScopes) ? suite.pathScopes.map(String) : [];
  const runtimes = Array.isArray(suite?.runtimes) ? suite.runtimes.map(String) : [];
  const touchesUi = pathScopes.some((path) => UI_PATH_SCOPE.includes(path)) || runtimes.some((runtime) => UI_RUNTIMES.includes(runtime));
  if (touchesUi) return 'ui-workbench';
  if (pathScopes.length > 0 && within(pathScopes, ENGINE_PATH_SCOPE)) return 'engine-invariant';
  return 'unknown';
}

/**
 * 이월 검증.
 *
 * @param {{ verification: any, candidateSha: string, gitChangedFiles?: (fromSha: string, toSha: string, paths: string[]) => string[] | null }} input
 * @returns {{ ok: boolean, checks: Array<{ id: string, title: string, status: 'PASS'|'FAIL'|'SKIP', detail: string }>,
 *             suites: Array<{ name: string, classification: string, carriesForward: boolean, effectiveStatus: string, reasons: string[] }> }}
 */
export function validateCarryOver({ verification, candidateSha, gitChangedFiles }) {
  const checks = [];
  const add = (id, title, status, detail) => checks.push({ id, title, status, detail });
  const suites = Array.isArray(verification?.suites) ? verification.suites : [];
  const outcome = [];
  const problemsFor = new Map();

  if (!SHA1.test(String(candidateSha ?? ''))) {
    add('F8-01', '후보 SHA로 이월을 판정한다', 'FAIL', `candidateSha 형식 위반: ${JSON.stringify(candidateSha)}`);
    return { ok: false, checks, suites: [] };
  }

  /* F8-01 — 분류와 선언이 일치한다(Workbench를 지나가는 스위트를 engine-invariant로 선언하지 못한다) */
  {
    const problems = [];
    for (const suite of suites) {
      const computed = classifySuite(suite);
      const declared = String(suite?.classification ?? '');
      if (!['engine-invariant', 'ui-workbench'].includes(declared)) problems.push(`${suite?.name ?? '?'}: classification 없음`);
      else if (computed !== declared) problems.push(`${suite?.name ?? '?'}: 선언 ${declared} ≠ 계산 ${computed}`);
    }
    add('F8-01', '엔진 불변 증거와 Workbench 결과의 분리', problems.length === 0 ? 'PASS' : 'FAIL', problems.length === 0 ? `${suites.length}개 스위트 분류 일치` : problems.join(' · '));
    for (const problem of problems) problemsFor.set(problem.split(':')[0], problem);
  }

  for (const suite of suites) {
    const name = String(suite?.name ?? '?');
    const computed = classifySuite(suite);
    const declared = String(suite?.classification ?? computed);
    const carriesForward = suite?.carriesForward === true;
    const reasons = [];
    const measuredAtSha = String(suite?.measuredAtSha ?? suite?.commit ?? '');

    if (!STATUSES.includes(String(suite?.status ?? ''))) reasons.push(`status ${JSON.stringify(suite?.status)}`);

    /* F8-02 — Workbench를 지나간 결과는 이월 금지 */
    if (carriesForward && (declared === 'ui-workbench' || computed === 'ui-workbench')) {
      reasons.push('UI/Workbench 결과를 이월했다 — 후보에서 다시 재거나 NOT RUN/BLOCKED로 남긴다');
    }

    /* F8-03 — 이월은 원본 SHA + 불변 근거가 있어야 한다 */
    if (carriesForward) {
      const originalSha = String(suite?.originalSha ?? '');
      const immutability = suite?.immutability ?? {};
      const pathScopes = Array.isArray(suite?.pathScopes) ? suite.pathScopes.map(String) : [];
      if (!SHA1.test(originalSha)) reasons.push(`originalSha 형식 위반: ${JSON.stringify(originalSha)}`);
      if (pathScopes.length === 0) reasons.push('pathScopes 없음');
      if (!within(pathScopes, ENGINE_PATH_SCOPE)) reasons.push(`pathScopes가 엔진 범위를 벗어난다: ${pathScopes.join(',')}`);
      if (typeof immutability.command !== 'string' || immutability.command.length === 0) reasons.push('immutability.command 없음');
      if (immutability.changedFiles !== 0) reasons.push(`immutability.changedFiles=${JSON.stringify(immutability.changedFiles)} (0이어야 한다)`);

      if (typeof gitChangedFiles === 'function' && SHA1.test(originalSha) && pathScopes.length > 0) {
        const changed = gitChangedFiles(originalSha, candidateSha, pathScopes);
        if (changed === null) {
          checks.push({ id: 'F8-03', title: `이월 불변 재계산(${name})`, status: 'SKIP', detail: 'git 사용 불가 — 기록만 검사' });
        } else if (changed.length > 0) {
          reasons.push(`불변 재계산 실패: ${originalSha.slice(0, 12)}..${candidateSha.slice(0, 12)} ${changed.length}건 변경(${changed.slice(0, 5).join(', ')})`);
        }
      }
    }

    /* F8-04 — 이월하지 않는 스위트는 후보 SHA에서 쟀어야 한다 */
    if (!carriesForward && measuredAtSha !== candidateSha) {
      reasons.push(`후보 ${candidateSha.slice(0, 12)}가 아닌 ${measuredAtSha ? measuredAtSha.slice(0, 12) : '(측정 SHA 없음)'}에서 쟀다`);
    }

    const effectiveStatus = reasons.length > 0 ? 'BLOCKED' : String(suite?.status ?? 'BLOCKED');
    outcome.push({ name, classification: declared, carriesForward, effectiveStatus, reasons, measuredAtSha });
    for (const reason of reasons) problemsFor.set(name, reason);
  }

  /* F8-05 — 이월 표기와 판정 */
  {
    const carried = outcome.filter((suite) => suite.carriesForward);
    const uiCarried = carried.filter((suite) => suite.classification === 'ui-workbench');
    const blocked = outcome.filter((suite) => suite.effectiveStatus === 'BLOCKED');
    const ok = uiCarried.length === 0 && blocked.length === 0;
    add(
      'F8-05',
      '이월 항목 표기·판정 정직성',
      ok,
      ok
        ? `이월 ${carried.length}건(전부 엔진 범위) · 후보 측정 ${outcome.length - carried.length}건`
        : [
            uiCarried.length > 0 ? `UI 이월 ${uiCarried.map((suite) => suite.name).join(', ')}` : '',
            blocked.length > 0 ? `BLOCKED ${blocked.map((suite) => `${suite.name}(${suite.reasons[0]})`).join(' · ')}` : '',
          ]
            .filter(Boolean)
            .join(' | '),
    );
  }

  return { ok: checks.every((check) => check.status !== 'FAIL'), checks, suites: outcome };
}
