/**
 * 데스크톱 GUI(WebView) 실행 증빙 검증 — PO-PKP0026-WO-R10-HOTFIX-A-REV00 의 F6.
 *
 * 감사 F6의 실패는 생성기(`build-release-docs.ts`)가 `desktop-gui.json`의 **존재 여부**만으로
 * `guiExecution=RUN`과 `releaseReady`를 정했고, `gate-a6` 테스트가 RUN이면 G10=PASS를
 * 기대했던 것이다. 빈 파일 하나로 릴리스 가능 상태가 될 수 있었다.
 *
 * 그래서 이 모듈은 파일 존재를 RUN/PASS로 승격하지 않는다. 내용을 읽어
 *  1. 스키마(필수 필드·타입),
 *  2. 후보 RC SHA(낡은 SHA 차단),
 *  3. 설치본 이름·SHA-256(틀린 해시 차단),
 *  4. 실행 플랫폼(OS·아키텍처),
 *  5. 시나리오별 판정(필수 시나리오 누락 차단),
 *  6. 실제 증거 파일(경로 존재·비어 있지 않음)
 * 를 확인하고 판정을 돌려준다.
 *
 * 판정:
 *  - `NOT_RUN`  증빙 파일이 없다 → G10은 PASS가 될 수 없다.
 *  - `BLOCKED`  파일은 있는데 검증할 수 없다(빈 파일·스키마 위반·낡은 SHA·틀린 해시·시나리오 누락·증거 없음).
 *  - `FAIL`     실기에서 실패한 시나리오가 있다 → FAIL을 그대로 보존한다(PASS로 올리지 않는다).
 *  - `PASS`     필수 시나리오 전부가 이 후보의 설치본·플랫폼에서 입증됐다.
 *
 * 증빙 파일 형식(권장):
 * ```json
 * {
 *   "schemaVersion": 1,
 *   "candidateSha": "…40hex…",
 *   "installer": { "filename": "HD2Lab Office_1.0.0_x64_en-US.msi", "sha256": "…64hex…" },
 *   "platform": { "os": "windows", "version": "11 23H2", "arch": "x64", "webview": "WebView2 1xx" },
 *   "executedAt": "2026-12-14T05:00:00Z",
 *   "executedBy": "PO (Windows x64 실기)",
 *   "scenarios": [ { "id": "3-1", "verdict": "PASS", "evidence": ["docs/…/shot-3-1.png"], "note": "" } ],
 *   "metrics": { "coldStartSeconds": 1.8, "idleRamMb": 96 }
 * }
 * ```
 * 여러 OS를 한 파일로 낼 때는 `{ "schemaVersion": 1, "runs": [ …위 객체… ] }`를 쓴다.
 *
 * F6 재검증(PO-PKP0026-WO-R10-HOTFIX-A-RC4-G10-REV00): 이전에는 run 하나만 PASS여도(Windows만,
 * macOS만, Windows 2건) 전역 PASS가 됐다. 출시 대상은 **Windows x64와 macOS arm64 둘 다**이고,
 * 한쪽 누락·동일 OS 중복은 전역 PASS가 아니다. OS별 판정은 `targets`에 따로 남긴다.
 */

/** GUI 증빙 파일 기본 경로(저장소 루트 기준). */
export const GUI_EVIDENCE_PATH = 'docs/engineering-b/wo-0005/evidence/desktop-gui.json';

/** 이 후보가 입증해야 하는 시나리오 — PO UAT 인계서 §3~§5와 1:1이다. */
export const REQUIRED_SCENARIOS = ['3-1', '3-2', '3-3', '3-4', '3-5', '3-6', '4-a', '4-b', '4-c', '5'];

/**
 * 출시 대상 실행 환경 — **둘 다** 실기에서 입증되어야 전역 PASS다.
 * 하나만 있거나 같은 OS가 두 번 오면 전역 PASS가 되지 않는다(F6 재검증).
 */
export const REQUIRED_TARGETS = [
  { os: 'windows', arch: 'x64' },
  { os: 'macos', arch: 'arm64' },
];

/** 실행 1건의 출시 대상 키 — `windows/x64`, `macos/arm64`. */
export function targetKeyOf(run) {
  return `${String(run?.platform?.os ?? '?')}/${String(run?.platform?.arch ?? '?')}`;
}

export const SCENARIO_VERDICTS = ['PASS', 'FAIL', 'NOT_RUN', 'BLOCKED'];

const SHA256 = /^[0-9a-f]{64}$/;
const SHA1 = /^[0-9a-f]{40}$/;
const PLATFORMS = ['windows', 'macos'];

function emptyResult(state, problems) {
  return { state, problems, present: state !== 'NOT_RUN', scenarios: {}, summary: {} };
}

function schemaProblems(run) {
  const problems = [];
  if (!Number.isInteger(run?.schemaVersion) || run.schemaVersion < 1) problems.push('GU-SCHEMA: schemaVersion 없음/정수 아님');
  if (!SHA1.test(String(run?.candidateSha ?? ''))) problems.push('GU-SCHEMA: candidateSha가 40hex가 아니다');
  if (typeof run?.installer?.filename !== 'string' || run.installer.filename.length === 0) problems.push('GU-SCHEMA: installer.filename 없음');
  if (!SHA256.test(String(run?.installer?.sha256 ?? ''))) problems.push('GU-SCHEMA: installer.sha256이 64hex가 아니다');
  if (!PLATFORMS.includes(String(run?.platform?.os ?? ''))) problems.push('GU-SCHEMA: platform.os는 windows|macos');
  if (typeof run?.platform?.arch !== 'string' || run.platform.arch.length === 0) problems.push('GU-SCHEMA: platform.arch 없음');
  if (typeof run?.executedAt !== 'string' || run.executedAt.length === 0) problems.push('GU-SCHEMA: executedAt 없음');
  if (typeof run?.executedBy !== 'string' || run.executedBy.length === 0) problems.push('GU-SCHEMA: executedBy 없음(누가 실행했는지)');
  if (!Array.isArray(run?.scenarios)) problems.push('GU-SCHEMA: scenarios 배열 없음');
  return problems;
}

/**
 * 한 실행(run)을 검증한다.
 *
 * @param {{ run: any, candidate: any, reader: { exists(path: string): boolean, size?(path: string): number } }} input
 */
export function validateGuiRun({ run, candidate, reader }) {
  const problems = [];
  problems.push(...schemaProblems(run));
  if (problems.length > 0) return { state: 'BLOCKED', problems, scenarios: {} };

  const candidateSha = String(candidate?.candidate?.sourceSha ?? '');
  const platform = String(run.platform.os);
  const arch = String(run.platform.arch);

  /* 1. 후보 SHA — 낡은 증빙은 다른 후보의 실행 기록이다 */
  if (candidateSha && run.candidateSha !== candidateSha) {
    problems.push(`GU-STALE-SHA: 증빙 ${String(run.candidateSha).slice(0, 12)} ≠ 후보 ${candidateSha.slice(0, 12)}`);
  }

  /* 2. 설치본 — 이 후보가 배포하는 그 설치본에서 실행했는가 */
  const installer = (Array.isArray(candidate?.installers) ? candidate.installers : []).find(
    (entry) => entry?.os === platform && entry?.filename === run.installer.filename,
  );
  if (!installer) {
    problems.push(`GU-WRONG-INSTALLER: ${platform} 후보 설치본에 ${run.installer.filename}이 없다`);
  } else if (installer.sha256 !== run.installer.sha256) {
    problems.push(`GU-WRONG-HASH: ${run.installer.filename} SHA-256 ${String(run.installer.sha256).slice(0, 12)}… ≠ 후보 ${String(installer.sha256).slice(0, 12)}…`);
  } else if (installer.arch !== arch) {
    problems.push(`GU-WRONG-ARCH: 설치본 ${installer.arch} ≠ 실행 ${arch}`);
  }

  /* 3. 플랫폼 — 실기 Windows/macOS GUI 세션이어야 한다 */
  if (!/gui/i.test(String(run.platform.session ?? 'gui'))) {
    problems.push(`GU-WRONG-PLATFORM: GUI 세션이 아니다(${String(run.platform.session)})`);
  }

  /* 4. 시나리오 — 필수 전부, 판정 enum, 실제 증거 */
  const seen = new Map();
  for (const scenario of run.scenarios) {
    const id = String(scenario?.id ?? '');
    if (!id) {
      problems.push('GU-SCENARIO-ID: id 없는 시나리오');
      continue;
    }
    if (seen.has(id)) problems.push(`GU-SCENARIO-DUP: ${id} 중복`);
    seen.set(id, scenario);
    if (!SCENARIO_VERDICTS.includes(String(scenario?.verdict ?? ''))) {
      problems.push(`GU-SCENARIO-VERDICT: ${id} 판정 ${JSON.stringify(scenario?.verdict)}`);
    }
  }
  const missing = REQUIRED_SCENARIOS.filter((id) => !seen.has(id));
  if (missing.length > 0) problems.push(`GU-SCENARIO-MISSING: ${missing.join(', ')}`);

  for (const id of REQUIRED_SCENARIOS) {
    const scenario = seen.get(id);
    if (!scenario) continue;
    if (scenario.verdict !== 'PASS' && scenario.verdict !== 'FAIL') continue;
    const evidence = Array.isArray(scenario.evidence) ? scenario.evidence.filter((path) => typeof path === 'string' && path.length > 0) : [];
    if (evidence.length === 0) {
      problems.push(`GU-EVIDENCE-MISSING: ${id} 증거 경로 없음`);
      continue;
    }
    for (const path of evidence) {
      if (!reader.exists(path)) {
        problems.push(`GU-EVIDENCE-MISSING: ${id} 증거 ${path} 없음`);
        continue;
      }
      const size = typeof reader.size === 'function' ? reader.size(path) : 1;
      if (!(size > 0)) problems.push(`GU-EVIDENCE-EMPTY: ${id} 증거 ${path}가 비었다`);
    }
  }

  /* 5. 판정 — 실기 FAIL은 보존, 검증 불가는 BLOCKED, 전부 입증되면 PASS */
  const verdicts = REQUIRED_SCENARIOS.map((id) => String(seen.get(id)?.verdict ?? ''));
  const scenarios = Object.fromEntries(REQUIRED_SCENARIOS.map((id) => [id, String(seen.get(id)?.verdict ?? 'MISSING')]));
  if (problems.length > 0) return { state: 'BLOCKED', problems, scenarios };
  if (verdicts.includes('FAIL')) return { state: 'FAIL', problems: [], scenarios };
  if (verdicts.some((verdict) => verdict !== 'PASS')) {
    return { state: 'BLOCKED', problems: REQUIRED_SCENARIOS.filter((id) => scenarios[id] !== 'PASS').map((id) => `GU-NOT-PROVEN: ${id} ${scenarios[id]}`), scenarios };
  }
  return { state: 'PASS', problems: [], scenarios };
}

/**
 * GUI 증빙 파일 전체 검증.
 *
 * @param {{ reader: { exists(path: string): boolean, text(path: string): string, size?(path: string): number },
 *           candidate: any, filePath?: string }} input
 */
export function validateGuiEvidence({ reader, candidate, filePath = GUI_EVIDENCE_PATH }) {
  if (!reader.exists(filePath)) return { ...emptyResult('NOT_RUN', []), filePath };

  let text;
  try {
    text = reader.text(filePath);
  } catch (error) {
    return { ...emptyResult('BLOCKED', [`GU-READ: ${String(error?.message ?? error)}`]), filePath };
  }
  if (typeof text !== 'string' || text.trim().length === 0) {
    return { ...emptyResult('BLOCKED', ['GU-EMPTY: desktop-gui.json이 비었다 — 존재만으로 RUN이 되지 않는다']), filePath };
  }

  let parsed;
  try {
    parsed = JSON.parse(text);
  } catch (error) {
    return { ...emptyResult('BLOCKED', [`GU-JSON: JSON 파싱 실패 — ${String(error?.message ?? error)}`]), filePath };
  }

  const runs = Array.isArray(parsed?.runs) ? parsed.runs : [parsed];
  if (runs.length === 0) return { ...emptyResult('BLOCKED', ['GU-SCHEMA: runs 배열이 비었다']), filePath };

  const results = runs.map((run) => validateGuiRun({ run, candidate, reader }));
  const platforms = runs.map((run) => String(run?.platform?.os ?? '?'));
  const blocking = [];

  /* 1. 출시 대상별 판정 — Windows x64와 macOS arm64를 **각각** 센다. */
  const targets = {};
  for (const required of REQUIRED_TARGETS) {
    const key = `${required.os}/${required.arch}`;
    const members = runs.map((run, index) => ({ run, index })).filter(({ run }) => targetKeyOf(run) === key);
    if (members.length === 0) {
      targets[key] = {
        os: required.os,
        arch: required.arch,
        state: 'MISSING',
        runs: 0,
        scenarios: {},
        problems: [`GU-TARGET-MISSING: ${key} 실기 증빙 없음 — 출시 대상 두 OS를 각각 입증해야 전역 PASS다`],
      };
    } else if (members.length > 1) {
      targets[key] = {
        os: required.os,
        arch: required.arch,
        state: 'DUPLICATE',
        runs: members.length,
        scenarios: {},
        problems: [`GU-TARGET-DUP: ${key} 실행 ${members.length}건 — 동일 OS 중복 제출은 어느 것이 판정인지 확정되지 않아 PASS가 아니다`],
      };
    } else {
      const result = results[members[0].index];
      targets[key] = {
        os: required.os,
        arch: required.arch,
        state: result.state,
        runs: 1,
        scenarios: result.scenarios,
        problems: result.problems,
      };
    }
    if (targets[key].state !== 'PASS' && targets[key].state !== 'FAIL') blocking.push(...targets[key].problems);
  }

  /* 2. 출시 대상이 아닌 실행 — PASS 계산에 넣지 않는다. */
  const unexpected = [...new Set(runs.map(targetKeyOf).filter((key) => !REQUIRED_TARGETS.some((required) => `${required.os}/${required.arch}` === key)))];
  for (const key of unexpected) blocking.push(`GU-TARGET-UNEXPECTED: ${key} 실행은 출시 대상(${REQUIRED_TARGETS.map((required) => `${required.os}/${required.arch}`).join(', ')})이 아니다`);

  /* 3. 시나리오 집계 — 한 OS의 PASS가 다른 OS의 FAIL/누락을 덮지 않는다(최악값 보존). */
  const complete = REQUIRED_TARGETS.every((required) => targets[`${required.os}/${required.arch}`].runs === 1);
  const scenarios = {};
  for (const id of REQUIRED_SCENARIOS) {
    const verdicts = results.map((result) => String(result.scenarios?.[id] ?? 'MISSING'));
    if (verdicts.includes('FAIL')) scenarios[id] = 'FAIL';
    else if (complete && verdicts.length === results.length && verdicts.every((verdict) => verdict === 'PASS')) scenarios[id] = 'PASS';
    else if (verdicts.some((verdict) => verdict === 'MISSING')) scenarios[id] = 'MISSING';
    else scenarios[id] = 'BLOCKED';
  }

  const targetStates = REQUIRED_TARGETS.map((required) => targets[`${required.os}/${required.arch}`].state);
  const problems = [...new Set([...blocking, ...results.flatMap((result) => (result.state === 'FAIL' ? [] : result.problems))])];

  let state;
  if (targetStates.includes('FAIL')) state = 'FAIL';
  else if (targetStates.every((value) => value === 'PASS') && unexpected.length === 0) state = 'PASS';
  else state = 'BLOCKED';

  return {
    state,
    /* 실기 FAIL은 보존하되, PASS로 승격하지 않는다는 판단은 targets/problems에 그대로 남긴다. */
    problems: state === 'FAIL' ? [] : problems,
    present: true,
    filePath,
    platforms,
    targets,
    runs: results.length,
    scenarios,
    summary: {
      platforms,
      runs: results.length,
      targets: Object.fromEntries(REQUIRED_TARGETS.map((required) => [`${required.os}/${required.arch}`, targets[`${required.os}/${required.arch}`].state])),
      proven: Object.values(scenarios).filter((verdict) => verdict === 'PASS').length,
    },
  };
}

/** GUI 판정 → 매니페스트 `desktop.guiExecution` 값. */
export function guiExecutionOf(state) {
  return state === 'PASS' ? 'RUN' : state;
}

/** GUI 판정 → G10 게이트 판정. 증빙이 없거나 검증 불가면 PENDING_B(다른 사람 실기 대기)다. */
export function g10VerdictOf(state) {
  if (state === 'PASS') return 'PASS';
  if (state === 'FAIL') return 'FAIL';
  return 'PENDING_B';
}
