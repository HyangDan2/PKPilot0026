/**
 * RC 후보·설치본 단일 출처 — PO-PKP0026-WO-R10-HOTFIX-A-REV00 의 F5.
 *
 * 감사(CLAUDE-DUET-QA-AUDIT-20261213-001) F5의 실패는 "매니페스트가 가리키는 설치본"과
 * "지금 후보의 CI 설치본"이 다른 것이다(2026-12-11 생성 MSI 3,764,224 B vs 후보 3,801,088 B).
 * 사람이 표를 두 번 옮겨 적는 한 다시 갈라진다. 그래서 **후보에 대한 사실은 이 파일 하나**
 * (`docs/engineering-a/wo-0006/evidence/release-candidate.json`)에만 적고, 매니페스트와
 * PO UAT 인계서의 후보·설치본 절은 여기서 **생성**한다.
 *
 * 이 모듈이 하는 일:
 *  1. 후보 파일을 읽는다(`loadCandidate`).
 *  2. 후보 파일이 스스로 정합적인지 검사한다(`validateCandidate`):
 *     CI run/head SHA, OS·아키텍처, 아티팩트 ID, 설치본 이름·크기·SHA-256, 이전 후보 재사용 금지.
 *  3. 인계서에 넣을 후보 블록을 만든다(`renderCandidateBlock`) — 표를 손으로 옮기지 않는다.
 *
 * 검사 결과는 `{ id, title, status: 'PASS'|'FAIL'|'SKIP', detail }` 배열이다. 매니페스트
 * 검증기(`release-manifest-check.mjs`)의 C10이 매니페스트 안의 후보 블록에 같은 검사를 건다.
 */
import { createHash } from 'node:crypto';

/** 후보 단일 출처 파일 경로(저장소 루트 기준). */
export const CANDIDATE_PATH = 'docs/engineering-a/wo-0006/evidence/release-candidate.json';

/** 요구 설치본 — OS·아키텍처·형식까지 고정한다. 하나라도 없으면 후보가 아니다. */
export const REQUIRED_INSTALLERS = [
  { os: 'windows', arch: 'x64', format: 'msi', label: 'Windows MSI' },
  { os: 'windows', arch: 'x64', format: 'nsis', label: 'Windows NSIS EXE' },
  { os: 'macos', arch: 'arm64', format: 'dmg', label: 'macOS DMG' },
  { os: 'macos', arch: 'arm64', format: 'app', label: 'macOS .app' },
];

/** 후보 지정 상태 — PO가 지정하기 전에는 릴리스 확정이 아니다. */
export const DESIGNATION_STATES = ['DESIGNATED', 'AWAITING_PO'];

const SHA256 = /^[0-9a-f]{64}$/;
const SHA1 = /^[0-9a-f]{40}$/;

function status(ok) {
  return ok ? 'PASS' : 'FAIL';
}

/** 후보 파일의 설치본 목록을 평평한 배열로 만든다. */
export function flattenInstallers(candidate) {
  return Array.isArray(candidate?.installers) ? candidate.installers : [];
}

/** OS별 설치본 집계 — 매니페스트 desktop.packaging의 크기·개수를 여기서 만든다. */
export function installerSummary(candidate) {
  const summary = {};
  for (const installer of flattenInstallers(candidate)) {
    const os = String(installer.os ?? '');
    if (!os) continue;
    summary[os] ??= { count: 0, totalBytes: 0, formats: [] };
    summary[os].count += 1;
    summary[os].totalBytes += Number(installer.bytes ?? 0);
    summary[os].formats.push(String(installer.format ?? ''));
  }
  return summary;
}

/** 이전 후보에 이미 쓰인 설치본 SHA-256 — 같은 digest면 "이전 후보 설치본을 새 후보로 착각"한 것이다. */
function priorInstallerDigests(candidate) {
  const digests = new Map();
  for (const prior of Array.isArray(candidate?.history) ? candidate.history : []) {
    for (const installer of Array.isArray(prior?.installers) ? prior.installers : []) {
      if (typeof installer?.sha256 === 'string') digests.set(installer.sha256, prior.label ?? prior.sourceSha ?? '이전 후보');
    }
  }
  return digests;
}

/**
 * 후보 파일 정합성 검사.
 *
 * @param {any} candidate 후보 파일 내용
 * @param {{ reader?: { text(path: string): string, exists(path: string): boolean } }} [options]
 *   reader를 주면 CI 증빙 스냅샷(설치본 이름·크기·SHA-256의 원본)까지 대조한다.
 * @returns {{ ok: boolean, checks: Array<{ id: string, title: string, status: 'PASS'|'FAIL'|'SKIP', detail: string }> }}
 */
export function validateCandidate(candidate, options = {}) {
  const checks = [];
  const add = (id, title, state, detail) => checks.push({ id, title, status: state, detail });

  if (candidate === null || typeof candidate !== 'object') {
    add('F5-00', '후보 파일을 읽는다', 'FAIL', `${CANDIDATE_PATH} 없음 또는 JSON 파싱 실패`);
    return { ok: false, checks };
  }

  const designation = candidate.designation ?? {};
  const source = candidate.candidate ?? {};
  const ci = candidate.ci ?? {};
  const artifacts = Array.isArray(candidate.artifacts) ? candidate.artifacts : [];
  const installers = flattenInstallers(candidate);
  const sourceSha = String(source.sourceSha ?? '');
  const pinned = SHA1.test(sourceSha);

  /* F5-01 — 후보 SHA·라벨·ref */
  add(
    'F5-01',
    '후보 source SHA·라벨·ref 형식',
    status(pinned && String(source.label ?? '').length > 0 && String(source.sourceRef ?? '').length > 0),
    pinned
      ? `${source.label ?? '(라벨 없음)'} · ${source.sourceRef} @ ${sourceSha}`
      : `source.sourceSha가 40hex가 아니다: ${JSON.stringify(sourceSha)}`,
  );

  /* F5-02 — CI run/head SHA/결론 */
  {
    const headSha = String(ci.headSha ?? '');
    const ok =
      Number.isInteger(ci.runId) &&
      SHA1.test(headSha) &&
      headSha === sourceSha &&
      ci.conclusion === 'success' &&
      String(ci.runUrl ?? '').length > 0;
    add(
      'F5-02',
      'CI run ID·head SHA·결론이 후보와 일치',
      status(ok),
      ok
        ? `run #${ci.runId} · head ${headSha.slice(0, 12)} · ${ci.conclusion}`
        : `run=${JSON.stringify(ci.runId)} · head=${headSha || '없음'} · 결론=${JSON.stringify(ci.conclusion)} · 후보=${sourceSha || '없음'}`,
    );
  }

  /* F5-03 — 필수 설치본 4종(OS·아키텍처·형식) */
  {
    const missing = REQUIRED_INSTALLERS.filter(
      (required) =>
        !installers.some(
          (installer) =>
            installer?.os === required.os && installer?.arch === required.arch && installer?.format === required.format,
        ),
    );
    add(
      'F5-03',
      '필수 설치본 4종(Windows MSI/EXE · macOS DMG/.app)',
      status(missing.length === 0 && installers.length > 0),
      missing.length === 0
        ? `${installers.length}종`
        : `누락: ${missing.map((required) => `${required.label}(${required.os}/${required.arch})`).join(', ')}`,
    );
  }

  /* F5-04 — 설치본 필드 완전성 */
  {
    const problems = [];
    for (const installer of installers) {
      const name = `${installer?.os ?? '?'}/${installer?.format ?? '?'}`;
      if (typeof installer?.filename !== 'string' || installer.filename.length === 0) problems.push(`${name}: filename 없음`);
      if (!Number.isInteger(installer?.bytes) || installer.bytes <= 0) problems.push(`${name}: bytes=${JSON.stringify(installer?.bytes)}`);
      if (!SHA256.test(String(installer?.sha256 ?? ''))) problems.push(`${name}: sha256 형식 위반`);
      if (!Number.isInteger(installer?.artifactId)) problems.push(`${name}: artifactId 없음`);
      if (typeof installer?.artifact !== 'string' || installer.artifact.length === 0) problems.push(`${name}: artifact 이름 없음`);
      if (!Number.isInteger(installer?.evidenceArtifactId)) problems.push(`${name}: evidenceArtifactId 없음`);
    }
    add('F5-04', '설치본 이름·크기·SHA-256·아티팩트 ID', status(problems.length === 0), problems.length === 0 ? `${installers.length}종 완전` : problems.join(' · '));
  }

  /* F5-05 — 설치본이 가리키는 CI 아티팩트가 실제로 있다 */
  {
    const problems = [];
    for (const installer of installers) {
      const artifact = artifacts.find((entry) => entry?.id === installer?.artifactId);
      if (!artifact) {
        problems.push(`${installer?.filename ?? '?'}: 아티팩트 ${installer?.artifactId} 없음`);
        continue;
      }
      if (artifact.name !== installer.artifact) problems.push(`${installer?.filename ?? '?'}: 아티팩트 이름 ${artifact.name} ≠ ${installer.artifact}`);
      if (!SHA256.test(String(String(artifact.digest ?? '').replace(/^sha256:/, '')))) problems.push(`${artifact.name}: digest 형식 위반`);
      if (!Number.isInteger(artifact.sizeBytes) || artifact.sizeBytes <= 0) problems.push(`${artifact.name}: sizeBytes=${JSON.stringify(artifact.sizeBytes)}`);
    }
    add('F5-05', '설치본 ↔ CI 아티팩트 ID·이름·다이제스트', status(problems.length === 0), problems.length === 0 ? `${artifacts.length}개 아티팩트 연결` : problems.join(' · '));
  }

  /* F5-06 — 설치본 크기·SHA-256이 CI 증빙 스냅샷과 같다 (digest 불일치 차단) */
  {
    const reader = options.reader;
    if (!reader) {
      add('F5-06', '설치본 ↔ CI 증빙 스냅샷(크기·SHA-256)', 'SKIP', 'reader 없음 — 스냅샷 대조 생략');
    } else {
      const problems = [];
      const evidenceCache = new Map();
      for (const installer of installers) {
        const evidenceFile = String(installer?.evidenceFile ?? '');
        if (!evidenceFile) {
          problems.push(`${installer?.filename ?? '?'}: evidenceFile 없음`);
          continue;
        }
        if (!evidenceCache.has(evidenceFile)) {
          if (!reader.exists(evidenceFile)) {
            problems.push(`${evidenceFile}: 없음`);
            evidenceCache.set(evidenceFile, null);
          } else {
            try {
              evidenceCache.set(evidenceFile, JSON.parse(reader.text(evidenceFile)));
            } catch {
              problems.push(`${evidenceFile}: JSON 파싱 실패`);
              evidenceCache.set(evidenceFile, null);
            }
          }
        }
        const evidence = evidenceCache.get(evidenceFile);
        if (!evidence) continue;
        const recorded = (Array.isArray(evidence.artifacts) ? evidence.artifacts : []).find((entry) =>
          String(entry?.path ?? '').replaceAll('\\', '/').endsWith(String(installer.filename)),
        );
        if (!recorded) {
          problems.push(`${installer.filename}: 증빙에 없음`);
          continue;
        }
        if (recorded.bytes !== installer.bytes) problems.push(`${installer.filename}: 크기 ${recorded.bytes} ≠ ${installer.bytes}`);
        if (recorded.sha256 !== installer.sha256) problems.push(`${installer.filename}: SHA-256 ${String(recorded.sha256).slice(0, 12)}… ≠ ${String(installer.sha256).slice(0, 12)}…`);
      }
      add('F5-06', '설치본 ↔ CI 증빙 스냅샷(크기·SHA-256)', status(problems.length === 0), problems.length === 0 ? `${installers.length}종 일치` : problems.join(' · '));
    }
  }

  /* F5-07 — OS별 합계가 기록과 같다 */
  {
    const summary = installerSummary(candidate);
    const recorded = candidate.installerSummary ?? {};
    const problems = [];
    for (const [os, computed] of Object.entries(summary)) {
      const stated = recorded[os];
      if (!stated) {
        problems.push(`${os}: installerSummary 없음`);
        continue;
      }
      if (stated.count !== computed.count) problems.push(`${os}: 개수 ${stated.count} ≠ ${computed.count}`);
      if (stated.totalBytes !== computed.totalBytes) problems.push(`${os}: 합계 ${stated.totalBytes} ≠ ${computed.totalBytes}`);
    }
    add('F5-07', 'OS별 설치본 개수·총 바이트', status(problems.length === 0 && Object.keys(summary).length > 0), problems.length === 0 ? JSON.stringify(summary) : problems.join(' · '));
  }

  /* F5-08 — 이전 후보 재사용 금지 */
  {
    const priorShas = new Set((Array.isArray(candidate.history) ? candidate.history : []).map((entry) => String(entry?.sourceSha ?? '')));
    const priorDigests = priorInstallerDigests(candidate);
    const problems = [];
    if (pinned && priorShas.has(sourceSha)) problems.push(`후보 SHA ${sourceSha.slice(0, 12)}가 이전 후보와 같다`);
    for (const installer of installers) {
      const prior = priorDigests.get(installer?.sha256);
      if (prior) problems.push(`${installer?.filename ?? '?'}: 이전 후보(${prior})의 설치본과 SHA-256이 같다`);
    }
    add(
      'F5-08',
      '이전 후보·이전 설치본 재사용 금지',
      status(problems.length === 0),
      problems.length === 0 ? `이전 후보 ${Array.isArray(candidate.history) ? candidate.history.length : 0}건과 겹침 없음` : problems.join(' · '),
    );
  }

  /* F5-09 — PO 지정 상태 */
  {
    const state = String(designation.state ?? '');
    const ok =
      DESIGNATION_STATES.includes(state) &&
      (state === 'AWAITING_PO'
        ? designation.designatedBy === null || designation.designatedBy === undefined
        : String(designation.designatedBy ?? '').length > 0 && String(designation.designatedAt ?? '').length > 0);
    add('F5-09', 'PO 후보 지정 상태(DESIGNATED | AWAITING_PO)', status(ok), `${state || '(없음)'}${state === 'AWAITING_PO' ? ' — PO 지정 전이므로 릴리스 확정이 아니다' : ''}`);
  }

  return { ok: checks.every((check) => check.status !== 'FAIL'), checks };
}

/**
 * PO UAT 인계서의 후보·설치본 블록을 만든다. 인계서에는 이 블록만 생성기가 쓰고,
 * 표의 숫자를 사람이 옮겨 적지 않는다(F5).
 *
 * @param {any} candidate 후보 파일 내용
 * @param {{ releaseReady?: boolean, blockers?: Array<{ gate: string, verdict: string }>, pageUrl?: string }} [extra]
 */
export function renderCandidateBlock(candidate, extra = {}) {
  const source = candidate.candidate ?? {};
  const ci = candidate.ci ?? {};
  const designation = candidate.designation ?? {};
  const installers = flattenInstallers(candidate);
  const artifacts = Array.isArray(candidate.artifacts) ? candidate.artifacts : [];
  const history = Array.isArray(candidate.history) ? candidate.history : [];
  const releaseReady = extra.releaseReady === true;
  const blockers = Array.isArray(extra.blockers) ? extra.blockers : [];
  const lines = [];

  lines.push('- 후보: **' + String(source.label ?? '?') + '** · `' + String(source.sourceSha ?? '') + '` (`' + String(source.sourceRef ?? 'beta') + '`' + (source.productTreeSha && source.productTreeSha !== source.sourceSha ? ` · 제품 트리 \`${source.productTreeSha}\`` : '') + ')');
  lines.push(
    '- PO 지정: ' +
      (designation.state === 'DESIGNATED'
        ? `**지정됨** — ${designation.designatedBy} · ${designation.designatedAt}`
        : `**대기(AWAITING_PO)** — ${String(designation.note ?? 'PO가 A·B 통합 후 제품 RC SHA를 지정한다.')}`),
  );
  lines.push(
    `- 지정 설치본: [${String(ci.workflow ?? 'Desktop (Tauri)')} run #${String(ci.runId ?? '?')}](${String(ci.runUrl ?? '')}) — head \`${String(ci.headSha ?? '').slice(0, 12)}\`, 결론 ${String(ci.conclusion ?? '?')} (${String(ci.createdAt ?? '?')}–${String(ci.completedAt ?? '?')} UTC)`,
  );
  lines.push(
    `- 릴리스 상태: **${releaseReady ? 'READY' : 'HOLD'} — \`releaseReady: ${releaseReady}\`** (\`docs/release/RELEASE_MANIFEST.json\`)` +
      (blockers.length > 0 ? ` · 차단: ${blockers.map((blocker) => `${blocker.gate}=${blocker.verdict}`).join(' · ')}` : ''),
  );
  lines.push('');
  lines.push('### 2.1 설치본 (이 후보의 CI 산출물)');
  lines.push('');
  lines.push('| # | 설치본 | OS / 아키텍처 | 형식 | 크기 (bytes) | SHA-256 | CI 아티팩트 |');
  lines.push('| --- | --- | --- | --- | ---: | --- | --- |');
  installers.forEach((installer, index) => {
    lines.push(
      `| ${index + 1} | \`${installer.filename}\` | ${installer.os} ${installer.arch} | ${installer.format} | ${installer.bytes} | \`${installer.sha256}\` | ${installer.artifact} ${installer.artifactId} |`,
    );
  });
  lines.push('');
  lines.push('재빌드·다른 SHA 아티팩트로 대체하지 않는다. 위 설치본이 이 후보의 설치본이다.');
  lines.push('');
  lines.push('### 2.2 CI 아티팩트 (다운로드 단위)');
  lines.push('');
  lines.push('| 아티팩트 | ID | 크기 (bytes) | SHA-256 (아카이브) |');
  lines.push('| --- | ---: | ---: | --- |');
  for (const artifact of artifacts) {
    lines.push(`| \`${artifact.name}\` | ${artifact.id} | ${artifact.sizeBytes} | \`${String(artifact.digest ?? '').replace(/^sha256:/, '')}\` |`);
  }
  lines.push('');
  const evidence = Array.isArray(candidate.evidenceSnapshots) ? candidate.evidenceSnapshots : [];
  if (evidence.length > 0) {
    lines.push('### 2.3 이 후보의 CI 증빙 스냅샷');
    lines.push('');
    lines.push('| 아티팩트 | ID | 스냅샷 경로 | SHA-256 (아카이브) |');
    lines.push('| --- | ---: | --- | --- |');
    for (const snapshot of evidence) {
      lines.push(`| \`${snapshot.artifact}\` | ${snapshot.artifactId} | \`${snapshot.path}\` | \`${String(snapshot.digest ?? '').replace(/^sha256:/, '')}\` |`);
    }
    lines.push('');
  }
  if (history.length > 0) {
    lines.push('### 2.4 이전 후보 (역사 — 새 증빙으로 쓰지 않는다)');
    lines.push('');
    lines.push('| 후보 | 커밋 | 대체 시점 | 사유 |');
    lines.push('| --- | --- | --- | --- |');
    for (const prior of history) {
      lines.push(`| ${prior.label} | \`${prior.sourceSha}\` | ${prior.supersededAt ?? '—'} | ${String(prior.reason ?? '—')} |`);
    }
    lines.push('');
  }
  if (extra.pageUrl) {
    lines.push(`- 정적 워크벤치: ${extra.pageUrl}`);
    lines.push('');
  }
  return lines.join('\n');
}

/** 설치본 요약의 SHA-256(세트 지문) — 표 전체가 같은지 싸게 비교할 때 쓴다. */
export function installerSetDigest(candidate) {
  const rows = flattenInstallers(candidate)
    .map((installer) => `${installer.os}/${installer.arch}/${installer.format}/${installer.filename}/${installer.bytes}/${installer.sha256}`)
    .sort();
  return createHash('sha256').update(rows.join('\n')).digest('hex');
}
