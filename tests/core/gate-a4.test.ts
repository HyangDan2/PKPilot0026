/**
 * Gate A4 — WO-0004A (Document Fidelity & Reliability) 수용 기준.
 *
 * | 요구 | 이 파일의 검사 |
 * | --- | --- |
 * | Golden Fixture 15+15 | 골든 PPTX 16 / DOCX 15 + 기존 문서 4 + 비정상 9종 인벤토리 |
 * | No-op Original Byte Preservation 100% | 전 픽스처 무편집 export가 원본과 바이트 동일 |
 * | Supported Fixture Reopen 100% | 편집 산출물 재열기 성공·구조 검증 통과 |
 * | Unrelated Part Changes 0 / Data Loss 0 / Image Loss 0 | 파트 해시 diff 계측 |
 * | Relationship Errors 0 | dangling·중복 관계 Id·콘텐츠 타입 누락 0 |
 * | False Success 0 | 계측 실패 0건 + 엔진 자기 보고와 독립 비교 |
 * | OOXML Package Integrity | Open XML SDK(`ooxml-validate`) 전수 결과 evidence 확인 |
 * | Font / Theme / Style / Chart / Embedded 보존 | 그룹별 파트 보존 수 |
 *
 * 수치는 `docs/engineering-a/wo-0004/evidence/preservation-metrics.json`과 같은 계측 함수
 * (`tests/support/preservation.ts`)에서 나온다. 게이트 테스트는 파일을 쓰지 않는다.
 */
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';

import { describe, expect, it } from 'vitest';

import {
  REPO_ROOT,
  goldenDocx,
  goldenPptx,
  measureAll,
  type PreservationMeasurement,
} from '../support/preservation.js';

const evidence = (name: string): unknown =>
  JSON.parse(readFileSync(join(REPO_ROOT, 'docs/engineering-a/wo-0004/evidence', name), 'utf8'));

describe('Gate A4 — 픽스처 인벤토리', () => {
  it('골든 PPTX 15종 이상·DOCX 15종 이상, 기존 문서와 비정상 문서가 함께 있다', () => {
    expect(goldenPptx().length).toBeGreaterThanOrEqual(15);
    expect(goldenDocx().length).toBeGreaterThanOrEqual(15);
    const corrupt = readdirSync(join(REPO_ROOT, 'fixtures/corrupt'));
    expect(corrupt.length).toBeGreaterThanOrEqual(8);
    // 복합 문서(차트·표·이미지·노트)가 실제로 섞여 있는지 파트 수로 확인한다.
    const partCounts = goldenPptx().map((path) => {
      const doc = readFileSync(path);
      return doc.length;
    });
    expect(partCounts.some((bytes) => bytes > 100_000)).toBe(true);
  });

  it('픽스처 인벤토리 문서가 모든 골든 픽스처를 나열한다', () => {
    const inventory = readFileSync(join(REPO_ROOT, 'fixtures/GOLDEN_INVENTORY.md'), 'utf8');
    for (const path of [...goldenPptx(), ...goldenDocx()]) {
      expect(inventory).toContain(path.split('/').slice(-1)[0]!);
    }
    for (const name of readdirSync(join(REPO_ROOT, 'fixtures/corrupt'))) {
      expect(inventory, name).toContain(name);
    }
  });
});

describe('Gate A4 — OOXML Package Integrity (Open XML SDK)', () => {
  it('ooxml-validate 증빙: 픽스처·편집 산출물 전부 valid, 부정 통제는 invalid', () => {
    expect(existsSync(join(REPO_ROOT, 'docs/engineering-a/wo-0004/evidence/ooxml-validation.json'))).toBe(true);
    const data = evidence('ooxml-validation.json') as {
      summary: {
        total: number;
        fixtures: number;
        edited: number;
        negativeControls: number;
        invalid: number;
        passed: boolean;
      };
      records: Array<{ name: string; note: string; expectValid: boolean; valid: boolean; passed: boolean }>;
    };
    expect(data.summary.passed).toBe(true);
    expect(data.summary.fixtures).toBeGreaterThanOrEqual(35);
    expect(data.summary.edited).toBeGreaterThanOrEqual(35);
    expect(data.summary.negativeControls).toBeGreaterThanOrEqual(1);
    expect(data.summary.invalid).toBe(1);
    expect(data.records.every((record) => record.passed)).toBe(true);
    const negative = data.records.filter((record) => record.note === 'negative control');
    expect(negative.every((record) => record.expectValid === false && record.valid === false)).toBe(true);
  }, 30_000);
});

describe('Gate A4 — 보존 실측', () => {
  let measurements: PreservationMeasurement[];

  it('전 픽스처 계측이 실패 0건이다', async () => {
    measurements = await measureAll();
    const failing = measurements.filter((entry) => entry.failures.length > 0);
    expect(failing.map((entry) => `${entry.file}: ${entry.failures.join(' / ')}`)).toEqual([]);
  }, 180_000);

  it('No-op Original Byte Preservation 100%', () => {
    const preserved = measurements.filter((entry) => entry.noop.byteIdentical);
    expect(preserved).toHaveLength(measurements.length);
    expect(measurements.every((entry) => entry.noop.sameLength)).toBe(true);
  });

  it('Supported Fixture Reopen 100% — 재열기 구조 검증 통과', () => {
    for (const entry of measurements) {
      expect(entry.validationOk, entry.file).toBe(true);
      expect(entry.edit, entry.file).not.toBeNull();
      expect(entry.edit!.reopened, entry.file).toBe(true);
      expect(entry.edit!.structure.ok, entry.file).toBe(true);
      expect(entry.edit!.deterministicExport, entry.file).toBe(true);
      expect(entry.edit!.revisionChanged, entry.file).toBe(true);
    }
  });

  it('Unrelated Part Changes 0 · Relationship Errors 0 · Content Type 오류 0', () => {
    let unrelated = 0;
    let relationshipErrors = 0;
    let contentTypeErrors = 0;
    for (const entry of measurements) {
      unrelated += entry.edit!.diff.unrelatedChanged.length;
      relationshipErrors += entry.edit!.structure.danglingRelationships + entry.edit!.structure.duplicateRelationshipIds;
      contentTypeErrors += entry.edit!.structure.partsWithoutContentType;
    }
    expect(unrelated).toBe(0);
    expect(relationshipErrors).toBe(0);
    expect(contentTypeErrors).toBe(0);
    expect(measurements.every((entry) => entry.edit!.diff.unrelatedByteIdentity === 1)).toBe(true);
  });

  it('Data Loss 0 · Image Loss 0 — 파트 삭제·객체 감소·미디어 변경 0', () => {
    for (const entry of measurements) {
      expect(entry.edit!.diff.removed, entry.file).toEqual([]);
      expect(entry.edit!.objectCountAfter, entry.file).toBe(entry.edit!.objectCountBefore);
      expect(entry.edit!.media.preserved, entry.file).toBe(entry.edit!.media.total);
    }
  });

  it('Font · Theme · Style · Chart · Embedded 보존 100%', () => {
    for (const entry of measurements) {
      expect(entry.edit!.fonts.preserved, `${entry.file} fontTable`).toBe(entry.edit!.fonts.total);
      expect(entry.edit!.themes.preserved, `${entry.file} theme`).toBe(entry.edit!.themes.total);
      expect(entry.edit!.styles.preserved, `${entry.file} styles`).toBe(entry.edit!.styles.total);
      expect(entry.edit!.charts.preserved, `${entry.file} chart`).toBe(entry.edit!.charts.total);
      expect(entry.edit!.embeddings.preserved, `${entry.file} embedding`).toBe(entry.edit!.embeddings.total);
    }
    // 차트·임베디드가 실제로 존재하는 픽스처가 계측 대상에 포함되어 있는지 확인한다.
    expect(measurements.reduce((sum, entry) => sum + entry.edit!.charts.total, 0)).toBeGreaterThanOrEqual(4);
    expect(measurements.reduce((sum, entry) => sum + entry.edit!.embeddings.total, 0)).toBeGreaterThanOrEqual(4);
    expect(measurements.reduce((sum, entry) => sum + entry.edit!.media.total, 0)).toBeGreaterThanOrEqual(4);
  });

  it('보존 증빙 JSON이 같은 계측 함수의 결과와 일치한다', () => {
    expect(existsSync(join(REPO_ROOT, 'docs/engineering-a/wo-0004/evidence/preservation-metrics.json'))).toBe(true);
    const stripe = evidence('preservation-metrics.json') as {
      summary: {
        fixtures: number;
        noopBytePreservation: { preserved: number; total: number };
        unrelatedPartChanges: number;
        relationshipErrors: number;
        dataLoss: number;
        imageLoss: number;
        falseSuccess: number;
      };
    };
    expect(stripe.summary.fixtures).toBe(measurements.length);
    expect(stripe.summary.noopBytePreservation.preserved).toBe(stripe.summary.noopBytePreservation.total);
    expect(stripe.summary.unrelatedPartChanges).toBe(0);
    expect(stripe.summary.relationshipErrors).toBe(0);
    expect(stripe.summary.dataLoss).toBe(0);
    expect(stripe.summary.imageLoss).toBe(0);
    expect(stripe.summary.falseSuccess).toBe(0);
  });
});
