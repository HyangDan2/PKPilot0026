/**
 * 자원 한도 — 손상·악성 패키지가 엔진을 멈추지 않게 하는 1차 방어선.
 *
 * WO-0004A A407(Archive Entry / XML 자원 한도)의 계약측 구현이며, WO-0000A에서도
 * 열기 경로에 이미 적용한다. 위반은 `LIMIT_EXCEEDED`로 돌려주고 문서는 건드리지 않는다.
 */

import { DEFAULT_EXECUTION_LIMITS, type ExecutionLimits } from '@pkpilot0026/contracts';

export interface LimitViolation {
  limit: keyof ExecutionLimits;
  observed: number;
  allowed: number;
  message: string;
}

export interface PackageSizeSample {
  partCount: number;
  totalBytes: number;
  largestPart?: { partName: string; bytes: number };
}

export function checkPackageLimits(
  sample: PackageSizeSample,
  limits: ExecutionLimits = DEFAULT_EXECUTION_LIMITS,
): LimitViolation[] {
  const violations: LimitViolation[] = [];
  if (sample.partCount > limits.maxParts) {
    violations.push({
      limit: 'maxParts',
      observed: sample.partCount,
      allowed: limits.maxParts,
      message: `패키지 파트 수 ${sample.partCount} > ${limits.maxParts}`,
    });
  }
  if (sample.totalBytes > limits.maxTotalBytes) {
    violations.push({
      limit: 'maxTotalBytes',
      observed: sample.totalBytes,
      allowed: limits.maxTotalBytes,
      message: `압축 해제 총량 ${sample.totalBytes} > ${limits.maxTotalBytes}`,
    });
  }
  const largest = sample.largestPart;
  if (largest && largest.bytes > limits.maxPartBytes) {
    violations.push({
      limit: 'maxPartBytes',
      observed: largest.bytes,
      allowed: limits.maxPartBytes,
      message: `파트 ${largest.partName} ${largest.bytes} bytes > ${limits.maxPartBytes}`,
    });
  }
  return violations;
}

/** ZIP 엔트리 이름이 안전한가 — 절대경로·상위 탈출·역슬래시·NUL을 거부한다. */
export function isSafePartName(name: string): boolean {
  if (name.length === 0) return false;
  if (name.startsWith('/') || name.startsWith('\\')) return false;
  if (name.includes('\0')) return false;
  if (name.includes('\\')) return false;
  if (/^[A-Za-z]:/.test(name)) return false;
  const segments = name.split('/');
  if (segments.some((segment) => segment === '..' || segment === '.')) return false;
  return true;
}
