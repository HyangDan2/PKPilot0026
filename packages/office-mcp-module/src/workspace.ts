/**
 * R2.0 Office MCP Module — 허용 workspace 경로 경계.
 *
 * host가 모듈 생성 시 명시적으로 등록한 workspace 루트 안의 **상대 경로**만 해석한다.
 *  - 절대 경로 · `..` 상위 탐색 · 빈 세그먼트 · 백슬래시 · NUL → `PATH_OUTSIDE_WORKSPACE`
 *  - 경로의 어느 구성요소라도 심볼릭 링크 → `PATH_OUTSIDE_WORKSPACE` (루트 밖 탈출 차단)
 *  - 등록되지 않은 workspace id · 사용할 수 없는 루트 → `WORKSPACE_NOT_FOUND`
 *
 * `realpath(root)`로 루트를 정규화한 뒤 같은 문자열 접두를 쓰므로 대소문자·링크 별칭으로
 * 루트를 벗어날 수 없다.
 */

import { lstat, realpath, stat } from 'node:fs/promises';
import { isAbsolute, join, relative, resolve } from 'node:path';

import { OfficeModuleError } from './errors.js';
import type { OfficeWorkspaceDefinition } from './types.js';

const WORKSPACE_ID_PATTERN = /^[a-z0-9][a-z0-9_-]{0,31}$/;

export interface ResolvedWorkspaceTarget {
  readonly workspaceId: string;
  /** realpath로 정규화된 workspace 루트(절대 경로). */
  readonly root: string;
  /** `/`로 구분된 정규화 상대 경로. */
  readonly relativePath: string;
  /** 실제 대상 절대 경로(루트 안). */
  readonly absolutePath: string;
  /** 대상 파일이 이미 존재하는가. */
  readonly exists: boolean;
}

function isErrno(error: unknown, code: string): boolean {
  return (error as NodeJS.ErrnoException | undefined)?.code === code;
}

export class OfficeWorkspaceRegistry {
  private readonly definitions = new Map<string, string>();

  constructor(workspaces: readonly OfficeWorkspaceDefinition[]) {
    for (const workspace of workspaces) {
      if (!workspace || typeof workspace.id !== 'string' || !WORKSPACE_ID_PATTERN.test(workspace.id)) {
        throw new Error(`Invalid workspace id: ${String(workspace?.id)} (pattern ${WORKSPACE_ID_PATTERN.source})`);
      }
      if (this.definitions.has(workspace.id)) throw new Error(`Duplicate workspace id: ${workspace.id}`);
      if (typeof workspace.root !== 'string' || workspace.root.length === 0 || workspace.root.includes('\0')) {
        throw new Error(`Workspace "${workspace.id}" root must be a non-empty absolute path`);
      }
      if (!isAbsolute(workspace.root)) {
        throw new Error(`Workspace "${workspace.id}" root must be absolute: ${workspace.root}`);
      }
      this.definitions.set(workspace.id, resolve(workspace.root));
    }
  }

  /** 등록된 workspace id 목록(정렬). */
  ids(): string[] {
    return [...this.definitions.keys()].sort();
  }

  private outside(workspaceId: string, path: unknown, reason: string, detail?: string): never {
    throw new OfficeModuleError(
      'PATH_OUTSIDE_WORKSPACE',
      `Path is not allowed in workspace "${workspaceId}" (${reason}${detail ? `: ${detail}` : ''})`,
      { workspaceId, reason, ...(detail ? { path: String(path) } : {}) },
    );
  }

  private normalizeRelative(workspaceId: string, rawPath: unknown): { relativePath: string; segments: string[] } {
    if (typeof rawPath !== 'string' || rawPath.length === 0) {
      throw new OfficeModuleError('INVALID_REQUEST', 'path must be a non-empty string', { field: 'path' });
    }
    if (rawPath.length > 1024) {
      throw new OfficeModuleError('INVALID_REQUEST', 'path is too long (max 1024)', { field: 'path' });
    }
    if (rawPath.includes('\0')) this.outside(workspaceId, rawPath, 'nul-byte');
    if (rawPath.includes('\\')) this.outside(workspaceId, rawPath, 'backslash');
    if (isAbsolute(rawPath) || rawPath.startsWith('/')) this.outside(workspaceId, rawPath, 'absolute-path');
    const segments = rawPath.split('/');
    for (const segment of segments) {
      if (segment === '' ) this.outside(workspaceId, rawPath, 'empty-segment');
      if (segment === '.' || segment === '..') this.outside(workspaceId, rawPath, 'parent-traversal');
      if (/^[A-Za-z]:$/.test(segment)) this.outside(workspaceId, rawPath, 'drive-letter');
    }
    return { relativePath: segments.join('/'), segments };
  }

  /**
   * workspace 안의 상대 경로를 해석한다. 대상은 존재할 수도(파일) 새로 만들 수도 있다.
   * 루트·중간 구성요소는 심볼릭 링크를 허용하지 않는다.
   */
  async resolve(workspaceId: string, rawPath: unknown): Promise<ResolvedWorkspaceTarget> {
    if (typeof workspaceId !== 'string' || !this.definitions.has(workspaceId)) {
      throw new OfficeModuleError('WORKSPACE_NOT_FOUND', `Workspace "${String(workspaceId)}" is not registered in this Office module`, {
        workspaceId: String(workspaceId),
        reason: 'not-registered',
      });
    }
    const configuredRoot = this.definitions.get(workspaceId)!;

    let root: string;
    try {
      root = await realpath(configuredRoot);
      const info = await stat(root);
      if (!info.isDirectory()) throw new Error('not a directory');
    } catch {
      throw new OfficeModuleError('WORKSPACE_NOT_FOUND', `Workspace "${workspaceId}" root is unavailable`, {
        workspaceId,
        reason: 'root-unavailable',
      });
    }

    const { relativePath, segments } = this.normalizeRelative(workspaceId, rawPath);

    let cursor = root;
    let exists = false;
    for (let index = 0; index < segments.length; index += 1) {
      cursor = join(cursor, segments[index]!);
      const isLast = index === segments.length - 1;
      let info;
      try {
        info = await lstat(cursor);
      } catch (error) {
        if (isErrno(error, 'ENOENT')) {
          // 없는 구성요소 — 새 파일 생성 경로에서는 만들 수 있다. 남은 세그먼트를 이어 붙이고
          // 마지막까지 존재하지 않는 상태로 끝낸다.
          for (let rest = index + 1; rest < segments.length; rest += 1) {
            cursor = join(cursor, segments[rest]!);
          }
          break;
        }
        if (isErrno(error, 'ENOTDIR')) {
          throw new OfficeModuleError('INVALID_REQUEST', `Path component is not a directory: ${relativePath}`, {
            field: 'path',
            reason: 'parent-not-directory',
          });
        }
        throw error;
      }
      if (info.isSymbolicLink()) this.outside(workspaceId, rawPath, 'symlink-not-allowed', relativePath);
      if (!isLast) {
        if (!info.isDirectory()) {
          throw new OfficeModuleError('INVALID_REQUEST', `Path component is not a directory: ${relativePath}`, {
            field: 'path',
            reason: 'parent-not-directory',
          });
        }
        continue;
      }
      if (!info.isFile()) {
        throw new OfficeModuleError('INVALID_REQUEST', `Target exists but is not a regular file: ${relativePath}`, {
          field: 'path',
          reason: 'not-a-regular-file',
        });
      }
      exists = true;
    }

    // 접두 검증 — 루트 안인지 문자열로 다시 확인한다.
    const inside = relative(root, cursor);
    if (inside === '' || inside.startsWith('..') || isAbsolute(inside)) {
      this.outside(workspaceId, rawPath, 'escaped-root', relativePath);
    }

    return { workspaceId, root, relativePath, absolutePath: cursor, exists };
  }
}

/** 파일 참조 문자열 — `office://<workspaceId>/<relativePath>`. */
export function fileRefFor(workspaceId: string, relativePath: string): string {
  return `office://${workspaceId}/${relativePath}`;
}
