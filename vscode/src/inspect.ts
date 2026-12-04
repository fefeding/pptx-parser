// Host-side glue for the "Inspect PPTX" commands.
//
// Exposes parser APIs that were previously library-only:
//   * pptxToFiles  → OOXML package parts (XML/rels text, binaries summarised by size + hash)
//   * pptxToStandard → semantic JSON for diagnostics / diffing
//
// Both run in the extension host (the host already owns the latest bytes, including unsaved edits).
// Binary payloads are never concatenated into the report: a large deck would otherwise be expanded
// into a second (base64) copy in memory and then again by openTextDocument, which can freeze VS Code.

import { createHash } from 'node:crypto';
import { pptxToFiles, pptxToStandard } from '@fefeding/ppt-parser';

export type PackagePartKind = 'text' | 'image' | 'binary' | 'error';

export interface PackagePart {
  name: string;
  dir: boolean;
  size: number;
  kind?: PackagePartKind;
  format?: string;
  /** 二进制部件的 sha256 前 16 位（base64 正文不进入报告） */
  digest?: string;
  error?: string;
}

export interface PackageInspectResult {
  parts: PackagePart[];
  /** 仅文本部件（XML / rels）的原文；二进制部件只保留元信息 */
  content: Record<string, string>;
}

function shortHash(payload: string): string {
  return createHash('sha256').update(payload).digest('hex').slice(0, 16);
}

/** Enumerate every part, keeping XML/rels text but never carrying base64 into the report. */
export async function inspectPackage(bytes: Uint8Array): Promise<PackageInspectResult> {
  const result: any = await pptxToFiles(bytes);
  const raw = result.content || {};
  const content: Record<string, string> = {};
  const parts: PackagePart[] = (result.files || []).map((f: any) => {
    const name = String(f.name);
    const part: PackagePart = { name, dir: !!f.dir, size: Number(f.size) || 0 };
    const meta = f.dir ? null : raw[name];
    if (!meta) return part;
    switch (meta.type) {
      case 'text':
        part.kind = 'text';
        content[name] = String(meta.content ?? '');
        break;
      case 'image':
        part.kind = 'image';
        part.format = String(meta.format || '');
        part.digest = shortHash(String(meta.base64 || ''));
        break;
      case 'error':
        part.kind = 'error';
        part.error = String(meta.error ?? '');
        break;
      default:
        part.kind = 'binary';
        part.digest = shortHash(String(meta.base64 || ''));
    }
    return part;
  });
  return { parts, content };
}

/**
 * 语义 JSON 里可能带图片/字体的 base64 正文。诊断视图只需要结构与形状，
 * 长二进制串统一替换为「长度 + 摘要」，避免把整个包展开成两倍大小的字符串。
 */
function redactBinary(key: string, value: unknown): unknown {
  if (typeof value !== 'string' || value.length < 256) return value;
  const named = /^(base64|data|dataUrl|src|fontData)$/i.test(key) || value.startsWith('data:');
  const bareBase64 = value.length > 512 && /^[A-Za-z0-9+/]+={0,2}$/.test(value);
  if (!named && !bareBase64) return value;
  return `[omitted ${value.length} chars, sha256:${shortHash(value)}]`;
}

/** Export the semantic JSON document (raw OOXML-independent view) for diagnostics. */
export async function exportSemanticJson(bytes: Uint8Array): Promise<string> {
  const doc: any = await pptxToStandard(bytes, { mediaProcess: false } as any);
  return JSON.stringify(doc, redactBinary, 2);
}

/** Render the inspection as a readable Markdown document: manifest + XML text only. */
export function formatPackageReport(result: PackageInspectResult): string {
  const files = result.parts.filter(p => !p.dir);
  const lines: string[] = [`# PPTX package parts (${files.length} files)`, ''];
  for (const part of files) {
    const meta = [`${part.size} bytes`];
    if (part.kind) meta.push(part.kind);
    if (part.format) meta.push(part.format);
    if (part.digest) meta.push(`sha256:${part.digest}`);
    lines.push(`## ${part.name} (${meta.join(', ')})`);
    lines.push('');
    if (part.kind === 'text') lines.push(result.content[part.name] ?? '');
    else if (part.kind === 'error') lines.push(`error: ${part.error || ''}`);
    else lines.push('[binary payload omitted]');
    lines.push('');
  }
  return lines.join('\n');
}
