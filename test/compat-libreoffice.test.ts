// @vitest-environment node
// Optional real-world compatibility check: the rest of the suite validates generated XML
// by re-parsing it with this library, which cannot catch attributes Office rejects.
// Runs only when LibreOffice (soffice) is installed; skips cleanly otherwise.
import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { jsonToPptx } from '../src/index';

function findSoffice(): string | null {
    const candidates = process.platform === 'win32'
        ? ['soffice', 'C:\\Program Files\\LibreOffice\\program\\soffice.exe']
        : ['soffice', 'libreoffice'];
    for (const cmd of candidates) {
        const probe = spawnSync(cmd, ['--version'], { encoding: 'utf8', timeout: 10000 });
        if (probe.status === 0) return cmd;
    }
    return null;
}

const soffice = findSoffice();

describe('LibreOffice compatibility (optional)', () => {
    it.skipIf(!soffice)('generated PPTX opens and converts to PDF', async () => {
        const dir = mkdtempSync(path.join(tmpdir(), 'pptx-parser-compat-'));
        const input = path.join(dir, 'generated.pptx');
        writeFileSync(input, await jsonToPptx({
            slides: [{
                background: '#ffffff',
                elements: [{ type: 'text', x: 60, y: 40, width: 600, height: 60, text: 'LibreOffice compatibility' }]
            }]
        }));

        const result = spawnSync(soffice!, [
            '--headless', '--norestore', '--convert-to', 'pdf', '--outdir', dir, input
        ], { encoding: 'utf8', timeout: 60000 });

        expect(result.status, result.stderr || result.stdout).toBe(0);
        const pdf = path.join(dir, 'generated.pdf');
        expect(existsSync(pdf)).toBe(true);
        expect(readFileSync(pdf).subarray(0, 5).toString('latin1')).toBe('%PDF-');
    }, 90000);
});
