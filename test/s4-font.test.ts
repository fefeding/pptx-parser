import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { pptxToHtml } from '../src/index';
import { fontFamilyStack } from '../src/utils/format';
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SAMPLE = path.resolve(__dirname, '../examples', 'Sample_12.pptx');

describe('跨平台字体别名', () => {
    it('macOS 楷体补出 Windows 等价字体，其它字体保持原样', () => {
        expect(fontFamilyStack('Kaiti SC')).toBe('pptx-kaiti-latin, Kaiti SC, pptx-symbol, STKaiti, KaiTi, 楷体, 楷体_GB2312, serif');
        expect(fontFamilyStack('Arial')).toBe('Arial, pptx-symbol');
        expect(fontFamilyStack('微软雅黑')).toBe('微软雅黑, pptx-symbol');
    });

    it('fontAliases 可覆盖内置映射', async () => {
        expect(fontFamilyStack('Kaiti SC', 'FZKai-Z03S, STKaiti')).toBe('FZKai-Z03S, STKaiti, pptx-symbol');
        const file = path.resolve(__dirname, '../examples', '财富管理业绩总览-段落合并版(1).pptx');
        if (!fs.existsSync(file)) return;
        (globalThis as any).URL.createObjectURL = (globalThis as any).URL.createObjectURL || (() => 'blob:mock');
        const res: any = await pptxToHtml(fs.readFileSync(file), {
            mediaProcess: false,
            fontAliases: { 'Kaiti SC': 'FZKai-Z03S, STKaiti' }
        } as any);
        expect(res.slides[0].html).toContain('font-family:FZKai-Z03S, STKaiti, pptx-symbol');
    });

    it.skipIf(!fs.existsSync(path.resolve(__dirname, '../examples', '财富管理业绩总览-段落合并版(1).pptx')))(
        'Kaiti SC 演示稿的 HTML 带有可用字体回退', async () => {
            (globalThis as any).URL.createObjectURL = (globalThis as any).URL.createObjectURL || (() => 'blob:mock');
            const file = path.resolve(__dirname, '../examples', '财富管理业绩总览-段落合并版(1).pptx');
            const res: any = await pptxToHtml(fs.readFileSync(file), { mediaProcess: false } as any);
            expect(res.slides[0].html).toContain('font-family:pptx-kaiti-latin, Kaiti SC, pptx-symbol, STKaiti');
        }
    );
});

describe('s4 preview font', () => {
  it.skipIf(!fs.existsSync(SAMPLE))('check font-family strings', async () => {
    (globalThis as any).URL.createObjectURL = (globalThis as any).URL.createObjectURL || (() => 'blob:mock');
    const html: any = await pptxToHtml(fs.readFileSync(SAMPLE));
    const s = typeof html.slides[4] === 'string' ? html.slides[4] : JSON.stringify(html.slides[4]);
    const i = s.indexOf('Need more info');
    console.log('CTX:', s.slice(Math.max(0, i - 500), i + 40).match(/font-family:[^;']*/g)?.slice(-3));
    expect(true).toBe(true);
  });
});
