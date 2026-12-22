import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { pptxToHtml } from '../src/index';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SAMPLE = path.resolve(__dirname, '../examples', '机构端版本计划V1.7 0105.pptx');

describe('形状内文字的默认左右内边距', () => {
    it.skipIf(!fs.existsSync(SAMPLE))('恰好铺满一行的短标签不折行，文本框仍用 0.1in', async () => {
        const res: any = await pptxToHtml(fs.readFileSync(SAMPLE), { mediaProcess: false } as any);
        const html: string = res.slides[2].html;

        let from = 0;
        let checked = 0;
        while (true) {
            const i = html.indexOf('>管家？<', from);
            if (i < 0) break;
            from = i + 1;
            const block = html.slice(Math.max(0, i - 1200), i);
            // 形状文字：左右 0.05in（4.8px），可用宽度 108.07 - 9.6 = 98.47px
            expect(block).toContain('padding: 4.80px 4.80px 4.80px 4.80px;');
            expect(block).toContain('width:98.47px;');
            // 7 个 10pt 汉字需约 93.3px，不应出现由换行产生的 <br>
            expect(block).not.toContain('<br');
            checked++;
        }
        expect(checked).toBe(2);
        // 真正的文本框（type=textBox）不受影响，仍为 0.1in
        expect(html).toContain('padding: 4.80px 9.60px 4.80px 9.60px;');
    });
});
