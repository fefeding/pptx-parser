import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { pptxToHtml } from '../src/index';
import { convert } from '../src/convert/index';
import { textRotationDeg } from '../src/utils/format';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SAMPLE = path.resolve(__dirname, '../examples', '机构端版本计划V1.7 0105.pptx');
const has = fs.existsSync(SAMPLE);

describe('翻转形状中的文字保持正立', () => {
    it('单一翻转时取消文字旋转，双翻转/无翻转时保留旋转', () => {
        expect(textRotationDeg(180, false, true)).toBe(0);
        expect(textRotationDeg(180, true, false)).toBe(0);
        expect(textRotationDeg(90, false, false)).toBe(90);
        expect(textRotationDeg(90, true, true)).toBe(90);
        expect(textRotationDeg(0, false, true)).toBe(0);
    });

    it.skipIf(!has)('WPS 导出的 rot=10800000 flipV=1 标签不再倒置', async () => {
        const buf = fs.readFileSync(SAMPLE);
        const res: any = await pptxToHtml(buf, { mediaProcess: false } as any);
        const html: string = res.slides[0].html;
        for (const label of ['功能开发', '关键依赖', '系统测试与发布']) {
            const i = html.indexOf(`>${label}<`);
            expect(i).toBeGreaterThan(0);
            const block = html.slice(Math.max(0, i - 1200), i);
            // 文字容器不带 180° 旋转，形状 SVG 仍按 OOXML 保留 rotate + flip
            expect(block).not.toContain('transform: rotate(180deg); transform-origin: center;');
            expect(block).toContain('data-flip-v="1"');
        }
        // 形状 SVG 仍按 OOXML 保留 rotate + flip，文字容器不带 180° 旋转
        expect(html).toContain('transform: rotate(180deg) scale(1,-1);');
        expect(html).not.toContain('transform: rotate(180deg); transform-origin: center;');
    });

    it.skipIf(!has)('导出 HTML 路径同样不旋转被翻转的文本', async () => {
        const html = await convert(fs.readFileSync(SAMPLE), 'html') as string;
        const i = html.indexOf('功能开发');
        expect(i).toBeGreaterThan(0);
        const textDiv = html.slice(html.lastIndexOf('<div class="jt-text"', i), i);
        expect(textDiv).toContain('class="jt-text"');
        expect(textDiv).not.toContain('transform:rotate(180deg)');
    });
});
