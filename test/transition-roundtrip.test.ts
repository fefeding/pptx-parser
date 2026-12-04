import { describe, it, expect } from 'vitest';
import { jsonToPptx, pptxToStandard, pptxToHtml } from '../src/index';

describe('切换时序（T14）生成 + 解析往返', () => {
    it('advTm / advClick / dir 生成规范属性且可回读', async () => {
        const buf: any = await jsonToPptx({
            slides: [{
                background: '#ffffff',
                elements: [],
                transition: { type: 'wipe', duration: 1000, advanceAfterTime: 5000, advanceOnClick: false, direction: 'l' }
            }]
        });
        const JSZip = (await import('jszip')).default;
        const zip = await JSZip.loadAsync(buf);
        const xml = await zip.file('ppt/slides/slide1.xml').async('text');
        expect(xml).toContain('advTm="5000"');
        expect(xml).toContain('advClick="0"');
        expect(xml).not.toContain('advanceOnClick=');

        const std: any = await pptxToStandard(buf, { mediaProcess: false } as any);
        const tr = std.slides[0].transition;
        expect(tr).toBeTruthy();
        expect(tr.type).toBe('wipe');
        expect(tr.advanceAfterTime).toBe(5000);
        expect(tr.advanceOnClick).toBe(false);
        expect(tr.direction).toBe('l');
    });

    it('HTML 预览的 data-transition 带出 advTm/advClick/dir（放映链路可消费）', async () => {
        const buf: any = await jsonToPptx({
            slides: [{
                elements: [{ type: 'text', x: 60, y: 60, width: 300, height: 50, text: 't' }],
                transition: { type: 'wipe', duration: 800, advanceAfterTime: 3000, advanceOnClick: false, direction: 'l' }
            }]
        });
        const html: any = await pptxToHtml(buf, { mediaProcess: false } as any);
        const slideHtml = (html.slides || []).map((s: any) => s.html || s).join('');
        expect(slideHtml).toContain('data-transition=');
        const m = slideHtml.match(/data-transition='([^']*)'/);
        expect(m).toBeTruthy();
        const tr = JSON.parse(m![1]);
        // dir 写在类型子元素 p:wipe@dir 上，预览端必须从那里读，不能只读 p:transition@dir
        expect(tr).toMatchObject({ type: 'wipe', advanceAfterTime: 3000, advanceOnClick: false, direction: 'l' });
    });
});
