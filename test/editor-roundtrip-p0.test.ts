import { describe, it, expect } from 'vitest';
import { jsonToPptx, pptxToStandard, pptxToHtml } from '../src/index';
import { docFromPptx, docToPptx } from '../src/editor/model';

const FONT_B64 = Buffer.from([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20]).toString('base64');

describe('P0: 编辑器链路 round-trip 数据丢失修复', () => {
    it('嵌入字体 docFromPptx → docToPptx 不再丢失', async () => {
        const buf: any = await jsonToPptx({
            slides: [{ elements: [{ type: 'text', x: 60, y: 30, width: 600, height: 50, text: '字体' }] }],
            fonts: [{ name: 'Embedded Sans', data: FONT_B64, panose: '020B0604020202020204', embedType: 'subset' }]
        });
        const std: any = await pptxToStandard(buf, { mediaProcess: false } as any);
        expect(std.fonts).toHaveLength(1);
        const doc = docFromPptx(std);
        expect(Array.isArray(doc.fonts)).toBe(true);
        const back = docToPptx(doc);
        expect(back.fonts).toHaveLength(1);
        expect(back.fonts[0].name).toBe('Embedded Sans');
        expect(back.fonts[0].data).toBe(FONT_B64);

        // 真正再生成一次，确认字体部件落进 zip
        const out: any = await jsonToPptx(back);
        const JSZip = (await import('jszip')).default;
        const zip = await JSZip.loadAsync(out);
        expect(zip.file('ppt/fonts/font1.fntdata')).toBeTruthy();
        const ft = await zip.file('ppt/fontTable.xml').async('text');
        expect(ft).toContain('Embedded Sans');
    });

    it('动画 presetSubtype 导入后保留', async () => {
        // editor 层职责：标准 JSON → 编辑模型 → 标准 JSON，字段必须无损
        const std: any = {
            slideSize: { width: 1280, height: 720 },
            slides: [{
                elements: [{ type: 'text', x: 60, y: 60, width: 300, height: 50, text: '目标' }],
                animations: [{
                    target: 0, type: 'entr', presetClass: 'entr', presetId: 8,
                    presetSubtype: 4, duration: 0.5, trigger: 'onClick'
                }]
            }]
        };
        const doc = docFromPptx(std);
        expect(doc.slides[0].animations?.[0]?.target).toBeTruthy();
        expect(doc.slides[0].animations?.[0]?.presetSubtype).toBe(4);
        const back = docToPptx(doc);
        expect(back.slides[0].animations?.[0]?.presetSubtype).toBe(4);
    });

    it('元素级 hidden 保留为 p:cNvPr@hidden 而非被过滤删除', async () => {
        const buf: any = await jsonToPptx({
            slides: [{
                elements: [
                    { type: 'text', x: 60, y: 60, width: 300, height: 50, text: '可见', hidden: false },
                    { type: 'text', x: 60, y: 120, width: 300, height: 50, text: '隐藏', hidden: true }
                ]
            }]
        });
        const std: any = await pptxToStandard(buf, { mediaProcess: false } as any);
        expect(std.slides[0].elements).toHaveLength(2);
        expect(std.slides[0].elements[1].hidden).toBe(true);

        const doc = docFromPptx(std);
        expect(doc.slides[0].elements).toHaveLength(2);
        expect(doc.slides[0].elements[1].hidden).toBe(true);

        const back = docToPptx(doc);
        expect(back.slides[0].elements).toHaveLength(2);
        expect(back.slides[0].elements[1].hidden).toBe(true);

        const out: any = await jsonToPptx(back);
        const JSZip = (await import('jszip')).default;
        const zip = await JSZip.loadAsync(out);
        const slideXml = await zip.file('ppt/slides/slide1.xml').async('text');
        expect(slideXml).toContain('hidden="1"');
        expect(slideXml).toContain('隐藏');

        // 预览端必须同步遵守元素级 hidden：形状在包内，但 HTML 里不能渲染出来
        const html: any = await pptxToHtml(out, { mediaProcess: false } as any);
        const slideHtml = (html.slides || []).map((s: any) => s.html || s).join('');
        expect(slideHtml).toContain('可见');
        expect(slideHtml).not.toContain('隐藏');
    });

    it('组合内隐藏子元素保留（不被 group 分支过滤删除）', async () => {
        const std: any = {
            slideSize: { width: 1280, height: 720 },
            slides: [{
                elements: [{
                    type: 'group', x: 0, y: 0, width: 400, height: 300,
                    childrenCoordinates: 'relative',
                    children: [
                        { type: 'text', x: 10, y: 10, width: 100, height: 40, text: '组内可见' },
                        { type: 'text', x: 10, y: 60, width: 100, height: 40, text: '组内隐藏', hidden: true }
                    ]
                }]
            }]
        };
        const doc = docFromPptx(std);
        const back = docToPptx(doc);
        expect(back.slides[0].elements[0].children).toHaveLength(2);
        expect(back.slides[0].elements[0].children[1].hidden).toBe(true);
        const buf: any = await jsonToPptx(back);
        const JSZip = (await import('jszip')).default;
        const zip = await JSZip.loadAsync(buf);
        const xml = await zip.file('ppt/slides/slide1.xml').async('text');
        expect(xml).toContain('组内隐藏');
        expect(xml).toContain('hidden="1"');
    });

    it('解析端兼容 hidden="true"、组合级 hidden 与组合内隐藏子元素', async () => {
        const JSZip = (await import('jszip')).default;
        const buf: any = await jsonToPptx({
            slides: [{
                elements: [
                    { type: 'text', x: 10, y: 10, width: 100, height: 40, text: 'x', hidden: true },
                    {
                        type: 'group', x: 0, y: 60, width: 400, height: 300,
                        children: [
                            { type: 'text', x: 10, y: 10, width: 100, height: 40, text: '组内可见' },
                            { type: 'text', x: 10, y: 60, width: 100, height: 40, text: '组内隐藏', hidden: true }
                        ]
                    }
                ]
            }]
        });
        const zip = await JSZip.loadAsync(buf);
        let xml = await zip.file('ppt/slides/slide1.xml').async('text');
        // 形状用 xsd:boolean 的另一种合法写法
        xml = xml.replace('hidden="1"', 'hidden="true"');
        // 组合自身的 hidden 在 p:grpSp/p:nvGrpSpPr/p:cNvPr 上（不是 p:transition 之类属性）
        const before = xml;
        xml = xml.replace(/(<p:grpSp><p:nvGrpSpPr><p:cNvPr)([^>]*?)(\/>)/, '$1$2 hidden="true"$3');
        expect(xml).not.toBe(before); // 确认确实打到了组合节点
        zip.file('ppt/slides/slide1.xml', xml);
        const out: any = await zip.generateAsync({ type: 'uint8array' });
        const std: any = await pptxToStandard(out, { mediaProcess: false } as any);
        const els = std.slides[0].elements;
        expect(els[0].hidden).toBe(true);
        const group = els.find((e: any) => e.type === 'group');
        expect(group).toBeTruthy();
        expect(group.hidden).toBe(true);
        expect(group.children).toHaveLength(2);
        expect(group.children[1].hidden).toBe(true);
        // 预览端同样不渲染组合（组合级 hidden 一并生效）
        const html: any = await pptxToHtml(out, { mediaProcess: false } as any);
        const slideHtml = (html.slides || []).map((s: any) => s.html || s).join('');
        expect(slideHtml).not.toContain('组内可见');
        expect(slideHtml).not.toContain('组内隐藏');
    });

    /** 真实链路：OOXML → pptxToStandard（会把 schemeClr 展开为 hex）→ 编辑器模型 */
    async function schemeDoc() {
        const buf: any = await jsonToPptx({
            slides: [{
                elements: [{
                    type: 'text', x: 60, y: 60, width: 300, height: 50,
                    color: 'scheme:accent1',
                    paragraphs: [{ runs: [{ text: '主题色文字', color: 'scheme:accent1' }] }]
                }]
            }]
        });
        const std: any = await pptxToStandard(buf, { mediaProcess: false } as any);
        // 断言真实解析结果：绝对色已展开，但色槽名通过旁路保留
        expect(std.slides[0].elements[0].color).not.toContain('scheme:');
        expect(std.slides[0].elements[0].__schemeColor).toBe('accent1');
        expect(std.slides[0].elements[0].paragraphs[0].runs[0].__schemeColor).toBe('accent1');
        return docFromPptx(std);
    }

    it('真实链路：scheme 色编辑字号后仍以 scheme 引用回写，不被固化为 hex', async () => {
        const doc = await schemeDoc();
        const el = doc.slides[0].elements[0];
        expect(el.colorScheme).toBe('accent1');
        expect(el.paragraphs[0].runs[0].colorScheme).toBe('accent1');

        // 模拟用户改字号（未改颜色）
        el.fontSize = 24;
        el.propsSet.fontSize = true;
        const back = docToPptx(doc);
        const outEl = back.slides[0].elements[0];
        expect(outEl.color).toBe('scheme:accent1');
        expect(outEl.paragraphs[0].runs[0].color).toBe('scheme:accent1');

        const buf: any = await jsonToPptx(back);
        const JSZip = (await import('jszip')).default;
        const zip = await JSZip.loadAsync(buf);
        const slideXml = await zip.file('ppt/slides/slide1.xml').async('text');
        expect(slideXml).toContain('<a:schemeClr val="accent1"/>');
    });

    it('webview 直接改模型（不经主库 applyTextStyle）后写回绝对色', async () => {
        const doc = await schemeDoc();
        const el = doc.slides[0].elements[0];
        // 复刻 vscode/src/webview/main.ts:1192 的行为：直接赋值，不设任何标记
        el.color = '#FF0000';
        el.propsSet.color = true;
        for (const p of el.paragraphs) for (const r of p.runs) r.color = '#FF0000';
        const back = docToPptx(doc);
        expect(back.slides[0].elements[0].color).toBe('#FF0000');
        // run 与元素同色时无需重复写 run.color（继承元素色即可）
        expect(back.slides[0].elements[0].paragraphs[0].runs[0].color).toBeUndefined();
        const buf: any = await jsonToPptx(back);
        const JSZip = (await import('jszip')).default;
        const zip = await JSZip.loadAsync(buf);
        const slideXml = await zip.file('ppt/slides/slide1.xml').async('text');
        expect(slideXml).not.toContain('<a:schemeClr val="accent1"/>');
        expect(slideXml).toContain('FF0000');
    });

    it('主库 applyTextStyle 改色同样写回绝对色', async () => {
        const doc = await schemeDoc();
        const { applyTextStyle } = await import('../src/editor/model');
        applyTextStyle(doc.slides[0].elements[0], { color: '#00FF00' });
        const back = docToPptx(doc);
        expect(back.slides[0].elements[0].color).toBe('#00FF00');
    });
});
