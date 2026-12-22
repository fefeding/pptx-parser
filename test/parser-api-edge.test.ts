import { describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { jsonToPptx, pptxToFiles, pptxToHtml, pptxToJson } from '../src/index';
import { htmlToBlocks } from '../src/convert/convert/html';

async function samplePptx(): Promise<Uint8Array> {
    return await jsonToPptx({
        slides: [
            {
                background: '#ffffff',
                elements: [{ type: 'text', x: 60, y: 40, width: 600, height: 60, text: 'edge case' }]
            },
            { elements: [] }
        ]
    });
}

describe('pptxToFiles', () => {
    it('indexes ZIP parts and reads XML as text / images as base64 data URLs', async () => {
        const zip = new JSZip();
        zip.file('ppt/presentation.xml', '<p:presentation/>');
        zip.file('ppt/_rels/presentation.xml.rels', '<Relationships/>');
        zip.file('ppt/media/pic.png', new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]));
        const bytes = await zip.generateAsync({ type: 'uint8array' });

        const result = await pptxToFiles(bytes);
        const names = result.files.map((f) => f.name);
        expect(names).toContain('ppt/presentation.xml');
        expect(names).toContain('ppt/media/pic.png');
        expect((result.content['ppt/presentation.xml'] as any).type).toBe('text');
        expect((result.content['ppt/presentation.xml'] as any).content).toContain('<p:presentation/>');
        expect((result.content['ppt/media/pic.png'] as any).type).toBe('image');
        expect((result.content['ppt/media/pic.png'] as any).dataUrl).toMatch(/^data:image\/png;base64,/);
    });

    it('rejects files that are too small', async () => {
        await expect(pptxToFiles(new Uint8Array([1, 2, 3]))).rejects.toThrow(/file too small/);
    });
});

describe('parser callbacks and error paths', () => {
    it('parses presentations whose app.xml uses a prefix and omits AppVersion', async () => {
        const zip = new JSZip();
        zip.file('docProps/app.xml', '<?xml version="1.0" encoding="utf-8"?><ap:Properties xmlns:ap="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><ap:Application>Walnut Exporter</ap:Application></ap:Properties>');
        zip.file('[Content_Types].xml', '<Types><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>');
        zip.file('ppt/presentation.xml', '<p:presentation><p:sldSz cx="12192000" cy="6858000"/></p:presentation>');
        zip.file('ppt/_rels/presentation.xml.rels', '<Relationships/>');
        zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>');
        zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>');
        zip.file('ppt/slideMasters/slideMaster1.xml', '<p:sldMaster><p:cSld><p:spTree/></p:cSld></p:sldMaster>');
        zip.file('ppt/theme/theme1.xml', '<a:theme><a:themeElements/></a:theme>');
        zip.file('ppt/slideLayouts/slideLayout1.xml', '<p:sldLayout><p:cSld><p:spTree/></p:cSld></p:sldLayout>');
        zip.file('ppt/slides/slide1.xml', '<p:sld><p:cSld><p:spTree/></p:cSld></p:sld>');
        zip.file('ppt/slides/_rels/slide1.xml.rels', '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>');
        const bytes = await zip.generateAsync({ type: 'uint8array' });

        const result: any = await pptxToJson(bytes);
        expect(result.slides).toHaveLength(1);
    });

    it('fires fileStart / slide / slideSize / globalCSS / complete in pptxToHtml', async () => {
        const events: string[] = [];
        const onFileStart = vi.fn(() => events.push('fileStart'));
        const onSlide = vi.fn(() => events.push('slide'));
        const onSlideSize = vi.fn(() => events.push('slideSize'));
        const onGlobalCSS = vi.fn(() => events.push('globalCSS'));
        const onComplete = vi.fn(() => events.push('complete'));

        const result: any = await pptxToHtml(await samplePptx(), {
            callbacks: { onFileStart, onSlide, onSlideSize, onGlobalCSS, onComplete }
        });

        expect(result.slides.length).toBe(2);
        expect(onFileStart).toHaveBeenCalledTimes(1);
        expect(onSlide).toHaveBeenCalledTimes(2);
        expect(onSlide.mock.calls[0][1].slideNum).toBe(1);
        expect(onSlideSize).toHaveBeenCalledWith(expect.objectContaining({ width: expect.any(Number) }));
        expect(onGlobalCSS).toHaveBeenCalledWith(expect.any(String));
        expect(onComplete).toHaveBeenCalledWith(expect.objectContaining({ slideWidth: expect.any(Number) }));
        expect(events[0]).toBe('fileStart');
        expect(events[events.length - 1]).toBe('complete');
    });

    it('reports file errors through onError and rejects', async () => {
        const onError = vi.fn();
        await expect(
            pptxToHtml(new Uint8Array([1, 2, 3]), { callbacks: { onError } })
        ).rejects.toThrow(/file too small/);
        expect(onError).toHaveBeenCalledWith(expect.objectContaining({
            type: 'file_error',
            message: 'Invalid file: file too small'
        }));
    });

    it('rejects a corrupt ZIP with a descriptive error instead of hanging', async () => {
        const corrupt = new Uint8Array(Buffer.from('PK\x03\x04this is not a valid zip archive'));
        await expect(pptxToJson(corrupt)).rejects.toThrow();
    });
});

/** 非 Office 导出常见的部件缺失/命名空间差异，解析应降级而非整体抛错 */
describe('非标准 PPTX 宽容解析', () => {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
    const textShape = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
        '<p:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="1000" cy="500"/></a:xfrm></p:spPr>' +
        '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp>';
    const slideXml = `<p:sld><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${textShape}</p:spTree></p:cSld></p:sld>`;
    const base: Record<string, string> = {
        'docProps/app.xml': '<?xml version="1.0"?><Properties><Application>Test</Application><AppVersion>16.0000</AppVersion></Properties>',
        '[Content_Types].xml': '<Types><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>',
        'ppt/presentation.xml': '<p:presentation><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:defaultTextStyle/></p:presentation>',
        'ppt/_rels/presentation.xml.rels': '<Relationships/>',
        'ppt/slides/slide1.xml': slideXml,
        'ppt/slides/_rels/slide1.xml.rels': `<Relationships><Relationship Id="rId1" Type="${R}slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`,
        'ppt/slideLayouts/slideLayout1.xml': '<p:sldLayout><p:cSld><p:spTree/></p:cSld></p:sldLayout>',
        'ppt/slideLayouts/_rels/slideLayout1.xml.rels': `<Relationships><Relationship Id="rId1" Type="${R}slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`,
        'ppt/slideMasters/slideMaster1.xml': '<p:sldMaster><p:cSld><p:spTree/></p:cSld></p:sldMaster>',
        'ppt/slideMasters/_rels/slideMaster1.xml.rels': `<Relationships><Relationship Id="rId1" Type="${R}theme" Target="../theme/theme1.xml"/></Relationships>`,
        'ppt/theme/theme1.xml': '<a:theme><a:themeElements><a:fmtScheme name="s"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>',
        'ppt/tableStyles.xml': '<a:tblStyleLst/>'
    };
    type Changes = { remove?: string[]; set?: Record<string, string> };
    const variants: Record<string, Changes> = {
        'no [Content_Types].xml': { remove: ['[Content_Types].xml'] },
        'single Override': { set: { '[Content_Types].xml': '<Types><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>' } },
        'prefixed Types root': { set: { '[Content_Types].xml': '<ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types"><ct:Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></ct:Types>' } },
        'no presentation.xml': { remove: ['ppt/presentation.xml'] },
        'no p:sldSz': { set: { 'ppt/presentation.xml': '<p:presentation><p:defaultTextStyle/></p:presentation>' } },
        'sldSz without cx/cy': { set: { 'ppt/presentation.xml': '<p:presentation><p:sldSz type="screen16x9"/><p:defaultTextStyle/></p:presentation>' } },
        'default-ns presentation': { set: { 'ppt/presentation.xml': '<presentation xmlns="http://schemas.openxmlformats.org/presentationml/2006/main"><sldSz cx="12192000" cy="6858000"/></presentation>' } },
        'no slide rels': { remove: ['ppt/slides/_rels/slide1.xml.rels'] },
        'empty slide rels': { set: { 'ppt/slides/_rels/slide1.xml.rels': '<Relationships/>' } },
        'prefixed rels root': { set: { 'ppt/slides/_rels/slide1.xml.rels': `<r:Relationships xmlns:r="http://schemas.openxmlformats.org/package/2006/relationships"><r:Relationship Id="rId1" Type="${R}slideLayout" Target="../slideLayouts/slideLayout1.xml"/></r:Relationships>` } },
        'rel missing Type': { set: { 'ppt/slides/_rels/slide1.xml.rels': '<Relationships><Relationship Id="rId1" Target="../slideLayouts/slideLayout1.xml"/></Relationships>' } },
        'no slideLayout part': { remove: ['ppt/slideLayouts/slideLayout1.xml'] },
        'no layout rels': { remove: ['ppt/slideLayouts/_rels/slideLayout1.xml.rels'] },
        'empty layout rels': { set: { 'ppt/slideLayouts/_rels/slideLayout1.xml.rels': '<Relationships/>' } },
        'no master rels': { remove: ['ppt/slideMasters/_rels/slideMaster1.xml.rels'] },
        'empty master rels': { set: { 'ppt/slideMasters/_rels/slideMaster1.xml.rels': '<Relationships/>' } },
        'no theme part': { remove: ['ppt/theme/theme1.xml'] },
        'default-ns theme': { set: { 'ppt/theme/theme1.xml': '<theme xmlns="http://schemas.openxmlformats.org/drawingml/2006/main"><themeElements/></theme>' } },
        'no tableStyles': { remove: ['ppt/tableStyles.xml'] },
        'slide missing cSld': { set: { 'ppt/slides/slide1.xml': '<p:sld/>' } },
        'default-ns slide': { set: { 'ppt/slides/slide1.xml': '<sld xmlns="http://schemas.openxmlformats.org/presentationml/2006/main"><cSld><spTree/></cSld></sld>' } },
        'corrupt slide xml': { set: { 'ppt/slides/slide1.xml': '<<<not xml' } },
        'shape missing a:off/a:ext': { set: { 'ppt/slides/slide1.xml': slideXml.replace('<a:off x="100" y="100"/><a:ext cx="1000" cy="500"/>', '') } },
        'group xfrm missing chOff': { set: { 'ppt/slides/slide1.xml': slideXml.replace('<p:grpSpPr/>', '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:grpSpPr>') } },
        'shape with p:style missing theme': { remove: ['ppt/theme/theme1.xml'], set: { 'ppt/slides/slide1.xml': slideXml.replace('</p:spPr>', '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef></p:style></p:spPr>') } }
    };

    async function build(changes: Changes = {}): Promise<Uint8Array> {
        const zip = new JSZip();
        for (const [name, content] of Object.entries(base)) zip.file(name, content);
        for (const [name, content] of Object.entries(changes.set ?? {})) zip.file(name, content);
        for (const name of changes.remove ?? []) zip.remove(name);
        return await zip.generateAsync({ type: 'uint8array' });
    }

    for (const [name, changes] of Object.entries(variants)) {
        it(`${name} 仍能解析出页面`, async () => {
            const bytes = await build(changes);
            const json: any = await pptxToJson(bytes);
            expect(json.slides).toHaveLength(1);
            const html: any = await pptxToHtml(bytes);
            expect(html.slides).toHaveLength(1);
        });
    }

    it('基线与非标准变体都保留文本渲染结果', async () => {
        const cases = [
            undefined,
            variants['no slide rels'],
            variants['single Override'],
            variants['prefixed rels root'],
            variants['rel missing Type'],
            variants['no theme part'],
            variants['shape missing a:off/a:ext'],
            variants['shape with p:style missing theme']
        ];
        for (const changes of cases) {
            const html: any = await pptxToHtml(await build(changes));
            expect(html.slides[0].html).toContain('Hello');
        }
    });
});

describe('htmlToBlocks', () => {
    it('maps headings, paragraphs, lists and inline styles to blocks/runs', () => {
        const blocks = htmlToBlocks(
            '<h1>Title</h1><p>Hello <strong>bold</strong> and <a href="https://example.com">link</a></p>' +
            '<ul><li>one</li><li>two</li></ul><table><tr><td>a</td><td>b</td></tr></table>'
        );
        expect(blocks.length).toBeGreaterThanOrEqual(4);
        expect(blocks[0]).toMatchObject({ type: 'heading', text: 'Title' });
        const paragraph = blocks.find((b) => b.type === 'paragraph');
        expect(paragraph).toBeTruthy();
        expect(JSON.stringify(paragraph)).toContain('bold');
        expect(blocks.some((b) => b.type === 'list')).toBe(true);
        expect(blocks.some((b) => b.type === 'table')).toBe(true);
    });
});
