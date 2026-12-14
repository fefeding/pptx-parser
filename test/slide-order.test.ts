import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { jsonToPptx, pptxToJson } from '../src/index';

function toArrayBuffer(data: Uint8Array): ArrayBuffer {
    return data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer;
}

describe('幻灯片逻辑顺序（p:sldIdLst）', () => {
    it('演示顺序与 slideN.xml 文件名序号不一致时，按 sldIdLst 输出', async () => {
        const data = await jsonToPptx({
            slides: [
                { elements: [{ type: 'text', x: 60, y: 40, width: 600, height: 60, text: 'FILE-1' }] },
                { elements: [{ type: 'text', x: 60, y: 40, width: 600, height: 60, text: 'FILE-2' }] }
            ]
        });
        const zip = await JSZip.loadAsync(data);
        const presName = 'ppt/presentation.xml';
        const pres = await zip.file(presName)!.async('string');
        const swapped = pres.replace(
            '<p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/>',
            '<p:sldId id="256" r:id="rId3"/><p:sldId id="257" r:id="rId2"/>'
        );
        expect(swapped).not.toBe(pres); // 确认替换命中，避免测试假阳性
        zip.file(presName, swapped);

        const result: any = await pptxToJson(toArrayBuffer(await zip.generateAsync({ type: 'uint8array' })), { mode: 'semantic' });
        const texts = result.document.slides.map((s: any) => (s.elements[0] as any)?.paragraphs?.[0]?.runs?.[0]?.text);
        expect(texts).toEqual(['FILE-2', 'FILE-1']);
    });
});
