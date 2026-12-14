import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { jsonToPptx, pptxToJson } from '../src/index';

const PNG_1x1 = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+M8AAAMBAQDJ/pLvAAAAAElFTkSuQmCC';

function toArrayBuffer(u8: Uint8Array): ArrayBuffer {
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
}

describe('外链图片（a:blip@r:link）', () => {
    it('关系 TargetMode=External 的图片保留为 src，不再被直接丢弃', async () => {
        const data = await jsonToPptx({
            slides: [{ elements: [{ type: 'image', x: 0, y: 0, width: 100, height: 100, data: PNG_1x1 }] }]
        });
        const zip = await JSZip.loadAsync(data);
        const slideName = 'ppt/slides/slide1.xml';
        const relsName = 'ppt/slides/_rels/slide1.xml.rels';
        const slide = await zip.file(slideName)!.async('string');
        const rels = await zip.file(relsName)!.async('string');
        const linkedSlide = slide.replace('<a:blip r:embed="rId2"/>', '<a:blip r:link="rId2"/>');
        const linkedRels = rels.replace(
            'Target="../media/image1.png"',
            'Target="https://example.com/pic.png" TargetMode="External"'
        );
        expect(linkedSlide).not.toBe(slide);
        expect(linkedRels).not.toBe(rels);
        zip.file(slideName, linkedSlide);
        zip.file(relsName, linkedRels);

        const result: any = await pptxToJson(toArrayBuffer(await zip.generateAsync({ type: 'uint8array' })), { mode: 'semantic' });
        const image: any = result.document.slides[0].elements[0];
        expect(image.type).toBe('image');
        expect(image.src).toBe('https://example.com/pic.png');
    });
});
