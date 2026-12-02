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
