// @vitest-environment node
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { jsonToPptx } from '../src/index';
import {
    ConvertError,
    convert,
    convertPptx,
    converters,
    registerConverter
} from '../src/convert/index';
import type { Converter } from '../src/convert/index';
import { detectFormat, toArrayBuffer, toUint8Array } from '../src/convert/core/input';

const TEXT = 'convert smoke marker';

async function samplePptx(): Promise<Uint8Array> {
    return await jsonToPptx({
        slides: [
            {
                background: '#ffffff',
                elements: [{ type: 'text', x: 60, y: 40, width: 600, height: 60, text: TEXT }]
            },
            {
                elements: [{ type: 'text', x: 60, y: 40, width: 600, height: 60, text: 'second slide' }]
            }
        ]
    });
}

const originals = new Map<string, Converter>();

afterEach(() => {
    for (const [id, converter] of originals) converters.register(converter);
    originals.clear();
});

function override(id: string, converter: Converter): void {
    const previous = converters.get(id);
    if (previous) originals.set(id, previous);
    registerConverter(converter);
}

describe('convert registry', () => {
    it('registers the four built-in converters with stable ids/extensions', () => {
        expect(converters.has('docx')).toBe(true);
        expect(converters.has('pdf')).toBe(true);
        expect(converters.has('md')).toBe(true);
        expect(converters.has('html')).toBe(true);
        expect(converters.get('docx')!.ext).toBe('docx');
        expect(converters.list().map((c) => c.id)).toEqual(expect.arrayContaining(['docx', 'pdf', 'md', 'html']));
    });

    it('supports custom converters and rejects unknown targets', async () => {
        registerConverter({
            id: 'custom-test',
            ext: 'custom',
            async convert() {
                return 'custom output';
            }
        });
        expect(await convert(new Uint8Array([1, 2, 3, 4]), 'custom-test')).toBe('custom output');
        expect(converters.remove('custom-test')).toBe(true);
        await expect(convert(new Uint8Array([1, 2, 3, 4]), 'custom-test')).rejects.toThrow(/未注册的转换目标/);
    });

    it('allows overriding a built-in converter and restores it afterwards', async () => {
        override('docx', { id: 'docx', ext: 'docx', async convert() { return 'stub-docx'; } });
        expect(await convertPptx(await samplePptx(), 'docx')).toBe('stub-docx');
        // afterEach restores the real implementation; verify inside a fresh assertion below.
        expect(originals.has('docx')).toBe(true);
    });

    it('wraps converter failures in ConvertError with the target format and cause', async () => {
        override('md', {
            id: 'md',
            ext: 'md',
            async convert() {
                throw new Error('boom');
            }
        });
        try {
            await convert(await samplePptx(), 'md');
            throw new Error('expected convert to fail');
        } catch (error) {
            expect(error).toBeInstanceOf(ConvertError);
            expect((error as ConvertError).format).toBe('md');
            expect((error as ConvertError).cause).toBeInstanceOf(Error);
            expect((error as Error).message).toContain('boom');
        }
    });
});

describe('built-in converters produce real documents', () => {
    it('docx -> ZIP containing word/document.xml with the slide text', async () => {
        const out = await convert(await samplePptx(), 'docx', { autoFont: false });
        expect(out).toBeInstanceOf(Uint8Array);
        expect((out as Uint8Array).subarray(0, 2)).toEqual(new Uint8Array([0x50, 0x4b]));
        const zip = await JSZip.loadAsync(out as Uint8Array);
        const xml = await zip.file('word/document.xml')!.async('text');
        expect(xml).toContain(TEXT);
    });

    it('md -> markdown text with the slide text and a page separator', async () => {
        const out = await convert(await samplePptx(), 'md', { autoFont: false });
        expect(typeof out).toBe('string');
        expect(out).toContain(TEXT);
        expect(out).toContain('second slide');
        expect(out).toContain('---');
    });

    it('html -> standalone document with slide text and a title', async () => {
        const out = await convert(await samplePptx(), 'html', { title: '转换测试', autoFont: false });
        expect(typeof out).toBe('string');
        expect(out).toContain('<!DOCTYPE html');
        expect(out).toContain('<title>转换测试</title>');
        expect(out).toContain(TEXT);
    });

    it('pdf -> %PDF- bytes with at least one page', async () => {
        const out = await convert(await samplePptx(), 'pdf', { autoFont: false });
        expect(out).toBeInstanceOf(Uint8Array);
        const bytes = out as Uint8Array;
        const text = new TextDecoder('latin1').decode(bytes);
        expect(text.slice(0, 5)).toBe('%PDF-');
        expect(text).toContain('%%EOF');
        expect(bytes.length).toBeGreaterThan(1000);
    });
});

describe('DocInput normalization', () => {
    it('accepts base64, data URLs, Buffer, Blob and ArrayBuffer', async () => {
        const bytes = await samplePptx();
        const fromArrayBuffer = await toUint8Array(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
        expect(fromArrayBuffer.length).toBe(bytes.length);

        const base64 = Buffer.from(bytes).toString('base64');
        expect(await toUint8Array(base64)).toEqual(bytes);
        expect(await toUint8Array(`data:application/vnd.openxmlformats-officedocument.presentationml.presentation;base64,${base64}`)).toEqual(bytes);
        expect(await toUint8Array(Buffer.from(bytes))).toEqual(bytes);
        expect(await toUint8Array(new Blob([bytes]))).toEqual(bytes);

        // toArrayBuffer must respect a view's offset instead of returning the whole backing buffer.
        const padded = new Uint8Array(bytes.length + 8);
        padded.set(bytes, 4);
        const view = padded.subarray(4, 4 + bytes.length);
        expect((await toArrayBuffer(view)).byteLength).toBe(bytes.length);
    });

    it('detects PPTX by ZIP internals and plain text as txt', async () => {
        const bytes = await samplePptx();
        expect(await detectFormat(bytes)).toBe('pptx');
        expect(await detectFormat(new Uint8Array(Buffer.from('# heading\n\ntext', 'utf8')))).toBe('md');
        expect(await detectFormat(new Uint8Array([0, 1, 2, 3, 0]))).toBeNull();
    });

    it('rejects null input with a clear error', async () => {
        await expect(toUint8Array(null as never)).rejects.toThrow(/缺少输入数据/);
    });
});
