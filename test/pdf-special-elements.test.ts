// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { convert } from '../src/convert/index';
import { jsonToPptx } from '../src/index';

function presentation() {
    return {
        slides: [{
            background: '#ffffff',
            elements: [
                {
                    type: 'chart', chartType: 'barChart', barDir: 'col',
                    x: 40, y: 30, width: 400, height: 260,
                    title: 'PDF chart fallback', legend: true,
                    categories: ['A', 'B', 'C'],
                    series: [{ name: 'Series 1', values: [3, 7, 5], color: '#4472C4' }]
                },
                {
                    type: 'diagram', diagramType: 'hierarchy',
                    x: 480, y: 30, width: 400, height: 260,
                    nodes: [{ text: 'root', children: [{ text: 'a' }, { text: 'b' }] }]
                },
                {
                    type: 'video', extension: 'mp4',
                    x: 40, y: 320, width: 320, height: 180,
                    data: 'data:video/mp4;base64,AAAA',
                    poster: {
                        extension: 'png',
                        data: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
                    }
                }
            ]
        }]
    };
}

describe('PDF direct layout: chart / diagram / video', () => {
    it('renders fallbacks instead of silently dropping the elements', async () => {
        const pptx = await jsonToPptx(presentation());
        const out = await convert(pptx, 'pdf', { autoFont: false }) as Uint8Array;
        expect(out).toBeInstanceOf(Uint8Array);
        const text = new TextDecoder('latin1').decode(out);
        expect(text.startsWith('%PDF-')).toBe(true);
        expect(text).toContain('%%EOF');
        // Same canvas with a single text box: chart/diagram/video must add real draw commands.
        const baseline = await convert(await jsonToPptx({
            slides: [{ elements: [{ type: 'text', x: 40, y: 30, width: 100, height: 30, text: 'x' }] }]
        }), 'pdf', { autoFont: false }) as Uint8Array;
        expect(out.length).toBeGreaterThan(baseline.length + 200);
    });

    it('a chart-only slide produces a valid PDF', async () => {
        const doc = presentation();
        doc.slides[0].elements = [doc.slides[0].elements[0]] as never;
        const out = await convert(await jsonToPptx(doc), 'pdf', { autoFont: false }) as Uint8Array;
        expect(new TextDecoder('latin1').decode(out).startsWith('%PDF-')).toBe(true);
    });
});
