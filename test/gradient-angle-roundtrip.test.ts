import { describe, it, expect } from 'vitest';
import { jsonToPptx, pptxToJson } from '../src/index';

function toArrayBuffer(u8: Uint8Array): ArrayBuffer {
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
}

const stops = [{ color: 'FF0000', position: 0 }, { color: '0000FF', position: 1 }];

describe('渐变角度往返', () => {
    it('非 0/45/90 度的 angle 在形状填充与背景上都原样保留', async () => {
        const data = await jsonToPptx({
            slides: [{
                background: { type: 'gradient', angle: 30, stops },
                elements: [
                    { type: 'shape', shapeType: 'rect', x: 0, y: 0, width: 100, height: 100, fill: { type: 'gradient', angle: 120, stops } }
                ]
            }]
        });
        const result: any = await pptxToJson(toArrayBuffer(data), { mode: 'semantic' });
        const slide = result.document.slides[0];
        expect(slide.background.angle).toBeCloseTo(30, 1);
        expect(slide.elements[0].fill.angle).toBeCloseTo(120, 1);
    });

    it('45 度归为 diagonal，不再被 vertical 区间抢占', async () => {
        const data = await jsonToPptx({
            slides: [{
                elements: [
                    { type: 'shape', shapeType: 'rect', x: 0, y: 0, width: 100, height: 100, fill: { type: 'gradient', angle: 45, stops } }
                ]
            }]
        });
        const result: any = await pptxToJson(toArrayBuffer(data), { mode: 'semantic' });
        const fill = result.document.slides[0].elements[0].fill;
        expect(fill.angle).toBeCloseTo(45, 1);
        expect(fill.direction).toBe('diagonal');
    });
});
