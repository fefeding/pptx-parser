import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { jsonToPptx, pptxToJson, pptxToHtml } from '../src/index';

function toArrayBuffer(u8: Uint8Array): ArrayBuffer {
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
}

async function deckWithoutCaches(): Promise<Uint8Array> {
    const data = await jsonToPptx({
        slides: [{
            elements: [{
                type: 'chart', chartType: 'barChart', x: 0, y: 0, width: 400, height: 300,
                categories: ['Q1', 'Q2', 'Q3'],
                series: [{ name: 'Revenue', values: [10, 20, 30] }]
            }]
        }]
    });
    const zip = await JSZip.loadAsync(data);
    const name = 'ppt/charts/chart1.xml';
    const xml = await zip.file(name)!.async('string');
    const stripped = xml.replace(/<c:(num|str)Cache>[\s\S]*?<\/c:\1Cache>/g, '');
    expect(stripped).not.toContain('c:numCache');
    expect(stripped).not.toContain('c:strCache');
    zip.file(name, stripped);
    return zip.generateAsync({ type: 'uint8array' });
}

describe('图表 c:f 无缓存时从内嵌 xlsx 回读', () => {
    it('语义解析保留系列值、系列名与类别', async () => {
        const result: any = await pptxToJson(toArrayBuffer(await deckWithoutCaches()), { mode: 'semantic' });
        const chart = result.document.slides[0].elements[0];
        expect(chart.type).toBe('chart');
        expect(chart.series[0].values).toEqual([10, 20, 30]);
        expect(chart.series[0].name).toBe('Revenue');
        expect(chart.categories).toEqual(['Q1', 'Q2', 'Q3']);
    });

    it('HTML 图表消息队列也能拿到工作簿数据', async () => {
        const result: any = await pptxToHtml(toArrayBuffer(await deckWithoutCaches()));
        const text = JSON.stringify(result.charts || []);
        expect(text).toContain('Revenue');
        expect(text).toContain('Q1');
        expect(text).toContain('"y":10');
    });
});
