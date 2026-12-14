import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { jsonToPptx, pptxToJson } from '../src/index';
import { hydrateChartCaches } from '../src/serializer/chart-workbook';
import { PPTXXmlUtils } from '../src/utils/xml';

function toArrayBuffer(u8: Uint8Array): ArrayBuffer {
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
}

async function deck(doc: any): Promise<JSZip> {
    return JSZip.loadAsync(await jsonToPptx(doc));
}

function stripCaches(xml: string): string {
    return xml.replace(/<c:(num|str)Cache>[\s\S]*?<\/c:\1Cache>/g, '');
}

describe('图表 c:f 回读边界', () => {
    it('气泡/散点系列名指向各自表头，股票系列名字面量不被工作簿覆盖', async () => {
        const zip = await deck({
            slides: [{
                elements: [{
                    type: 'chart', chartType: 'bubbleChart', x: 0, y: 0, width: 400, height: 300,
                    series: [
                        { name: 'S1', x: [1, 2], y: [3, 4], values: [5, 6] },
                        { name: 'S2', x: [7, 8], y: [9, 10], values: [11, 12] }
                    ]
                }]
            }]
        });
        const name = 'ppt/charts/chart1.xml';
        zip.file(name, stripCaches(await zip.file(name)!.async('string')));
        const result: any = await pptxToJson(toArrayBuffer(await zip.generateAsync({ type: 'uint8array' })), { mode: 'semantic' });
        expect(result.document.slides[0].elements[0].series.map((s: any) => s.name)).toEqual(['S1', 'S2']);
    });

    it('工作簿中的空单元格保留 pt 的原始 idx，不塌陷数据点位置', async () => {
        const zip = await deck({
            slides: [{
                elements: [{
                    type: 'chart', chartType: 'barChart', x: 0, y: 0, width: 400, height: 300,
                    categories: ['Q1', 'Q2', 'Q3'],
                    series: [{ name: 'Revenue', values: [10, 20, 30] }]
                }]
            }]
        });
        const chartPart = 'ppt/charts/chart1.xml';
        zip.file(chartPart, stripCaches(await zip.file(chartPart)!.async('string')));
        const wbPart = 'ppt/embeddings/workbook1.xlsx';
        const wb = await JSZip.loadAsync(await zip.file(wbPart)!.async('uint8array'));
        const sheet = 'xl/worksheets/sheet1.xml';
        const sheetXml = await wb.file(sheet)!.async('string');
        // B3 是第二个数值单元格，删掉它模拟真实工作簿的空缺
        const gapped = sheetXml.replace(/<c r="B3"[^>]*><v>20<\/v><\/c>/, '');
        expect(gapped).not.toBe(sheetXml);
        wb.file(sheet, gapped);
        zip.file(wbPart, await wb.generateAsync({ type: 'uint8array' }));

        const chartXml = await PPTXXmlUtils.readXmlFile(zip, chartPart);
        expect(await hydrateChartCaches(zip, chartPart, chartXml)).toBe(true);
        const cache = chartXml['c:chartSpace']['c:chart']['c:plotArea']['c:barChart']['c:ser']['c:val']['c:numRef']['c:numCache'];
        const pts = Array.isArray(cache['c:pt']) ? cache['c:pt'] : [cache['c:pt']];
        expect(pts.map((p: any) => [p.attrs.idx, p['c:v']])).toEqual([['0', '10'], ['2', '30']]);
    });
});
