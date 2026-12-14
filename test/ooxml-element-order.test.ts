import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { jsonToPptx } from '../src/index';

async function slideXml(doc: any): Promise<string> {
    const data = await jsonToPptx(doc);
    return (await JSZip.loadAsync(data)).file('ppt/slides/slide1.xml')!.async('string');
}

function order(xml: string, ...tokens: string[]): number[] {
    return tokens.map((t) => xml.indexOf(t));
}

function expectAscending(xml: string, ...tokens: string[]): void {
    const positions = order(xml, ...tokens);
    expect(positions.every((p) => p >= 0), `缺少节点: ${tokens.join(', ')} positions=${positions}`).toBe(true);
    for (let i = 1; i < positions.length; i++) {
        expect(positions[i - 1]).toBeLessThan(positions[i]);
    }
}

describe('OOXML 子节点顺序（schema sequence）', () => {
    it('p:clrMapOvr 紧跟 p:cSld，位于 p:transition / p:timing 之前', async () => {
        const xml = await slideXml({
            slides: [{
                transition: { type: 'fade', duration: 500 },
                elements: [{ type: 'shape', shapeType: 'rect', x: 0, y: 0, width: 50, height: 50 }],
                animations: [{ target: 0, type: 'flyIn', duration: 0.5, presetClass: 'entr' }]
            }]
        });
        expectAscending(xml, '</p:cSld>', '<p:clrMapOvr', '<p:transition', '<p:timing');
    });

    it('项目符号限定组按 buClr → buSzPct → buFont → buChar 排列', async () => {
        const xml = await slideXml({
            slides: [{
                elements: [{
                    type: 'text', x: 0, y: 0, width: 200, height: 60,
                    paragraphs: [{
                        text: 'item',
                        bullet: { type: 'bullet', char: 'ü', font: 'Wingdings', sizePct: 120, color: 'FF0000' }
                    }]
                }]
            }]
        });
        expectAscending(xml, '<a:buClr', '<a:buSzPct', '<a:buFont', '<a:buChar');
    });

    it('单元格对角线边框位于填充之前', async () => {
        const xml = await slideXml({
            slides: [{
                elements: [{
                    type: 'table', x: 0, y: 0, width: 200, height: 100,
                    colWidths: [200], rowHeights: [100],
                    rows: [{ cells: [{ text: 'A', fill: 'FF0000', borders: { diagonal: 'both' } }] }]
                }]
            }]
        });
        expectAscending(xml, '<a:lnTlToBr', '<a:lnBlToTr', '<a:solidFill><a:srgbClr val="FF0000"/>');
    });
});
