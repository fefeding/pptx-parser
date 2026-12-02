// @vitest-environment node
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { PPTXComposer } from '../src/index';

async function layoutXmlFor(type: string): Promise<string> {
    const composer = new PPTXComposer();
    composer.addSlide((slide: any) => {
        slide.addDiagram((d: any) => d
            .x(40).y(40).width(500).height(400)
            .diagramType(type)
            .nodes([{ text: 'root', children: [{ text: 'a' }, { text: 'b' }] }]));
    });
    const zip = await JSZip.loadAsync(await composer.save());
    return await zip.file('ppt/diagrams/layout1.xml')!.async('string');
}

describe('SmartArt layoutDef structure (T16)', () => {
    it('hierarchy emits populated node/conn/rule/alg lists', async () => {
        const xml = await layoutXmlFor('hierarchy');
        expect(xml).toMatch(/<dgm:catLst><dgm:cat type="hier"/);
        expect(xml).toMatch(/<dgm:nodeLst><dgm:node type="doc"/);
        expect(xml).toMatch(/<dgm:connLst><dgm:conn type="presOf"/);
        expect(xml).toMatch(/<dgm:ruleLst><dgm:rule type="pos" val="b"\/>/);
        expect(xml).toMatch(/<dgm:algLst><dgm:alg type="hierChild"\/>/);
        expect(xml).not.toContain('<dgm:nodeLst/>');
        expect(xml).not.toContain('<dgm:algLst/>');
    });

    it('process uses a left-to-right layout profile', async () => {
        const xml = await layoutXmlFor('process');
        expect(xml).toMatch(/<dgm:catLst><dgm:cat type="process"/);
        expect(xml).toMatch(/<dgm:rule type="pos" val="r"\/>/);
        expect(xml).toMatch(/<dgm:alg type="snake"\/>/);
    });
});
