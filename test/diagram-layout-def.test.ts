// @vitest-environment node
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { PPTXComposer } from '../src/index';

async function diagramParts(type: string): Promise<{ layout: string; colors: string; quick: string }> {
    const composer = new PPTXComposer();
    composer.addSlide((slide: any) => {
        slide.addDiagram((d: any) => d
            .x(40).y(40).width(500).height(400)
            .diagramType(type)
            .nodes([{ text: 'root', children: [{ text: 'a' }, { text: 'b' }] }]));
    });
    const zip = await JSZip.loadAsync(await composer.save());
    return {
        layout: await zip.file('ppt/diagrams/layout1.xml')!.async('string'),
        colors: await zip.file('ppt/diagrams/colors1.xml')!.async('string'),
        quick: await zip.file('ppt/diagrams/quickStyle1.xml')!.async('string')
    };
}

/** 读取根元素的直接子标签顺序（与微软原生 DGML 部件对齐） */
function rootChildren(xml: string): string[] {
    const body = xml.slice(xml.indexOf('>', xml.indexOf('<?xml')) + 1);
    const names: string[] = [];
    let depth = 0;
    const re = /<(\/?)(dgm:|a:)?([A-Za-z0-9]+)([^>]*?)(\/?)>/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(body))) {
        const closing = m[1] === '/';
        const selfClosing = m[5] === '/';
        const tag = (m[2] || '') + m[3];
        if (!closing) {
            if (depth === 1) names.push(tag);
            if (!selfClosing) depth++;
        } else depth--;
    }
    return names;
}

describe('SmartArt DGML 部件结构 (T16)', () => {
    it('layoutDef 根节点顺序与微软原生一致，算法参数在 layoutNode 内', async () => {
        const { layout } = await diagramParts('hierarchy');
        const children = rootChildren(layout);
        expect(children.slice(0, 7)).toEqual([
            'dgm:title', 'dgm:desc', 'dgm:catLst', 'dgm:sampData',
            'dgm:styleData', 'dgm:clrData', 'dgm:layoutNode'
        ]);
        expect(layout).toMatch(/<dgm:catLst><dgm:cat type="hier"/);
        expect(layout).toContain('<dgm:alg type="hierChild">');
        expect(layout).toContain('<dgm:shp type="rect" txBox="1"/>');
        // nodeLst/connLst/ruleLst/algLst 不属于 CT_DiagramDefinition，不应出现在根节点
        expect(layout).not.toContain('<dgm:nodeLst>');
        expect(layout).not.toContain('<dgm:algLst>');
        expect(layout).not.toContain('<dgm:ruleLst>');
    });

    it('process 使用 snake 算法', async () => {
        const { layout } = await diagramParts('process');
        expect(layout).toMatch(/<dgm:catLst><dgm:cat type="process"/);
        expect(layout).toContain('<dgm:alg type="snake">');
    });

    it('cycle 使用原生 DGML 出现过的参数值域', async () => {
        const { layout } = await diagramParts('cycle');
        expect(layout).toContain('<dgm:param type="stAng" val="0"/>');
        expect(layout).toContain('<dgm:param type="spanAng" val="360"/>');
        expect(layout).not.toContain('linDir');
    });

    it('colorsDef / styleDef 为布局标签提供完整样式定义', async () => {
        const { colors, quick } = await diagramParts('hierarchy');
        expect(rootChildren(colors).slice(0, 4)).toEqual([
            'dgm:title', 'dgm:desc', 'dgm:catLst', 'dgm:styleLbl'
        ]);
        expect(colors).toContain('<dgm:styleLbl name="node">');
        expect(colors).toContain('<dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1"/></dgm:fillClrLst>');
        expect(colors).toContain('<dgm:txFillClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:txFillClrLst>');
        expect(colors).not.toContain('styleLblLst');

        expect(rootChildren(quick).slice(0, 5)).toEqual([
            'dgm:title', 'dgm:desc', 'dgm:catLst', 'dgm:scene3d', 'dgm:styleLbl'
        ]);
        // CT_StyleLabel 中的引用顺序：lnRef → fillRef → effectRef → fontRef
        const style = quick.slice(quick.indexOf('<dgm:style>'), quick.indexOf('</dgm:style>'));
        expect(style.indexOf('<a:lnRef')).toBeLessThan(style.indexOf('<a:fillRef'));
        expect(style.indexOf('<a:fillRef')).toBeLessThan(style.indexOf('<a:effectRef'));
        expect(style.indexOf('<a:effectRef')).toBeLessThan(style.indexOf('<a:fontRef'));
        expect(quick).not.toContain('<dgm:quickStyleDef');
    });
});
