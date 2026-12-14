import { describe, it, expect } from 'vitest';
import { pptxDocumentToBlocks } from '../src/convert/convert/pptx';

describe('PPTX → 文档块：标题框多段落', () => {
    it('标题框中未用作标题的段落作为正文保留，不再随标题框一起丢弃', () => {
        const doc: any = {
            slideSize: { width: 1280, height: 720 },
            slides: [{
                elements: [{
                    type: 'text', x: 100, y: 40, width: 600, height: 120,
                    paragraphs: [
                        { runs: [{ text: 'Title', fontSize: 32 }] },
                        { runs: [{ text: 'Subtitle', fontSize: 14 }] },
                        { runs: [{ text: 'Third line', fontSize: 14 }] }
                    ]
                }]
            }]
        };
        const { blocks } = pptxDocumentToBlocks(doc, { slideHeading: true, subHeadings: false });
        const heading: any = blocks.find((b: any) => b.type === 'heading');
        expect(heading?.text).toBe('Title');
        const text = JSON.stringify(blocks);
        expect(text).toContain('Subtitle');
        expect(text).toContain('Third line');
    });

    it('标题文字与 runs 取自同一段落', () => {
        const doc: any = {
            slideSize: { width: 1280, height: 720 },
            slides: [{
                elements: [{
                    type: 'text', x: 100, y: 40, width: 600, height: 120,
                    paragraphs: [
                        { runs: [{ text: '  ', fontSize: 32 }] },
                        { runs: [{ text: 'Real Title', fontSize: 30, color: 'FF0000' }] }
                    ]
                }]
            }]
        };
        const { blocks } = pptxDocumentToBlocks(doc, { slideHeading: true, subHeadings: false });
        const heading: any = blocks.find((b: any) => b.type === 'heading');
        expect(heading.text).toBe('Real Title');
        expect(heading.runs?.[0]?.text).toBe('Real Title');
    });
});
