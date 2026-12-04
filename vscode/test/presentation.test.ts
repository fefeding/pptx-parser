import { describe, it, expect } from 'vitest';
import {
  parseSlideHtmlMeta,
  computeAutoAdvanceMs,
  resolveAutoAdvanceMs,
  resolveSlideTransition,
  presentationKeyframes,
  animationIterations,
  svgPathPoints
} from '../src/webview/presentation';
import { formatPackageReport } from '../src/inspect';
import type { PackageInspectResult } from '../src/inspect';

describe('放映链路：预览模式 data-* 解析', () => {
  it('解析 data-transition 与 data-timing.autoplay（两者不合并）', () => {
    const html = `<section class="slide"
      data-transition='{"type":"fade","duration":600,"advanceAfterTime":3000,"advanceOnClick":false}'
      data-timing='{"autoplay":2000,"animations":[{"spid":"4","type":"fadeIn"}]}'>
      <div>content</div></section>`;
    const meta = parseSlideHtmlMeta(html);
    expect(meta.transition).toMatchObject({ type: 'fade', duration: 600, advanceAfterTime: 3000, advanceOnClick: false });
    expect(meta.timing.autoAdvanceMs).toBe(2000); // p:timing 的 afterTime，不再被 advTm 覆盖
    expect(meta.timing.animations).toHaveLength(1);
    expect(meta.timing.animations![0].spid).toBe('4');
  });

  it('仅有 data-timing.autoplay 时也能取到自动换片时间', () => {
    const meta = parseSlideHtmlMeta(`<section class="slide" data-timing='{"autoplay":1500}'></section>`);
    expect(meta.transition).toBeNull();
    expect(meta.timing.autoAdvanceMs).toBe(1500);
  });

  it('脏 JSON 与空输入不抛错', () => {
    expect(parseSlideHtmlMeta(null)).toEqual({ transition: null, timing: {} });
    expect(parseSlideHtmlMeta(`<section data-transition='{bad' data-timing='nope'></section>`))
      .toEqual({ transition: null, timing: {} });
  });
});

describe('放映链路：自动换片时间计算与接线', () => {
  it('slide.advanceTime 优先于 transition.advanceAfterTime（与 buildTimingNode 一致）', () => {
    expect(computeAutoAdvanceMs({ slideAdvanceTime: 5000, transitionAdvanceAfterTime: 2000 })).toBe(5000);
  });
  it('只有 advTm 时使用它', () => {
    expect(computeAutoAdvanceMs({ transitionAdvanceAfterTime: 2000 })).toBe(2000);
  });
  it('0 / 负数 / 缺失表示不自动换片', () => {
    expect(computeAutoAdvanceMs({})).toBe(0);
    expect(computeAutoAdvanceMs({ slideAdvanceTime: -1 })).toBe(0);
    expect(computeAutoAdvanceMs({ transitionAdvanceAfterTime: 0 })).toBe(0);
  });

  it('预览模式真正消费 data-timing.autoplay（阻塞 3 接线）', () => {
    expect(resolveAutoAdvanceMs({
      editing: false,
      timing: { autoAdvanceMs: 2000 },
      transition: { advanceAfterTime: 3000 }
    })).toBe(2000);
    expect(resolveAutoAdvanceMs({
      editing: false,
      timing: {},
      transition: { advanceAfterTime: 3000 }
    })).toBe(3000);
    expect(resolveAutoAdvanceMs({ editing: false, timing: {}, transition: null })).toBe(0);
  });

  it('编辑模式读模型值并忽略预览残留', () => {
    expect(resolveAutoAdvanceMs({
      editing: true,
      slide: { advanceTime: 5000 },
      timing: { autoAdvanceMs: 2000 },
      transition: { advanceAfterTime: 3000 }
    })).toBe(5000);
    expect(resolveAutoAdvanceMs({
      editing: true,
      slide: {},
      timing: { autoAdvanceMs: 2000 },
      transition: { advanceAfterTime: 3000 }
    })).toBe(3000);
  });

  it('从真实 HTML 到自动换片时间的完整链路', () => {
    const html = `<section data-transition='{"type":"fade","advanceAfterTime":3000}' data-timing='{"autoplay":1500}'></section>`;
    const meta = parseSlideHtmlMeta(html);
    expect(resolveAutoAdvanceMs({
      editing: false,
      timing: meta.timing,
      transition: meta.transition
    })).toBe(1500);
  });

  it('编辑模式无切换时不回退到上次预览的残留值（状态泄漏）', () => {
    const stale = { type: 'zoom', advanceAfterTime: 999 };
    expect(resolveSlideTransition({ editing: true, modelTransition: null, previewTransition: stale })).toBeNull();
    expect(resolveSlideTransition({ editing: true, modelTransition: { type: 'wipe' }, previewTransition: stale }))
      .toEqual({ type: 'wipe' });
    expect(resolveSlideTransition({ editing: false, modelTransition: { type: 'wipe' }, previewTransition: stale }))
      .toBe(stale);
  });
});

describe('放映链路：动画 keyframes 与 repeat', () => {
  it('path 动画按 SVG path 字符串生成位移轨迹', () => {
    const kf = presentationKeyframes({ presetClass: 'path', type: 'path', path: 'M 0 0 L 120 -40' });
    expect(kf.frames).toHaveLength(3);
    expect(kf.frames[0].transform).toBe('translate(0px, 0px)');
    expect(kf.frames[1].transform).toBe('translate(120px, -40px)');
    expect(kf.frames[2].transform).toBe('translate(0px, 0px)');
    expect(kf.frames[1].offset).toBeCloseTo(0.5);
  });

  it('多段/相对坐标 path 逐点生成轨迹', () => {
    expect(svgPathPoints('M0 0 C 10 20 40 60 100 80 L 200 0'))
      .toEqual([{ x: 0, y: 0 }, { x: 100, y: 80 }, { x: 200, y: 0 }]);
    expect(svgPathPoints('m 0 0 l 30 10 l 20 -5'))
      .toEqual([{ x: 0, y: 0 }, { x: 30, y: 10 }, { x: 50, y: 5 }]);
    const kf = presentationKeyframes({ presetClass: 'path', path: 'm 0 0 l 30 10 l 20 -5' });
    expect(kf.frames).toHaveLength(4);
    expect(kf.frames[2].transform).toBe('translate(50px, 5px)');
  });

  it('无 path / 旧对象形态时按 direction 退化', () => {
    expect(presentationKeyframes({ presetClass: 'path', type: 'path', direction: 'r' }).frames[1].transform)
      .toBe('translateX(80px)');
    expect(presentationKeyframes({ presetClass: 'path', path: { dx: 120, dy: 0 } }).frames[1].transform)
      .toBe('translateX(-80px)');
  });

  it('mediacall 不改变视觉', () => {
    const kf = presentationKeyframes({ presetClass: 'mediacall', type: 'play' });
    expect(kf.frames.every((f) => f.opacity === 1)).toBe(true);
  });

  it('entrance / exit / emph 主分支保持原有关键帧', () => {
    expect(presentationKeyframes({ type: 'flyIn', direction: 'r' }).frames[0].transform).toBe('translateX(80px)');
    expect(presentationKeyframes({ presetClass: 'exit', type: 'fadeOut' }).frames[1].opacity).toBe(0);
    const grow = presentationKeyframes({ presetClass: 'emph', type: 'grow' }).frames;
    expect(grow).toHaveLength(3);
    expect(grow[2].transform).toBe('scale(1)');
  });

  it('repeat 就是总播放次数（indefinite → Infinity，N → N）', () => {
    expect(animationIterations({})).toBe(1);
    expect(animationIterations({ repeat: 'indefinite' })).toBe(Infinity);
    expect(animationIterations({ repeat: 2 })).toBe(2);
    expect(animationIterations({ repeat: 1 })).toBe(1);
    expect(animationIterations({ repeat: 0 })).toBe(1);
    expect(animationIterations({ repeat: 'bad' })).toBe(1);
  });
});

describe('Inspect 命令：报告不落地二进制正文', () => {
  it('只输出清单 + XML 文本 + 大小/哈希', () => {
    const base64 = 'A'.repeat(4096);
    const result: PackageInspectResult = {
      parts: [
        { name: 'ppt/', dir: true, size: 0 },
        { name: 'ppt/slides/slide1.xml', dir: false, size: 42, kind: 'text' },
        { name: 'ppt/media/image1.png', dir: false, size: 3000, kind: 'image', format: 'png', digest: '0123456789abcdef' },
        { name: 'ppt/fonts/font1.fntdata', dir: false, size: 2048, kind: 'binary', digest: 'fedcba9876543210' }
      ],
      content: { 'ppt/slides/slide1.xml': '<p:sld>hello</p:sld>' }
    };
    const report = formatPackageReport(result);
    expect(report).toContain('PPTX package parts (3 files)');
    expect(report).toContain('<p:sld>hello</p:sld>');
    expect(report).toContain('sha256:0123456789abcdef');
    expect(report).toContain('[binary payload omitted]');
    expect(report).not.toContain(base64);
    expect(report).not.toContain('data:image/');
    expect(report).not.toContain('base64:');
    // 即使调用方误把 base64 塞进 content，格式化函数也不会把它拼进报告
    expect(formatPackageReport({ ...result, content: { ...result.content, extra: base64 } })).not.toContain(base64);
  });

  it('语义 JSON 中的嵌入字体 base64 被替换为长度 + 摘要', async () => {
    const { jsonToPptx } = await import('@fefeding/ppt-parser');
    const { exportSemanticJson } = await import('../src/inspect');
    const font = 'A'.repeat(2048);
    const buf: any = await jsonToPptx({
      slides: [{ elements: [{ type: 'text', x: 10, y: 10, width: 100, height: 40, text: 'x' }] }],
      fonts: [{ name: 'Embedded', data: font }]
    });
    const json = await exportSemanticJson(buf as Uint8Array);
    expect(json).toContain('Embedded');
    expect(json).toContain('omitted 2048 chars');
    expect(json).toContain('sha256:');
    expect(json).not.toContain(font);
  });
});
