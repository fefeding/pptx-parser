import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { ChartRenderer } from '../examples/chart-lib/chart-renderer.js';
import { pptxToHtml } from '../src/index';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const WEALTH = path.resolve(__dirname, '../examples', '财富管理业绩总览-段落合并版(1).pptx');

describe('chart-renderer 选项构建', () => {
  const r = new ChartRenderer();
  it('scatter 生成散点 series', () => {
    const info = {
      chartId: 'c1', type: 'scatterChart', title: '',
      data: [
        { key: 'S1', xlabels: [], values: [{ x: 1, y: 10 }, { x: 2, y: 20 }] },
        { key: 'S2', xlabels: [], values: [{ x: 1, y: 5 }, { x: 2, y: 15 }] }
      ],
      style: { legend: { position: 'right' } }
    };
    const opt = r.prepareEChartsOption(info as any);
    console.log('SCATTER OPT', JSON.stringify(opt?.series));
    expect(opt?.series?.[0]?.type).toBe('scatter');
    expect(opt?.xAxis?.type).toBe('value');
    expect(JSON.stringify(opt?.series?.[0]?.data)).toContain('[1,10]');
  });
  it('趋势线：linear 追加虚线 series 且线性拟合正确', () => {
    const info = {
      chartId: 'c3', type: 'lineChart', title: '',
      data: [{ key: 'S', xlabels: ['a', 'b', 'c', 'd'], values: [{ y: 2 }, { y: 4 }, { y: 6 }, { y: 8 }] }],
      style: { legend: { position: 'right' } },
      trendlines: [[{ type: 'linear' }]]
    };
    const opt = r.prepareEChartsOption(info as any);
    const tl = opt?.series?.[1];
    expect(tl?.type).toBe('line');
    expect(tl?.showSymbol).toBe(false);
    expect(tl?.lineStyle?.type).toBe('dashed');
    expect(tl?.data?.[0]).toBeCloseTo(2);
    expect(tl?.data?.[3]).toBeCloseTo(8);
  });
  it('趋势线：forward/backward 扩展类目轴并补齐原 series', () => {
    const info = {
      chartId: 'c4', type: 'lineChart', title: '',
      data: [{ key: 'S', xlabels: ['a', 'b'], values: [{ y: 1 }, { y: 3 }] }],
      style: { legend: { position: 'right' } },
      trendlines: [[{ type: 'linear', backward: 1, forward: 2 }]]
    };
    const opt = r.prepareEChartsOption(info as any);
    expect(opt?.xAxis?.data?.length).toBe(5);
    expect(opt?.series?.[0]?.data?.length).toBe(5);
    expect(opt?.series?.[1]?.data?.length).toBe(5);
    expect(opt?.series?.[0]?.data?.[0]).toBeNull();
    expect(opt?.series?.[1]?.data?.[0]).toBeCloseTo(-1);
    expect(opt?.series?.[1]?.data?.[4]).toBeCloseTo(7);
  });
  it('趋势线：poly / movingAvg 可拟合，非法数据不生成 series', () => {
    const info = {
      chartId: 'c5', type: 'lineChart', title: '',
      data: [{ key: 'S', xlabels: ['a', 'b', 'c'], values: [{ y: 1 }, { y: 4 }, { y: 9 }] }],
      style: { legend: { position: 'right' } },
      trendlines: [[{ type: 'poly', order: 2 }, { type: 'movingAvg', period: 2 }]]
    };
    const opt = r.prepareEChartsOption(info as any);
    expect(opt?.series).toHaveLength(3);
    expect(opt?.series?.[1]?.smooth).toBe(true);
    expect(opt?.series?.[2]?.data?.[0]).toBe(1);
    expect(opt?.series?.[2]?.data?.[1]).toBeCloseTo(2.5);

    const bad = r.prepareEChartsOption({ ...info, chartId: 'c6', data: [{ key: 'S', xlabels: [], values: [] }] } as any);
    expect(bad?.series).toHaveLength(1); // 只有原 series，点数不足不生成趋势线
    expect(bad?.series?.[1]).toBeUndefined();
  });
  it('无轴标签/图例时遵循 OOXML 默认 plotArea 边距', () => {
    const info = {
      chartId: 'grid', type: 'barChart', title: '',
      data: [{ key: 'S', values: [{ y: 1 }, { y: 2 }] }],
      style: {
        categoryAxis: { showLabels: false },
        valueAxis: { showLabels: false },
        gapWidth: 140
      }
    };
    expect(r.getGridConfig(info as any)).toEqual({
      left: '11%', right: '12%', top: '10%', bottom: '14%', containLabel: true
    });
  });

  it('inside 数据标签按柱宽折行并保留非粗体字形', () => {
    const info = {
      chartId: 'lbl', type: 'barChart', title: '',
      data: [{ key: 'S', values: [{ y: 4.9 }, { y: 8.2 }] }],
      style: { categoryAxis: { showLabels: false }, valueAxis: { showLabels: false }, gapWidth: 140 },
      dataLabels: {
        showValue: true, position: 'ctr', numberFormat: '0.0;-0.0;;',
        fontSize: 9.333333333333332, fontFamily: 'Kaiti SC, STKaiti',
        fontWeight: 'normal', color: '#161616'
      }
    };
    const viewport = { width: 131.9, height: 120.2 };
    const barPx = r.getBarPixelWidth(info as any, 'bar', viewport);
    expect(barPx).toBeCloseTo(21.16, 1);
    const label = r.prepareEChartsOption(info as any, viewport)?.series?.[0]?.label;
    expect(label.fontWeight).toBe('normal');
    expect(label.overflow).toBe('breakAll');
    expect(label.align).toBe('center');
    expect(label.width).toBeCloseTo(12.76, 1);
    // 无容器尺寸时不做折行，保持其它调用方行为不变
    const plain = r.prepareEChartsOption(info as any)?.series?.[0]?.label;
    expect(plain.overflow).toBeUndefined();
  });

  it('c:dLbls 未声明粗体时数据标签使用 normal 字重', async () => {
    if (!fs.existsSync(WEALTH)) return;
    const res: any = await pptxToHtml(fs.readFileSync(WEALTH), { mediaProcess: false } as any);
    expect(res.charts[1].dataLabels.fontWeight).toBeUndefined();
    const opt = r.prepareEChartsOption(res.charts[1], { width: 131.9, height: 120.2 });
    expect(opt?.series?.[0]?.label?.fontWeight).toBe('normal');
    expect(opt?.series?.[0]?.label?.overflow).toBe('breakAll');
  });

  it('stock 生成蜡烛 series', () => {
    const info = {
      chartId: 'c2', type: 'stockChart', title: '',
      data: [
        { key: 'K', xlabels: ['d1', 'd2'], values: [[1, 1.5, 0.5, 2], [2, 2.5, 1.5, 3]] }
      ],
      style: { legend: { position: 'right' } }
    };
    const opt = r.prepareEChartsOption(info as any);
    console.log('STOCK OPT', JSON.stringify(opt?.series));
    expect(opt?.series?.[0]?.type).toBe('candlestick');
    expect(JSON.stringify(opt?.series?.[0]?.data)).toContain('[1,1.5,0.5,2]');
  });
});
