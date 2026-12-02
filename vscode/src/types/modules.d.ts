// The chart renderer is a plain JS asset shared with the parser's browser demo.
declare module '@fefeding/ppt-parser/chart-renderer' {
  export interface ChartInfo {
    [key: string]: unknown;
  }
  export interface ChartRenderer {
    chartInstances?: Map<string, unknown>;
    prepareEChartsOption?(info: ChartInfo): Record<string, unknown> | null;
    renderCharts?(charts: unknown[], host: Element): void;
    [key: string]: unknown;
  }
  export const chartRenderer: ChartRenderer;
}
