/**
 * 放映链路的纯逻辑：从 PPTX HTML 的 data-* 属性解析切换/计时信息，
 * 计算自动换片时间，以及把动画记录映射为 Web Animations API 的 keyframes/options。
 *
 * 这些函数不依赖 DOM / VS Code API，便于单元测试；main.ts 只负责把它们接到放映状态机上。
 */

export interface SlideTiming {
  /** 自动换片时间（毫秒），来自 p:timing 的 afterTime（pptxToHtml 的 data-timing.autoplay） */
  autoAdvanceMs?: number;
  /** 元素动画记录（OOXML spid → target） */
  animations?: any[];
}

/** Web Animations keyframe；放映与纯逻辑层共用同一份类型定义。 */
export interface EntranceFrame {
  opacity?: number;
  transform?: string;
  clipPath?: string;
  offset?: number;
}

export interface EntranceFrames {
  frames: EntranceFrame[];
}

const EMPTY_TIMING: SlideTiming = {};

/**
 * 解析 pptxToHtml 渲染出的 <section class="slide" data-transition="..." data-timing="..."> 片段。
 * 两个属性都是 JSON；解析失败时返回空对象，绝不抛错（放映链路不能因脏数据中断）。
 *
 * data-timing.autoplay 对应生成端 buildTimingNode 的 slide.advanceTime，
 * data-transition.advanceAfterTime 对应 p:transition@advTm；两者不合并，
 * 由 resolveAutoAdvanceMs 按生成端的优先级选择。
 */
export function parseSlideHtmlMeta(html: string | null | undefined): { transition: any | null; timing: SlideTiming } {
  if (!html) return { transition: null, timing: EMPTY_TIMING };
  const attr = (name: string): string | null => {
    // pptxToHtml 输出 data-transition='{"type":"fade"}'：单引号包裹、JSON 内含双引号。
    // 依次尝试单引号 / 双引号包裹，捕获到同类引号为止。
    const single = html.match(new RegExp(`${name}='([^']*)'`));
    if (single) return single[1];
    const double = html.match(new RegExp(`${name}="([^"]*)"`));
    return double ? double[1] : null;
  };
  const parse = (raw: string | null): any => {
    if (!raw) return null;
    try { return JSON.parse(raw); } catch { return null; }
  };
  const transition = parse(attr('data-transition'));
  const timingRaw = parse(attr('data-timing')) || {};
  const timing: SlideTiming = {};
  // autoplay 来自 p:timing@afterTime，单位毫秒（pptxToHtml 直接透传）
  if (typeof timingRaw.autoplay === 'number' && timingRaw.autoplay > 0) {
    timing.autoAdvanceMs = timingRaw.autoplay;
  }
  if (Array.isArray(timingRaw.animations)) timing.animations = timingRaw.animations;
  return { transition, timing };
}

/**
 * 决定当前页自动换片的等待时间（毫秒）。
 * 优先级与生成端 buildTimingNode（slide.advanceTime ?? slide.transition?.advanceAfterTime）
 * 一致：先取 slide.advanceTime，再退回 p:transition@advTm。返回 0 表示不自动换片。
 */
export function computeAutoAdvanceMs(opts: {
  slideAdvanceTime?: number;
  transitionAdvanceAfterTime?: number;
}): number {
  const s = opts.slideAdvanceTime;
  if (typeof s === 'number' && s > 0) return s;
  const t = opts.transitionAdvanceAfterTime;
  if (typeof t === 'number' && t > 0) return t;
  return 0;
}

/**
 * 把「当前模式 + 两种来源」接到 computeAutoAdvanceMs 上，供放映状态机直接调用。
 * 预览模式没有编辑器模型：slide.advanceTime 由 data-timing.autoplay 承载（必须消费它，
 * 否则最常见的自动换片配置不生效）；编辑模式直接读模型；p:transition@advTm 两模式都作回退。
 * 抽成纯函数是为了能断言接线本身，而不只是断言解析。
 */
export function resolveAutoAdvanceMs(opts: {
  editing: boolean;
  slide?: { advanceTime?: number } | null;
  timing?: SlideTiming;
  transition?: { advanceAfterTime?: number } | null;
}): number {
  return computeAutoAdvanceMs({
    slideAdvanceTime: opts.editing ? opts.slide?.advanceTime : opts.timing?.autoAdvanceMs,
    transitionAdvanceAfterTime: opts.transition?.advanceAfterTime
  });
}

/** 编辑模式只认模型上的切换，绝不回退到上次预览解析出的残留值。 */
export function resolveSlideTransition(opts: {
  editing: boolean;
  modelTransition?: any | null;
  previewTransition?: any | null;
}): any | null {
  return opts.editing ? (opts.modelTransition || null) : (opts.previewTransition || null);
}

const MOVE: Record<string, string> = {
  l: 'translateX(-80px)', r: 'translateX(80px)',
  t: 'translateY(-80px)', b: 'translateY(80px)'
};
const CLIP_FROM: Record<string, string> = {
  l: 'inset(0 0 0 100%)', r: 'inset(0 100% 0 0)',
  t: 'inset(100% 0 0 0)', b: 'inset(0 0 100% 0)'
};

/**
 * 解析 SVG path 字符串（PptxAnimation.path / OOXML a:path）为路径端点序列。
 * 位移轨迹只需每条命令的终点：M/L/C/S/Q/T/A 的最后两个数值就是终点，H/V 只改一个轴，
 * Z 回到子路径起点；小写命令按相对坐标累加。非数值的弧线标志位不影响取末尾坐标。
 */
export function svgPathPoints(path: string): { x: number; y: number }[] {
  const points: { x: number; y: number }[] = [];
  let cx = 0, cy = 0, sx = 0, sy = 0;
  const re = /([MmLlHhVvCcSsQqTtAaZz])([^MmLlHhVvCcSsQqTtAaZz]*)/g;
  for (const m of path.matchAll(re)) {
    const cmd = m[1];
    const upper = cmd.toUpperCase();
    const rel = cmd !== upper;
    const nums = (m[2].match(/-?\d*\.?\d+(?:[eE][-+]?\d+)?/g) || []).map(Number);
    if (upper === 'Z') {
      cx = sx; cy = sy;
      points.push({ x: cx, y: cy });
      continue;
    }
    if (!nums.length) continue;
    let nx = cx, ny = cy;
    if (upper === 'H') nx = nums[0] + (rel ? cx : 0);
    else if (upper === 'V') ny = nums[0] + (rel ? cy : 0);
    else if (nums.length >= 2) {
      nx = nums[nums.length - 2] + (rel ? cx : 0);
      ny = nums[nums.length - 1] + (rel ? cy : 0);
    } else continue;
    // M 后跟多组坐标时为隐式 L，起点取第一组
    if (upper === 'M') {
      if (nums.length >= 4) {
        nx = nums[0] + (rel ? cx : 0);
        ny = nums[1] + (rel ? cy : 0);
      }
      sx = nx; sy = ny;
    }
    cx = nx; cy = ny;
    points.push({ x: cx, y: cy });
  }
  return points;
}

/**
 * 动画记录 → keyframes。补上主库已建模但原播放器缺失的 `path`（动作路径）类：
 * PptxAnimation.path 是 SVG path 字符串，按路径端点生成位移轨迹；
 * 没有可解析的 path 时退化为按 direction 的平移。
 */
export function presentationKeyframes(a: any): EntranceFrames {
  const dir = a.direction || 'l';
  const type = a.type || 'fadeIn';
  const cls = a.presetClass || 'entr';

  if (cls === 'path') {
    const points = typeof a.path === 'string' ? svgPathPoints(a.path) : [];
    if (points.length >= 2) {
      // 首尾回到起点：fill:'both' 时动画结束后元素仍在原位，不残留位移
      const stops = [...points, points[0]];
      return {
        frames: stops.map((p, i) => ({
          opacity: 1,
          transform: `translate(${p.x}px, ${p.y}px)`,
          offset: i / (stops.length - 1)
        }))
      };
    }
    return { frames: [{ opacity: 1, transform: 'translate(0px, 0px)' }, { opacity: 1, transform: MOVE[dir] || MOVE.l }] };
  }
  if (cls === 'mediacall') {
    // 媒体调用没有可见的形状变化，保持占位（不改变视觉）
    return { frames: [{ opacity: 1 }, { opacity: 1 }] };
  }
  if (cls === 'emph') {
    switch (type) {
      case 'grow': return { frames: [
        { opacity: 1, transform: 'scale(1)', offset: 0 },
        { opacity: 1, transform: 'scale(1.3)', offset: 0.7 },
        { opacity: 1, transform: 'scale(1)', offset: 1 }
      ] };
      case 'shake': return { frames: [
        { opacity: 1, transform: 'translateX(0)', offset: 0 },
        { opacity: 1, transform: 'translateX(-11px)', offset: 0.16 },
        { opacity: 1, transform: 'translateX(11px)', offset: 0.32 },
        { opacity: 1, transform: 'translateX(-9px)', offset: 0.48 },
        { opacity: 1, transform: 'translateX(9px)', offset: 0.62 },
        { opacity: 1, transform: 'translateX(-5px)', offset: 0.76 },
        { opacity: 1, transform: 'translateX(5px)', offset: 0.9 },
        { opacity: 1, transform: 'translateX(0)', offset: 1 }
      ] };
      case 'flash': return { frames: [
        { opacity: 1, offset: 0 }, { opacity: 0, offset: 0.25 }, { opacity: 1, offset: 0.5 },
        { opacity: 0, offset: 0.75 }, { opacity: 1, offset: 1 }
      ] };
      default: return { frames: [
        { opacity: 1, transform: 'scale(1)', offset: 0 },
        { opacity: 1, transform: 'scale(1.12)', offset: 0.5 },
        { opacity: 1, transform: 'scale(1)', offset: 1 }
      ] };
    }
  }
  if (cls === 'exit') {
    switch (type) {
      case 'fadeOut': return { frames: [{ opacity: 1 }, { opacity: 0 }] };
      case 'wipeOut':
      case 'wipe': return { frames: [{ opacity: 1, clipPath: 'none' }, { opacity: 1, clipPath: CLIP_FROM[dir] || CLIP_FROM.l }] };
      case 'zoomOut':
      case 'zoom': return { frames: [{ opacity: 1, transform: 'scale(1)' }, { opacity: 0, transform: 'scale(0.3)' }] };
      default: return { frames: [{ opacity: 1, transform: 'translateX(0)' }, { opacity: 0, transform: MOVE[dir] || MOVE.l }] };
    }
  }
  // entrance
  switch (type) {
    case 'flyIn':
    case 'fly': return { frames: [{ opacity: 0, transform: MOVE[dir] || MOVE.l }, { opacity: 1 }] };
    case 'wipeIn':
    case 'wipe': return { frames: [{ opacity: 1, clipPath: CLIP_FROM[dir] || CLIP_FROM.l }, { opacity: 1, clipPath: 'inset(0 0 0 0)' }] };
    case 'zoomIn':
    case 'zoom': return { frames: [{ opacity: 0, transform: 'scale(0.3)' }, { opacity: 1 }] };
    case 'riseUp': return { frames: [{ opacity: 0, transform: 'translateY(60px)' }, { opacity: 1 }] };
    case 'bounceIn':
    case 'bounce': {
      const fromBelow = dir === 'b';
      const top = fromBelow ? 'translateY(120px)' : 'translateY(-120px)';
      const rebound = (px: number) => `translateY(${fromBelow ? px : -px}px)`;
      return { frames: [
        { opacity: 0, transform: top, offset: 0 },
        { opacity: 1, transform: 'translateY(0)', offset: 0.4 },
        { opacity: 1, transform: rebound(28), offset: 0.58 },
        { opacity: 1, transform: 'translateY(0)', offset: 0.73 },
        { opacity: 1, transform: rebound(12), offset: 0.87 },
        { opacity: 1, transform: 'translateY(0)', offset: 1 }
      ] };
    }
    default: return { frames: [{ opacity: 0 }, { opacity: 1 }] };
  }
}

/**
 * 把动画记录的 repeat 字段映射为 Web Animations 的 iterations（'indefinite' → Infinity）。
 * 生成端写 repeatCount = Math.round(repeat * 1000)、解析端 /1000 还原，说明 repeat 本身就是
 * 总播放次数；WAA 的 iterations 同样是总次数，不能再 +1（否则每次都多播一遍）。
 */
export function animationIterations(a: any): number {
  const r = a && a.repeat;
  if (r === 'indefinite') return Infinity;
  const n = Number(r);
  if (Number.isFinite(n) && n > 0) return n;
  return 1;
}
