/**
 * 字符串 / dataURL 工具。下沉自编辑器 util.js（纯逻辑、无 DOM 依赖）。
 */

/**
 * PPTX 字体名 -> 跨平台等价字体。
 * macOS/设计工具导出的字体名（如 Kaiti SC）在 Windows/浏览器里通常不存在，
 * 若原样写入 font-family，浏览器会退回默认衬线/无衬线字体，导致中文字形、
 * 粗细、数字倾斜与换行位置整体跑偏。命中时把等价系统字体补到字体栈后面，
 * 保留原字体名优先，未命中时行为不变。
 *
 * Kaiti SC 是 macOS 的华文楷体，Windows 对应 STKaiti；中易楷体 KaiTi 字形
 * 明显更方、更粗，因此 STKaiti 必须排在 KaiTi 前面。
 */
const FONT_FAMILY_ALIASES: Record<string, string[]> = {
    'kaiti sc': ['STKaiti', 'KaiTi', '楷体', '楷体_GB2312', 'serif'],
    'kaiti tc': ['STKaiti', 'KaiTi', '楷体', 'serif'],
    'kaiti': ['STKaiti', 'KaiTi', '楷体', 'serif'],
    'stkaiti': ['STKaiti', 'KaiTi', '楷体', 'serif'],
    'songti sc': ['STSong', 'SimSun', '宋体', 'NSimSun', 'serif'],
    'st song': ['STSong', 'SimSun', '宋体', 'serif'],
    'heiti sc': ['STHeiti', 'SimHei', '黑体', 'Microsoft YaHei', 'sans-serif'],
    'pingfang sc': ['Microsoft YaHei', '微软雅黑', 'sans-serif'],
    'hiragino sans gb': ['Microsoft YaHei', '微软雅黑', 'sans-serif']
};

/** 把字体名（含别名栈）转成可直接拼进 `font-family:` 的 CSS 值 */
export function fontFamilyStack(typeface: string, customAlias?: string): string {
    // 输出不含引号/逗号/分号：HTML 渲染端用 style='...'（单引号），导出 HTML 端用 style="..."（双引号），
    // 一旦字体名带引号就会提前闭合属性，导致整条 font-family 声明被浏览器丢弃。
    // CSS 标识符允许空格、连字符与非 ASCII 字符，故中文别名可直接写成 楷体 这类形式。
    const clean = (f: string) => String(f).trim().replace(/["';,()]/g, '').trim();
    const valid = (f: string) => f && /^[A-Za-z0-9_\-\u0080-\uFFFF ]+$/.test(f);
    // 调用方显式指定字体栈时原样使用（仍补符号字体以修正箭头字形）
    if (customAlias) {
        const parts = customAlias.split(',').map(clean).filter(valid);
        if (!parts.includes('pptx-symbol')) parts.push('pptx-symbol');
        return parts.join(', ');
    }
    const face = clean(typeface);
    const isKaiti = face.toLowerCase().includes('kaiti');
    // 楷体字体的西文/数字在 macOS 原字体里是手写斜体，Windows 的 STKaiti 却是直立衬线数字；
    // 把 ASCII 交给 pptx-kaiti-latin（本地 Segoe Script），中文字形仍走楷体。
    const families = isKaiti
        ? ['pptx-kaiti-latin', face, 'pptx-symbol', ...(FONT_FAMILY_ALIASES[face.toLowerCase()] ?? [])]
        : [face, 'pptx-symbol', ...(FONT_FAMILY_ALIASES[face.toLowerCase()] ?? [])];
    return families.filter(valid).join(', ');
}

/**
 * 文字应使用的旋转角度（度）。
 *
 * a:xfrm@rot 与 flipH/flipV 共同组成形状变换 R(rot)·Fh·Fv；PowerPoint/WPS
 * 只把翻转作用于形状几何，文字始终保持可读（不作镜像）。当恰好只有一个翻转时，
 * 净变换是一次镜像（det = -1），不含独立的旋转分量，因此文字必须保持正立：
 * 典型例子是 WPS 导出的 `rot="10800000" flipV="1"` 标签，若照搬 rot 会得到 180° 倒置文字。
 * 无翻转或双翻转（等价于 180° 旋转）时，文字仍随 rot 一起旋转。
 */
export function textRotationDeg(rotation: number, flipH?: boolean, flipV?: boolean): number {
    const mirrored = Boolean(flipH) !== Boolean(flipV);
    return mirrored ? 0 : rotation;
}

/** HTML 转义 */
export function escapeHtml(s: unknown): string {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c] as string));
}

/** dataURL → 裸 base64 */
export function stripDataUrl(dataUrl: string): string {
  if (typeof dataUrl !== 'string') return '';
  const i = dataUrl.indexOf(',');
  return i >= 0 ? dataUrl.slice(i + 1) : dataUrl;
}

/** dataURL → 扩展名（jpg/png/svg/...），无法识别回退 fallback */
export function extOfDataUrl(dataUrl: string, fallback = 'png'): string {
  const m = /^data:image\/([a-zA-Z0-9.+-]+)/.exec(String(dataUrl || ''));
  if (!m) return fallback;
  const e = m[1].toLowerCase();
  return e === 'jpeg' ? 'jpg' : e === 'svg+xml' ? 'svg' : e;
}
