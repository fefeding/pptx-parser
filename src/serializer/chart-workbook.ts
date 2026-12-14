/**
 * 图表内嵌工作簿回读。
 *
 * OOXML 的 c:numRef / c:strRef 允许只写 c:f（指向 ppt/embeddings/*.xlsx），
 * c:numCache / c:strCache 是可选缓存。本库此前只读缓存，导致这类图表数据为空。
 * 这里在解析 chartN.xml 后按 c:f 把工作簿单元格回填成缓存节点，后续所有消费方
 * （extractChart / genChart / extractChartsFromSlide）无需改动即可读到数据。
 */

import JSZip from 'jszip';
import { PPTXXmlUtils } from '../utils/xml';

type CellValue = string | number;
type SheetCells = Record<string, CellValue>;
type WorkbookCells = Record<string, SheetCells>;

function asArray(v: any): any[] {
    return v === undefined || v === null ? [] : (Array.isArray(v) ? v : [v]);
}

/** tXml 的叶子值有时是字符串，有时包在 innerText / text 中 */
function textOf(node: any): string | undefined {
    if (node === undefined || node === null) return undefined;
    if (typeof node === 'string' || typeof node === 'number') return String(node);
    if (typeof node.innerText === 'string') return node.innerText;
    if (typeof node.text === 'string') return node.text;
    if (typeof node['c:v'] !== 'undefined') return textOf(node['c:v']);
    if (typeof node['v'] !== 'undefined') return textOf(node['v']);
    return undefined;
}

/** 递归收集 <t> 文本（sharedStrings 的富文本 si 可能拆成多个 r/t） */
function collectText(node: any): string {
    if (node === undefined || node === null) return '';
    if (typeof node === 'string') return node;
    if (Array.isArray(node)) return node.map(collectText).join('');
    let out = '';
    for (const key of Object.keys(node)) {
        if (key === 'attrs' || key === 'pos' || key === 'order' || key === 'innerText') continue;
        if (key === 't' || key === 'c:t') out += textOf(node[key]) ?? '';
        else out += collectText(node[key]);
    }
    return out;
}

/** 相对 ZIP 部件路径解析（../embeddings/workbook1.xlsx → ppt/embeddings/workbook1.xlsx） */
function resolveZipPath(basePart: string, target: string): string {
    if (!target) return '';
    if (/^[a-z][a-z0-9+.-]*:/i.test(target)) return target;
    const stack = target.startsWith('/') ? [] as string[] : basePart.split('/').slice(0, -1);
    for (const seg of target.replace(/^\/+/, '').split('/')) {
        if (!seg || seg === '.') continue;
        if (seg === '..') stack.pop();
        else stack.push(seg);
    }
    return stack.join('/');
}

/** 在 tXml 结果里按根标签定位节点（readXmlFile 对 ?xml 的处理在不同版本有差异） */
function rootNode(xml: any, tag: string): any {
    if (!xml) return undefined;
    if (xml[tag]) return xml[tag];
    const queue: any[] = [xml];
    const seen = new Set<any>();
    while (queue.length) {
        const cur = queue.shift();
        if (!cur || typeof cur !== 'object' || seen.has(cur)) continue;
        seen.add(cur);
        if (cur[tag]) return cur[tag];
        for (const key of Object.keys(cur)) {
            if (key === 'attrs' || key === 'pos') continue;
            const v = cur[key];
            if (v && typeof v === 'object') queue.push(v);
        }
    }
    return undefined;
}

function attr(node: any, name: string): string | undefined {
    const raw = node && node.attrs ? node.attrs[name] : undefined;
    return raw === undefined ? undefined : String(raw);
}

/** 定位 chartN.xml 引用的嵌入 xlsx 部件：优先 c:externalData@r:id，其次 oleObject 关系 */
async function findWorkbookPart(zip: JSZip, chartPart: string, chartXml: any): Promise<string | undefined> {
    const dir = chartPart.replace(/[^/]+$/, '');
    const name = chartPart.split('/').pop() || '';
    const relsPath = `${dir}_rels/${name}.rels`;
    const relsXml = await PPTXXmlUtils.readXmlFile(zip, relsPath);
    const relationships = asArray(rootNode(relsXml, 'Relationships')?.Relationship);
    const externalId = attr(rootNode(chartXml, 'c:chartSpace')?.['c:externalData'], 'r:id');

    for (const rel of relationships) {
        const id = attr(rel, 'Id');
        const target = attr(rel, 'Target') || '';
        if (externalId && id === externalId) return resolveZipPath(chartPart, target);
    }
    for (const rel of relationships) {
        const type = attr(rel, 'Type') || '';
        const target = attr(rel, 'Target') || '';
        if (/oleObject/i.test(type) && /\.xlsx$/i.test(target)) return resolveZipPath(chartPart, target);
    }
    return undefined;
}

/** 读取 xlsx 的全部工作表单元格（共享字符串 + inlineStr + 数值） */
async function readWorkbook(zip: JSZip, part: string): Promise<WorkbookCells | undefined> {
    const file = zip.file(part);
    if (!file) return undefined;
    let wbZip: JSZip;
    try {
        wbZip = await JSZip.loadAsync(await file.async('uint8array'));
    } catch {
        return undefined;
    }

    const sstXml = await PPTXXmlUtils.readXmlFile(wbZip, 'xl/sharedStrings.xml');
    const sharedStrings = asArray(rootNode(sstXml, 'sst')?.si).map(collectText);

    const wbXml = await PPTXXmlUtils.readXmlFile(wbZip, 'xl/workbook.xml');
    const sheetsNode = rootNode(wbXml, 'workbook')?.sheets;
    const relsXml = await PPTXXmlUtils.readXmlFile(wbZip, 'xl/_rels/workbook.xml.rels');
    const relMap: Record<string, string> = {};
    for (const rel of asArray(rootNode(relsXml, 'Relationships')?.Relationship)) {
        const id = attr(rel, 'Id');
        const target = attr(rel, 'Target');
        if (id && target) relMap[id] = resolveZipPath('xl/workbook.xml', target);
    }

    const out: WorkbookCells = {};
    const sheets = asArray(sheetsNode?.sheet);
    if (!sheets.length) return undefined;
    for (const sheet of sheets) {
        const name = attr(sheet, 'name') || 'Sheet1';
        const rid = attr(sheet, 'r:id') || attr(sheet, 'id') || '';
        const sheetPart = relMap[rid] || 'xl/worksheets/sheet1.xml';
        const sheetXml = await PPTXXmlUtils.readXmlFile(wbZip, sheetPart);
        const cells: SheetCells = {};
        for (const row of asArray(rootNode(sheetXml, 'worksheet')?.sheetData?.row)) {
            for (const cell of asArray(row?.c)) {
                const ref = attr(cell, 'r');
                if (!ref) continue;
                const type = attr(cell, 't');
                let value: CellValue | undefined;
                if (type === 's') {
                    const idx = Number(textOf(cell?.v));
                    value = sharedStrings[idx];
                } else if (type === 'inlineStr') {
                    value = collectText(cell?.is);
                } else {
                    const raw = textOf(cell?.v);
                    if (raw !== undefined && raw !== '') {
                        const n = Number(raw);
                        value = type === 'str' || type === 'e' || !Number.isFinite(n) ? raw : n;
                    }
                }
                if (value !== undefined) cells[ref] = value;
            }
        }
        out[name] = cells;
    }
    return Object.keys(out).length ? out : undefined;
}

function colToIndex(col: string): number {
    let n = 0;
    for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
}
function indexToCol(index: number): string {
    let n = index, s = '';
    while (n > 0) {
        const rem = (n - 1) % 26;
        s = String.fromCharCode(65 + rem) + s;
        n = Math.floor((n - 1) / 26);
    }
    return s;
}

/** 解析 c:f（如 'Sheet 1'!$B$2:$B$5,$D$2:$D$5）并取出单元格值，顺序按行优先 */
function resolveFormula(formula: string, wb: WorkbookCells): (CellValue | undefined)[] {
    const f = String(formula || '').trim().replace(/^=/, '');
    if (!f) return [];
    let sheetName: string | undefined;
    let refs = f;
    const quoted = f.match(/^'((?:[^']|'')+)'!([\s\S]+)$/);
    const plain = f.match(/^([^'!,]+)!([\s\S]+)$/);
    if (quoted) {
        sheetName = quoted[1].replace(/''/g, "'");
        refs = quoted[2];
    } else if (plain) {
        sheetName = plain[1];
        refs = plain[2];
    }
    const cells = wb[sheetName || Object.keys(wb)[0]];
    if (!cells) return [];

    const out: (CellValue | undefined)[] = [];
    for (const ref of refs.split(',')) {
        const m = ref.trim().match(/^\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/);
        if (!m) continue;
        const c1 = colToIndex(m[1]);
        const c2 = colToIndex(m[3] || m[1]);
        const r1 = Number(m[2]);
        const r2 = Number(m[4] || m[2]);
        for (let r = r1; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) {
                // 保留空单元格占位，否则 idx 会塌陷、后续数据点整体前移一位
                out.push(cells[`${indexToCol(c)}${r}`]);
            }
        }
    }
    return out;
}

function buildCache(values: (CellValue | undefined)[], numeric: boolean): any {
    const pts = values
        .map((v, idx) => ({
            attrs: { idx: String(idx) },
            'c:v': v === undefined ? '' : numeric
                ? (Number.isFinite(Number(v)) ? String(Number(v)) : '')
                : String(v)
        }))
        .filter((p) => p['c:v'] !== ''); // 空/非数值点跳过，但保留其余点的原始 idx
    const cache: any = { 'c:ptCount': { attrs: { val: String(pts.length) } }, 'c:pt': pts };
    // CT_NumData 有 formatCode（此处按仓库惯例写 c:fmtCode）；CT_StrData 没有该节点。
    if (numeric) {
        return { 'c:fmtCode': 'General', ...cache };
    }
    return cache;
}

/** 递归把缺少缓存的 numRef/strRef 按 c:f 从工作簿回填 */
function hydrateNode(node: any, wb: WorkbookCells): void {
    if (!node || typeof node !== 'object') return;
    for (const key of Object.keys(node)) {
        if (key === 'attrs' || key === 'pos' || key === 'innerText') continue;
        const child = node[key];
        if (key === 'c:numRef' || key === 'c:strRef') {
            const numeric = key === 'c:numRef';
            const cacheKey = numeric ? 'c:numCache' : 'c:strCache';
            if (child && !child[cacheKey]) {
                const formula = textOf(child['c:f']);
                if (formula) {
                    const values = resolveFormula(formula, wb);
                    if (values.length) child[cacheKey] = buildCache(values, numeric);
                }
            }
        }
        for (const item of asArray(child)) hydrateNode(item, wb);
    }
}

/** 只有存在「有 c:f 但无缓存」的引用时才需要读工作簿，避免给每个正常图表都解压 xlsx */
function needsHydration(node: any): boolean {
    if (!node || typeof node !== 'object') return false;
    for (const key of Object.keys(node)) {
        if (key === 'attrs' || key === 'pos' || key === 'innerText') continue;
        const child = node[key];
        if (key === 'c:numRef' || key === 'c:strRef') {
            const cacheKey = key === 'c:numRef' ? 'c:numCache' : 'c:strCache';
            if (child && !child[cacheKey] && textOf(child['c:f'])) return true;
        }
        for (const item of asArray(child)) if (needsHydration(item)) return true;
    }
    return false;
}

/** 同一次解析里多条链路会读同一个 chart 部件，工作簿解压/解析结果按 zip+部件复用 */
const workbookCache = new WeakMap<JSZip, Map<string, Promise<WorkbookCells | undefined>>>();

/**
 * 若 chartN.xml 存在只含 c:f 的引用，读取内嵌工作簿并把缓存写入 chartXml（原地修改）。
 * 找不到工作簿/公式/单元格时保持原样，不影响既有行为。
 */
export async function hydrateChartCaches(zip: JSZip, chartPart: string, chartXml: any): Promise<boolean> {
    if (!chartXml || !zip || !chartPart || !needsHydration(chartXml)) return false;
    try {
        let byPart = workbookCache.get(zip);
        if (!byPart) { byPart = new Map(); workbookCache.set(zip, byPart); }
        let pending = byPart.get(chartPart);
        if (!pending) {
            pending = (async () => {
                const part = await findWorkbookPart(zip, chartPart, chartXml);
                return part ? readWorkbook(zip, part) : undefined;
            })();
            byPart.set(chartPart, pending);
        }
        const wb = await pending;
        if (!wb) return false;
        hydrateNode(chartXml, wb);
        return true;
    } catch {
        return false;
    }
}
