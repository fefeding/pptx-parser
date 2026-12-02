/**
 * 弧形箭头路径计算模块
 *
 * 从 shape.ts 提取的四个自包含几何计算函数：给定形状节点与宽高，
 * 按 OOXML 预设 adj 公式生成 curvedDownArrow / curvedLeftArrow /
 * curvedRightArrow / curvedUpArrow 的 SVG path d 字符串。
 *
 * 本模块是纯函数集合，只依赖 XML 读取工具、SLIDE_FACTOR 与
 * path-generators 中的圆弧函数，不持有闭包状态；返回的字符串与原
 * shape.ts 内联实现逐字一致。
 */

import { PPTXXmlUtils } from '../utils/xml';
import { SLIDE_FACTOR } from '../core/constants';
import { shapeArc, shapeArcAlt } from './path-generators';
import type { XmlNode } from '../core/types';

/**
 * 生成 curvedDownArrow 预设形状的 SVG path d 字符串。
 * 与原 shape.ts switch case 内联实现逐字一致，仅将 PPTXShapeUtils.shapeArc*
 * 替换为直接导入的同名函数引用。
 */
export function buildCurvedDownArrowPath(node: XmlNode | undefined, w: any, h: any, drawW: any, drawH: any): string {
    // 下弧形箭头使用drawW和drawH（原始尺寸）进行形状计算
    const shapAdjst_ary = PPTXXmlUtils.getTextByPathList(node, ["p:spPr", "a:prstGeom", "a:avLst", "a:gd"]);
    let sAdj1, adj1 = 25000 * SLIDE_FACTOR;
    let sAdj2, adj2 = 50000 * SLIDE_FACTOR;
    let sAdj3, adj3 = 25000 * SLIDE_FACTOR;
    const cnstVal1 = 50000 * SLIDE_FACTOR;
    const cnstVal2 = 100000 * SLIDE_FACTOR;
    if (shapAdjst_ary !== undefined) {
        for (const i of shapAdjst_ary.keys()){
            const sAdj_name = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "name"]);
            if (sAdj_name == "adj1") {
                sAdj1 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj1 = parseInt(sAdj1.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj2") {
                sAdj2 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj2 = parseInt(sAdj2.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj3") {
                sAdj3 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj3 = parseInt(sAdj3.substr(4)) * SLIDE_FACTOR;
            }
        }
    }
    // 使用drawW和drawH进行形状计算
    let cw = (drawW !== undefined) ? drawW : w;
    let ch = (drawH !== undefined) ? drawH : h;
    var vc = ch / 2, hc = cw / 2, wd2: any = cw / 2, r: any = cw, b: any = ch, l = 0, t = 0, c3d4 = 270, cd2: any = 180, cd4: any = 90;
    const ss = Math.min(cw, ch);
    var maxAdj2, a2, a1, th, aw, q1, wR, q7, q8, q9, q10, q11, idy, maxAdj3, a3, ah, x3, q2, q3, q4, q5, dx, x5, x7, q6, dh, x4, x8: any, aw2, x6, y1, swAng, mswAng, iy, ix, q12, dang2, stAng, stAng2, swAng2, swAng3;

    // 辅助函数：格式化数字为2位小数
    function fmt(num: any) {
        return parseFloat(num.toFixed(2));
    }

    maxAdj2 = cnstVal1 * cw / ss;
    a2 = (adj2 < 0) ? 0 : (adj2 > maxAdj2) ? maxAdj2 : adj2;
    a1 = (adj1 < 0) ? 0 : (adj1 > cnstVal2) ? cnstVal2 : adj1;
    th = ss * a1 / cnstVal2;
    aw = ss * a2 / cnstVal2;
    q1 = (th + aw) / 4;
    wR = wd2 - q1;
    q7 = wR * 2;
    q8 = q7 * q7;
    q9 = th * th;
    q10 = q8 - q9;
    q11 = Math.sqrt(q10);
    idy = q11 * ch / q7;
    maxAdj3 = cnstVal2 * idy / ss;
    a3 = (adj3 < 0) ? 0 : (adj3 > maxAdj3) ? maxAdj3 : adj3;
    ah = ss * adj3 / cnstVal2;
    x3 = wR + th;
    q2 = ch * ch;
    q3 = ah * ah;
    q4 = q2 - q3;
    q5 = Math.sqrt(q4);
    dx = q5 * wR / ch;
    x5 = wR + dx;
    x7 = x3 + dx;
    q6 = aw - th;
    dh = q6 / 2;
    x4 = x5 - dh;
    x8 = x7 + dh;
    aw2 = aw / 2;
    x6 = r - aw2;
    y1 = b - ah;
    swAng = Math.atan(dx / ah);
    const swAngDeg = swAng * 180 / Math.PI;
    mswAng = -swAngDeg;
    iy = b - idy;
    ix = (wR + x3) / 2;
    q12 = th / 2;
    dang2 = Math.atan(q12 / idy);
    const dang2Deg = dang2 * 180 / Math.PI;
    stAng = c3d4 + swAngDeg;
    stAng2 = c3d4 - dang2Deg;
    swAng2 = dang2Deg - cd4;
    swAng3 = cd4 + dang2Deg;
    //var cX = x5 - Math.cos(stAng*Math.PI/180) * wR;
    //var cY = y1 - Math.sin(stAng*Math.PI/180) * h;

    // 格式化所有坐标值
    x6 = fmt(x6);
    b = fmt(b);
    x4 = fmt(x4);
    y1 = fmt(y1);
    x5 = fmt(x5);
    x3 = fmt(x3);
    t = fmt(t);
    th = fmt(th);
    x8 = fmt(x8);
    wR = fmt(wR);
    ch = fmt(ch);

    let d_val = `M${x6},${b} L${x4},${y1} L${x5},${y1}${shapeArc(wR, ch, wR, ch, stAng, (stAng + mswAng), false).replace("M", "L")} L${x3},${t}${shapeArc(x3, ch, wR, ch, c3d4, (c3d4 + swAngDeg), false).replace("M", "L")} L${fmt(x5 + th)},${y1} L${x8},${y1} zM${x3},${t}${shapeArc(x3, ch, wR, ch, stAng2, (stAng2 + swAng2), false).replace("M", "L")}${shapeArc(wR, ch, wR, ch, cd2, (cd2 + swAng3), false).replace("M", "L")}`;

    return d_val;
}

/**
 * 生成 curvedLeftArrow 预设形状的 SVG path d 字符串。
 * 与原 shape.ts switch case 内联实现逐字一致，仅将 PPTXShapeUtils.shapeArc*
 * 替换为直接导入的同名函数引用。
 */
export function buildCurvedLeftArrowPath(node: XmlNode | undefined, w: any, h: any, drawW: any, drawH: any): string {
    // 左弧形箭头使用drawW和drawH（原始尺寸）进行形状计算
    const shapAdjst_ary = PPTXXmlUtils.getTextByPathList(node, ["p:spPr", "a:prstGeom", "a:avLst", "a:gd"]);
    let sAdj1, adj1 = 25000 * SLIDE_FACTOR;
    let sAdj2, adj2 = 50000 * SLIDE_FACTOR;
    let sAdj3, adj3 = 25000 * SLIDE_FACTOR;
    const cnstVal1 = 50000 * SLIDE_FACTOR;
    const cnstVal2 = 100000 * SLIDE_FACTOR;
    if (shapAdjst_ary !== undefined) {
        for (const i of shapAdjst_ary.keys()){
            const sAdj_name = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "name"]);
            if (sAdj_name == "adj1") {
                sAdj1 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj1 = parseInt(sAdj1.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj2") {
                sAdj2 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj2 = parseInt(sAdj2.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj3") {
                sAdj3 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj3 = parseInt(sAdj3.substr(4)) * SLIDE_FACTOR;
            }
        }
    }
    // 使用drawW和drawH进行形状计算
    let cw = (drawW !== undefined) ? drawW : w;
    let ch = (drawH !== undefined) ? drawH : h;
    var vc = ch / 2, hc = cw / 2, hd2: any = ch / 2, r: any = cw, b: any = ch, l = 0, t = 0, c3d4 = 270, cd2: any = 180, cd4: any = 90;
    const ss = Math.min(cw, ch);
    var maxAdj2, a2, a1, th, aw, q1, hR, q7, q8, q9, q10, q11, iDx, maxAdj3, a3, ah, y3, q2, q3, q4, q5, dy, y5, y7, q6, dh, y4, y8, aw2, y6, x1, swAng, mswAng, ix, iy, q12, dang2, swAng2, swAng3, stAng3;

    // 辅助函数：格式化数字为2位小数
    function fmt(num: any) {
        return parseFloat(num.toFixed(2));
    }

    maxAdj2 = cnstVal1 * ch / ss;
    a2 = (adj2 < 0) ? 0 : (adj2 > maxAdj2) ? maxAdj2 : adj2;
    a1 = (adj1 < 0) ? 0 : (adj1 > a2) ? a2 : adj1;
    th = ss * a1 / cnstVal2;
    aw = ss * a2 / cnstVal2;
    q1 = (th + aw) / 4;
    hR = hd2 - q1;
    q7 = hR * 2;
    q8 = q7 * q7;
    q9 = th * th;
    q10 = q8 - q9;
    q11 = Math.sqrt(q10);
    iDx = q11 * cw / q7;
    maxAdj3 = cnstVal2 * iDx / ss;
    a3 = (adj3 < 0) ? 0 : (adj3 > maxAdj3) ? maxAdj3 : adj3;
    ah = ss * a3 / cnstVal2;
    y3 = hR + th;
    q2 = cw * cw;
    q3 = ah * ah;
    q4 = q2 - q3;
    q5 = Math.sqrt(q4);
    dy = q5 * hR / cw;
    y5 = hR + dy;
    y7 = y3 + dy;
    q6 = aw - th;
    dh = q6 / 2;
    y4 = y5 - dh;
    y8 = y7 + dh;
    aw2 = aw / 2;
    y6 = b - aw2;
    x1 = l + ah;
    swAng = Math.atan(dy / ah);
    mswAng = -swAng;
    ix = l + iDx;
    iy = (hR + y3) / 2;
    q12 = th / 2;
    dang2 = Math.atan(q12 / iDx);
    swAng2 = dang2 - swAng;
    swAng3 = swAng + dang2;
    stAng3 = -dang2;
    var swAngDg, swAng2Dg, swAng3Dg, stAng3dg;
    swAngDg = swAng * 180 / Math.PI;
    swAng2Dg = swAng2 * 180 / Math.PI;
    swAng3Dg = swAng3 * 180 / Math.PI;
    stAng3dg = stAng3 * 180 / Math.PI;

    // 格式化所有坐标值
    r = fmt(r);
    y3 = fmt(y3);
    l = fmt(l);
    hR = fmt(hR);
    cw = fmt(cw);
    t = fmt(t);
    x1 = fmt(x1);
    y7 = fmt(y7);
    y8 = fmt(y8);
    y6 = fmt(y6);
    y4 = fmt(y4);
    y5 = fmt(y5);

    let d_val = `M${r},${y3}${shapeArc(l, hR, cw, hR, 0, -cd4, false).replace("M", "L")} L${l},${t}${shapeArc(l, y3, cw, hR, c3d4, (c3d4 + cd4), false).replace("M", "L")} L${r},${y3}${shapeArc(l, y3, cw, hR, 0, swAngDg, false).replace("M", "L")} L${x1},${y7} L${x1},${y8} L${l},${y6} L${x1},${y4} L${x1},${y5}${shapeArc(l, hR, cw, hR, swAngDg, (swAngDg + swAng2Dg), false).replace("M", "L")}${shapeArc(l, hR, cw, hR, 0, -cd4, false).replace("M", "L")}${shapeArc(l, y3, cw, hR, c3d4, (c3d4 + cd4), false).replace("M", "L")}`;

    return d_val;
}

/**
 * 生成 curvedRightArrow 预设形状的 SVG path d 字符串。
 * 与原 shape.ts switch case 内联实现逐字一致，仅将 PPTXShapeUtils.shapeArc*
 * 替换为直接导入的同名函数引用。
 */
export function buildCurvedRightArrowPath(node: XmlNode | undefined, w: any, h: any, drawW: any, drawH: any): string {
    /**
     * curvedRightArrow: 手杖形箭头（弯曲向右的箭头）
     *
     * 形状说明：
     * - 从左侧开始，向上弯曲，最后指向右侧
     * - 有箭头头部
     *
     * 参数说明：
     * - adj1: 控制箭头尖端的高度
     * - adj2: 控制箭头宽度
     * - adj3: 控制弯曲程度（箭头宽度）
     */
    const shapAdjst_ary = PPTXXmlUtils.getTextByPathList(node, ["p:spPr", "a:prstGeom", "a:avLst", "a:gd"]);
    let sAdj1, adj1 = 25000 * SLIDE_FACTOR;
    let sAdj2, adj2 = 50000 * SLIDE_FACTOR;
    let sAdj3, adj3 = 25000 * SLIDE_FACTOR;
    const cnstVal1 = 50000 * SLIDE_FACTOR;
    const cnstVal2 = 100000 * SLIDE_FACTOR;
    if (shapAdjst_ary !== undefined) {
        for (const i of shapAdjst_ary.keys()){
            const sAdj_name = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "name"]);
            if (sAdj_name == "adj1") {
                sAdj1 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj1 = parseInt(sAdj1.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj2") {
                sAdj2 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj2 = parseInt(sAdj2.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj3") {
                sAdj3 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj3 = parseInt(sAdj3.substr(4)) * SLIDE_FACTOR;
            }
        }
    }
    // 使用drawW和drawH进行形状计算
    let cw = (drawW !== undefined) ? drawW : w;
    let ch = (drawH !== undefined) ? drawH : h;
    var vc = ch / 2, hc = cw / 2, hd2: any = ch / 2, r: any = cw, b: any = ch, l = 0, t = 0, c3d4 = 270, cd2: any = 180, cd4: any = 90;
    const ss = Math.min(cw, ch);
    var maxAdj2, a2, a1, th, aw, q1, hR, q7, q8, q9, q10, q11, iDx, maxAdj3, a3, ah, y3, q2, q3, q4, q5, dy,
        y5, y7, q6, dh, y4, y8, aw2, y6, x1, swAng, stAng, mswAng, ix, iy, q12, dang2, swAng2, swAng3, stAng3;

    maxAdj2 = cnstVal1 * ch / ss;
    a2 = (adj2 < 0) ? 0 : (adj2 > maxAdj2) ? maxAdj2 : adj2;
    a1 = (adj1 < 0) ? 0 : (adj1 > a2) ? a2 : adj1;
    th = ss * a1 / cnstVal2;
    aw = ss * a2 / cnstVal2;
    q1 = (th + aw) / 4;
    hR = hd2 - q1;
    q7 = hR * 2;
    q8 = q7 * q7;
    q9 = th * th;
    q10 = q8 - q9;
    q11 = Math.sqrt(q10);
    iDx = q11 * cw / q7;
    maxAdj3 = cnstVal2 * iDx / ss;
    a3 = (adj3 < 0) ? 0 : (adj3 > maxAdj3) ? maxAdj3 : adj3;
    ah = ss * a3 / cnstVal2;
    y3 = hR + th;
    q2 = cw * cw;
    q3 = ah * ah;
    q4 = q2 - q3;
    q5 = Math.sqrt(q4);
    dy = q5 * hR / cw;
    y5 = hR + dy;
    y7 = y3 + dy;
    q6 = aw - th;
    dh = q6 / 2;
    y4 = y5 - dh;
    y8 = y7 + dh;
    aw2 = aw / 2;
    y6 = b - aw2;
    x1 = r - ah;
    swAng = Math.atan(dy / ah);
    stAng = Math.PI + 0 - swAng;
    mswAng = -swAng;
    ix = r - iDx;
    iy = (hR + y3) / 2;
    q12 = th / 2;
    dang2 = Math.atan(q12 / iDx);
    swAng2 = dang2 - Math.PI / 2;
    swAng3 = Math.PI / 2 + dang2;
    stAng3 = Math.PI - dang2;

    var stAngDg, mswAngDg, swAngDg, swAng2dg;
    stAngDg = stAng * 180 / Math.PI;
    mswAngDg = mswAng * 180 / Math.PI;
    swAngDg = swAng * 180 / Math.PI;
    swAng2dg = swAng2 * 180 / Math.PI;

    /**
     * 路径绘制顺序（参考 pptxjs.js）：
     * 1. 从左侧 (l, hR) 开始，画第一个大圆弧
     * 2. 画箭头下翼（多条线段）
     * 3. 连接到箭头上翼
     * 4. 画第二个大圆弧（沿上边缘）
     * 5. 画第三个圆弧（箭头部分）
     * 6. 闭合
     */
    let d_val = `M${l},${hR}${shapeArcAlt!(cw, hR, cw, hR, cd2, cd2 + mswAngDg, false).replace!("M", "L")} L${x1},${y5} L${x1},${y4} L${r},${y6} L${x1},${y8} L${x1},${y7}${shapeArcAlt!(cw, y3, cw, hR, stAngDg, stAngDg + swAngDg, false).replace!("M", "L")} L${l},${hR}${shapeArcAlt!(cw, hR, cw, hR, cd2, cd2 + cd4, false).replace!("M", "L")} L${r},${th}${shapeArcAlt!(cw, y3, cw, hR, c3d4, c3d4 + swAng2dg, false).replace!("M", "L")} z`;

    return d_val;
}

/**
 * 生成 curvedUpArrow 预设形状的 SVG path d 字符串。
 * 与原 shape.ts switch case 内联实现逐字一致，仅将 PPTXShapeUtils.shapeArc*
 * 替换为直接导入的同名函数引用。
 */
export function buildCurvedUpArrowPath(node: XmlNode | undefined, w: any, h: any, drawW: any, drawH: any): string {
    // 上弧形箭头使用drawW和drawH（原始尺寸）进行形状计算
    // 这样在group-abs类型组合中不会被缩放影响
    const shapAdjst_ary = PPTXXmlUtils.getTextByPathList(node, ["p:spPr", "a:prstGeom", "a:avLst", "a:gd"]);
    let sAdj1, adj1 = 25000 * SLIDE_FACTOR;
    let sAdj2, adj2 = 50000 * SLIDE_FACTOR;
    let sAdj3, adj3 = 25000 * SLIDE_FACTOR;
    const cnstVal1 = 50000 * SLIDE_FACTOR;
    const cnstVal2 = 100000 * SLIDE_FACTOR;
    if (shapAdjst_ary !== undefined) {
        for (const i of shapAdjst_ary.keys()){
            const sAdj_name = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "name"]);
            if (sAdj_name == "adj1") {
                sAdj1 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj1 = parseInt(sAdj1.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj2") {
                sAdj2 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj2 = parseInt(sAdj2.substr(4)) * SLIDE_FACTOR;
            } else if (sAdj_name == "adj3") {
                sAdj3 = PPTXXmlUtils.getTextByPathList(shapAdjst_ary[i], ["attrs", "fmla"]);
                adj3 = parseInt(sAdj3.substr(4)) * SLIDE_FACTOR;
            }
        }
    }
    // 使用drawW和drawH进行形状计算
    let cw = (drawW !== undefined) ? drawW : w;
    let ch = (drawH !== undefined) ? drawH : h;
    var vc = ch / 2, hc = cw / 2, wd2: any = cw / 2, r: any = cw, b: any = ch, l = 0, t = 0, c3d4 = 270, cd2: any = 180, cd4: any = 90;
    const ss = Math.min(cw, ch);
    var maxAdj2, a2, a1, th, aw, q1, wR, q7, q8, q9, q10, q11, idy, maxAdj3, a3, ah, x3, q2, q3, q4, q5, dx, x5, x7, q6, dh, x4, x8: any, aw2, x6, y1, swAng, mswAng, iy, ix, q12, dang2, swAng2, mswAng2, stAng3, swAng3, stAng2;

    // 辅助函数：格式化数字为2位小数
    function fmt(num: any) {
        return parseFloat(num.toFixed(2));
    }

    // 辅助函数：格式化弧线路径中的所有坐标
    function fmtArc(arcStr: any) {
        return arcStr.replace(/[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?/g, (match: any) => {
    return fmt(parseFloat(match)).toString();
});
    }

    maxAdj2 = cnstVal1 * cw / ss;
    a2 = (adj2 < 0) ? 0 : (adj2 > maxAdj2) ? maxAdj2 : adj2;
    a1 = (adj1 < 0) ? 0 : (adj1 > cnstVal2) ? cnstVal2 : adj1;
    th = ss * a1 / cnstVal2;
    aw = ss * a2 / cnstVal2;
    q1 = (th + aw) / 4;
    wR = wd2 - q1;
    q7 = wR * 2;
    q8 = q7 * q7;
    q9 = th * th;
    q10 = q8 - q9;
    q11 = Math.sqrt(q10);
    idy = q11 * ch / q7;
    maxAdj3 = cnstVal2 * idy / ss;
    a3 = (adj3 < 0) ? 0 : (adj3 > maxAdj3) ? maxAdj3 : adj3;
    ah = ss * adj3 / cnstVal2;
    x3 = wR + th;
    q2 = ch * ch;
    q3 = ah * ah;
    q4 = q2 - q3;
    q5 = Math.sqrt(q4);
    dx = q5 * wR / ch;
    x5 = wR + dx;
    x7 = x3 + dx;
    q6 = aw - th;
    dh = q6 / 2;
    x4 = x5 - dh;
    x8 = x7 + dh;
    aw2 = aw / 2;
    x6 = r - aw2;
    y1 = t + ah;
    swAng = Math.atan(dx / ah);
    mswAng = -swAng;
    iy = t + idy;
    ix = (wR + x3) / 2;
    q12 = th / 2;
    dang2 = Math.atan(q12 / idy);
    swAng2 = dang2 - swAng;
    mswAng2 = -swAng2;
    stAng3 = Math.PI / 2 - swAng;
    swAng3 = swAng + dang2;
    stAng2 = Math.PI / 2 - dang2;

    // stAng3dg 原由 shape.ts 中 curvedLeftArrow case 的 var 声明提升而来，
    // 此处在独立函数作用域内显式声明，赋值与使用顺序保持不变。
    var stAng2dg, swAng2dg, swAngDg, stAng3dg;
    stAng2dg = stAng2 * 180 / Math.PI;
    swAng2dg = swAng2 * 180 / Math.PI;
    stAng3dg = stAng3 * 180 / Math.PI;
    swAngDg = swAng * 180 / Math.PI;

    // 格式化所有坐标值
    wR = fmt(wR);
    ch = fmt(ch);
    cw = fmt(cw);
    x3 = fmt(x3);
    x5 = fmt(x5);
    x7 = fmt(x7);
    x4 = fmt(x4);
    x8 = fmt(x8);
    x6 = fmt(x6);
    y1 = fmt(y1);
    b = fmt(b);
    th = fmt(th);
    t = fmt(t);

    let d_val = //"M" + ix + "," +iy +
        `${fmtArc(shapeArc(wR, 0, wR, ch, stAng2dg, stAng2dg + swAng2dg, false))} L${x5},${y1} L${x4},${y1} L${x6},${t} L${x8},${y1} L${x7},${y1}${fmtArc(shapeArc(x3, 0, wR, ch, stAng3dg, stAng3dg + swAngDg, false)).replace("M", "L")} L${wR},${b}${fmtArc(shapeArc(wR, 0, wR, ch, cd4, cd2, false)).replace("M", "L")} L${th},${t}${fmtArc(shapeArc(x3, 0, wR, ch, cd2, cd4, false)).replace("M", "L")}`;
    return d_val;
}
