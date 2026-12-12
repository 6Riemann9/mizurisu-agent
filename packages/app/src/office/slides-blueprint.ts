import type { SlideArchetypeId, SlidePageSpec } from "./slides";

/**
 * 出版/咨询级高定幻灯片确定性蓝图定义。
 * 大模型或前端 UI 只需提供语义化结构数据，由编译器生成 1280×720 零溢出、
 * 零坐标碰撞、支持 5 套主题实时换肤与原生 PPTX 保真导出的 HTML + SVG 片段。
 */

export interface CoverEditorialBlueprint {
  archetype: "cover-editorial";
  /** 页眉刊号/分类，如 "ISSUE 02 · EXECUTIVE BRIEFING · 2026" */
  kicker?: string;
  /** 主标题，支持用 \n 显式分两行 */
  title: string;
  /** 英文等宽副题（高亮焦点色） */
  englishSubtitle?: string;
  /** 精炼导语（建议 <= 50 字） */
  lead?: string;
  /** 右侧建筑线框 SVG 中的三行极细刻度注释 */
  visualLabels?: [string, string, string] | string[];
  /** 右侧焦点色块标签，如 "FOCUS Q2" */
  focusTag?: string;
  /** 底部通栏三段元信息 */
  meta?: [string, string, string] | string[];
  notes?: string;
}

export interface StatementHeroBlueprint {
  archetype: "statement-hero";
  sectionLabel?: string;
  rightLabel?: string;
  indexTag?: string;
  /** 主断言前段 */
  quotePrefix?: string;
  /** 主断言唯一高亮片段 */
  quoteHighlight?: string;
  /** 主断言后段（若仅提供 quote，则整段展示） */
  quoteSuffix?: string;
  /** 简洁整句断言（当未拆 prefix/highlight 时使用，支持 \n 换行） */
  quote?: string;
  /** 底部注解（建议 <= 55 字） */
  note?: string;
  /** 右下角极淡水印文字，默认 "01" */
  watermark?: string;
  footerLeft?: string;
  notes?: string;
}

export interface MetricStripItem {
  index?: string;
  value: string;
  unit?: string;
  title: string;
  desc: string;
  highlight?: boolean;
}

export interface MetricStripBlueprint {
  archetype: "metric-strip";
  sectionLabel?: string;
  rightLabel?: string;
  kicker?: string;
  actionTitle: string;
  /** 2-4 项无框发丝线指标，建议至多 1 项设 highlight: true */
  metrics: MetricStripItem[];
  insightPrefix?: string;
  insightText?: string;
  footerLeft?: string;
  notes?: string;
}

export interface SpotlightChartItem {
  label: string;
  value: number;
  /** 可选自定义展示文本，如 "41%" 或 "¥385万"；省略时自动格式化数字 */
  displayValue?: string;
  highlight?: boolean;
}

export interface SpotlightChartSpec {
  /** bar = 垂直柱状图（2-7项），hbar = 水平排名条形图（3-7项） */
  kind?: "bar" | "hbar";
  items: SpotlightChartItem[];
  /** 顶部跨度或核心落差标注，如 "2.4× 区域体量落差" 或 "10.2× 影响力落差" */
  callout?: string;
  /** 前两项联合括弧注释（仅 bar 且 >= 3 项时显示），如 "结构与排版 65%" */
  bracketLabel?: string;
  unit?: string;
}

export interface ChartSpotlightBlueprint {
  archetype: "chart-spotlight";
  sectionLabel?: string;
  rightLabel?: string;
  actionTitle: string;
  takeawayLabel?: string;
  summary: string;
  points?: Array<{ title: string; desc: string }>;
  chart: SpotlightChartSpec;
  footerLeft?: string;
  notes?: string;
}

export interface EditorialSplitRow {
  dimension: string;
  left: string;
  right: string;
}

export interface EditorialSplitBlueprint {
  archetype: "editorial-split";
  sectionLabel?: string;
  rightLabel?: string;
  actionTitle: string;
  /** 表头三列标签：[维度, 淘汰/旧态, 推荐/高定] */
  colHeaders?: [string, string, string] | string[];
  /** 最多渲染 5 行以保证 720px 画布充裕呼吸 */
  rows: EditorialSplitRow[];
  footerLeft?: string;
  notes?: string;
}

export interface ArchitectureStageItem {
  code?: string;
  enLabel?: string;
  title: string;
  line1: string;
  line2?: string;
}

export interface ArchitectureLoopSpec {
  title: string;
  desc: string;
  /** 反馈源节点序号（从 1 开始），默认倒数第 2 个 */
  fromStage?: number;
  /** 反馈目标节点序号（从 1 开始），默认中间节点 */
  toStage?: number;
  sourceLabel?: string;
  targetLabel?: string;
}

export interface ArchitectureDiagramBlueprint {
  archetype: "architecture-diagram";
  sectionLabel?: string;
  rightLabel?: string;
  actionTitle: string;
  /** 3-5 个主阶段工程线框节点 */
  stages: ArchitectureStageItem[];
  /** 可选唯一高亮反馈闭环 */
  loop?: ArchitectureLoopSpec;
  /** 底部 2-3 条无框工程注解 */
  footnotes?: Array<{ title: string; desc: string }>;
  footerLeft?: string;
  notes?: string;
}

export interface TimelinePhaseItem {
  tag?: string;
  title: string;
  points: string[];
  highlight?: boolean;
}

export interface TimelineHorizonBlueprint {
  archetype: "timeline-horizon";
  sectionLabel?: string;
  rightLabel?: string;
  actionTitle: string;
  /** 3-4 个演进阶段 */
  phases: TimelinePhaseItem[];
  footerLeft?: string;
  notes?: string;
}

export interface ClosingMinimalBlueprint {
  archetype: "closing-minimal";
  topLeft?: string;
  /** 宣言主句，支持 \n 换行 */
  quote: string;
  subtitle?: string;
  /** 底部 2-4 项原则/战略索引 */
  principles?: Array<{ label: string; value: string }>;
  /** 默认 true，启用高对比反色剧场画布 */
  inverse?: boolean;
  notes?: string;
}

export type SlideBlueprint =
  | CoverEditorialBlueprint
  | StatementHeroBlueprint
  | MetricStripBlueprint
  | ChartSpotlightBlueprint
  | EditorialSplitBlueprint
  | ArchitectureDiagramBlueprint
  | TimelineHorizonBlueprint
  | ClosingMinimalBlueprint;

function esc(value: string | undefined | null): string {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function escWithBreaks(value: string | undefined | null): string {
  return esc(value).replace(/\r?\n/g, "<br />");
}

function clamp(text: string | undefined | null, maxLen: number): string {
  const s = String(text ?? "").replace(/\s+/g, " ").trim();
  if (s.length <= maxLen) return s;
  return `${s.slice(0, Math.max(1, maxLen - 1))}…`;
}

function formatPageNumber(index: number, total: number): string {
  const cur = String(Math.max(1, index)).padStart(2, "0");
  const all = String(Math.max(1, total)).padStart(2, "0");
  return `${cur} / ${all}`;
}

function formatChartVal(item: SpotlightChartItem, unit?: string): string {
  if (item.displayValue?.trim()) return item.displayValue.trim();
  const numStr = Number.isInteger(item.value)
    ? String(item.value)
    : Number(item.value.toFixed(1)).toString();
  return unit ? `${numStr}${unit}` : numStr;
}

/**
 * 确定性麦肯锡灰底单色焦点矢量图表生成器（0 网格线、柱顶/条尾直标数字、支持 5 主题换肤）。
 */
export function renderSpotlightChartSvg(spec: SpotlightChartSpec): string {
  const items = (spec.items || []).slice(0, 7);
  if (items.length === 0) {
    return `<svg viewBox="0 0 700 370" width="700" height="370" aria-label="空数据图表">
      <line x1="24" y1="320" x2="676" y2="320" class="svg-rule-strong" stroke-width="1.2" />
      <text x="350" y="185" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="14" class="svg-subtle">暂无可视化数据</text>
    </svg>`;
  }

  // 若用户未显式标记 highlight，自动高亮最大值项（严格执行单焦点原则）
  const hasExplicitHighlight = items.some((it) => it.highlight);
  let maxVal = -Infinity;
  let maxIdx = 0;
  items.forEach((it, idx) => {
    const numeric = Number.isFinite(it.value) ? it.value : 0;
    if (numeric > maxVal) {
      maxVal = numeric;
      maxIdx = idx;
    }
  });
  const safeMax = Math.max(maxVal, 1e-6);

  if (spec.kind === "hbar") {
    const width = 700;
    const height = 370;
    const count = items.length;
    const topPad = spec.callout ? 58 : 28;
    const bottomPad = 24;
    const availH = height - topPad - bottomPad;
    const rowStep = Math.floor(availH / Math.max(1, count));
    const barH = Math.min(34, Math.max(18, Math.floor(rowStep * 0.56)));
    const labelRight = 132;
    const barStartX = 148;
    const maxBarW = 446;

    const calloutSvg = spec.callout
      ? `<text x="${barStartX}" y="28" font-family="JetBrains Mono, Consolas, monospace" font-size="12" font-weight="600" class="svg-accent">${esc(clamp(spec.callout, 36))}</text>`
      : "";

    const rowsSvg = items
      .map((item, idx) => {
        const isHero = hasExplicitHighlight ? Boolean(item.highlight) : idx === maxIdx;
        const val = Math.max(0, Number.isFinite(item.value) ? item.value : 0);
        const barW = Math.max(8, Math.round((val / safeMax) * maxBarW));
        const yCenter = topPad + idx * rowStep + Math.floor(rowStep / 2);
        const barY = yCenter - Math.floor(barH / 2);
        const valText = formatChartVal(item, spec.unit);
        return `
        <text x="${labelRight}" y="${yCenter + 5}" text-anchor="end" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="13.5" font-weight="${isHero ? "600" : "400"}" class="${isHero ? "svg-ink" : "svg-muted"}">${esc(clamp(item.label, 12))}</text>
        <rect class="${isHero ? "chart-bar-accent svg-accent" : "chart-bar-base svg-bar-muted"}" x="${barStartX}" y="${barY}" width="${barW}" height="${barH}" />
        <text x="${barStartX + barW + 12}" y="${yCenter + 5}" text-anchor="start" font-family="JetBrains Mono, Consolas, monospace" font-size="${isHero ? "15" : "13.5"}" font-weight="${isHero ? "600" : "400"}" class="${isHero ? "svg-accent" : "svg-subtle"}">${esc(valText)}</text>`;
      })
      .join("");

    return `<svg viewBox="0 0 ${width} ${height}" width="${width}" height="${height}" aria-label="焦点水平条形图">
      ${calloutSvg}
      <line x1="${barStartX}" y1="${topPad - 8}" x2="${barStartX}" y2="${height - bottomPad + 6}" class="svg-rule-strong" stroke-width="1.2" />
      ${rowsSvg}
    </svg>`;
  }

  // 默认垂直焦点柱状图（bar）
  const width = 700;
  const height = 370;
  const baselineY = 320;
  const count = items.length;
  const leftX = 36;
  const rightX = 664;
  const plotW = rightX - leftX;
  const slotW = plotW / count;
  const barW = Math.min(80, Math.max(40, Math.round(slotW * 0.52)));
  const maxBarH = spec.bracketLabel ? 176 : 196;

  const barsMeta = items.map((item, idx) => {
    const isHero = hasExplicitHighlight ? Boolean(item.highlight) : idx === maxIdx;
    const val = Math.max(0, Number.isFinite(item.value) ? item.value : 0);
    const barH = Math.max(12, Math.round((val / safeMax) * maxBarH));
    const cx = Math.round(leftX + slotW * idx + slotW / 2);
    const x = Math.round(cx - barW / 2);
    const y = baselineY - barH;
    return { item, idx, isHero, val, barH, cx, x, y };
  });

  // 顶部阶梯折线标尺（连接高亮项与最末项，若高亮即最末项则连接首项与高亮项）
  let calloutSvg = "";
  if (spec.callout && barsMeta.length >= 2) {
    const heroBar = barsMeta.find((b) => b.isHero) ?? barsMeta[0];
    const compareBar =
      heroBar.idx === barsMeta.length - 1 ? barsMeta[0] : barsMeta[barsMeta.length - 1];
    const startBar = heroBar.cx <= compareBar.cx ? heroBar : compareBar;
    const endBar = heroBar.cx <= compareBar.cx ? compareBar : heroBar;
    const lineY = 26;
    const startDotY = Math.max(lineY + 18, startBar.y - 26);
    const endDotY = Math.max(lineY + 18, endBar.y - 26);
    const midX = Math.round((startBar.cx + endBar.cx) / 2);
    const pillW = Math.min(240, Math.max(120, spec.callout.length * 11 + 26));
    calloutSvg = `
      <path d="M ${startBar.cx} ${startDotY} L ${startBar.cx} ${lineY} L ${endBar.cx} ${lineY} L ${endBar.cx} ${endDotY}" fill="none" class="svg-accent-stroke" stroke-width="1.25" stroke-dasharray="3 3" />
      <circle cx="${startBar.cx}" cy="${startDotY}" r="2.5" class="svg-accent" />
      <circle cx="${endBar.cx}" cy="${endDotY}" r="2.5" class="svg-accent" />
      <rect x="${Math.round(midX - pillW / 2)}" y="${lineY - 13}" width="${pillW}" height="24" class="svg-paper" />
      <text x="${midX}" y="${lineY + 3}" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="12" font-weight="600" class="svg-accent">${esc(clamp(spec.callout, 26))}</text>`;
  }

  // 前两柱上方括弧标注
  let bracketSvg = "";
  if (spec.bracketLabel && barsMeta.length >= 3) {
    const b0 = barsMeta[0];
    const b1 = barsMeta[1];
    const bx1 = b0.cx + 16;
    const bx2 = b1.x + barW;
    const by = 82;
    const bMid = Math.round((bx1 + bx2) / 2);
    const bPillW = Math.min(180, Math.max(100, spec.bracketLabel.length * 10 + 18));
    bracketSvg = `
      <path d="M ${bx1} ${by + 12} L ${bx1} ${by} L ${bx2} ${by} L ${bx2} ${by + 12}" fill="none" class="svg-rule-strong" stroke-width="1" />
      <rect x="${Math.round(bMid - bPillW / 2)}" y="${by - 12}" width="${bPillW}" height="20" class="svg-paper" />
      <text x="${bMid}" y="${by + 2}" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="11.5" class="svg-muted">${esc(clamp(spec.bracketLabel, 18))}</text>`;
  }

  const barsSvg = barsMeta
    .map((b) => {
      const valText = formatChartVal(b.item, spec.unit);
      const labelFont = count >= 6 ? 12 : 13.5;
      return `
      <rect class="${b.isHero ? "chart-bar-accent svg-accent" : "chart-bar-base svg-bar-muted"}" x="${b.x}" y="${b.y}" width="${barW}" height="${b.barH}" />
      <text x="${b.cx}" y="${b.y - 10}" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="${b.isHero ? "17" : "14"}" font-weight="${b.isHero ? "600" : "400"}" class="${b.isHero ? "svg-accent" : b.idx <= 1 ? "svg-ink" : "svg-subtle"}">${esc(valText)}</text>
      <text x="${b.cx}" y="${baselineY + 28}" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="${labelFont}" font-weight="${b.isHero ? "600" : "400"}" class="${b.isHero ? "svg-ink" : "svg-muted"}">${esc(clamp(b.item.label, 8))}</text>`;
    })
    .join("");

  return `<svg viewBox="0 0 ${width} ${height}" width="${width}" height="${height}" aria-label="麦肯锡单焦点柱状图">
    ${calloutSvg}
    ${bracketSvg}
    ${barsSvg}
    <line x1="20" y1="${baselineY}" x2="680" y2="${baselineY}" class="svg-rule-strong" stroke-width="1.2" />
  </svg>`;
}

/**
 * 确定性瑞士工业蓝图风 3-5 阶段矢量架构图生成器（单色线框 + 唯一高亮反馈闭环）。
 */
export function renderArchitectureBlueprintSvg(
  stagesInput: ArchitectureStageItem[],
  loop?: ArchitectureLoopSpec
): string {
  const stages = (stagesInput || []).slice(0, 5);
  if (stages.length === 0) return "";

  const totalW = 1128;
  const count = stages.length;
  const gap = count >= 5 ? 36 : count === 4 ? 44 : 56;
  const boxW = Math.floor((totalW - gap * (count - 1)) / count);
  const boxH = 136;
  const boxY = 20;
  const svgH = loop ? 332 : 184;

  const centers: number[] = [];

  const arrowsSvg = stages
    .slice(0, -1)
    .map((_, idx) => {
      const x1 = idx * (boxW + gap) + boxW;
      const x2 = (idx + 1) * (boxW + gap) - 3;
      const y = boxY + Math.floor(boxH / 2);
      return `<line x1="${x1}" y1="${y}" x2="${x2}" y2="${y}" class="svg-rule-strong" stroke-width="1.2" marker-end="url(#arch-arrow-ink)" />`;
    })
    .join("");

  const boxesSvg = stages
    .map((stage, idx) => {
      const x = idx * (boxW + gap);
      centers.push(x + Math.floor(boxW / 2));
      const code = stage.code || String(idx + 1).padStart(2, "0");
      const en = stage.enLabel ? `${code} · ${stage.enLabel.toUpperCase()}` : `STAGE ${code}`;
      return `
      <g class="arch-stage">
        <rect x="${x + 0.5}" y="${boxY + 0.5}" width="${boxW - 1}" height="${boxH - 1}" rx="2" class="svg-paper svg-rule-strong" stroke-width="1" />
        <text x="${x + 18}" y="${boxY + 26}" font-family="JetBrains Mono, Consolas, monospace" font-size="11" letter-spacing="1.1" class="svg-subtle">${esc(clamp(en, 22))}</text>
        <text x="${x + 18}" y="${boxY + 62}" font-family="Georgia, Source Han Serif SC, Songti SC, serif" font-size="21" font-weight="500" class="svg-ink">${esc(clamp(stage.title, 10))}</text>
        <line x1="${x + 18}" y1="${boxY + 78}" x2="${x + boxW - 18}" y2="${boxY + 78}" class="svg-rule" stroke-width="1" />
        <text x="${x + 18}" y="${boxY + 100}" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="12.5" class="svg-muted">${esc(clamp(stage.line1, 18))}</text>
        ${stage.line2 ? `<text x="${x + 18}" y="${boxY + 119}" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="12.5" class="svg-muted">${esc(clamp(stage.line2, 18))}</text>` : ""}
      </g>`;
    })
    .join("");

  let loopSvg = "";
  if (loop && count >= 2) {
    const fromIdx = Math.max(
      0,
      Math.min(count - 1, (loop.fromStage ?? Math.max(2, count - 1)) - 1)
    );
    const toIdx = Math.max(
      0,
      Math.min(count - 1, (loop.toStage ?? Math.max(1, fromIdx)) - 1)
    );
    const fromX = centers[fromIdx];
    const toX = centers[toIdx];
    const gateW = 580;
    const gateH = 72;
    const gateX = Math.round((totalW - gateW) / 2);
    const gateY = 228;
    const gateMidX = gateX + Math.round(gateW / 2);
    const gateMidY = gateY + Math.round(gateH / 2);
    const rightTurnX = Math.min(totalW - 24, gateX + gateW + 46);
    const leftTurnX = Math.max(24, gateX - 46);
    const railY = 216;

    loopSvg = `
    <g class="arch-self-heal">
      <path d="M ${fromX} ${boxY + boxH} L ${fromX} ${railY} L ${rightTurnX} ${railY} L ${rightTurnX} ${gateMidY} L ${gateX + gateW + 4} ${gateMidY}" fill="none" class="svg-accent-stroke" stroke-width="1.5" stroke-dasharray="4 3" marker-end="url(#arch-arrow-accent)" />
      <text x="${fromX + 12}" y="${railY - 8}" font-family="JetBrains Mono, Consolas, monospace" font-size="10.5" class="svg-accent">${esc(clamp(loop.sourceLabel || "AUDIT FEEDBACK", 22))}</text>

      <rect x="${gateX}" y="${gateY}" width="${gateW}" height="${gateH}" rx="2" class="svg-surface svg-accent-stroke" stroke-width="1.5" />
      <rect x="${gateX}" y="${gateY}" width="6" height="${gateH}" class="svg-accent" />
      <text x="${gateMidX + 3}" y="${gateY + 26}" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="11.5" font-weight="600" letter-spacing="1.2" class="svg-accent">${esc(clamp(loop.title, 44))}</text>
      <text x="${gateMidX + 3}" y="${gateY + 51}" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="13" class="svg-ink">${esc(clamp(loop.desc, 46))}</text>

      <path d="M ${gateX} ${gateMidY} L ${leftTurnX} ${gateMidY} L ${leftTurnX} ${railY} L ${toX} ${railY} L ${toX} ${boxY + boxH + 4}" fill="none" class="svg-accent-stroke" stroke-width="1.5" stroke-dasharray="4 3" marker-end="url(#arch-arrow-accent)" />
      <text x="${leftTurnX + 10}" y="${railY - 8}" font-family="JetBrains Mono, Consolas, monospace" font-size="10.5" class="svg-accent">${esc(clamp(loop.targetLabel || "PATCH & RE-COMPILE", 22))}</text>
    </g>`;
  }

  return `<svg viewBox="0 0 ${totalW} ${svgH}" width="${totalW}" height="${svgH}" aria-label="精密系统架构蓝图">
    <defs>
      <marker id="arch-arrow-ink" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
        <path d="M 1 2 L 8 5 L 1 8 z" class="svg-ink" />
      </marker>
      <marker id="arch-arrow-accent" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
        <path d="M 1 2 L 8 5 L 1 8 z" class="svg-accent" />
      </marker>
    </defs>
    ${arrowsSvg}
    ${boxesSvg}
    ${loopSvg}
  </svg>`;
}

/**
 * 将结构化高定蓝图确定性编译为 1280×720 出版级 SlidePageSpec。
 */
export function compileSlideBlueprint(
  blueprint: SlideBlueprint,
  slideIndex = 1,
  totalSlides = 1
): SlidePageSpec {
  const pageNumStr = formatPageNumber(slideIndex, totalSlides);

  switch (blueprint.archetype) {
    case "cover-editorial": {
      const kicker = blueprint.kicker || `ISSUE 01 · EXECUTIVE BRIEFING · ${new Date().getFullYear()}`;
      const visualLabels = blueprint.visualLabels || [
        "16:9 EDITORIAL GRID",
        "40% WHITESPACE",
        "90 / 10 RULE",
      ];
      const v0 = visualLabels[0] || "16:9 EDITORIAL GRID";
      const v1 = visualLabels[1] || "40% WHITESPACE";
      const v2 = visualLabels[2] || "90 / 10 RULE";
      const focusTag = blueprint.focusTag || "FOCUS 01";
      const meta = blueprint.meta || ["MIZURISU AGENT", "EDITORIAL EDITION", pageNumStr];
      const m0 = meta[0] || "MIZURISU AGENT";
      const m1 = meta[1] || "EDITORIAL EDITION";
      const m2 = meta[2] || pageNumStr;

      return {
        title: clamp(blueprint.title.replace(/\r?\n/g, " "), 60),
        archetype: "cover-editorial",
        notes: blueprint.notes,
        html: `
<div class="cover-editorial">
  <div class="cover-editorial-grid">
    <div class="cover-editorial-main">
      <div class="slide-kicker" style="margin-bottom: 36px;">${esc(kicker)}</div>
      <h1 class="slide-h1" style="margin-bottom: 24px;">${escWithBreaks(blueprint.title)}</h1>
      ${
        blueprint.englishSubtitle
          ? `<div class="font-code" style="font-size: 13px; letter-spacing: 0.12em; color: var(--slide-accent); margin-bottom: 34px;">${esc(blueprint.englishSubtitle)}</div>`
          : ""
      }
      ${
        blueprint.lead
          ? `<p class="slide-lead" style="max-width: 480px; margin-top: 0;">${esc(clamp(blueprint.lead, 90))}</p>`
          : ""
      }
    </div>

    <div class="cover-editorial-visual">
      <svg viewBox="0 0 440 490" width="440" height="490" aria-label="16:9 编辑部结构网格线框">
        <rect x="0.5" y="0.5" width="439" height="489" fill="none" class="svg-rule" stroke-width="1" />
        <line x1="110" y1="0" x2="110" y2="490" class="svg-rule" stroke-width="0.75" stroke-dasharray="3 4" />
        <line x1="220" y1="0" x2="220" y2="490" class="svg-rule" stroke-width="0.75" />
        <line x1="330" y1="0" x2="330" y2="490" class="svg-rule" stroke-width="0.75" stroke-dasharray="3 4" />
        <line x1="0" y1="122" x2="440" y2="122" class="svg-rule" stroke-width="0.75" />
        <line x1="0" y1="245" x2="440" y2="245" class="svg-rule" stroke-width="0.75" stroke-dasharray="3 4" />
        <line x1="0" y1="368" x2="440" y2="368" class="svg-rule" stroke-width="0.75" />
        <rect x="44" y="54" width="286" height="161" class="svg-surface svg-rule-strong" fill-opacity="0.55" stroke-width="1" />
        <rect x="110" y="122" width="286" height="161" fill="none" class="svg-rule-strong" stroke-width="1" />
        <rect x="44" y="245" width="212" height="123" fill="none" class="svg-rule" stroke-width="1" />
        <text x="56" y="76" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.4" class="svg-subtle">${esc(clamp(v0, 22))}</text>
        <text x="122" y="144" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.4" class="svg-subtle">${esc(clamp(v1, 22))}</text>
        <text x="56" y="354" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.4" class="svg-muted">${esc(clamp(v2, 24))}</text>
        <line x1="44" y1="215" x2="330" y2="54" class="svg-rule" stroke-width="0.75" />
        <rect x="308" y="314" width="88" height="124" class="svg-accent" />
        <line x1="296" y1="314" x2="320" y2="314" class="svg-rule-strong" stroke-width="1" />
        <line x1="308" y1="302" x2="308" y2="326" class="svg-rule-strong" stroke-width="1" />
        <text x="318" y="424" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.2" class="svg-inverse-ink">${esc(clamp(focusTag, 10))}</text>
      </svg>
    </div>
  </div>

  <div class="cover-editorial-meta">
    <span>${esc(clamp(m0, 32))}</span>
    <span>${esc(clamp(m1, 36))}</span>
    <span>${esc(clamp(m2, 24))}</span>
  </div>
</div>`.trim(),
      };
    }

    case "statement-hero": {
      const sectionLabel = blueprint.sectionLabel || "01 · CORE PREMISE";
      const rightLabel = blueprint.rightLabel || "EXECUTIVE THESIS";
      const indexTag = blueprint.indexTag || "01";
      const watermark = blueprint.watermark || indexTag;
      const hasSplit = Boolean(blueprint.quotePrefix || blueprint.quoteHighlight || blueprint.quoteSuffix);
      const quoteMarkup = hasSplit
        ? `${escWithBreaks(blueprint.quotePrefix)}${
            blueprint.quoteHighlight
              ? `<span style="color: var(--slide-accent);">${escWithBreaks(blueprint.quoteHighlight)}</span>`
              : ""
          }${escWithBreaks(blueprint.quoteSuffix)}`
        : escWithBreaks(blueprint.quote || "聚焦唯一关键问题，消除全部视觉噪音。");

      const plainTitle = clamp(
        (hasSplit
          ? `${blueprint.quotePrefix || ""}${blueprint.quoteHighlight || ""}${blueprint.quoteSuffix || ""}`
          : blueprint.quote || "核心断言"
        ).replace(/\r?\n/g, ""),
        42
      );

      return {
        title: plainTitle,
        archetype: "statement-hero",
        notes: blueprint.notes,
        html: `
<div class="running-header-minimal">
  <span>${esc(sectionLabel)}</span>
  <span>${esc(rightLabel)}</span>
</div>

<div class="statement-stage">
  <div class="statement-index">${esc(indexTag)}</div>
  <h2 class="statement-quote">${quoteMarkup}</h2>
  <div class="hairline-divider"></div>
  ${
    blueprint.note
      ? `<p class="statement-note">${esc(clamp(blueprint.note, 90))}</p>`
      : ""
  }
  <div class="statement-watermark" aria-hidden="true">${esc(clamp(watermark, 4))}</div>
</div>

<div class="running-footer">
  <span>${esc(blueprint.footerLeft || "STRATEGIC STATEMENT")}</span>
  <span>${pageNumStr}</span>
</div>`.trim(),
      };
    }

    case "metric-strip": {
      const metrics = (blueprint.metrics || []).slice(0, 4);
      const cols = Math.max(2, metrics.length || 3);
      const valueSize = cols >= 4 ? "64px" : "80px";
      const gridStyle = cols !== 3 ? ` style="grid-template-columns: repeat(${cols}, minmax(0, 1fr));"` : "";

      const colsHtml = metrics
        .map((m, idx) => {
          const idxLabel = m.index || `${String(idx + 1).padStart(2, "0")} / METRIC`;
          const accentCls = m.highlight ? " is-accent" : "";
          const unitHtml = m.unit
            ? `<span style="font-size: ${cols >= 4 ? "22px" : "28px"}; margin-left: 4px;">${esc(m.unit)}</span>`
            : "";
          return `
    <div class="metric-col">
      <div class="metric-index${accentCls}">${esc(clamp(idxLabel, 24))}</div>
      <div class="metric-value${accentCls}" style="font-size: ${valueSize};">${esc(clamp(m.value, 14))}${unitHtml}</div>
      <div class="metric-title">${esc(clamp(m.title, 20))}</div>
      <p class="metric-desc">${esc(clamp(m.desc, 54))}</p>
    </div>`;
        })
        .join("");

      return {
        title: clamp(blueprint.actionTitle, 56),
        archetype: "metric-strip",
        notes: blueprint.notes,
        html: `
<div class="running-header">
  <span>${esc(blueprint.sectionLabel || "02 · BENCHMARK")}</span>
  <span>${esc(blueprint.rightLabel || "KEY PERFORMANCE METRICS")}</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 30px;">
  <div>
    ${blueprint.kicker ? `<div class="slide-kicker">${esc(blueprint.kicker)}</div>` : ""}
    <h2 class="slide-h2">${esc(clamp(blueprint.actionTitle, 56))}</h2>
  </div>

  <div class="metric-strip"${gridStyle}>${colsHtml}
  </div>

  ${
    blueprint.insightText
      ? `<div class="insight-line"><strong style="color: var(--slide-text);">${esc(blueprint.insightPrefix || "核心结论：")}</strong>${esc(clamp(blueprint.insightText, 76))}</div>`
      : ""
  }
</div>

<div class="running-footer">
  <span>${esc(blueprint.footerLeft || "VERIFIED METRICS BASELINE")}</span>
  <span>${pageNumStr}</span>
</div>`.trim(),
      };
    }

    case "chart-spotlight": {
      const points = (blueprint.points || []).slice(0, 3);
      const pointsHtml =
        points.length > 0
          ? `<div class="narrative-list">${points
              .map(
                (pt) => `
        <div>
          <div class="narrative-item-title">${esc(clamp(pt.title, 24))}</div>
          <div class="narrative-item-desc">${esc(clamp(pt.desc, 56))}</div>
        </div>`
              )
              .join("")}
      </div>`
          : "";

      const chartSvg = renderSpotlightChartSvg(blueprint.chart);

      return {
        title: clamp(blueprint.actionTitle, 56),
        archetype: "chart-spotlight",
        notes: blueprint.notes,
        html: `
<div class="running-header">
  <span>${esc(blueprint.sectionLabel || "03 · EVIDENCE")}</span>
  <span>${esc(blueprint.rightLabel || "DATA SPOTLIGHT")}</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 22px;">
  <div>
    <h2 class="slide-h2">${esc(clamp(blueprint.actionTitle, 56))}</h2>
  </div>

  <div class="chart-split">
    <div class="chart-narrative">
      <div class="slide-kicker" style="margin-bottom: 12px;">${esc(blueprint.takeawayLabel || "KEY TAKEAWAY")}</div>
      <p style="font-size: 15px; line-height: 1.72; color: var(--slide-text);">${esc(clamp(blueprint.summary, 86))}</p>
      ${pointsHtml}
    </div>

    <div class="chart-canvas">
      ${chartSvg}
    </div>
  </div>
</div>

<div class="running-footer">
  <span>${esc(blueprint.footerLeft || "VERIFIED DATA VISUALIZATION")}</span>
  <span>${pageNumStr}</span>
</div>`.trim(),
      };
    }

    case "editorial-split": {
      const headers = blueprint.colHeaders || ["DIMENSION", "LEGACY · 现状问题", "EDITORIAL · 目标标准"];
      const rows = (blueprint.rows || []).slice(0, 5);
      const rowMinH = rows.length >= 5 ? "64px" : "74px";
      const rowsHtml = rows
        .map(
          (row) => `
    <div class="editorial-matrix-row" style="min-height: ${rowMinH};">
      <div style="font-size: 15px; font-weight: 600; color: var(--slide-text);">${esc(clamp(row.dimension, 12))}</div>
      <div class="matrix-dim">${esc(clamp(row.left, 34))}</div>
      <div class="matrix-pro"><span class="matrix-dot"></span><span>${esc(clamp(row.right, 36))}</span></div>
    </div>`
        )
        .join("");

      return {
        title: clamp(blueprint.actionTitle, 56),
        archetype: "editorial-split",
        notes: blueprint.notes,
        html: `
<div class="running-header">
  <span>${esc(blueprint.sectionLabel || "04 · CONTRAST")}</span>
  <span>${esc(blueprint.rightLabel || "COMPARISON MATRIX")}</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 24px;">
  <div>
    <h2 class="slide-h2">${esc(clamp(blueprint.actionTitle, 56))}</h2>
  </div>

  <div class="editorial-matrix">
    <div class="editorial-matrix-head">
      <div style="color: var(--slide-text-muted);">${esc(headers[0] || "DIMENSION")}</div>
      <div style="color: var(--slide-text-muted);">${esc(headers[1] || "BEFORE")}</div>
      <div style="color: var(--slide-accent);">${esc(headers[2] || "AFTER")}</div>
    </div>
    ${rowsHtml}
  </div>
</div>

<div class="running-footer">
  <span>${esc(blueprint.footerLeft || "STRUCTURED CONTRAST MATRIX")}</span>
  <span>${pageNumStr}</span>
</div>`.trim(),
      };
    }

    case "architecture-diagram": {
      const svg = renderArchitectureBlueprintSvg(blueprint.stages, blueprint.loop);
      const footnotes = (blueprint.footnotes || []).slice(0, 3);
      const notesGrid =
        footnotes.length > 0
          ? `<div class="arch-notes" style="grid-template-columns: repeat(${footnotes.length}, minmax(0, 1fr));">
    ${footnotes
      .map(
        (fn) => `
    <div>
      <div class="font-code" style="font-size: 12.5px; font-weight: 600; color: var(--slide-text); margin-bottom: 6px;">${esc(clamp(fn.title, 18))}</div>
      <p style="font-size: 13.5px; line-height: 1.62; color: var(--slide-text-secondary);">${esc(clamp(fn.desc, 48))}</p>
    </div>`
      )
      .join("")}
  </div>`
          : "";

      return {
        title: clamp(blueprint.actionTitle, 56),
        archetype: "architecture-diagram",
        notes: blueprint.notes,
        html: `
<div class="running-header">
  <span>${esc(blueprint.sectionLabel || "05 · ARCHITECTURE")}</span>
  <span>${esc(blueprint.rightLabel || "SYSTEM BLUEPRINT")}</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 18px;">
  <div>
    <h2 class="slide-h2">${esc(clamp(blueprint.actionTitle, 56))}</h2>
  </div>
  <div>${svg}</div>
  ${notesGrid}
</div>

<div class="running-footer">
  <span>${esc(blueprint.footerLeft || "DETERMINISTIC SYSTEM ARCHITECTURE")}</span>
  <span>${pageNumStr}</span>
</div>`.trim(),
      };
    }

    case "timeline-horizon": {
      const phases = (blueprint.phases || []).slice(0, 4);
      const count = Math.max(2, phases.length || 3);
      const gap = count >= 4 ? 32 : 44;
      const colW = (1128 - gap * (count - 1)) / count;

      // 精确对齐每列文字左缘的渐进态圆点（空心 → 双环 → 实心焦点）
      const nodesSvg = phases
        .map((ph, idx) => {
          const colLeft = idx * (colW + gap);
          const isLast = idx === count - 1;
          const isMidHighlight = ph.highlight || (idx > 0 && !isLast);
          if (idx === 0 && !ph.highlight) {
            const cx = Math.round((colLeft + 8) * 10) / 10;
            return `<circle cx="${cx}" cy="20" r="8" class="svg-paper svg-rule-strong" stroke-width="1.8" />`;
          }
          if (isLast) {
            const cx = Math.round((colLeft + 13) * 10) / 10;
            return `<circle cx="${cx}" cy="20" r="13" class="svg-paper svg-accent-stroke" stroke-width="1.2" stroke-dasharray="3 2.5" />
                    <circle cx="${cx}" cy="20" r="7.5" class="svg-accent" />`;
          }
          const cx = Math.round((colLeft + 11) * 10) / 10;
          return isMidHighlight
            ? `<circle cx="${cx}" cy="20" r="11" class="svg-paper svg-accent-stroke" stroke-width="1.2" />
               <circle cx="${cx}" cy="20" r="5.5" class="svg-accent" />`
            : `<circle cx="${cx}" cy="20" r="9" class="svg-paper svg-rule-strong" stroke-width="1.5" />`;
        })
        .join("");

      const phasesHtml = phases
        .map((ph, idx) => {
          const accent = ph.highlight || idx > 0;
          const tag = ph.tag || `PHASE 0${idx + 1}`;
          const pts = (ph.points || []).slice(0, 3);
          return `
      <div>
        <div class="horizon-phase${accent ? " is-accent" : ""}">${esc(clamp(tag, 24))}</div>
        <h3 class="horizon-title">${esc(clamp(ph.title, 18))}</h3>
        <div class="horizon-points">
          ${pts.map((pt) => `<div>— ${esc(clamp(pt, 28))}</div>`).join("")}
        </div>
      </div>`;
        })
        .join("");

      return {
        title: clamp(blueprint.actionTitle, 56),
        archetype: "timeline-horizon",
        notes: blueprint.notes,
        html: `
<div class="running-header">
  <span>${esc(blueprint.sectionLabel || "06 · ROADMAP")}</span>
  <span>${esc(blueprint.rightLabel || "PHASED EVOLUTION")}</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 44px;">
  <div>
    <h2 class="slide-h2">${esc(clamp(blueprint.actionTitle, 56))}</h2>
  </div>

  <div class="horizon-timeline">
    <svg viewBox="0 0 1128 40" width="1128" height="40" aria-hidden="true" style="display: block;">
      <line x1="8" y1="20" x2="1128" y2="20" class="svg-rule-strong" stroke-width="1" />
      ${nodesSvg}
    </svg>

    <div class="horizon-grid" style="grid-template-columns: repeat(${count}, minmax(0, 1fr)); gap: ${gap}px;">
      ${phasesHtml}
    </div>
  </div>
</div>

<div class="running-footer">
  <span>${esc(blueprint.footerLeft || "MILESTONE HORIZON")}</span>
  <span>${pageNumStr}</span>
</div>`.trim(),
      };
    }

    case "closing-minimal": {
      const principles = (blueprint.principles || []).slice(0, 4);
      const principlesHtml = principles
        .map(
          (pr) => `
      <div>
        <div class="closing-principle-label">${esc(clamp(pr.label, 24))}</div>
        <div class="closing-principle-val">${esc(clamp(pr.value, 28))}</div>
      </div>`
        )
        .join("");

      return {
        title: clamp(blueprint.quote.replace(/\r?\n/g, " "), 52),
        archetype: "closing-minimal",
        inverse: blueprint.inverse !== false,
        notes: blueprint.notes,
        html: `
<div class="closing-stage">
  <div class="closing-top">
    <span>${esc(blueprint.topLeft || "FINALE · EXECUTIVE MANDATE")}</span>
    <span>${pageNumStr}</span>
  </div>

  <div>
    <h2 class="closing-quote">${escWithBreaks(blueprint.quote)}</h2>
    ${
      blueprint.subtitle
        ? `<p class="closing-sub">${esc(clamp(blueprint.subtitle, 90))}</p>`
        : ""
    }
  </div>

  <div class="closing-footer">
    <div class="closing-principles">${principlesHtml}</div>
    <div class="closing-stamp" aria-hidden="true"></div>
  </div>
</div>`.trim(),
      };
    }
  }
}

export interface SlideArchetypePresetMeta {
  id: SlideArchetypeId;
  name: string;
  desc: string;
}

export const SLIDE_ARCHETYPE_PRESETS: SlideArchetypePresetMeta[] = [
  { id: "cover-editorial", name: "出版物封面", desc: "7:5 非对称刊物封面与建筑线框" },
  { id: "statement-hero", name: "断言喘息页", desc: "60%+ 留白与单焦点巨字宣言" },
  { id: "metric-strip", name: "无框指标带", desc: "1px 发丝线与 80px 等宽数字" },
  { id: "chart-spotlight", name: "焦点柱状图", desc: "4:8 非对称观点 + 灰底单红矢量图" },
  { id: "editorial-split", name: "瑞士对比矩阵", desc: "无色块、零斑马纹明度对照表" },
  { id: "architecture-diagram", name: "精密架构蓝图", desc: "单色线框流水线 + 高亮反馈闭环" },
  { id: "timeline-horizon", name: "地平线路线图", desc: "贯穿基准线与三阶段渐进节点" },
  { id: "closing-minimal", name: "反色收尾页", desc: "高对比反色剧场收束与落款印" },
];

/**
 * 为用户在工作台点击「+ 插入高定页」时生成零溢出、可直接双击改字的预填蓝图。
 */
export function createDefaultBlueprintForArchetype(
  archetype: SlideArchetypeId,
  deckTitle = "演示文稿"
): SlideBlueprint {
  switch (archetype) {
    case "cover-editorial":
      return {
        archetype: "cover-editorial",
        kicker: "ISSUE 01 · EXECUTIVE BRIEFING",
        title: `${deckTitle}\n核心进展与战略演进`,
        englishSubtitle: "ARCHITECTURAL CLARITY · 1280×720 EDITORIAL GRID",
        lead: "双击舞台任意文字即可直接改写标题与导语，右侧建筑网格自动跟随 5 套高定主题换色。",
        visualLabels: ["16:9 GRID", "40% WHITESPACE", "90 / 10 RULE"],
        focusTag: "FOCUS 01",
        meta: ["MIZURISU AGENT", "EDITORIAL EDITION", "2026"],
        notes: "封面页：交代本次汇报的核心背景与主要议题。",
      };
    case "statement-hero":
      return {
        archetype: "statement-hero",
        sectionLabel: "01 · CORE PREMISE",
        rightLabel: "STRATEGIC THESIS",
        indexTag: "01",
        quotePrefix: "真正驱动业务跃迁的，\n从来不是叠加更多复杂流程，\n而是建立",
        quoteHighlight: "确定性的交付闭环",
        quoteSuffix: "。",
        note: "保留六成以上主动留白，将本页作为节奏停顿，让决策者一眼记住整场汇报的唯一核心主张。",
        watermark: "01",
        footerLeft: deckTitle,
        notes: "喘息页：停顿 5 秒强调核心观点，再展开下一节量化证据。",
      };
    case "metric-strip":
      return {
        archetype: "metric-strip",
        sectionLabel: "02 · BENCHMARK",
        rightLabel: "KEY METRICS",
        kicker: "PERFORMANCE HIGHLIGHTS",
        actionTitle: "核心经营指标全面超预期，高毛利业务增速领跑",
        metrics: [
          {
            index: "01 / REVENUE",
            value: "¥1,845",
            unit: "万",
            title: "累计核心营收",
            desc: "较上季度稳步攀升，保持健康现金流与毛利结构。",
          },
          {
            index: "02 / GROWTH",
            value: "+24.0%",
            title: "平均同比增速",
            desc: "全页唯一焦点高亮项，3 秒锁定最具说服力的增长证明。",
            highlight: true,
          },
          {
            index: "03 / RETENTION",
            value: "96.4%",
            title: "企业客户留存",
            desc: "核心大客续费与增购贡献超过六成净增量。",
          },
        ],
        insightPrefix: "行动结论：",
        insightText: "双击任意数字或文案即可就地修改，完整数据口径请沉淀在底部演讲者备注。",
        footerLeft: deckTitle,
        notes: "指标带：重点解读中间高亮项的增长驱动因素。",
      };
    case "chart-spotlight":
      return {
        archetype: "chart-spotlight",
        sectionLabel: "03 · EVIDENCE",
        rightLabel: "REGIONAL BREAKDOWN",
        actionTitle: "头部业务线贡献最高体量，与尾部呈现 2.8 倍清晰梯度",
        takeawayLabel: "KEY TAKEAWAY",
        summary: "去除冗余网格线与多彩柱体，仅用主焦点色突出唯一冠军项，让受众 2 秒读懂结构分布。",
        points: [
          { title: "A. 头部压舱稳健", desc: "华东区以 385 万贡献最高基本盘，季度留存领先。" },
          { title: "B. 新兴战区放量", desc: "华南与西南保持高速环比增长，成为下季度重点投入区。" },
        ],
        chart: {
          kind: "bar",
          callout: "2.4× 体量落差",
          items: [
            { label: "华东区", value: 385, highlight: true },
            { label: "华南区", value: 268 },
            { label: "华北区", value: 195 },
            { label: "西南区", value: 162 },
          ],
        },
        footerLeft: deckTitle,
        notes: "焦点图表页：引导听众先看高亮冠军柱，再看梯度差异。",
      };
    case "editorial-split":
      return {
        archetype: "editorial-split",
        sectionLabel: "04 · CONTRAST",
        rightLabel: "BEFORE VS AFTER",
        actionTitle: "以四项确定性工程能力，系统淘汰低效手工流程",
        colHeaders: ["DIMENSION", "BEFORE · 现状瓶颈", "AFTER · 优化目标"],
        rows: [
          { dimension: "数据口径", left: "多表手工汇总，易出现跨表误差", right: "隔离沙箱自动校验，公式直写可溯源" },
          { dimension: "文档修订", left: "重复复制改版，母版样式易错乱", right: "原地保格式精修，支持版本一键回滚" },
          { dimension: "演示呈现", left: "卡片盒子堆砌，排版风格前后割裂", right: "出版级无框网格 + 单焦点图表自动体检" },
          { dimension: "交付周期", left: "多轮返工排版，临场修改成本高", right: "分钟级成稿，支持双击改字与原生 PPTX" },
        ],
        footerLeft: deckTitle,
        notes: "对比矩阵：左列降对比退后，右列用焦点方点强调核心升级点。",
      };
    case "architecture-diagram":
      return {
        archetype: "architecture-diagram",
        sectionLabel: "05 · ARCHITECTURE",
        rightLabel: "SYSTEM BLUEPRINT",
        actionTitle: "五阶段解耦流水线叠加视觉自愈闭环，保障端到端交付确定性",
        stages: [
          { code: "01", enLabel: "INGEST", title: "数据解析", line1: "读取工作区多表", line2: "核验真实口径" },
          { code: "02", enLabel: "PLAN", title: "叙事编排", line1: "提炼 Action Title", line2: "分配互斥原型" },
          { code: "03", enLabel: "COMPILE", title: "空间编译", line1: "1280×720 网格", line2: "矢量焦点图表" },
          { code: "04", enLabel: "AUDIT", title: "真实体检", line1: "检测溢出越界", line2: "反 Slop 审计" },
          { code: "05", enLabel: "DELIVER", title: "双轨交付", line1: "独立演播 HTML", line2: "原生可编辑 PPTX" },
        ],
        loop: {
          title: "SELF-HEALING GATE · VISUAL AUDIT LOOP",
          desc: "自动检测内容溢出、卡片堆砌与重复版式（≤ 2 轮精准局部修复）",
          fromStage: 4,
          toStage: 3,
          sourceLabel: "AUDIT REPORT",
          targetLabel: "PATCH & RE-COMPILE",
        },
        footnotes: [
          { title: "01 解耦生成", desc: "先锁定业务结论与原型，再编译精准排版坐标。" },
          { title: "02 确定性体检", desc: "离屏盒模型实测边界，杜绝文字截断与互撞。" },
          { title: "03 双端可编辑", desc: "既支持浏览器独立放映，又导出矢量可改 PPTX。" },
        ],
        footerLeft: deckTitle,
        notes: "架构图：用单色线框展示主链路，唯一焦点色突出自愈门禁壁垒。",
      };
    case "timeline-horizon":
      return {
        archetype: "timeline-horizon",
        sectionLabel: "06 · ROADMAP",
        rightLabel: "PHASED EXECUTION",
        actionTitle: "三阶段渐进落地路径：先稳住底线，再放大规模复利",
        phases: [
          {
            tag: "PHASE 01 · FOUNDATION",
            title: "夯实核心基线",
            points: ["统一数据口径与模板规范", "打通高频业务核心闭环", "建立自动化回归校验门槛"],
          },
          {
            tag: "PHASE 02 · EXPANSION",
            title: "高增速场景复制",
            points: ["将标杆方案向重点区域推广", "沉淀行业专属原型与图表库", "提升团队协作与复盘周转率"],
            highlight: true,
          },
          {
            tag: "PHASE 03 · SCALE",
            title: "端到端自动演进",
            points: ["实现数据到汇报全自动流转", "持续追踪转化与效率复利", "构建可复用的组织知识资产"],
            highlight: true,
          },
        ],
        footerLeft: deckTitle,
        notes: "路线图：按三阶段说明里程碑与关键交付物。",
      };
    case "closing-minimal":
      return {
        archetype: "closing-minimal",
        topLeft: "FINALE · EXECUTIVE MANDATE",
        quote: "克制而精准的交付，\n让每一次决策都清晰笃定。",
        subtitle: "用确定性的工程能力承载专业洞察，从源头告别冗余装饰与低效返工。",
        principles: [
          { label: "01 · CLARITY", value: "单页聚焦唯一结论" },
          { label: "02 · PRECISION", value: "真实口径与矢量坐标" },
          { label: "03 · ACTION", value: "明确下一步责任与节奏" },
        ],
        inverse: true,
        notes: "收尾页：反色画布定格全场，总结三项核心落地原则。",
      };
  }
}
