import { exportToPptx } from "dom-to-pptx";
import { injectNotesIntoPptxBytes } from "./ooxml-ppt";
import { sanitizeSlideCss, sanitizeSlideHtml } from "./slides-sanitize";

export { sanitizeSlideCss, sanitizeSlideHtml } from "./slides-sanitize";

export type SlideThemeId =
  | "linear-dark"
  | "apple-keynote"
  | "consulting-exec"
  | "swiss-editorial"
  | "warm-founder";

export type SlideArchetypeId =
  | "cover-editorial"
  | "statement-hero"
  | "metric-strip"
  | "chart-spotlight"
  | "editorial-split"
  | "architecture-diagram"
  | "timeline-horizon"
  | "closing-minimal";

export interface SlideThemeMeta {
  id: SlideThemeId;
  name: string;
  subtitle: string;
  bgHex: string;
  accentHex: string;
  isDark: boolean;
}

export const SLIDE_THEMES: SlideThemeMeta[] = [
  {
    id: "linear-dark",
    name: "Linear 深空",
    subtitle: "纯石墨画布 · 极细发丝线与克制靛蓝",
    bgHex: "#0B0C0E",
    accentHex: "#6E7BF2",
    isDark: true,
  },
  {
    id: "apple-keynote",
    name: "Keynote 极夜",
    subtitle: "冷石墨剧场 · 象牙衬线与哑光香槟金",
    bgHex: "#0E0F11",
    accentHex: "#D9A45B",
    isDark: true,
  },
  {
    id: "consulting-exec",
    name: "麦肯锡战略",
    subtitle: "暖象牙纸面 · 深海墨蓝决策风格",
    bgHex: "#F8F7F4",
    accentHex: "#1D4ED8",
    isDark: false,
  },
  {
    id: "swiss-editorial",
    name: "瑞士暖纸",
    subtitle: "暖象牙纸面 · 衬线炭墨与国际朱红",
    bgHex: "#F6F3EC",
    accentHex: "#C43D28",
    isDark: false,
  },
  {
    id: "warm-founder",
    name: "暖金创投",
    subtitle: "深胡桃画布 · 宣纸白字与哑光琥珀",
    bgHex: "#141210",
    accentHex: "#D99442",
    isDark: true,
  },
];

export interface SlidePageSpec {
  title: string;
  notes?: string;
  archetype?: SlideArchetypeId | string;
  inverse?: boolean;
  html: string;
}

export interface SlideDeckSpec {
  title: string;
  theme: SlideThemeId;
  customCss?: string;
  slides: SlidePageSpec[];
}

export interface SlideValidationIssue {
  slideIndex: number;
  severity: "error" | "warning";
  code: string;
  message: string;
}

export interface SlideValidationReport {
  ok: boolean;
  slideCount: number;
  issues: SlideValidationIssue[];
}

interface ThemePaletteTokens {
  slideBg: string;
  slideBgSolid: string;
  surface: string;
  surfaceElevated: string;
  accentSurface: string;
  border: string;
  borderStrong: string;
  rule: string;
  ruleStrong: string;
  textPrimary: string;
  textSecondary: string;
  textMuted: string;
  accent: string;
  accentSecondary: string;
  accentSoft: string;
  accentText: string;
  barMuted: string;
  inverseBg: string;
  inverseInk: string;
  inverseMuted: string;
  inverseRule: string;
  inverseAccent: string;
  success: string;
  successSoft: string;
  warning: string;
  warningSoft: string;
  tableHeaderBg: string;
  tableHeaderText: string;
  tableStripeBg: string;
  shadowCard: string;
}

const THEME_PALETTES: Record<SlideThemeId, ThemePaletteTokens> = {
  "linear-dark": {
    slideBg: "none",
    slideBgSolid: "#0B0C0E",
    surface: "#14161A",
    surfaceElevated: "#1C1F26",
    accentSurface: "#171A27",
    border: "rgba(242, 243, 245, 0.12)",
    borderStrong: "rgba(242, 243, 245, 0.68)",
    rule: "rgba(242, 243, 245, 0.12)",
    ruleStrong: "rgba(242, 243, 245, 0.68)",
    textPrimary: "#F2F3F5",
    textSecondary: "#9AA0AD",
    textMuted: "#686E7C",
    accent: "#6E7BF2",
    accentSecondary: "#38BDF8",
    accentSoft: "rgba(110, 123, 242, 0.15)",
    accentText: "#8E99FF",
    barMuted: "#282C36",
    inverseBg: "#F3F4F6",
    inverseInk: "#0B0C0E",
    inverseMuted: "#525866",
    inverseRule: "rgba(11, 12, 14, 0.16)",
    inverseAccent: "#4F5BD5",
    success: "#34D399",
    successSoft: "rgba(52, 211, 153, 0.14)",
    warning: "#FBBF24",
    warningSoft: "rgba(251, 191, 36, 0.14)",
    tableHeaderBg: "#181B22",
    tableHeaderText: "#F2F3F5",
    tableStripeBg: "rgba(255, 255, 255, 0.02)",
    shadowCard: "none",
  },
  "apple-keynote": {
    slideBg: "none",
    slideBgSolid: "#0E0F11",
    surface: "#17181C",
    surfaceElevated: "#1F2127",
    accentSurface: "#1C1914",
    border: "rgba(242, 239, 233, 0.13)",
    borderStrong: "rgba(242, 239, 233, 0.72)",
    rule: "rgba(242, 239, 233, 0.13)",
    ruleStrong: "rgba(242, 239, 233, 0.72)",
    textPrimary: "#F2EFE9",
    textSecondary: "#9D9A93",
    textMuted: "#6E6B64",
    accent: "#D9A45B",
    accentSecondary: "#F2EFE9",
    accentSoft: "rgba(217, 164, 91, 0.14)",
    accentText: "#D9A45B",
    barMuted: "#2B2D33",
    inverseBg: "#F3EFE7",
    inverseInk: "#161513",
    inverseMuted: "#5F5B53",
    inverseRule: "rgba(22, 21, 19, 0.16)",
    inverseAccent: "#B83A26",
    success: "#30D158",
    successSoft: "rgba(48, 209, 88, 0.14)",
    warning: "#FFD60A",
    warningSoft: "rgba(255, 214, 10, 0.14)",
    tableHeaderBg: "#1A1B20",
    tableHeaderText: "#F2EFE9",
    tableStripeBg: "rgba(242, 239, 233, 0.025)",
    shadowCard: "none",
  },
  "consulting-exec": {
    slideBg: "none",
    slideBgSolid: "#F8F7F4",
    surface: "#EFEDE7",
    surfaceElevated: "#E5E8F0",
    accentSurface: "#EDF1FA",
    border: "rgba(17, 24, 39, 0.12)",
    borderStrong: "rgba(17, 24, 39, 0.75)",
    rule: "rgba(17, 24, 39, 0.12)",
    ruleStrong: "rgba(17, 24, 39, 0.75)",
    textPrimary: "#111827",
    textSecondary: "#4B5563",
    textMuted: "#768194",
    accent: "#1d4ed8",
    accentSecondary: "#0284C7",
    accentSoft: "rgba(29, 78, 216, 0.09)",
    accentText: "#1d4ed8",
    barMuted: "#CFD5E0",
    inverseBg: "#0F172A",
    inverseInk: "#F8FAFC",
    inverseMuted: "#94A3B8",
    inverseRule: "rgba(248, 250, 252, 0.18)",
    inverseAccent: "#60A5FA",
    success: "#059669",
    successSoft: "rgba(5, 150, 105, 0.1)",
    warning: "#D97706",
    warningSoft: "rgba(217, 119, 6, 0.12)",
    tableHeaderBg: "#111827",
    tableHeaderText: "#F8F7F4",
    tableStripeBg: "rgba(17, 24, 39, 0.02)",
    shadowCard: "none",
  },
  "swiss-editorial": {
    slideBg: "none",
    slideBgSolid: "#F6F3EC",
    surface: "#ECE7DC",
    surfaceElevated: "#E5DFD2",
    accentSurface: "#F3EAE4",
    border: "rgba(22, 21, 19, 0.14)",
    borderStrong: "rgba(22, 21, 19, 0.78)",
    rule: "rgba(22, 21, 19, 0.14)",
    ruleStrong: "rgba(22, 21, 19, 0.78)",
    textPrimary: "#161513",
    textSecondary: "#5F5B53",
    textMuted: "#8C867B",
    accent: "#C43D28",
    accentSecondary: "#161513",
    accentSoft: "rgba(196, 61, 40, 0.1)",
    accentText: "#C43D28",
    barMuted: "#D6D0C4",
    inverseBg: "#161513",
    inverseInk: "#F4F0E8",
    inverseMuted: "#A9A398",
    inverseRule: "rgba(244, 240, 232, 0.18)",
    inverseAccent: "#E25A42",
    success: "#15803D",
    successSoft: "rgba(21, 128, 61, 0.1)",
    warning: "#B45309",
    warningSoft: "rgba(180, 83, 9, 0.12)",
    tableHeaderBg: "#161513",
    tableHeaderText: "#F6F3EC",
    tableStripeBg: "rgba(22, 21, 19, 0.025)",
    shadowCard: "none",
  },
  "warm-founder": {
    slideBg: "none",
    slideBgSolid: "#141210",
    surface: "#1E1A16",
    surfaceElevated: "#28221C",
    accentSurface: "#261E16",
    border: "rgba(245, 239, 230, 0.13)",
    borderStrong: "rgba(245, 239, 230, 0.7)",
    rule: "rgba(245, 239, 230, 0.13)",
    ruleStrong: "rgba(245, 239, 230, 0.7)",
    textPrimary: "#F5EFE6",
    textSecondary: "#B8AA99",
    textMuted: "#7E7264",
    accent: "#D99442",
    accentSecondary: "#F5C16C",
    accentSoft: "rgba(217, 148, 66, 0.16)",
    accentText: "#E5AA60",
    barMuted: "#312A23",
    inverseBg: "#F5EFE6",
    inverseInk: "#181410",
    inverseMuted: "#61564A",
    inverseRule: "rgba(24, 20, 16, 0.16)",
    inverseAccent: "#B85C28",
    success: "#4ADE80",
    successSoft: "rgba(74, 222, 128, 0.14)",
    warning: "#FBBF24",
    warningSoft: "rgba(251, 191, 36, 0.14)",
    tableHeaderBg: "#241E19",
    tableHeaderText: "#F5EFE6",
    tableStripeBg: "rgba(245, 239, 230, 0.025)",
    shadowCard: "none",
  },
};

export function normalizeSlideThemeId(theme?: string): SlideThemeId {
  if (theme && theme in THEME_PALETTES) {
    return theme as SlideThemeId;
  }
  return "swiss-editorial";
}

export function getSlideThemeStyles(theme: SlideThemeId): string {
  const safeTheme = normalizeSlideThemeId(theme);
  const p = THEME_PALETTES[safeTheme];
  const serifStack =
    '"Georgia", "Iowan Old Style", "Source Han Serif SC", "Noto Serif SC", "Songti SC", "STSong", "SimSun", serif';
  const sansStack =
    '"Inter", "SF Pro Text", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei UI", "Segoe UI", system-ui, sans-serif';
  const monoStack =
    '"JetBrains Mono", "SF Mono", "Cascadia Mono", "Consolas", monospace';

  return `
.mizurisu-slide-scope {
  --slide-w: 1280px;
  --slide-h: 720px;
  --slide-font-serif: ${serifStack};
  --slide-font-sans: ${sansStack};
  --slide-font-mono: ${monoStack};
  --slide-bg: ${p.slideBgSolid};
  --slide-surface: ${p.surface};
  --slide-elevated: ${p.surfaceElevated};
  --slide-border: ${p.border};
  --slide-border-strong: ${p.borderStrong};
  --slide-rule: ${p.rule};
  --slide-rule-strong: ${p.ruleStrong};
  --slide-text: ${p.textPrimary};
  --slide-text-secondary: ${p.textSecondary};
  --slide-text-muted: ${p.textMuted};
  --slide-accent: ${p.accent};
  --slide-accent-2: ${p.accentSecondary};
  --slide-accent-soft: ${p.accentSoft};
  --slide-accent-text: ${p.accentText};
  --slide-bar-muted: ${p.barMuted};
  --slide-inverse-bg: ${p.inverseBg};
  --slide-inverse-ink: ${p.inverseInk};
  --slide-inverse-muted: ${p.inverseMuted};
  --slide-inverse-rule: ${p.inverseRule};
  --slide-inverse-accent: ${p.inverseAccent};
  --slide-success: ${p.success};
  --slide-success-soft: ${p.successSoft};
  --slide-warning: ${p.warning};
  --slide-warning-soft: ${p.warningSoft};
  font-family: ${sansStack};
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .slide {
  width: 1280px;
  height: 720px;
  position: relative;
  overflow: hidden;
  box-sizing: border-box;
  padding: 44px 76px 38px 76px;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  background-color: ${p.slideBgSolid};
  background-image: ${p.slideBg};
  color: ${p.textPrimary};
  font-family: ${sansStack};
  -webkit-font-smoothing: antialiased;
}

.mizurisu-slide-scope .slide.slide-inverse {
  background-color: ${p.inverseBg};
  background-image: none;
  color: ${p.inverseInk};
  --slide-bg: ${p.inverseBg};
  --slide-text: ${p.inverseInk};
  --slide-text-secondary: ${p.inverseMuted};
  --slide-text-muted: ${p.inverseMuted};
  --slide-rule: ${p.inverseRule};
  --slide-rule-strong: ${p.inverseRule};
  --slide-accent: ${p.inverseAccent};
  --slide-accent-text: ${p.inverseAccent};
}

.mizurisu-slide-scope .slide *,
.mizurisu-slide-scope .slide *::before,
.mizurisu-slide-scope .slide *::after {
  box-sizing: border-box;
}

.mizurisu-slide-scope .slide p,
.mizurisu-slide-scope .slide h1,
.mizurisu-slide-scope .slide h2,
.mizurisu-slide-scope .slide h3,
.mizurisu-slide-scope .slide h4,
.mizurisu-slide-scope .slide ul,
.mizurisu-slide-scope .slide ol {
  margin: 0;
}

.mizurisu-slide-scope .slide ul,
.mizurisu-slide-scope .slide ol {
  padding-left: 20px;
}

.mizurisu-slide-scope .slide li {
  margin-bottom: 8px;
  line-height: 1.55;
  color: ${p.textSecondary};
}

.mizurisu-slide-scope .slide strong {
  color: ${p.textPrimary};
}

/* 三字体系统工具类 */
.mizurisu-slide-scope .font-editorial {
  font-family: ${serifStack};
  font-weight: 500;
}

.mizurisu-slide-scope .font-body {
  font-family: ${sansStack};
}

.mizurisu-slide-scope .font-code {
  font-family: ${monoStack};
  font-variant-numeric: tabular-nums;
}

/* 通用运行页眉与页脚 */
.mizurisu-slide-scope .running-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 28px;
  border-bottom: 1px solid ${p.rule};
  padding-bottom: 8px;
  font-family: ${monoStack};
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  letter-spacing: 0.14em;
  text-transform: uppercase;
  color: ${p.textMuted};
}

.mizurisu-slide-scope .running-header-minimal {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 24px;
  font-family: ${monoStack};
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  letter-spacing: 0.14em;
  text-transform: uppercase;
  color: ${p.textMuted};
}

.mizurisu-slide-scope .running-footer {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 24px;
  border-top: 1px solid ${p.rule};
  padding-top: 8px;
  font-family: ${monoStack};
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  color: ${p.textMuted};
}

.mizurisu-slide-scope .slide-header {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 24px;
  margin-bottom: 18px;
}

.mizurisu-slide-scope .slide-header-main {
  flex: 1;
  min-width: 0;
}

.mizurisu-slide-scope .slide-kicker {
  font-family: ${monoStack};
  font-size: 11px;
  font-weight: 500;
  letter-spacing: 0.16em;
  text-transform: uppercase;
  color: ${p.accentText};
  margin-bottom: 10px;
}

.mizurisu-slide-scope .slide-h1 {
  font-family: ${serifStack};
  font-size: 62px;
  font-weight: 500;
  line-height: 1.14;
  letter-spacing: -0.03em;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .slide-h2 {
  font-family: ${serifStack};
  font-size: 34px;
  font-weight: 500;
  line-height: 1.26;
  letter-spacing: -0.02em;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .slide-h3 {
  font-family: ${serifStack};
  font-size: 21px;
  font-weight: 500;
  line-height: 1.3;
  letter-spacing: -0.01em;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .slide-subtitle,
.mizurisu-slide-scope .slide-lead {
  font-size: 17px;
  font-weight: 400;
  line-height: 1.65;
  color: ${p.textSecondary};
  margin-top: 10px;
}

.mizurisu-slide-scope .slide-body {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
  justify-content: center;
  gap: 18px;
}

/* 原型一：出版物非对称封面 (cover-editorial) */
.mizurisu-slide-scope .cover-editorial {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  padding-top: 8px;
}

.mizurisu-slide-scope .cover-editorial-grid {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 52px;
}

.mizurisu-slide-scope .cover-editorial-main {
  width: 636px;
  display: flex;
  flex-direction: column;
}

.mizurisu-slide-scope .cover-editorial-visual {
  width: 440px;
  height: 490px;
  flex-shrink: 0;
}

.mizurisu-slide-scope .cover-editorial-meta {
  border-top: 1px solid ${p.ruleStrong};
  padding-top: 14px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-family: ${monoStack};
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  letter-spacing: 0.14em;
  text-transform: uppercase;
  color: ${p.textSecondary};
}

/* 原型二：剧场级断言喘息页 (statement-hero) */
.mizurisu-slide-scope .statement-stage {
  flex: 1;
  min-height: 0;
  position: relative;
  display: flex;
  flex-direction: column;
  justify-content: center;
  max-width: 920px;
  padding-bottom: 24px;
}

.mizurisu-slide-scope .statement-index {
  font-family: ${monoStack};
  font-size: 13px;
  letter-spacing: 0.18em;
  color: ${p.accentText};
  margin-bottom: 22px;
}

.mizurisu-slide-scope .statement-quote {
  font-family: ${serifStack};
  font-size: 56px;
  font-weight: 500;
  line-height: 1.24;
  letter-spacing: -0.025em;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .hairline-divider {
  width: 68px;
  height: 1px;
  background-color: ${p.ruleStrong};
  margin: 30px 0 22px 0;
}

.mizurisu-slide-scope .statement-note {
  font-size: 17px;
  line-height: 1.7;
  color: ${p.textSecondary};
  max-width: 640px;
}

.mizurisu-slide-scope .statement-watermark {
  position: absolute;
  right: 0;
  bottom: 18px;
  font-family: ${serifStack};
  font-size: 200px;
  font-weight: 500;
  line-height: 0.84;
  color: ${p.textPrimary};
  opacity: 0.045;
  pointer-events: none;
}

/* 原型三：无框巨字指标带 (metric-strip) */
.mizurisu-slide-scope .metric-strip {
  width: 100%;
  border-top: 1px solid ${p.ruleStrong};
  border-bottom: 1px solid ${p.rule};
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
}

.mizurisu-slide-scope .metric-col {
  padding: 30px 32px 32px 32px;
  border-right: 1px solid ${p.rule};
  display: flex;
  flex-direction: column;
}

.mizurisu-slide-scope .metric-col:first-child {
  padding-left: 0;
}

.mizurisu-slide-scope .metric-col:last-child {
  padding-right: 0;
  border-right: 0;
}

.mizurisu-slide-scope .metric-index {
  font-family: ${monoStack};
  font-size: 12px;
  letter-spacing: 0.14em;
  color: ${p.textMuted};
  margin-bottom: 22px;
}

.mizurisu-slide-scope .metric-index.is-accent {
  color: ${p.accentText};
}

.mizurisu-slide-scope .metric-value {
  font-family: ${serifStack};
  font-size: 80px;
  font-weight: 500;
  line-height: 1;
  letter-spacing: -0.03em;
  font-variant-numeric: tabular-nums;
  color: ${p.textPrimary};
  margin-bottom: 20px;
}

.mizurisu-slide-scope .metric-value.is-accent {
  color: ${p.accent};
}

.mizurisu-slide-scope .metric-title {
  font-size: 16px;
  font-weight: 600;
  color: ${p.textPrimary};
  margin-bottom: 8px;
}

.mizurisu-slide-scope .metric-desc {
  font-size: 14px;
  line-height: 1.66;
  color: ${p.textSecondary};
}

.mizurisu-slide-scope .insight-line {
  border-left: 2px solid ${p.accent};
  padding-left: 16px;
  font-size: 15px;
  line-height: 1.6;
  color: ${p.textSecondary};
}

/* 原型四：4:8 非对称焦点图表布局 (chart-spotlight) */
.mizurisu-slide-scope .chart-split {
  display: flex;
  align-items: flex-start;
  gap: 52px;
  width: 100%;
}

.mizurisu-slide-scope .chart-narrative {
  width: 340px;
  flex-shrink: 0;
  padding-top: 6px;
}

.mizurisu-slide-scope .chart-canvas {
  flex: 1;
  min-width: 0;
}

.mizurisu-slide-scope .narrative-list {
  border-top: 1px solid ${p.rule};
  padding-top: 20px;
  margin-top: 22px;
  display: flex;
  flex-direction: column;
  gap: 18px;
}

.mizurisu-slide-scope .narrative-item-title {
  font-family: ${monoStack};
  font-size: 13px;
  font-weight: 600;
  color: ${p.textPrimary};
  margin-bottom: 6px;
}

.mizurisu-slide-scope .narrative-item-desc {
  font-size: 13.5px;
  line-height: 1.65;
  color: ${p.textSecondary};
}

/* 原型五：无框瑞士排版对比矩阵 (editorial-split) */
.mizurisu-slide-scope .editorial-matrix {
  width: 100%;
}

.mizurisu-slide-scope .editorial-matrix-head {
  display: grid;
  grid-template-columns: 160px 464px 504px;
  align-items: center;
  padding-bottom: 12px;
  border-bottom: 1px solid ${p.ruleStrong};
  font-family: ${monoStack};
  font-size: 12px;
  letter-spacing: 0.12em;
  text-transform: uppercase;
}

.mizurisu-slide-scope .editorial-matrix-row {
  display: grid;
  grid-template-columns: 160px 464px 504px;
  align-items: center;
  min-height: 70px;
  padding: 12px 0;
  border-bottom: 1px solid ${p.rule};
}

.mizurisu-slide-scope .matrix-dim {
  font-size: 14.5px;
  color: ${p.textMuted};
  padding-right: 28px;
  line-height: 1.5;
}

.mizurisu-slide-scope .matrix-pro {
  font-size: 15px;
  color: ${p.textPrimary};
  display: flex;
  align-items: center;
  gap: 12px;
  line-height: 1.5;
}

.mizurisu-slide-scope .matrix-dot {
  width: 5px;
  height: 5px;
  background-color: ${p.accent};
  flex-shrink: 0;
}

/* 原型六 / 七：架构注解与地平线路线图 */
.mizurisu-slide-scope .arch-notes {
  border-top: 1px solid ${p.rule};
  padding-top: 18px;
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 44px;
}

.mizurisu-slide-scope .horizon-timeline {
  width: 100%;
}

.mizurisu-slide-scope .horizon-grid {
  margin-top: 24px;
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 44px;
}

.mizurisu-slide-scope .horizon-phase {
  font-family: ${monoStack};
  font-size: 12px;
  letter-spacing: 0.14em;
  color: ${p.textMuted};
  margin-bottom: 12px;
}

.mizurisu-slide-scope .horizon-phase.is-accent {
  color: ${p.accentText};
}

.mizurisu-slide-scope .horizon-title {
  font-family: ${serifStack};
  font-size: 24px;
  font-weight: 500;
  line-height: 1.3;
  color: ${p.textPrimary};
  margin-bottom: 18px;
}

.mizurisu-slide-scope .horizon-points {
  border-top: 1px solid ${p.rule};
  padding-top: 16px;
  display: flex;
  flex-direction: column;
  gap: 12px;
  font-size: 14.5px;
  line-height: 1.7;
  color: ${p.textSecondary};
}

/* 原型八：反色高对比收尾页 (closing-minimal) */
.mizurisu-slide-scope .closing-stage {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  padding: 6px 0;
}

.mizurisu-slide-scope .closing-top {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-family: ${monoStack};
  font-size: 11px;
  letter-spacing: 0.16em;
  text-transform: uppercase;
  color: ${p.inverseMuted};
}

.mizurisu-slide-scope .closing-quote {
  font-family: ${serifStack};
  font-size: 60px;
  font-weight: 500;
  line-height: 1.18;
  letter-spacing: -0.025em;
  color: ${p.inverseInk};
}

.mizurisu-slide-scope .closing-sub {
  font-size: 18px;
  line-height: 1.75;
  color: ${p.inverseMuted};
  max-width: 680px;
  margin-top: 24px;
}

.mizurisu-slide-scope .closing-footer {
  border-top: 1px solid ${p.inverseRule};
  padding-top: 22px;
  display: flex;
  align-items: flex-end;
  justify-content: space-between;
}

.mizurisu-slide-scope .closing-principles {
  display: flex;
  align-items: center;
  gap: 64px;
}

.mizurisu-slide-scope .closing-principle-label {
  font-family: ${monoStack};
  font-size: 11px;
  letter-spacing: 0.14em;
  color: ${p.inverseMuted};
  margin-bottom: 6px;
}

.mizurisu-slide-scope .closing-principle-val {
  font-size: 14px;
  color: ${p.inverseInk};
}

.mizurisu-slide-scope .closing-stamp {
  width: 10px;
  height: 10px;
  background-color: ${p.inverseAccent};
  margin-bottom: 4px;
}

/* 向后兼容既有原子类（弱化冗余圆角与投影） */
.mizurisu-slide-scope .cover-stage {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  padding: 6px 0;
}

.mizurisu-slide-scope .cover-hero {
  display: flex;
  flex-direction: column;
  gap: 14px;
  max-width: 980px;
}

.mizurisu-slide-scope .cover-meta-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 18px;
}

.mizurisu-slide-scope .cover-meta-card {
  background-color: ${p.surface};
  border: 1px solid ${p.border};
  border-radius: 4px;
  padding: 18px 22px;
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.mizurisu-slide-scope .cover-meta-value {
  font-size: 28px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  line-height: 1.2;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .cover-meta-value.is-success {
  color: ${p.success};
}

.mizurisu-slide-scope .cover-meta-value.is-accent {
  color: ${p.accentText};
}

.mizurisu-slide-scope .kpi-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 20px;
}

.mizurisu-slide-scope .kpi-grid-2 {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 20px;
}

.mizurisu-slide-scope .kpi-grid-4 {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 18px;
}

.mizurisu-slide-scope .kpi-card {
  background-color: transparent;
  border: 1px solid ${p.border};
  border-radius: 4px;
  padding: 22px 24px;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  gap: 12px;
}

.mizurisu-slide-scope .kpi-card.is-accent {
  background-color: ${p.surface};
  border-color: ${p.accent};
}

.mizurisu-slide-scope .kpi-label {
  font-size: 13px;
  font-weight: 600;
  letter-spacing: 0.02em;
  color: ${p.textSecondary};
}

.mizurisu-slide-scope .kpi-num {
  font-size: 64px;
  font-weight: 600;
  line-height: 1.05;
  letter-spacing: -0.03em;
  font-variant-numeric: tabular-nums;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .kpi-unit {
  font-size: 24px;
  font-weight: 500;
  color: ${p.textSecondary};
  margin-left: 4px;
}

.mizurisu-slide-scope .kpi-delta {
  font-size: 14px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  color: ${p.success};
}

.mizurisu-slide-scope .kpi-delta.is-down {
  color: ${p.warning};
}

.mizurisu-slide-scope .kpi-delta.is-accent {
  color: ${p.accentText};
}

.mizurisu-slide-scope .kpi-sub {
  font-size: 13px;
  line-height: 1.45;
  color: ${p.textMuted};
}

.mizurisu-slide-scope .bento-grid {
  display: grid;
  grid-template-columns: repeat(12, minmax(0, 1fr));
  gap: 18px;
}

.mizurisu-slide-scope .span-4 {
  grid-column: span 4 / span 4;
}

.mizurisu-slide-scope .span-5 {
  grid-column: span 5 / span 5;
}

.mizurisu-slide-scope .span-6 {
  grid-column: span 6 / span 6;
}

.mizurisu-slide-scope .span-7 {
  grid-column: span 7 / span 7;
}

.mizurisu-slide-scope .span-8 {
  grid-column: span 8 / span 8;
}

.mizurisu-slide-scope .span-12 {
  grid-column: span 12 / span 12;
}

.mizurisu-slide-scope .bento-card {
  background-color: transparent;
  border: 1px solid ${p.border};
  border-radius: 4px;
  padding: 20px 22px;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  gap: 10px;
}

.mizurisu-slide-scope .bento-card.is-accent {
  background-color: ${p.surface};
  border-color: ${p.borderStrong};
}

.mizurisu-slide-scope .cols-2 {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 24px;
}

.mizurisu-slide-scope .cols-3 {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 20px;
}

.mizurisu-slide-scope .card-title {
  font-size: 18px;
  font-weight: 600;
  line-height: 1.3;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .card-desc {
  font-size: 14px;
  line-height: 1.55;
  color: ${p.textSecondary};
}

.mizurisu-slide-scope .timeline-row {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 16px;
}

.mizurisu-slide-scope .timeline-step {
  background-color: transparent;
  border: 1px solid ${p.border};
  border-radius: 4px;
  padding: 18px;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.mizurisu-slide-scope .timeline-num {
  font-family: ${monoStack};
  font-size: 12px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  letter-spacing: 0.08em;
  color: ${p.accentText};
}

.mizurisu-slide-scope .timeline-title {
  font-size: 16px;
  font-weight: 600;
  color: ${p.textPrimary};
}

.mizurisu-slide-scope .timeline-desc {
  font-size: 13px;
  line-height: 1.5;
  color: ${p.textSecondary};
}

.mizurisu-slide-scope .slide-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 14px;
  font-variant-numeric: tabular-nums;
  background-color: transparent;
  border-top: 1px solid ${p.ruleStrong};
  border-bottom: 1px solid ${p.ruleStrong};
}

.mizurisu-slide-scope .slide-table th {
  background-color: transparent;
  color: ${p.textMuted};
  font-family: ${monoStack};
  font-size: 12px;
  font-weight: 600;
  letter-spacing: 0.08em;
  text-transform: uppercase;
  text-align: left;
  padding: 12px 14px;
  border-bottom: 1px solid ${p.ruleStrong};
}

.mizurisu-slide-scope .slide-table td {
  padding: 12px 14px;
  color: ${p.textPrimary};
  border-bottom: 1px solid ${p.rule};
}

.mizurisu-slide-scope .slide-table tbody tr:nth-child(even) td {
  background-color: transparent;
}

.mizurisu-slide-scope .slide-table tbody tr:last-child td {
  border-bottom: 0;
}

.mizurisu-slide-scope .badge-row {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 10px;
}

.mizurisu-slide-scope .badge {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  padding: 4px 10px;
  border-radius: 3px;
  font-family: ${monoStack};
  font-size: 11px;
  font-weight: 500;
  letter-spacing: 0.06em;
  background-color: ${p.surface};
  border: 1px solid ${p.border};
  color: ${p.textSecondary};
  white-space: nowrap;
}

.mizurisu-slide-scope .badge.is-accent {
  background-color: ${p.accentSoft};
  border-color: ${p.accent};
  color: ${p.accentText};
}

.mizurisu-slide-scope .badge.is-success {
  background-color: ${p.successSoft};
  border-color: ${p.success};
  color: ${p.success};
}

.mizurisu-slide-scope .badge.is-warning {
  background-color: ${p.warningSoft};
  border-color: ${p.warning};
  color: ${p.warning};
}

.mizurisu-slide-scope .callout-strip {
  background-color: transparent;
  border-left: 2px solid ${p.accent};
  padding: 6px 0 6px 16px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  font-size: 14.5px;
  line-height: 1.55;
  color: ${p.textSecondary};
}

.mizurisu-slide-scope .action-list {
  display: flex;
  flex-direction: column;
  gap: 12px;
}

.mizurisu-slide-scope .action-item {
  background-color: transparent;
  border-bottom: 1px solid ${p.rule};
  padding: 10px 0 12px 0;
  display: flex;
  align-items: flex-start;
  gap: 12px;
}

.mizurisu-slide-scope .action-index {
  font-family: ${monoStack};
  font-size: 12px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  color: ${p.accentText};
  flex-shrink: 0;
  padding-top: 2px;
}

.mizurisu-slide-scope .action-title {
  font-size: 14px;
  font-weight: 600;
  color: ${p.textPrimary};
  margin-bottom: 3px;
}

.mizurisu-slide-scope .action-desc {
  font-size: 13px;
  color: ${p.textSecondary};
  line-height: 1.45;
}

.mizurisu-slide-scope .chart-frame {
  width: 100%;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.mizurisu-slide-scope .chart-legend {
  display: flex;
  align-items: center;
  gap: 14px;
  font-size: 12px;
  color: ${p.textSecondary};
}

.mizurisu-slide-scope .chart-legend-accent {
  color: ${p.accentText};
  font-weight: 600;
}

.mizurisu-slide-scope .chart-grid-line {
  stroke: ${p.rule};
}

.mizurisu-slide-scope .chart-axis-line {
  stroke: ${p.ruleStrong};
}

.mizurisu-slide-scope .chart-axis-text {
  fill: ${p.textMuted};
}

.mizurisu-slide-scope .chart-val-text {
  fill: ${p.textSecondary};
}

.mizurisu-slide-scope .chart-val-strong {
  fill: ${p.textPrimary};
}

.mizurisu-slide-scope .chart-label-text {
  fill: ${p.textPrimary};
}

.mizurisu-slide-scope .chart-bar-base {
  fill: ${p.barMuted};
}

.mizurisu-slide-scope .chart-bar-accent {
  fill: ${p.accent};
}

.mizurisu-slide-scope .chart-bar-secondary {
  fill: ${p.accentSecondary};
}

.mizurisu-slide-scope .chart-bar-success {
  fill: ${p.success};
}

/* 内联 SVG 主题自适应语义类（切换 5 套风格实时联动） */
.mizurisu-slide-scope .svg-accent {
  fill: ${p.accent};
}

.mizurisu-slide-scope .svg-accent-stroke {
  stroke: ${p.accent};
}

.mizurisu-slide-scope .svg-bar-muted {
  fill: ${p.barMuted};
}

.mizurisu-slide-scope .svg-ink {
  fill: ${p.textPrimary};
}

.mizurisu-slide-scope .svg-muted {
  fill: ${p.textSecondary};
}

.mizurisu-slide-scope .svg-subtle {
  fill: ${p.textMuted};
}

.mizurisu-slide-scope .svg-rule {
  stroke: ${p.rule};
}

.mizurisu-slide-scope .svg-rule-strong {
  stroke: ${p.ruleStrong};
}

.mizurisu-slide-scope .svg-surface {
  fill: ${p.surface};
}

.mizurisu-slide-scope .svg-paper {
  fill: ${p.slideBgSolid};
}

.mizurisu-slide-scope .svg-inverse-ink {
  fill: ${p.slideBgSolid};
}

.mizurisu-slide-scope .slide-footer {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding-top: 10px;
  margin-top: 10px;
  border-top: 1px solid ${p.rule};
  font-family: ${monoStack};
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  color: ${p.textMuted};
}
`.trim();
}

function escapeHtmlAttr(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\r/g, "&#13;")
    .replace(/\n/g, "&#10;");
}

function escapeHtmlText(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function decodeHtmlEntities(value: string): string {
  return value
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCharCode(Number(dec)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCharCode(parseInt(hex, 16)))
    .replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&amp;/g, "&");
}

function sanitizeSlideHtmlForDom(html: string): string {
  return sanitizeSlideHtml(html);
}

function stripClosingStyleTag(css: string): string {
  return css.replace(/<\/style/gi, "<\\/style");
}

function extractInnerSlideMarkup(rawHtml: string): string {
  const trimmed = rawHtml.trim();
  const match = trimmed.match(
    /^<section\b[^>]*class=["'][^"']*\bslide\b[^"']*["'][^>]*>([\s\S]*)<\/section>$/i
  );
  if (match) {
    return match[1].trim();
  }
  return trimmed;
}

export function buildSlidesHtmlDocument(spec: SlideDeckSpec): string {
  const theme = normalizeSlideThemeId(spec.theme);
  const themeMeta =
    SLIDE_THEMES.find((t) => t.id === theme) ?? SLIDE_THEMES[0];
  const deckTitle = spec.title?.trim() || "未命名演示文稿";
  const themeCss = stripClosingStyleTag(getSlideThemeStyles(theme));
  const customCss = stripClosingStyleTag(sanitizeSlideCss((spec.customCss || "").trim()));
  const metaJson = JSON.stringify({
    version: 1,
    title: deckTitle,
    theme,
  });

  const sections = spec.slides
    .map((slide, idx) => {
      const slideNum = idx + 1;
      const slideTitle = slide.title?.trim() || `第 ${slideNum} 页`;
      const notesAttr = slide.notes
        ? ` data-notes="${escapeHtmlAttr(slide.notes)}"`
        : ` data-notes=""`;
      const archetypeAttr = slide.archetype?.trim()
        ? ` data-archetype="${escapeHtmlAttr(slide.archetype.trim())}"`
        : "";
      const inverseAttr = slide.inverse ? ` data-inverse="true"` : "";
      const slideClass = slide.inverse ? "slide slide-inverse" : "slide";
      const inner = sanitizeSlideHtml(extractInnerSlideMarkup(slide.html || ""));
      return [
        `    <section class="${slideClass}" data-slide-index="${slideNum}" data-title="${escapeHtmlAttr(slideTitle)}"${notesAttr}${archetypeAttr}${inverseAttr} style="width: 1280px; height: 720px; position: relative; overflow: hidden;">`,
        inner,
        `    </section>`,
      ].join("\n");
    })
    .join("\n\n");

  return [
    `<!DOCTYPE html>`,
    `<html lang="zh-CN" data-theme="${theme}">`,
    `<head>`,
    `  <meta charset="UTF-8" />`,
    `  <meta name="viewport" content="width=1280, initial-scale=1.0" />`,
    `  <meta name="mizurisu-deck" content="${escapeHtmlAttr(metaJson)}" />`,
    `  <title>${escapeHtmlText(deckTitle)}</title>`,
    `  <style data-mizurisu-host>`,
    `    html, body { margin: 0; padding: 0; background-color: ${themeMeta.bgHex}; }`,
    `    .mizurisu-slide-scope { display: flex; flex-direction: column; align-items: center; gap: 24px; padding: 24px 0; }`,
    `  </style>`,
    `  <style data-mizurisu-theme>`,
    themeCss,
    `  </style>`,
    `  <style data-mizurisu-custom>`,
    customCss,
    `  </style>`,
    `</head>`,
    `<body data-theme="${theme}">`,
    `  <div class="mizurisu-slide-scope" data-theme="${theme}">`,
    sections,
    `  </div>`,
    `</body>`,
    `</html>`,
  ].join("\n");
}

function readTagAttr(tagSource: string, attrName: string): string | undefined {
  const re = new RegExp(
    `\\b${attrName}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`,
    "i"
  );
  const m = tagSource.match(re);
  if (!m) return undefined;
  return decodeHtmlEntities(m[1] ?? m[2] ?? "");
}

function extractBalancedSectionBlocks(
  html: string
): Array<{ openTag: string; innerHtml: string }> {
  const results: Array<{ openTag: string; innerHtml: string }> = [];
  const openRe = /<section\b[^>]*\bclass\s*=\s*(?:"[^"]*\bslide\b[^"]*"|'[^']*\bslide\b[^']*')[^>]*>/gi;
  let match: RegExpExecArray | null;

  while ((match = openRe.exec(html)) !== null) {
    const openTag = match[0];
    const startIdx = match.index + openTag.length;
    let depth = 1;
    let cursor = startIdx;
    const tagRe = /<\/?section\b[^>]*>/gi;
    tagRe.lastIndex = startIdx;

    let closeStart = -1;
    let closeEnd = -1;
    let innerMatch: RegExpExecArray | null;
    while ((innerMatch = tagRe.exec(html)) !== null) {
      const token = innerMatch[0];
      if (token.startsWith("</")) {
        depth -= 1;
        if (depth === 0) {
          closeStart = innerMatch.index;
          closeEnd = tagRe.lastIndex;
          break;
        }
      } else if (!token.endsWith("/>")) {
        depth += 1;
      }
      cursor = tagRe.lastIndex;
    }

    if (closeStart >= 0) {
      results.push({
        openTag,
        innerHtml: html.slice(startIdx, closeStart).trim(),
      });
      openRe.lastIndex = closeEnd;
    } else {
      results.push({
        openTag,
        innerHtml: html.slice(cursor).trim(),
      });
      break;
    }
  }

  return results;
}

export function parseSlidesHtmlWithRegex(html: string): SlideDeckSpec {
  let title = "";
  let themeRaw: string | undefined;

  const metaTags = html.match(/<meta\b[^>]*>/gi) || [];
  for (const tag of metaTags) {
    const name = readTagAttr(tag, "name");
    if (name === "mizurisu-deck" || name === "pidesk-deck") {
      const content = readTagAttr(tag, "content");
      if (content) {
        try {
          const parsed = JSON.parse(content) as {
            title?: string;
            theme?: string;
          };
          if (parsed.title) title = parsed.title;
          if (parsed.theme) themeRaw = parsed.theme;
        } catch {
          // 忽略损坏的 meta JSON，走其余属性兜底
        }
      }
    }
  }

  if (!themeRaw) {
    const themeMatch = html.match(/\bdata-theme\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
    if (themeMatch) {
      themeRaw = decodeHtmlEntities(themeMatch[1] ?? themeMatch[2] ?? "");
    }
  }

  if (!title) {
    const titleMatch = html.match(/<title\b[^>]*>([\s\S]*?)<\/title>/i);
    if (titleMatch) {
      title = decodeHtmlEntities(titleMatch[1]).trim();
    }
  }

  let customCss: string | undefined;
  const customStyleMatch = html.match(
    /<style\b[^>]*(?:data-mizurisu-custom|data-pidesk-custom)[^>]*>([\s\S]*?)<\/style>/i
  );
  if (customStyleMatch) {
    const cssText = sanitizeSlideCss(customStyleMatch[1].trim());
    if (cssText) customCss = cssText;
  }

  const blocks = extractBalancedSectionBlocks(html);
  const slides: SlidePageSpec[] = blocks.map((blk, idx) => {
    const slideTitle =
      readTagAttr(blk.openTag, "data-title")?.trim() || `第 ${idx + 1} 页`;
    const notesRaw = readTagAttr(blk.openTag, "data-notes");
    const archetypeRaw = readTagAttr(blk.openTag, "data-archetype")?.trim();
    const classAttr = readTagAttr(blk.openTag, "class") || "";
    const inverseAttr = readTagAttr(blk.openTag, "data-inverse")?.trim().toLowerCase();
    const isInverse = /\bslide-inverse\b/i.test(classAttr) || inverseAttr === "true";
    return {
      title: slideTitle,
      notes: notesRaw && notesRaw.length > 0 ? notesRaw : undefined,
      ...(archetypeRaw ? { archetype: archetypeRaw } : {}),
      ...(isInverse ? { inverse: true } : {}),
      html: sanitizeSlideHtml(blk.innerHtml),
    };
  });

  return {
    title: title || "未命名演示文稿",
    theme: normalizeSlideThemeId(themeRaw),
    customCss,
    slides,
  };
}

export function parseSlidesHtmlDocument(html: string): SlideDeckSpec {
  if (typeof DOMParser === "undefined") {
    return parseSlidesHtmlWithRegex(html);
  }

  try {
    const doc = new DOMParser().parseFromString(html, "text/html");
    let title = "";
    let themeRaw: string | undefined;

    const metaEl = doc.querySelector(
      'meta[name="mizurisu-deck"], meta[name="pidesk-deck"]'
    );
    const metaContent = metaEl?.getAttribute("content");
    if (metaContent) {
      try {
        const parsed = JSON.parse(metaContent) as {
          title?: string;
          theme?: string;
        };
        if (parsed.title) title = parsed.title;
        if (parsed.theme) themeRaw = parsed.theme;
      } catch {
        // 忽略无效 JSON
      }
    }

    if (!themeRaw) {
      themeRaw =
        doc
          .querySelector(
            ".mizurisu-slide-scope[data-theme], .pidesk-slide-scope[data-theme]"
          )
          ?.getAttribute("data-theme") ||
        doc.body?.getAttribute("data-theme") ||
        doc.documentElement?.getAttribute("data-theme") ||
        undefined;
    }

    if (!title) {
      title = doc.querySelector("title")?.textContent?.trim() || "";
    }

    const customStyleEl = doc.querySelector(
      "style[data-mizurisu-custom], style[data-pidesk-custom]"
    );
    const customCssRaw = sanitizeSlideCss(customStyleEl?.textContent?.trim() || "");
    const customCss = customCssRaw ? customCssRaw : undefined;

    const rawSlideEls = Array.from(doc.querySelectorAll("section.slide"));
    const candidateEls =
      rawSlideEls.length > 0
        ? rawSlideEls
        : Array.from(doc.querySelectorAll(".slide")).filter(
            (el) => !el.parentElement?.closest(".slide")
          );

    const slides: SlidePageSpec[] = candidateEls.map((el, idx) => {
      const attrTitle = el.getAttribute("data-title")?.trim();
      const headingTitle = el
        .querySelector(".slide-h1, .slide-h2, h1, h2")
        ?.textContent?.trim();
      const notesAttr = el.getAttribute("data-notes");
      const archetypeAttr = el.getAttribute("data-archetype")?.trim();
      const inverseAttr = el.getAttribute("data-inverse")?.trim().toLowerCase();
      const isInverse =
        el.classList.contains("slide-inverse") || inverseAttr === "true";
      return {
        title: attrTitle || headingTitle || `第 ${idx + 1} 页`,
        notes: notesAttr && notesAttr.length > 0 ? notesAttr : undefined,
        ...(archetypeAttr ? { archetype: archetypeAttr } : {}),
        ...(isInverse ? { inverse: true } : {}),
        html: sanitizeSlideHtml(el.innerHTML.trim()),
      };
    });

    if (slides.length === 0) {
      const regexFallback = parseSlidesHtmlWithRegex(html);
      if (regexFallback.slides.length > 0) {
        return regexFallback;
      }
    }

    return {
      title: title || "未命名演示文稿",
      theme: normalizeSlideThemeId(themeRaw),
      customCss,
      slides,
    };
  } catch {
    return parseSlidesHtmlWithRegex(html);
  }
}

export function updateSlideInHtmlDocument(
  html: string,
  slideIndex: number,
  patch: Partial<SlidePageSpec> & { html?: string }
): string {
  const deck = parseSlidesHtmlDocument(html);
  if (!Number.isInteger(slideIndex) || slideIndex < 1 || slideIndex > deck.slides.length) {
    throw new Error(
      `幻灯片页码 ${slideIndex} 超出范围（共 ${deck.slides.length} 页，页码从 1 开始）`
    );
  }

  const target = deck.slides[slideIndex - 1];
  deck.slides[slideIndex - 1] = {
    title: patch.title !== undefined ? patch.title : target.title,
    notes: patch.notes !== undefined ? patch.notes : target.notes,
    archetype: patch.archetype !== undefined ? patch.archetype : target.archetype,
    inverse: patch.inverse !== undefined ? patch.inverse : target.inverse,
    html: sanitizeSlideHtml(patch.html !== undefined ? patch.html : target.html),
  };

  return buildSlidesHtmlDocument(deck);
}

export function switchSlidesHtmlTheme(
  html: string,
  theme: SlideThemeId
): string {
  const deck = parseSlidesHtmlDocument(html);
  return buildSlidesHtmlDocument({
    ...deck,
    theme: normalizeSlideThemeId(theme),
  });
}

/**
 * 在指定页之后插入新幻灯片（afterSlideIndex 为 0 时插入到首页之前，越界时钳位到末尾）
 */
export function insertSlideInHtmlDocument(
  html: string,
  afterSlideIndex: number,
  slide: SlidePageSpec
): string {
  const deck = parseSlidesHtmlDocument(html);
  const clampedAfter = Math.max(0, Math.min(deck.slides.length, Math.floor(afterSlideIndex)));
  const cleanSlide: SlidePageSpec = {
    title: slide.title?.trim() || `第 ${clampedAfter + 1} 页`,
    notes: slide.notes,
    ...(slide.archetype?.trim() ? { archetype: slide.archetype.trim() } : {}),
    ...(slide.inverse ? { inverse: true } : {}),
    html: sanitizeSlideHtml(extractInnerSlideMarkup(slide.html || "")),
  };
  const nextSlides = [...deck.slides];
  nextSlides.splice(clampedAfter, 0, cleanSlide);
  return buildSlidesHtmlDocument({
    ...deck,
    slides: nextSlides,
  });
}

/**
 * 删除指定页（1-based），至少保留 1 页避免破坏文档结构
 */
export function deleteSlideInHtmlDocument(
  html: string,
  slideIndex: number
): string {
  const deck = parseSlidesHtmlDocument(html);
  if (deck.slides.length <= 1) {
    throw new Error("演示文稿至少保留 1 页幻灯片，无法删除最后一页");
  }
  if (!Number.isInteger(slideIndex) || slideIndex < 1 || slideIndex > deck.slides.length) {
    throw new Error(
      `幻灯片页码 ${slideIndex} 超出范围（共 ${deck.slides.length} 页，页码从 1 开始）`
    );
  }
  const nextSlides = deck.slides.filter((_, idx) => idx !== slideIndex - 1);
  return buildSlidesHtmlDocument({
    ...deck,
    slides: nextSlides,
  });
}

/**
 * 调整幻灯片顺序（1-based，将 fromIndex 移动到 toIndex）
 */
export function moveSlideInHtmlDocument(
  html: string,
  fromIndex: number,
  toIndex: number
): string {
  const deck = parseSlidesHtmlDocument(html);
  const count = deck.slides.length;
  if (
    !Number.isInteger(fromIndex) ||
    !Number.isInteger(toIndex) ||
    fromIndex < 1 ||
    fromIndex > count ||
    toIndex < 1 ||
    toIndex > count
  ) {
    throw new Error(`页码范围无效（共 ${count} 页，页码从 1 开始）`);
  }
  if (fromIndex === toIndex) return buildSlidesHtmlDocument(deck);
  const nextSlides = [...deck.slides];
  const [moved] = nextSlides.splice(fromIndex - 1, 1);
  nextSlides.splice(toIndex - 1, 0, moved);
  return buildSlidesHtmlDocument({
    ...deck,
    slides: nextSlides,
  });
}

/**
 * 切换指定页的反色剧场画布状态（1-based）
 */
export function toggleSlideInverseInHtmlDocument(
  html: string,
  slideIndex: number
): string {
  const deck = parseSlidesHtmlDocument(html);
  if (!Number.isInteger(slideIndex) || slideIndex < 1 || slideIndex > deck.slides.length) {
    throw new Error(
      `幻灯片页码 ${slideIndex} 超出范围（共 ${deck.slides.length} 页，页码从 1 开始）`
    );
  }
  const target = deck.slides[slideIndex - 1];
  return updateSlideInHtmlDocument(html, slideIndex, {
    inverse: !target.inverse,
  });
}

/**
 * 生成零外部依赖、支持离线双击打开的独立高定演播 HTML 文件：
 * 内置 16:9 精密自适应缩放、键盘翻页、5 套高定主题一键实时切换、演讲者备注抽屉与全屏放映。
 */
export function buildStandalonePresentationHtml(html: string): string {
  const deck = parseSlidesHtmlDocument(html);
  if (deck.slides.length === 0) {
    throw new Error("幻灯片为空，无法导出独立演播 HTML");
  }

  const initialTheme = normalizeSlideThemeId(deck.theme);
  const deckTitle = deck.title?.trim() || "未命名演示文稿";

  // 打包全部 5 套高定主题样式，支持离线演播器一键实时无损换肤
  const allThemesCss = SLIDE_THEMES.map((t) =>
    stripClosingStyleTag(
      getSlideThemeStyles(t.id).replace(
        /\.mizurisu-slide-scope\b/g,
        `.mizurisu-slide-scope[data-theme="${t.id}"]`
      )
    )
  ).join("\n\n");

  const customCss = stripClosingStyleTag(sanitizeSlideCss((deck.customCss || "").trim()));
  const themesJson = JSON.stringify(
    SLIDE_THEMES.map((t) => ({
      id: t.id,
      name: t.name,
      isDark: t.isDark,
      accentHex: t.accentHex,
    }))
  ).replace(/<\//g, "<\\/");

  const slidesMarkup = deck.slides
    .map((slide, idx) => {
      const slideNum = idx + 1;
      const slideTitle = slide.title?.trim() || `第 ${slideNum} 页`;
      const slideClass = slide.inverse ? "slide slide-inverse" : "slide";
      const activeCls = idx === 0 ? " is-active" : "";
      const archetypeAttr = slide.archetype?.trim()
        ? ` data-archetype="${escapeHtmlAttr(slide.archetype.trim())}"`
        : "";
      const notesAttr = ` data-notes="${escapeHtmlAttr(slide.notes || "")}"`;
      const inner = sanitizeSlideHtml(extractInnerSlideMarkup(slide.html || ""));
      return [
        `        <section class="${slideClass}${activeCls}" data-slide-index="${slideNum}" data-title="${escapeHtmlAttr(slideTitle)}"${archetypeAttr}${notesAttr}>`,
        inner,
        `        </section>`,
      ].join("\n");
    })
    .join("\n\n");

  return `<!DOCTYPE html>
<html lang="zh-CN" data-theme="${initialTheme}">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${escapeHtmlText(deckTitle)} · Mizurisu 演播稿</title>
  <style data-mizurisu-player>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 0;
      width: 100%;
      height: 100%;
      overflow: hidden;
      font-family: "Inter", "SF Pro Text", "PingFang SC", "Microsoft YaHei UI", system-ui, sans-serif;
      -webkit-font-smoothing: antialiased;
    }
    body[data-shell-dark="true"] {
      background-color: #07080a;
      color: #edeae4;
      --bar-bg: rgba(20, 21, 25, 0.92);
      --bar-border: rgba(255, 255, 255, 0.12);
      --bar-muted: #93959e;
      --btn-bg: rgba(255, 255, 255, 0.06);
      --btn-hover: rgba(255, 255, 255, 0.12);
    }
    body[data-shell-dark="false"] {
      background-color: #e9e4da;
      color: #191816;
      --bar-bg: rgba(249, 247, 242, 0.94);
      --bar-border: rgba(22, 21, 19, 0.14);
      --bar-muted: #6c675e;
      --btn-bg: rgba(22, 21, 19, 0.05);
      --btn-hover: rgba(22, 21, 19, 0.1);
    }
    #player-root {
      width: 100vw;
      height: 100vh;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      padding: 20px 24px 66px 24px;
      position: relative;
      user-select: none;
    }
    #stage-frame {
      position: relative;
      border-radius: 6px;
      overflow: hidden;
      box-shadow: 0 18px 56px rgba(0, 0, 0, 0.28);
      border: 1px solid var(--bar-border);
    }
    #stage-scaler {
      position: absolute;
      top: 0;
      left: 0;
      width: 1280px;
      height: 720px;
      transform-origin: top left;
      overflow: hidden;
    }
    #stage-scaler .slide {
      position: absolute;
      inset: 0;
      display: none;
    }
    #stage-scaler .slide.is-active {
      display: flex;
    }
    #notes-panel {
      position: absolute;
      left: 16px;
      right: 16px;
      bottom: 14px;
      z-index: 30;
      background: var(--bar-bg);
      border: 1px solid var(--bar-border);
      border-radius: 6px;
      padding: 12px 16px;
      display: none;
      max-height: 36%;
      overflow-y: auto;
      user-select: text;
    }
    #notes-panel.is-open { display: block; }
    #notes-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      margin-bottom: 6px;
      font-size: 11px;
      letter-spacing: 0.08em;
      font-family: "JetBrains Mono", "Consolas", monospace;
      color: var(--bar-muted);
    }
    #notes-body {
      margin: 0;
      font-size: 13px;
      line-height: 1.65;
      white-space: pre-wrap;
    }
    #player-bar {
      position: fixed;
      left: 24px;
      right: 24px;
      bottom: 14px;
      height: 40px;
      padding: 0 12px;
      border-radius: 6px;
      background: var(--bar-bg);
      border: 1px solid var(--bar-border);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      font-size: 12px;
    }
    .bar-group {
      display: flex;
      align-items: center;
      gap: 6px;
      min-width: 0;
    }
    .p-btn {
      height: 26px;
      padding: 0 9px;
      border-radius: 4px;
      border: 1px solid var(--bar-border);
      background: var(--btn-bg);
      color: inherit;
      font-size: 12px;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      white-space: nowrap;
    }
    .p-btn:hover { background: var(--btn-hover); }
    .p-btn:disabled { opacity: 0.35; cursor: not-allowed; }
    .p-mono {
      font-family: "JetBrains Mono", "SF Mono", "Consolas", monospace;
      font-variant-numeric: tabular-nums;
      color: var(--bar-muted);
    }
    #ticks {
      display: flex;
      align-items: center;
      gap: 4px;
      margin-left: 4px;
    }
    .tick {
      width: 14px;
      height: 4px;
      border-radius: 2px;
      border: 0;
      padding: 0;
      cursor: pointer;
      background: currentColor;
      opacity: 0.22;
      transition: width 150ms ease, opacity 150ms ease;
    }
    .tick.is-current {
      width: 24px;
      opacity: 0.92;
    }
    #meta-title {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      max-width: 38vw;
      font-size: 12px;
      color: var(--bar-muted);
    }
    @media (max-width: 720px) {
      #ticks, #meta-title { display: none; }
    }
  </style>
  <style data-mizurisu-themes>
${allThemesCss}
  </style>
  <style data-mizurisu-custom>
${customCss}
  </style>
</head>
<body data-shell-dark="${SLIDE_THEMES.find((t) => t.id === initialTheme)?.isDark ? "true" : "false"}">
  <div id="player-root">
    <div id="stage-frame">
      <div id="stage-scaler" class="mizurisu-slide-scope" data-theme="${initialTheme}">
${slidesMarkup}
      </div>
      <div id="notes-panel" role="dialog" aria-label="演讲者备注">
        <div id="notes-head">
          <span id="notes-title">SPEAKER NOTES</span>
          <button id="btn-notes-close" type="button" class="p-btn" style="height: 20px; padding: 0 6px; font-size: 11px;">关闭</button>
        </div>
        <p id="notes-body"></p>
      </div>
    </div>

    <div id="player-bar">
      <div class="bar-group">
        <button id="btn-prev" type="button" class="p-btn" aria-label="上一页" title="上一页 (←)">←</button>
        <button id="btn-next" type="button" class="p-btn" aria-label="下一页" title="下一页 (→)">→</button>
        <span id="page-num" class="p-mono" style="padding: 0 4px;">01 / ${String(deck.slides.length).padStart(2, "0")}</span>
        <div id="ticks" aria-label="页码刻度"></div>
      </div>

      <div id="meta-title" class="p-mono"></div>

      <div class="bar-group">
        <button id="btn-theme" type="button" class="p-btn" title="切换高定主题 (T)">主题</button>
        <button id="btn-notes" type="button" class="p-btn" title="开关演讲者备注 (N)">备注</button>
        <button id="btn-fs" type="button" class="p-btn" title="全屏放映 (F)">全屏</button>
      </div>
    </div>
  </div>

  <script>
    (function () {
      var themes = ${themesJson};
      var root = document.getElementById("player-root");
      var frame = document.getElementById("stage-frame");
      var scaler = document.getElementById("stage-scaler");
      var slides = Array.prototype.slice.call(scaler.querySelectorAll("section.slide"));
      var total = slides.length;
      var current = 0;
      var themeIdx = Math.max(0, themes.findIndex(function (t) { return t.id === scaler.getAttribute("data-theme"); }));
      var notesOpen = false;

      var btnPrev = document.getElementById("btn-prev");
      var btnNext = document.getElementById("btn-next");
      var btnTheme = document.getElementById("btn-theme");
      var btnNotes = document.getElementById("btn-notes");
      var btnNotesClose = document.getElementById("btn-notes-close");
      var btnFs = document.getElementById("btn-fs");
      var pageNum = document.getElementById("page-num");
      var metaTitle = document.getElementById("meta-title");
      var ticksEl = document.getElementById("ticks");
      var notesPanel = document.getElementById("notes-panel");
      var notesTitle = document.getElementById("notes-title");
      var notesBody = document.getElementById("notes-body");

      var ticks = slides.map(function (_, idx) {
        var b = document.createElement("button");
        b.type = "button";
        b.className = "tick";
        b.setAttribute("aria-label", "第 " + (idx + 1) + " 页");
        b.addEventListener("click", function () { goTo(idx); });
        ticksEl.appendChild(b);
        return b;
      });

      function layoutStage() {
        var availW = Math.max(320, window.innerWidth - 48);
        var availH = Math.max(200, window.innerHeight - 92);
        var scale = Math.min(availW / 1280, availH / 720);
        frame.style.width = Math.round(1280 * scale) + "px";
        frame.style.height = Math.round(720 * scale) + "px";
        scaler.style.transform = "scale(" + scale + ")";
      }

      function applyTheme() {
        var meta = themes[themeIdx] || themes[0];
        scaler.setAttribute("data-theme", meta.id);
        document.documentElement.setAttribute("data-theme", meta.id);
        document.body.setAttribute("data-shell-dark", meta.isDark ? "true" : "false");
        btnTheme.textContent = meta.name;
      }

      function render() {
        slides.forEach(function (el, idx) {
          el.classList.toggle("is-active", idx === current);
        });
        ticks.forEach(function (t, idx) {
          t.classList.toggle("is-current", idx === current);
        });
        var s = slides[current];
        var num = String(current + 1).padStart(2, "0");
        var all = String(total).padStart(2, "0");
        var arch = s.getAttribute("data-archetype") || "";
        var title = s.getAttribute("data-title") || "";
        var note = s.getAttribute("data-notes") || "本页暂无演讲者备注";
        pageNum.textContent = num + " / " + all;
        metaTitle.textContent = arch ? (num + " · " + arch + " · " + title) : (num + " · " + title);
        notesTitle.textContent = "P" + num + (arch ? " · " + arch : "") + " · 演讲者备注";
        notesBody.textContent = note;
        btnPrev.disabled = current === 0;
        btnNext.disabled = current === total - 1;
      }

      function goTo(idx) {
        var next = Math.max(0, Math.min(total - 1, idx));
        if (next !== current) {
          current = next;
          render();
        }
      }

      function toggleNotes(force) {
        notesOpen = typeof force === "boolean" ? force : !notesOpen;
        notesPanel.classList.toggle("is-open", notesOpen);
      }

      function cycleTheme() {
        themeIdx = (themeIdx + 1) % themes.length;
        applyTheme();
      }

      function toggleFullscreen() {
        try {
          if (!document.fullscreenElement && root.requestFullscreen) {
            root.requestFullscreen().catch(function () {});
          } else if (document.fullscreenElement && document.exitFullscreen) {
            document.exitFullscreen().catch(function () {});
          }
        } catch (e) {}
      }

      btnPrev.addEventListener("click", function () { goTo(current - 1); });
      btnNext.addEventListener("click", function () { goTo(current + 1); });
      btnTheme.addEventListener("click", cycleTheme);
      btnNotes.addEventListener("click", function () { toggleNotes(); });
      btnNotesClose.addEventListener("click", function () { toggleNotes(false); });
      btnFs.addEventListener("click", toggleFullscreen);

      window.addEventListener("keydown", function (e) {
        if (e.metaKey || e.ctrlKey || e.altKey) return;
        if (e.key === "ArrowRight" || e.key === "PageDown" || e.key === " ") {
          e.preventDefault(); goTo(current + 1);
        } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
          e.preventDefault(); goTo(current - 1);
        } else if (e.key === "Home") {
          e.preventDefault(); goTo(0);
        } else if (e.key === "End") {
          e.preventDefault(); goTo(total - 1);
        } else if (e.key === "t" || e.key === "T") {
          e.preventDefault(); cycleTheme();
        } else if (e.key === "n" || e.key === "N") {
          e.preventDefault(); toggleNotes();
        } else if (e.key === "f" || e.key === "F") {
          e.preventDefault(); toggleFullscreen();
        } else if (e.key === "Escape" && notesOpen) {
          toggleNotes(false);
        }
      });

      window.addEventListener("resize", layoutStage);
      document.addEventListener("fullscreenchange", function () { setTimeout(layoutStage, 40); });
      applyTheme();
      render();
      layoutStage();
    })();
  </script>
</body>
</html>`;
}

interface CssBlacklistRule {
  code: string;
  pattern: RegExp;
  message: string;
}

const CSS_BLACKLIST_RULES: CssBlacklistRule[] = [
  {
    code: "CSS_FORBIDDEN_BACKDROP_FILTER",
    pattern: /backdrop-filter\b/i,
    message:
      "检测到禁止的 CSS 属性 backdrop-filter（幻灯片导出引擎不支持毛玻璃滤镜，请改用纯色或 rgba 半透明背景）",
  },
  {
    code: "CSS_FORBIDDEN_RADIAL_GRADIENT",
    pattern: /radial-gradient\s*\(/i,
    message:
      "检测到禁止的 radial-gradient（幻灯片导出引擎仅支持 linear-gradient 与矢量 SVG）",
  },
  {
    code: "CSS_FORBIDDEN_CONIC_GRADIENT",
    pattern: /conic-gradient\s*\(/i,
    message:
      "检测到禁止的 conic-gradient（请改用 linear-gradient 或内联矢量 SVG 圆环图）",
  },
  {
    code: "CSS_FORBIDDEN_TRANSFORM",
    pattern: /(?:translate(?:3d|X|Y|Z)?|scale(?:3d|X|Y|Z)?|skew(?:X|Y)?)\s*\(/i,
    message:
      "检测到禁止的 CSS transform（translate/scale/skew 会导致 PPTX 坐标提取错位，请改用 flex/grid 与 px 布局）",
  },
  {
    code: "CSS_FORBIDDEN_VIEWPORT_UNIT",
    pattern: /(?:^|[:\s,(])-?\d+(?:\.\d+)?v[hw]\b/i,
    message:
      "检测到禁止的视口单位 vh/vw（请使用基于 1280×720 画布的 px 或 % 尺寸）",
  },
  {
    code: "CSS_FORBIDDEN_KEYFRAMES",
    pattern: /@(?:-webkit-|-moz-)?keyframes\b/i,
    message:
      "检测到禁止的 @keyframes 动画规则（幻灯片静态渲染与 PPTX 导出不支持关键帧动画）",
  },
];

function scanCssChunk(
  cssText: string,
  slideIndex: number,
  issues: SlideValidationIssue[],
  seenKeys: Set<string>
): void {
  const stripped = cssText.replace(/\/\*[\s\S]*?\*\//g, "");
  if (!stripped.trim()) return;

  for (const rule of CSS_BLACKLIST_RULES) {
    if (rule.pattern.test(stripped)) {
      const dedupeKey = `${slideIndex}::${rule.code}`;
      if (!seenKeys.has(dedupeKey)) {
        seenKeys.add(dedupeKey);
        issues.push({
          slideIndex,
          severity: "error",
          code: rule.code,
          message:
            slideIndex === 0
              ? `全局样式：${rule.message}`
              : `第 ${slideIndex} 页：${rule.message}`,
        });
      }
    }
  }
}

function scanHtmlStaticCssBlacklist(
  html: string,
  deck: SlideDeckSpec,
  issues: SlideValidationIssue[]
): void {
  const seenKeys = new Set<string>();

  // 1. 扫描所有文档级与自定义 <style> 块（剔除每页内部的 <style>，后者归属对应页码）
  const styleBlockRe = /<style\b[^>]*>([\s\S]*?)<\/style>/gi;
  const slideBlocks = extractBalancedSectionBlocks(html);
  const perSlideStyleSet = new Set<string>();

  slideBlocks.forEach((blk, idx) => {
    const slideNumber = idx + 1;
    let innerMatch: RegExpExecArray | null;
    const innerStyleRe = /<style\b[^>]*>([\s\S]*?)<\/style>/gi;
    while ((innerMatch = innerStyleRe.exec(blk.innerHtml)) !== null) {
      perSlideStyleSet.add(innerMatch[1]);
      scanCssChunk(innerMatch[1], slideNumber, issues, seenKeys);
    }

    const sectionInlineStyle = readTagAttr(blk.openTag, "style");
    if (sectionInlineStyle) {
      scanCssChunk(sectionInlineStyle, slideNumber, issues, seenKeys);
    }
  });

  let styleMatch: RegExpExecArray | null;
  while ((styleMatch = styleBlockRe.exec(html)) !== null) {
    if (!perSlideStyleSet.has(styleMatch[1])) {
      scanCssChunk(styleMatch[1], 0, issues, seenKeys);
    }
  }

  // 2. 扫描每页内部元素的 inline style="..." 属性（不误伤正文文本中的英文单词）
  deck.slides.forEach((slide, idx) => {
    const slideNumber = idx + 1;
    const inlineStyleRe = /\bstyle\s*=\s*(?:"([^"]*)"|'([^']*)')/gi;
    let attrMatch: RegExpExecArray | null;
    while ((attrMatch = inlineStyleRe.exec(slide.html)) !== null) {
      const styleVal = decodeHtmlEntities(attrMatch[1] ?? attrMatch[2] ?? "");
      scanCssChunk(styleVal, slideNumber, issues, seenKeys);
    }
  });
}

function createOffscreenSlideHost(
  deck: SlideDeckSpec,
  mode: "validate" | "export"
): { host: HTMLDivElement; slideEls: HTMLElement[] } {
  const host = document.createElement("div");
  host.className = "mizurisu-slide-scope";
  host.setAttribute("data-theme", deck.theme);
  host.setAttribute("aria-hidden", "true");
  host.style.position = "fixed";
  host.style.left = "-99999px";
  host.style.top = "0";
  host.style.width = "1280px";
  host.style.pointerEvents = "none";
  host.style.zIndex = "-9999";

  // 注意：dom-to-pptx 会跳过 visibility === "hidden" 或 opacity === 0 的节点，
  // 因此导出模式保持 visible + opacity: 1（位于屏幕外 -99999px 不产生视觉闪烁）。
  if (mode === "validate") {
    host.style.visibility = "hidden";
    host.style.opacity = "0";
  } else {
    host.style.visibility = "visible";
    host.style.opacity = "1";
  }

  const styleEl = document.createElement("style");
  styleEl.textContent =
    getSlideThemeStyles(deck.theme) +
    (deck.customCss ? `\n${sanitizeSlideCss(deck.customCss)}` : "");
  host.appendChild(styleEl);

  const slideEls: HTMLElement[] = deck.slides.map((slide, idx) => {
    const section = document.createElement("section");
    section.className = slide.inverse ? "slide slide-inverse" : "slide";
    section.setAttribute("data-slide-index", String(idx + 1));
    section.setAttribute("data-title", slide.title);
    if (slide.archetype?.trim()) {
      section.setAttribute("data-archetype", slide.archetype.trim());
    }
    if (slide.inverse) {
      section.setAttribute("data-inverse", "true");
    }
    if (slide.notes) {
      section.setAttribute("data-notes", slide.notes);
    }
    section.style.width = "1280px";
    section.style.height = "720px";
    section.style.position = "relative";
    section.style.overflow = "hidden";
    section.innerHTML = sanitizeSlideHtmlForDom(slide.html);
    host.appendChild(section);
    return section;
  });

  return { host, slideEls };
}

/**
 * 统计单页剥离样式与矢量图之后的可见文本量（中文字符数 + 英文词数）
 */
function countSlideWords(slideHtml: string): number {
  const plain = decodeHtmlEntities(
    slideHtml
      .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, " ")
      .replace(/<svg\b[^>]*>[\s\S]*?<\/svg>/gi, " ")
      .replace(/<!--[\s\S]*?-->/g, " ")
      .replace(/<[^>]+>/g, " ")
  );
  const cjkMatches = plain.match(/[\u4e00-\u9fff]/g);
  const enWords = plain
    .replace(/[\u4e00-\u9fff]/g, " ")
    .match(/[A-Za-z0-9][A-Za-z0-9_.-]*/g);
  return (cjkMatches?.length ?? 0) + (enWords?.length ?? 0);
}

/**
 * 统计单页内含有的圆角/卡片容器数量（bento-card / kpi-card / cover-meta-card / timeline-step / action-item）
 */
function countSlideCardContainers(slideHtml: string): number {
  const cardTagRe =
    /<[a-z]+\b[^>]*\bclass\s*=\s*(?:"[^"]*\b(?:bento-card|kpi-card|cover-meta-card|timeline-step|action-item)\b[^"]*"|'[^']*\b(?:bento-card|kpi-card|cover-meta-card|timeline-step|action-item)\b[^']*')[^>]*>/gi;
  return slideHtml.match(cardTagRe)?.length ?? 0;
}

function scanAntiSlopHeuristics(
  deck: SlideDeckSpec,
  issues: SlideValidationIssue[]
): void {
  deck.slides.forEach((slide, idx) => {
    const slideNumber = idx + 1;
    const slideTitle = slide.title || `第 ${slideNumber} 页`;

    if (idx > 0) {
      const prevArch = deck.slides[idx - 1]?.archetype?.trim();
      const currArch = slide.archetype?.trim();
      if (prevArch && currArch && prevArch === currArch) {
        issues.push({
          slideIndex: slideNumber,
          severity: "warning",
          code: "SLIDE_CONSECUTIVE_ARCHETYPE",
          message: `第 ${slideNumber} 页「${slideTitle}」与上一页使用了相同的版式原型 (${currArch})，建议交替不同视觉结构以保持阅读节奏。`,
        });
      }
    }

    const cardCount = countSlideCardContainers(slide.html || "");
    if (cardCount >= 5) {
      issues.push({
        slideIndex: slideNumber,
        severity: "warning",
        code: "SLIDE_CARD_OVERUSE",
        message: `第 ${slideNumber} 页「${slideTitle}」堆砌了 ${cardCount} 个卡片容器，容易产生“卡片盒子综合征”；建议改用无框指标带 (.metric-strip)、瑞士矩阵 (.editorial-matrix) 或地平线路线图 (.horizon-timeline)。`,
      });
    }

    const wordCount = countSlideWords(slide.html || "");
    if (wordCount > 220) {
      issues.push({
        slideIndex: slideNumber,
        severity: "warning",
        code: "SLIDE_TEXT_OVERLOAD",
        message: `第 ${slideNumber} 页「${slideTitle}」可见字数约 ${wordCount}（超过 220 上限），建议精简屏幕要点并将详细论证下沉至 notes 演讲者备注。`,
      });
    }
  });
}

export function validateSlidesHtml(html: string): SlideValidationReport {
  const deck = parseSlidesHtmlDocument(html);
  const issues: SlideValidationIssue[] = [];

  if (deck.slides.length === 0) {
    issues.push({
      slideIndex: 1,
      severity: "error",
      code: "EMPTY_DECK",
      message: "未解析到任何幻灯片页面（缺少 <section class=\"slide\"> 元素）",
    });
    return { ok: false, slideCount: 0, issues };
  }

  // 1. 静态 CSS 黑名单扫描
  scanHtmlStaticCssBlacklist(html, deck, issues);

  // 2. 反 AI Slop 审美提示扫描（warning 级，不阻塞正常导出）
  scanAntiSlopHeuristics(deck, issues);

  // 2. 浏览器环境下无 transform 离屏 1280×720 溢出体检
  if (typeof document !== "undefined" && document.body) {
    const { host, slideEls } = createOffscreenSlideHost(deck, "validate");
    document.body.appendChild(host);
    try {
      slideEls.forEach((slideEl, idx) => {
        const slideIndex = idx + 1;
        const slideTitle = deck.slides[idx]?.title || `第 ${slideIndex} 页`;
        const scrollHeight = slideEl.scrollHeight;
        const scrollWidth = slideEl.scrollWidth;

        let reportedVertical = false;
        let reportedHorizontal = false;

        if (scrollHeight > 724) {
          reportedVertical = true;
          const excessY = Math.ceil(scrollHeight - 720);
          issues.push({
            slideIndex,
            severity: "error",
            code: "SLIDE_OVERFLOW_Y",
            message: `第 ${slideIndex} 页「${slideTitle}」纵向内容溢出 ${excessY}px（当前 ${Math.ceil(scrollHeight)}px > 720px），建议将本页文案精简至 60 字以内、减小卡片内边距或使用 slides_update_slide 拆分页面。`,
          });
        }

        if (scrollWidth > 1284) {
          reportedHorizontal = true;
          const excessX = Math.ceil(scrollWidth - 1280);
          issues.push({
            slideIndex,
            severity: "error",
            code: "SLIDE_OVERFLOW_X",
            message: `第 ${slideIndex} 页「${slideTitle}」横向内容溢出 ${excessX}px（当前 ${Math.ceil(scrollWidth)}px > 1280px），建议缩短长标签/表格列宽或调整栅格列数。`,
          });
        }

        const slideRect = slideEl.getBoundingClientRect();
        if (slideRect.width > 0 && slideRect.height > 0) {
          for (const child of Array.from(slideEl.children)) {
            const childRect = child.getBoundingClientRect();
            if (childRect.width === 0 && childRect.height === 0) continue;

            const leftExcess = Math.ceil(slideRect.left - 4 - childRect.left);
            const topExcess = Math.ceil(slideRect.top - 4 - childRect.top);
            const rightExcess = Math.ceil(childRect.right - (slideRect.right + 4));
            const bottomExcess = Math.ceil(childRect.bottom - (slideRect.bottom + 4));

            const uncapturedY =
              topExcess > 0 || (!reportedVertical && bottomExcess > 0);
            const uncapturedX =
              leftExcess > 0 || (!reportedHorizontal && rightExcess > 0);

            if (uncapturedY || uncapturedX) {
              const maxExcess = Math.max(
                leftExcess,
                topExcess,
                rightExcess,
                bottomExcess
              );
              issues.push({
                slideIndex,
                severity: "error",
                code: "SLIDE_CHILD_OUT_OF_BOUNDS",
                message: `第 ${slideIndex} 页「${slideTitle}」子元素越出 1280×720 边界 ${maxExcess}px，请检查绝对定位或网格高度并精简内容。`,
              });
              break;
            }
          }
        }
      });
    } finally {
      host.remove();
    }
  }

  return {
    ok: issues.every((issue) => issue.severity !== "error"),
    slideCount: deck.slides.length,
    issues,
  };
}

async function blobToUint8Array(blob: Blob): Promise<Uint8Array> {
  if (typeof blob.arrayBuffer === "function") {
    const buf = await blob.arrayBuffer();
    return new Uint8Array(buf);
  }
  const buf = await new Response(blob).arrayBuffer();
  return new Uint8Array(buf);
}

/**
 * 将依赖主题 CSS 类的 SVG 子节点计算样式固化为显式属性，避免导出 PPTX 脱离样式表后退化为纯黑图形
 */
export function inlineSvgComputedColors(root: HTMLElement): void {
  if (typeof window === "undefined" || typeof window.getComputedStyle !== "function") {
    return;
  }

  const svgNodes = root.querySelectorAll<SVGElement>(
    "svg path, svg rect, svg circle, svg ellipse, svg line, svg polyline, svg polygon, svg text, svg tspan"
  );

  for (const node of Array.from(svgNodes)) {
    const cs = window.getComputedStyle(node);
    const tag = node.tagName.toLowerCase();
    const rawFill = node.getAttribute("fill")?.trim().toLowerCase();
    const rawStroke = node.getAttribute("stroke")?.trim().toLowerCase();

    if (tag !== "line" && rawFill !== "none") {
      const fillVal = cs.fill?.trim();
      if (fillVal && fillVal !== "none" && fillVal !== "transparent" && fillVal !== "rgba(0, 0, 0, 0)") {
        node.setAttribute("fill", fillVal);
      }
    }

    if (rawStroke !== "none") {
      const strokeVal = cs.stroke?.trim();
      if (
        strokeVal &&
        strokeVal !== "none" &&
        strokeVal !== "transparent" &&
        strokeVal !== "rgba(0, 0, 0, 0)"
      ) {
        node.setAttribute("stroke", strokeVal);
        const sw = cs.strokeWidth?.trim();
        if (sw && sw !== "0px" && !node.hasAttribute("stroke-width")) {
          node.setAttribute("stroke-width", sw);
        }
      }
    }

    const op = cs.opacity?.trim();
    if (op && op !== "1" && !node.hasAttribute("opacity")) {
      node.setAttribute("opacity", op);
    }

    if (tag === "text" || tag === "tspan") {
      if (cs.fontFamily) node.setAttribute("font-family", cs.fontFamily);
      if (cs.fontSize) node.setAttribute("font-size", cs.fontSize);
      if (cs.fontWeight) node.setAttribute("font-weight", cs.fontWeight);
    }
  }
}

export async function exportHtmlSlidesToPptxBytes(
  html: string,
  filename?: string
): Promise<Uint8Array> {
  if (typeof document === "undefined" || !document.body) {
    throw new Error("exportHtmlSlidesToPptxBytes 需要在浏览器 DOM 环境中执行");
  }

  const deck = parseSlidesHtmlDocument(html);
  if (deck.slides.length === 0) {
    throw new Error("幻灯片为空，无法导出 PPTX");
  }

  const { host, slideEls } = createOffscreenSlideHost(deck, "export");
  document.body.appendChild(host);

  try {
    inlineSvgComputedColors(host);
    const targetName =
      filename ||
      `${(deck.title || "presentation").replace(/[\\/:*?"<>|]/g, "_")}.pptx`;
    const blob = await exportToPptx(slideEls, {
      skipDownload: true,
      width: 13.333,
      height: 7.5,
      fileName: targetName,
    });
    const rawBytes = await blobToUint8Array(blob);
    return await injectNotesIntoPptxBytes(
      rawBytes,
      deck.slides.map((s) => s.notes)
    );
  } finally {
    host.remove();
  }
}

export function createStarterDemoSlidesHtml(): string {
  const spec: SlideDeckSpec = {
    title: "示例_产品季度汇报",
    theme: "swiss-editorial",
    slides: [
      {
        title: "2026 Q2 经营复盘与 Q3 战略演进",
        archetype: "cover-editorial",
        notes:
          "开场定调：围绕示例_季度销售数据.xlsx 的真实经营指标，本汇报采用高克制出版级版式展示 Q2 跃迁与 Q3 战区布局。",
        html: `
<div class="cover-editorial">
  <div class="cover-editorial-grid">
    <div class="cover-editorial-main">
      <div class="slide-kicker" style="margin-bottom: 36px;">ISSUE 02 &nbsp;&middot;&nbsp; EXECUTIVE BRIEFING &nbsp;&middot;&nbsp; 2026</div>
      <h1 class="slide-h1" style="margin-bottom: 24px;">本地智能办公平台<br />Q2 经营复盘与演进</h1>
      <div class="font-code" style="font-size: 13px; letter-spacing: 0.12em; color: var(--slide-accent); margin-bottom: 34px;">
        ARCHITECTURAL CLARITY &middot; DATA SOURCE: 示例_季度销售数据.XLSX
      </div>
      <p class="slide-lead" style="max-width: 480px; margin-top: 0;">
        依托本地计算沙箱与多模型中转网关，半年度累计营收突破 ¥1,845 万，四大战区全线保持两位数同比增速。
      </p>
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

        <text x="56" y="76" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.4" class="svg-subtle">H1 REVENUE ¥1,845W</text>
        <text x="122" y="144" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.4" class="svg-subtle">+24.0% YOY AVERAGE</text>
        <text x="56" y="354" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.4" class="svg-muted">90 / 10 VISUAL DISCIPLINE</text>

        <line x1="44" y1="215" x2="330" y2="54" class="svg-rule" stroke-width="0.75" />
        <rect x="308" y="314" width="88" height="124" class="svg-accent" />
        <line x1="296" y1="314" x2="320" y2="314" class="svg-rule-strong" stroke-width="1" />
        <line x1="308" y1="302" x2="308" y2="326" class="svg-rule-strong" stroke-width="1" />
        <text x="318" y="424" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.2" class="svg-inverse-ink">FOCUS Q2</text>
      </svg>
    </div>
  </div>

  <div class="cover-editorial-meta">
    <span>MIZURISU AGENT WORKBENCH</span>
    <span>6 ARCHETYPES &middot; ZERO CARD-ITIS</span>
    <span>EDITION 2026 Q2</span>
  </div>
</div>`,
      },
      {
        title: "增长的本质：确定性闭环",
        archetype: "statement-hero",
        notes:
          "断言页故意保留六成以上留白：Q2 增长并非来自堆栈冗余功能，而是把多表核算、办公生成与多模型网关收束成一体。",
        html: `
<div class="running-header-minimal">
  <span>01 &nbsp;&middot;&nbsp; STRATEGIC PREMISE</span>
  <span>DETERMINISTIC WORKBENCH</span>
</div>

<div class="statement-stage">
  <div class="statement-index">01</div>
  <h2 class="statement-quote">
    增长的真正壁垒，<br />
    不在铺满功能的堆砌，<br />
    而在把复杂办公压缩为<span style="color: var(--slide-accent);">确定性闭环</span>。
  </h2>
  <div class="hairline-divider"></div>
  <p class="statement-note">
    本地沙箱口径校验消除数字幻觉，HTML-First 演示引擎将繁琐排版的边际成本趋近于零，让一线团队专注关键决策。
  </p>
  <div class="statement-watermark" aria-hidden="true">01</div>
</div>

<div class="running-footer">
  <span>MIZURISU Q2 OPERATING REVIEW</span>
  <span>02 / 06</span>
</div>`,
      },
      {
        title: "半年度核心经营指标达成",
        archetype: "metric-strip",
        notes:
          "无框指标带展示三个决策级数字：半年 1,845 万总营收、24.0% 平均同比增速，以及华南 API 中转网关 +31.0% 的高毛利引擎。",
        html: `
<div class="running-header">
  <span>02 &nbsp;&middot;&nbsp; PERFORMANCE BENCHMARK</span>
  <span>FY2026 H1 ACTUALS</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 32px;">
  <div>
    <div class="slide-kicker">QUARTERLY TRACTION</div>
    <h2 class="slide-h2">半年度营收突破 ¥1,845 万，Q2 环比提速 21%</h2>
  </div>

  <div class="metric-strip">
    <div class="metric-col">
      <div class="metric-index">01 / H1 REVENUE</div>
      <div class="metric-value">¥1,845<span style="font-size: 28px; margin-left: 4px;">万</span></div>
      <div class="metric-title">半年度累计营收</div>
      <p class="metric-desc">Q1 835 万跃升至 Q2 1,010 万，单季环比增幅达 21.0%。</p>
    </div>

    <div class="metric-col">
      <div class="metric-index is-accent">02 / YOY VELOCITY</div>
      <div class="metric-value is-accent">+24.0%</div>
      <div class="metric-title">四大战区平均同比</div>
      <p class="metric-desc">华东企服筑牢基本盘，华南与西南连续两季领跑增速榜。</p>
    </div>

    <div class="metric-col">
      <div class="metric-index">03 / SECOND CURVE</div>
      <div class="metric-value">+31.0%</div>
      <div class="metric-title">API 中转网关增速</div>
      <p class="metric-desc">半年贡献 ¥478 万高毛利营收，成为规模扩张核心引擎。</p>
    </div>
  </div>

  <div class="insight-line">
    <strong style="color: var(--slide-text);">核心判断：</strong>华东区企业版 SaaS 贡献 38.2% 营收基本盘，Q3 重点向华南与西南高增速战区复制渗透。
  </div>
</div>

<div class="running-footer">
  <span>DATA SOURCE: 示例_季度销售数据.XLSX</span>
  <span>03 / 06</span>
</div>`,
      },
      {
        title: "四大战区 Q2 营收焦点分布",
        archetype: "chart-spotlight",
        notes:
          "麦肯锡灰底单色柱状图：华东区 385 万以主焦点色突出显示，其余战区统一中性灰排布，2 秒读懂 2.4 倍体量梯度。",
        html: `
<div class="running-header">
  <span>03 &nbsp;&middot;&nbsp; REGIONAL EVIDENCE</span>
  <span>Q2 REVENUE BREAKDOWN (RMB 10K)</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 24px;">
  <div>
    <h2 class="slide-h2">华东区单季 385 万稳居压舱石，四大战区呈现 2.4 倍清晰梯度</h2>
  </div>

  <div class="chart-split">
    <div class="chart-narrative">
      <div class="slide-kicker" style="margin-bottom: 12px;">KEY TAKEAWAY</div>
      <p style="font-size: 15px; line-height: 1.72; color: var(--slide-text);">
        华东大区依靠企服年度大单贡献最高绝对营收；与此同时，华南与西南依托多模型网关需求，展现最强季度环比弹性。
      </p>

      <div class="narrative-list">
        <div>
          <div class="narrative-item-title">A. 华东稳态压舱（¥385万）</div>
          <div class="narrative-item-desc">较 Q1 的 320 万增长 20.3%，续费与增购率保持高位。</div>
        </div>
        <div>
          <div class="narrative-item-title">B. 华南/西南快速放量</div>
          <div class="narrative-item-desc">华南 Q2 达 268 万（+27.6% QoQ），西南达 162 万（+29.6% QoQ）。</div>
        </div>
      </div>
    </div>

    <div class="chart-canvas">
      <svg viewBox="0 0 700 370" width="700" height="370" aria-label="四大战区 Q2 营收对比柱状图">
        <!-- 顶部 2.4x 体量跨度折线标注，0 条背景网格线 -->
        <path d="M 105 92 L 105 26 L 595 26 L 595 212" fill="none" class="svg-accent-stroke" stroke-width="1.25" stroke-dasharray="3 3" />
        <circle cx="105" cy="92" r="2.5" class="svg-accent" />
        <circle cx="595" cy="212" r="2.5" class="svg-accent" />
        <rect x="275" y="13" width="150" height="24" class="svg-paper" />
        <text x="350" y="29" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="12" font-weight="600" class="svg-accent">2.4× 区域体量落差</text>

        <!-- 柱 1: 华东区 385 万（唯一高亮焦点色） -->
        <rect class="chart-bar-accent svg-accent" x="65" y="114" width="80" height="206" />
        <text x="105" y="102" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="17" font-weight="600" class="svg-accent">385</text>
        <text x="105" y="348" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="13.5" font-weight="600" class="svg-ink">华东区</text>

        <!-- 柱 2: 华南区 268 万 -->
        <rect class="chart-bar-base svg-bar-muted" x="228" y="177" width="80" height="143" />
        <text x="268" y="165" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="14" class="svg-ink">268</text>
        <text x="268" y="348" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="13.5" class="svg-muted">华南区</text>

        <!-- 柱 3: 华北区 195 万 -->
        <rect class="chart-bar-base svg-bar-muted" x="392" y="216" width="80" height="104" />
        <text x="432" y="204" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="14" class="svg-subtle">195</text>
        <text x="432" y="348" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="13.5" class="svg-muted">华北区</text>

        <!-- 柱 4: 西南区 162 万 -->
        <rect class="chart-bar-base svg-bar-muted" x="555" y="233" width="80" height="87" />
        <text x="595" y="221" text-anchor="middle" font-family="JetBrains Mono, Consolas, monospace" font-size="14" class="svg-subtle">162</text>
        <text x="595" y="348" text-anchor="middle" font-family="Inter, PingFang SC, Microsoft YaHei UI, sans-serif" font-size="13.5" class="svg-muted">西南区</text>

        <!-- 唯一底部基线 -->
        <line x1="20" y1="320" x2="680" y2="320" class="svg-rule-strong" stroke-width="1.2" />
      </svg>
    </div>
  </div>
</div>

<div class="running-footer">
  <span>UNIT: 万元 RMB &middot; VERIFIED BY LOCAL SANDBOX</span>
  <span>04 / 06</span>
</div>`,
      },
      {
        title: "工作流演进：从碎片拼贴到零摩擦闭环",
        archetype: "editorial-split",
        notes:
          "无框瑞士对比矩阵：以明度对比取代彩色卡片对比，直观呈现 Mizurisu Agent v0.2 在计算真实性、就地编辑与演示规范上的代际优势。",
        html: `
<div class="running-header">
  <span>04 &nbsp;&middot;&nbsp; WORKFLOW CONTRAST</span>
  <span>PARADIGM UPGRADE</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 28px;">
  <div>
    <h2 class="slide-h2">四项工程确定性，淘汰传统办公插件的拼贴惯性</h2>
  </div>

  <div class="editorial-matrix">
    <div class="editorial-matrix-head">
      <div style="color: var(--slide-text-muted);">DIMENSION</div>
      <div style="color: var(--slide-text-muted);">LEGACY &middot; 传统碎片流程</div>
      <div style="color: var(--slide-accent);">MIZURISU &middot; 本地高定闭环</div>
    </div>

    <div class="editorial-matrix-row">
      <div style="font-size: 15px; font-weight: 600; color: var(--slide-text);">数据计算</div>
      <div class="matrix-dim">模型直接心算大表，汇总极易口径漂移</div>
      <div class="matrix-pro"><span class="matrix-dot"></span><span>隔离 JS 沙箱多表核算，公式坐标直写</span></div>
    </div>

    <div class="editorial-matrix-row">
      <div style="font-size: 15px; font-weight: 600; color: var(--slide-text);">文档修改</div>
      <div class="matrix-dim">全量覆盖原文件，母版、公章与样式丢失</div>
      <div class="matrix-pro"><span class="matrix-dot"></span><span>OOXML 保格式原地精修，支持快照回滚</span></div>
    </div>

    <div class="editorial-matrix-row">
      <div style="font-size: 15px; font-weight: 600; color: var(--slide-text);">演示视觉</div>
      <div class="matrix-dim">满屏圆角卡片堆砌，跨页同质且易溢出</div>
      <div class="matrix-pro"><span class="matrix-dot"></span><span>出版级无框网格 + 8 类原型自动防溢出</span></div>
    </div>

    <div class="editorial-matrix-row">
      <div style="font-size: 15px; font-weight: 600; color: var(--slide-text);">交付出口</div>
      <div class="matrix-dim">静态图或纯网页导出，临场难以再编辑</div>
      <div class="matrix-pro"><span class="matrix-dot"></span><span>支持双击改字、一键换肤与原生 PPTX</span></div>
    </div>
  </div>
</div>

<div class="running-footer">
  <span>ARCHITECTURE COMPARISON MATRIX</span>
  <span>05 / 06</span>
</div>`,
      },
      {
        title: "Q3 战略收束：克制而精准的交付",
        archetype: "closing-minimal",
        inverse: true,
        notes:
          "反色剧场收尾页：总结 Q3 三项核心落地动作（复制华南网关模型、夯实桌面本地挂载、全自动数据汇报闭环），留白收束。",
        html: `
<div class="closing-stage">
  <div class="closing-top">
    <span>FINALE &nbsp;&middot;&nbsp; Q3 EXECUTION MANDATE</span>
    <span>06 / 06</span>
  </div>

  <div>
    <h2 class="closing-quote">克制而精准的交付，<br />是智能办公的终局形态。</h2>
    <p class="closing-sub">
      Q3 全面聚焦高增速战区放量与端到端本地确定性，让每一组数据都可验证、每一页汇报都具备直接决策张力。
    </p>
  </div>

  <div class="closing-footer">
    <div class="closing-principles">
      <div>
        <div class="closing-principle-label">01 &middot; GROWTH</div>
        <div class="closing-principle-val">复制华南 +31% API 网关模型</div>
      </div>
      <div>
        <div class="closing-principle-label">02 &middot; DESKTOP</div>
        <div class="closing-principle-val">夯实 Tauri 零配置本地挂载</div>
      </div>
      <div>
        <div class="closing-principle-label">03 &middot; WORKFLOW</div>
        <div class="closing-principle-val">Excel → 高定 Slides → PPTX 闭环</div>
      </div>
    </div>

    <div class="closing-stamp" aria-hidden="true"></div>
  </div>
</div>`,
      },
    ],
  };

  return buildSlidesHtmlDocument(spec);
}
