import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { createOfficeTools } from "../agent/tools/office-tools";
import {
  SLIDE_ARCHETYPE_PRESETS,
  SLIDE_THEMES,
  buildSlidesHtmlDocument,
  buildStandalonePresentationHtml,
  compileSlideBlueprint,
  createDefaultBlueprintForArchetype,
  createStarterDemoSlidesHtml,
  deleteSlideInHtmlDocument,
  insertSlideInHtmlDocument,
  moveSlideInHtmlDocument,
  parseSlidesHtmlDocument,
  renderArchitectureBlueprintSvg,
  renderSpotlightChartSvg,
  toggleSlideInverseInHtmlDocument,
  validateSlidesHtml,
} from "../office";
import { clearAllLocalData } from "../storage/db";
import { WorkspaceVFS } from "../storage/workspace-vfs";

describe("确定性高定蓝图编译器、页级编排 API 与独立演播 HTML 导出", () => {
  let vfs: WorkspaceVFS;

  beforeEach(async () => {
    await clearAllLocalData();
    vfs = new WorkspaceVFS();
  });

  afterEach(() => {
    document.body.innerHTML = "";
  });

  it("全部 8 大出版原型预设编译组合成 8 页演示稿后 0 error 且 0 warning", () => {
    expect(SLIDE_ARCHETYPE_PRESETS).toHaveLength(8);
    const total = SLIDE_ARCHETYPE_PRESETS.length;
    const slides = SLIDE_ARCHETYPE_PRESETS.map((preset, idx) => {
      const bp = createDefaultBlueprintForArchetype(preset.id, "2026 年度战略复盘");
      return compileSlideBlueprint(bp, idx + 1, total);
    });

    const doc = buildSlidesHtmlDocument({
      title: "2026 年度战略复盘",
      theme: "swiss-editorial",
      slides,
    });

    const parsed = parseSlidesHtmlDocument(doc);
    expect(parsed.slides).toHaveLength(8);
    expect(parsed.slides.map((s) => s.archetype)).toEqual(
      SLIDE_ARCHETYPE_PRESETS.map((p) => p.id)
    );
    expect(parsed.slides[7].inverse).toBe(true);

    const report = validateSlidesHtml(doc);
    expect(report.ok).toBe(true);
    expect(report.slideCount).toBe(8);
    expect(report.issues).toEqual([]);
  });

  it("renderSpotlightChartSvg 支持垂直柱状图、水平排名条形图、自动单焦点高亮与跨度标尺", () => {
    const barSvg = renderSpotlightChartSvg({
      kind: "bar",
      callout: "10.2× 影响力落差",
      bracketLabel: "结构与排版 65%",
      unit: "%",
      items: [
        { label: "留白与版式", value: 41 },
        { label: "字体与尺度", value: 24 },
        { label: "数据与叙事", value: 16 },
        { label: "插图与特效", value: 4 },
      ],
    });
    expect(barSvg).toContain('viewBox="0 0 700 370"');
    expect(barSvg).toContain("10.2× 影响力落差");
    expect(barSvg).toContain("结构与排版 65%");
    expect(barSvg).toContain("41%");
    // 自动单焦点高亮最大项，仅 1 根柱子带 chart-bar-accent
    expect(barSvg.match(/chart-bar-accent/g)?.length).toBe(1);
    expect(barSvg.match(/chart-bar-base/g)?.length).toBe(3);

    const hbarSvg = renderSpotlightChartSvg({
      kind: "hbar",
      callout: "Q2 区域转化率排名",
      unit: "%",
      items: [
        { label: "华南战区", value: 31.4, highlight: true },
        { label: "华东战区", value: 26.8 },
        { label: "西南战区", value: 22.1 },
      ],
    });
    expect(hbarSvg).toContain("焦点水平条形图");
    expect(hbarSvg).toContain("31.4%");
    expect(hbarSvg.match(/chart-bar-accent/g)?.length).toBe(1);
  });

  it("renderArchitectureBlueprintSvg 按阶段数自动等距排布并渲染高亮反馈闭环", () => {
    const svg = renderArchitectureBlueprintSvg(
      [
        { code: "01", enLabel: "INGEST", title: "数据解析", line1: "校验多表口径" },
        { code: "02", enLabel: "PLAN", title: "叙事策划", line1: "提炼核心论点" },
        { code: "03", enLabel: "COMPILE", title: "空间编译", line1: "生成矢量图" },
        { code: "04", enLabel: "AUDIT", title: "视觉体检", line1: "实测边界溢出" },
      ],
      {
        title: "VISUAL SELF-HEALING LOOP",
        desc: "溢出检测 · 卡片审计 · 自动修复",
        fromStage: 4,
        toStage: 3,
      }
    );
    expect(svg.match(/class="arch-stage"/g)?.length).toBe(4);
    expect(svg).toContain('class="arch-self-heal"');
    expect(svg).toContain("VISUAL SELF-HEALING LOOP");
  });

  it("Agent 工具支持纯 blueprint 声明式生成与局部蓝图更新（免手写 HTML/SVG）", async () => {
    const tools = createOfficeTools(vfs);
    const slidesCreate = tools.find((t) => t.name === "slides_create")!;
    const slidesUpdate = tools.find((t) => t.name === "slides_update_slide")!;
    const slidesRead = tools.find((t) => t.name === "slides_read")!;

    const createRes = await slidesCreate.execute("bp_1", {
      path: "exec_brief.slides.html",
      title: "季度经营复盘",
      slides: [
        {
          title: "2026 Q3 季度复盘",
          archetype: "cover-editorial",
          notes: "开场页备注",
          blueprint: {
            kicker: "ISSUE 03 · 2026",
            title: "季度经营复盘\n与重点增长策略",
            lead: "聚焦本地办公确定性闭环与高毛利战区放量。",
          },
        },
        {
          title: "华东与华南拉动季度营收跃升",
          archetype: "chart-spotlight",
          notes: "图表页备注",
          blueprint: {
            summary: "华东压舱基本盘，华南高速增长拉动增量。",
            chart: {
              kind: "bar",
              callout: "2.4× 区域差距",
              items: [
                { label: "华东", value: 385, highlight: true },
                { label: "华南", value: 268 },
                { label: "西南", value: 162 },
              ],
            },
          },
        },
        {
          title: "克制而笃定的交付",
          archetype: "closing-minimal",
          notes: "终页备注",
          blueprint: {
            quote: "克制，是最高级的表现力。",
            principles: [
              { label: "01 · 留白", value: "40%+ 呼吸空间" },
              { label: "02 · 焦点", value: "90-10 单色原则" },
            ],
          },
        },
      ],
    });

    const createText = (createRes.content[0] as { text: string }).text;
    expect(createText).toContain("0 项违规或溢出");

    // 局部用 blueprint 更新第 2 页为无框指标带
    const updateRes = await slidesUpdate.execute("bp_2", {
      path: "exec_brief.slides.html",
      slideIndex: 2,
      archetype: "metric-strip",
      blueprint: {
        actionTitle: "三大核心经营指标全线超预期达成",
        metrics: [
          { value: "¥1,845", unit: "万", title: "半年营收", desc: "同比稳步跃升" },
          { value: "+24.0%", title: "平均同比", desc: "核心高增速项", highlight: true },
          { value: "96.4%", title: "企业留存", desc: "大客稳健复购" },
        ],
      },
    });
    expect((updateRes.content[0] as { text: string }).text).toContain("0 项违规或溢出");

    const readRes = await slidesRead.execute("bp_3", { path: "exec_brief.slides.html" });
    const parsed = JSON.parse((readRes.content[0] as { text: string }).text);
    expect(parsed.theme).toBe("swiss-editorial");
    expect(parsed.slideCount).toBe(3);
    expect(parsed.slides[1].archetype).toBe("metric-strip");
    expect(parsed.slides[2].inverse).toBe(true);
    expect(parsed.validation.ok).toBe(true);
    expect(parsed.validation.issues).toEqual([]);
  });

  it("页级编排 API 支持安全插入、移动顺序、切换反色与删页底线保护", () => {
    const base = createStarterDemoSlidesHtml();
    expect(parseSlidesHtmlDocument(base).slides).toHaveLength(6);

    // 1. 在第 2 页后插入架构蓝图页
    const archPage = compileSlideBlueprint(
      createDefaultBlueprintForArchetype("architecture-diagram", "测试"),
      3,
      7
    );
    const afterInsert = insertSlideInHtmlDocument(base, 2, archPage);
    const deck1 = parseSlidesHtmlDocument(afterInsert);
    expect(deck1.slides).toHaveLength(7);
    expect(deck1.slides[2].archetype).toBe("architecture-diagram");

    // 2. 将第 3 页前移到第 2 页
    const afterMove = moveSlideInHtmlDocument(afterInsert, 3, 2);
    const deck2 = parseSlidesHtmlDocument(afterMove);
    expect(deck2.slides[1].archetype).toBe("architecture-diagram");

    // 3. 切换第 2 页反色状态
    const afterInverse = toggleSlideInverseInHtmlDocument(afterMove, 2);
    expect(parseSlidesHtmlDocument(afterInverse).slides[1].inverse).toBe(true);
    const afterInverseOff = toggleSlideInverseInHtmlDocument(afterInverse, 2);
    expect(parseSlidesHtmlDocument(afterInverseOff).slides[1].inverse).toBeUndefined();

    // 4. 删除第 2 页恢复 6 页
    const afterDelete = deleteSlideInHtmlDocument(afterInverseOff, 2);
    expect(parseSlidesHtmlDocument(afterDelete).slides).toHaveLength(6);

    // 5. 仅剩 1 页时拒绝删除
    const singleDoc = buildSlidesHtmlDocument({
      title: "单页",
      theme: "swiss-editorial",
      slides: [{ title: "唯一页", html: "<p>唯一内容</p>" }],
    });
    expect(() => deleteSlideInHtmlDocument(singleDoc, 1)).toThrow("至少保留 1 页");
  });

  it("buildStandalonePresentationHtml 输出含 5 套高定主题、离线演播交互且清除恶意脚本", () => {
    const dirty = buildSlidesHtmlDocument({
      title: "离线演播测试",
      theme: "swiss-editorial",
      slides: [
        {
          title: "安全封面",
          archetype: "cover-editorial",
          notes: "第一页演讲者备注",
          html: '<div class="cover-editorial"><h1 class="slide-h1">高定封面</h1><script>alert("xss")</script><img src="javascript:alert(1)" /></div>',
        },
        {
          title: "反色终页",
          archetype: "closing-minimal",
          inverse: true,
          notes: "第二页收束备注",
          html: '<div class="closing-stage"><h2 class="closing-quote">克制即高级</h2></div>',
        },
      ],
    });

    const standalone = buildStandalonePresentationHtml(dirty);
    expect(standalone).toContain("<!DOCTYPE html>");
    expect(standalone).toContain("data-mizurisu-player");
    expect(standalone).toContain("data-mizurisu-themes");
    for (const theme of SLIDE_THEMES) {
      expect(standalone).toContain(`.mizurisu-slide-scope[data-theme="${theme.id}"]`);
    }
    expect(standalone).toContain("第一页演讲者备注");
    expect(standalone).toContain("slide slide-inverse");
    // 严格确保幻灯片内容中的恶意脚本已被清洗
    expect(standalone).not.toContain('alert("xss")');
    expect(standalone).not.toContain("javascript:alert(1)");
  });
});
