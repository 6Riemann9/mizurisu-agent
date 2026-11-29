import type { AgentMessage } from "@earendil-works/pi-agent-core";
import type { Api, AssistantMessage, Model, TranscriptContext } from "@earendil-works/pi-ai";
import { AssistantMessageEventStream } from "@earendil-works/pi-ai/utils/event-stream";
import JSZip from "jszip";
import { beforeEach, describe, expect, it } from "vitest";
import {
  createDefaultExtensionHost,
  estimateCostUsd,
  estimateTokenBurden,
  isPublicHttpUrl,
  looksLikeEmptySpaShell,
  mergeTodos,
  type ExtensionRuntimeContext,
} from "../agent/extensions";
import { createOfficeTools } from "../agent/tools/office-tools";
import { formatMessageUsageDisplay, resolveWorkspaceHref } from "../components/chat/MessageItem";
import { isTransientSessionError, loginNewApiAccount } from "../newapi/auth";
import { classifyApiError, inferModelMetadata } from "../newapi/client";
import { createNewApiStreamFn, isRetryableStreamError } from "../newapi/stream";
import {
  createPptPresentation,
  injectNotesIntoPptxBytes,
  readPptDocument,
  updatePptDocumentInPlace,
} from "../office";
import { clearAllLocalData } from "../storage/db";
import { WorkspaceVFS } from "../storage/workspace-vfs";
import type { WorkspaceFileMeta } from "../types";

function makeSampleModel(overrides?: Partial<Model<Api>>): Model<Api> {
  return {
    id: "gpt-6.2-sol",
    name: "gpt-6.2-sol",
    api: "openai-completions",
    provider: "openai",
    baseUrl: "https://www.mizurisu.com/v1",
    reasoning: true,
    input: ["text", "image"],
    cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0 },
    contextWindow: 400000,
    maxTokens: 32768,
    ...overrides,
  };
}

function makeAssistantMessage(
  model: Model<Api>,
  text: string,
  stopReason: "stop" | "error" | "aborted" = "stop",
  errorMessage?: string
): AssistantMessage {
  return {
    role: "assistant",
    content: text ? [{ type: "text", text }] : [],
    api: model.api,
    provider: model.provider,
    model: model.id,
    usage: {
      input: 1200,
      output: 180,
      cacheRead: 800,
      cacheWrite: 0,
      totalTokens: 2180,
      cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, total: 0 },
    },
    stopReason,
    ...(errorMessage ? { errorMessage } : {}),
    timestamp: Date.now(),
  };
}

function makeRuntimeCtx(
  vfs: WorkspaceVFS,
  overrides?: Partial<ExtensionRuntimeContext>
): ExtensionRuntimeContext {
  const model = makeSampleModel();
  return {
    sessionId: "sess_v02_test",
    vfs,
    config: {
      brandName: "Mizurisu Agent",
      baseUrl: "https://www.mizurisu.com",
      apiKey: "sk-test",
      protocolMode: "compatible",
      selectedModelId: model.id,
      thinkingLevel: "medium",
      customModels: [],
      modelProtocolOverrides: {},
    },
    settings: {
      theme: "dark",
      autoApproveDelete: false,
      previewWidth: 520,
    },
    model,
    models: [],
    streamFn: () => new AssistantMessageEventStream(),
    platform: {
      kind: "desktop",
      label: "Desktop",
      canRunShell: true,
      canMountNativeDir: true,
      getFetch: () => globalThis.fetch,
      sessionRequest: async () => ({ status: 200, ok: true, text: "" }),
      fetchWebUrl: async () => ({ status: 200, ok: true, text: "<html><body>ok</body></html>" }),
      exportFile: async () => undefined,
      pickNativeDirectory: async () => null,
    },
    subagentDepth: 0,
    todos: [],
    updateTodos: () => undefined,
    ...overrides,
  };
}

describe("v0.2.0 稳定性、Token 透明化与联网原文读取专项测试", () => {
  let vfs: WorkspaceVFS;

  beforeEach(async () => {
    await clearAllLocalData();
    vfs = new WorkspaceVFS();
  });

  it("流式断连识别、HTTP/2 报错分类与 0 输出前无感退避重试", async () => {
    expect(isRetryableStreamError("Upstream HTTP/2 stream failed")).toBe(true);
    expect(isRetryableStreamError("RST_STREAM received from peer")).toBe(true);
    expect(isRetryableStreamError("Invalid API key")).toBe(false);

    const diag = classifyApiError("Upstream HTTP/2 stream failed", "https://www.mizurisu.com");
    expect(diag.code).toBe("cors_network");
    expect(diag.retryable).toBe(true);
    expect(diag.suggestSwitchModel).toBe(true);
    expect(diag.title).toContain("HTTP/2");

    const model = makeSampleModel();

    // 1. 前 2 次在未输出实质内容前遭遇 Upstream HTTP/2 stream failed，第 3 次成功恢复且只推 1 次 start
    let attempts = 0;
    const streamFn = createNewApiStreamFn(() => globalThis.fetch, {
      maxRetries: 2,
      retryDelaysMs: [0, 0],
      loadApi: async () => ({
        streamSimple: (m) => {
          attempts++;
          const inner = new AssistantMessageEventStream();
          queueMicrotask(() => {
            const partial = makeAssistantMessage(m, "");
            inner.push({ type: "start", partial });
            if (attempts < 3) {
              const errMsg = makeAssistantMessage(m, "", "error", "Upstream HTTP/2 stream failed");
              inner.push({ type: "error", reason: "error", error: errMsg });
              inner.end(errMsg);
            } else {
              const doneMsg = makeAssistantMessage(m, "恢复成功");
              inner.push({ type: "text_start", contentIndex: 0, partial: doneMsg });
              inner.push({ type: "text_delta", contentIndex: 0, delta: "恢复成功", partial: doneMsg });
              inner.push({ type: "text_end", contentIndex: 0, content: "恢复成功", partial: doneMsg });
              inner.push({ type: "done", reason: "stop", message: doneMsg });
              inner.end(doneMsg);
            }
          });
          return inner;
        },
      }),
    });

    const emptyCtx = { messages: [] } as unknown as TranscriptContext;
    const outer = await streamFn(model, emptyCtx, { apiKey: "sk-test" });
    const eventTypes: string[] = [];
    for await (const ev of outer) {
      eventTypes.push(ev.type);
    }
    const finalMsg = await outer.result();
    expect(attempts).toBe(3);
    expect(eventTypes.filter((t) => t === "start")).toHaveLength(1);
    expect(eventTypes).not.toContain("error");
    expect(finalMsg.stopReason).toBe("stop");
    expect((finalMsg.content[0] as { text: string }).text).toBe("恢复成功");

    // 2. 一旦已经吐出过正文 delta 后断连，绝不自动重试以免内容错乱
    let halfAttempts = 0;
    const halfStreamFn = createNewApiStreamFn(() => globalThis.fetch, {
      maxRetries: 2,
      retryDelaysMs: [0, 0],
      loadApi: async () => ({
        streamSimple: (m) => {
          halfAttempts++;
          const inner = new AssistantMessageEventStream();
          queueMicrotask(() => {
            const partial = makeAssistantMessage(m, "已输出一半");
            inner.push({ type: "start", partial });
            inner.push({ type: "text_delta", contentIndex: 0, delta: "已输出一半", partial });
            const errMsg = makeAssistantMessage(m, "已输出一半", "error", "Upstream HTTP/2 stream failed");
            inner.push({ type: "error", reason: "error", error: errMsg });
            inner.end(errMsg);
          });
          return inner;
        },
      }),
    });

    const halfOuter = await halfStreamFn(model, emptyCtx, { apiKey: "sk-test" });
    const halfTypes: string[] = [];
    for await (const ev of halfOuter) {
      halfTypes.push(ev.type);
    }
    expect(halfAttempts).toBe(1);
    expect(halfTypes).toContain("error");
  });

  it("账号登录遇到 TLS 握手中断或 502 网关瞬断可自动恢复，遇 401 密码错误立即停止", async () => {
    expect(isTransientSessionError(new Error("会话请求失败: TLS handshake EOF"))).toBe(true);
    expect(isTransientSessionError(new Error("请求失败 (HTTP 401): 用户名或密码错误"))).toBe(false);

    let flakyCalls = 0;
    const res = await loginNewApiAccount(
      {
        baseUrl: "https://www.mizurisu.com",
        username: "csly666",
        password: "secret",
      },
      {
        sessionRequest: async () => {
          flakyCalls++;
          if (flakyCalls === 1) {
            throw new Error("会话请求失败: tls handshake eof");
          }
          if (flakyCalls === 2) {
            return {
              status: 502,
              ok: false,
              text: JSON.stringify({
                error: { message: "代理连接上游站点网络/TLS 握手失败" },
              }),
            };
          }
          return {
            status: 200,
            ok: true,
            text: JSON.stringify({
              success: true,
              data: { id: 9, username: "csly666", display_name: "CSLY", quota: 1000000 },
            }),
          };
        },
      }
    );
    expect(flakyCalls).toBe(3);
    expect(res.user.id).toBe(9);
    expect(res.user.username).toBe("csly666");

    let authFailCalls = 0;
    await expect(
      loginNewApiAccount(
        {
          baseUrl: "https://www.mizurisu.com",
          username: "csly666",
          password: "wrong",
        },
        {
          sessionRequest: async () => {
            authFailCalls++;
            return {
              status: 401,
              ok: false,
              text: JSON.stringify({ success: false, message: "用户名或密码错误" }),
            };
          },
        }
      )
    ).rejects.toThrow("用户名或密码错误");
    expect(authFailCalls).toBe(1);
  });

  it("injectNotesIntoPptxBytes 与 updatePptDocumentInPlace 支持无 notesSlides 的 PPTX 补写备注", async () => {
    const rawBytes = await createPptPresentation({
      title: "无备注原稿",
      slides: [
        { layout: "cover", title: "第1页" },
        { layout: "bullets", title: "第2页", bullets: ["核心要点 A"] },
        { layout: "closing", title: "致谢" },
      ],
    });
    const beforeRead = await readPptDocument(rawBytes);
    expect(beforeRead.slides.every((s) => s.notes === "")).toBe(true);

    // 1. PptxGenJS 产物既有空白 notesSlide 写入备注（无 sldNum 干扰）
    const injected = await injectNotesIntoPptxBytes(rawBytes, [
      "开场：展示半年度增长总览。",
      "重点强调华东与华南增速差。",
      "收尾致谢并邀请提问。",
    ]);
    const afterInject = await readPptDocument(injected);
    expect(afterInject.slides[0]?.notes).toBe("开场：展示半年度增长总览。");
    expect(afterInject.slides[1]?.notes).toBe("重点强调华东与华南增速差。");
    expect(afterInject.slides[2]?.notes).toBe("收尾致谢并邀请提问。");

    // 2. 剔除全部 notesSlides 与 rels（模拟 dom-to-pptx 输出），验证从零补建 OOXML 备注页
    const cleanZip = await JSZip.loadAsync(rawBytes);
    for (const fileName of Object.keys(cleanZip.files)) {
      if (fileName.startsWith("ppt/notesSlides/") || fileName.startsWith("ppt/notesMasters/")) {
        cleanZip.remove(fileName);
      } else if (/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(fileName)) {
        const relXml = await cleanZip.file(fileName)!.async("string");
        cleanZip.file(
          fileName,
          relXml.replace(/<Relationship[^>]*notesSlide[^>]*\/>/gi, "")
        );
      }
    }
    const strippedBytes = await cleanZip.generateAsync({ type: "uint8array" });

    const patched = await updatePptDocumentInPlace(strippedBytes, {
      slideUpdates: [{ slideIndex: 1, notes: "从零补建第 1 页演讲者备注" }],
    });
    expect(patched.modifiedSlides).toContain(1);
    const afterPatch = await readPptDocument(patched.bytes);
    expect(afterPatch.slides[0]?.notes).toBe("从零补建第 1 页演讲者备注");
  });

  it("slides_read 默认返回轻量摘要与备注以大幅节省 Token，支持按需传 slideIndex 或 includeHtml", async () => {
    const tools = createOfficeTools(vfs);
    const slidesCreate = tools.find((t) => t.name === "slides_create")!;
    const slidesRead = tools.find((t) => t.name === "slides_read")!;

    await slidesCreate.execute("tc_c", {
      path: "lean_test.slides.html",
      title: "精简测试",
      slides: [
        {
          title: "封面",
          notes: "第一页备注",
          html: '<div class="cover-stage"><h1 class="slide-h1">Q2 核心经营看板</h1></div>',
        },
        {
          title: "营收图",
          notes: "第二页备注",
          html: '<div class="slide-body"><svg viewBox="0 0 400 200"><rect x="10" y="10" width="80" height="120"/></svg><p>华东收入增长 24%</p></div>',
        },
      ],
    });

    const compactRes = await slidesRead.execute("tc_r1", { path: "lean_test.slides.html" });
    const compactText = (compactRes.content[0] as { text: string }).text;
    const compactJson = JSON.parse(compactText);
    expect(compactJson.slides[0].textPreview).toContain("Q2 核心经营看板");
    expect(compactJson.slides[0].notes).toBe("第一页备注");
    expect(compactJson.slides[1].html).toBeUndefined();
    expect(compactText).not.toContain("<svg");

    const singleRes = await slidesRead.execute("tc_r2", {
      path: "lean_test.slides.html",
      slideIndex: 2,
    });
    const singleJson = JSON.parse((singleRes.content[0] as { text: string }).text);
    expect(singleJson.slide.slideIndex).toBe(2);
    expect(singleJson.slide.html).toContain("<svg");

    const fullRes = await slidesRead.execute("tc_r3", {
      path: "lean_test.slides.html",
      includeHtml: true,
    });
    const fullJson = JSON.parse((fullRes.content[0] as { text: string }).text);
    expect(fullJson.slides[0].html).toContain("Q2 核心经营看板");
  });

  it("Token 展示拆解、上下文 0% 水位实测修正、缓存计费与 Todo 缓存保护", async () => {
    const meta6 = inferModelMetadata("gpt-6.2-sol", {
      protocolMode: "compatible",
      modelProtocolOverrides: {},
    });
    expect(meta6.contextWindow).toBe(400000);
    expect(meta6.supportsReasoning).toBe(true);

    const formatted = formatMessageUsageDisplay({
      inputTokens: 79117,
      cacheReadTokens: 78848,
      outputTokens: 3746,
      totalTokens: 161711,
      lastPromptTokens: 21500,
      roundCount: 6,
    });
    expect(formatted.summary).toBe("· 79117新+78848缓存+3746出 (161711 tok)");
    expect(formatted.tooltip).toContain("单轮上下文 21,500");
    expect(formatted.tooltip).toContain("6 轮调用");

    const burden = estimateTokenBurden({
      systemPrompt: "",
      tools: [],
      historyMessages: [{ role: "user", content: "hi", timestamp: 1000 }],
      uiMessages: [
        {
          id: "u1",
          role: "user",
          content: "生成 PPT",
          createdAt: 1000,
        },
        {
          id: "a1",
          role: "assistant",
          content: "已完成",
          modelId: "gpt-6.2-sol",
          usage: {
            inputTokens: 79117,
            cacheReadTokens: 78848,
            outputTokens: 3746,
            totalTokens: 161711,
            lastPromptTokens: 21500,
            roundCount: 6,
          },
          createdAt: 2000,
        },
      ],
      contextWindow: 128000,
      modelId: "gpt-6.2-sol",
    });
    expect(burden.isMeasured).toBe(true);
    expect(burden.measuredContextTokens).toBe(21500);
    expect(burden.usagePercent).toBeGreaterThanOrEqual(25);
    expect(burden.estimatedSessionCostUsd).toBeGreaterThan(0);
    expect(
      estimateCostUsd("gpt-4o", 10000, 2000, 50000)
    ).toBeLessThan(estimateCostUsd("gpt-4o", 60000, 2000, 0));

    // 当最后一条是 toolResult 或最近消息已含进度时，todo-list 不追加假 user 消息打断缓存
    const host = createDefaultExtensionHost();
    const todos = mergeTodos([], [{ id: "1", content: "生成 PPT", status: "in_progress" }]);
    const ctx = makeRuntimeCtx(vfs, { todos, memoryInjectedInSystemPrompt: true });
    const compiled = host.compile(ctx);
    const msgsAfterTool: AgentMessage[] = [
      { role: "user", content: "做一份 PPT", timestamp: 1 },
      {
        role: "toolResult",
        toolCallId: "tc1",
        toolName: "todo_write",
        content: [{ type: "text", text: "[当前任务清单进度：已完成 0/1]\n- [~] (1) 生成 PPT" }],
        isError: false,
        timestamp: 2,
      },
    ];
    const transformed = await host.runTransformContext(compiled.transformHooks, msgsAfterTool, ctx);
    expect(transformed).toHaveLength(2);
  });

  it("联网抓取公网校验、空壳 SPA / 403 自动阅读器兜底与 CAPTCHA 严格拦截", async () => {
    expect(isPublicHttpUrl("https://example.com/article")).toBe(true);
    expect(isPublicHttpUrl("http://localhost:5173")).toBe(false);
    expect(isPublicHttpUrl("http://127.0.0.1:8080/api")).toBe(false);
    expect(isPublicHttpUrl("http://192.168.1.10")).toBe(false);
    expect(isPublicHttpUrl("http://169.254.169.254/latest")).toBe(false);
    expect(isPublicHttpUrl("https://user:pass@example.com")).toBe(false);

    const spaHtml = `<html><head><title>App</title></head><body><div id="root"></div><script src="/app.js"></script>${" ".repeat(900)}</body></html>`;
    expect(looksLikeEmptySpaShell(spaHtml, "# App")).toBe(true);

    // 1. 直连返回空壳 SPA -> 自动走 Jina Reader 提取原文
    const host = createDefaultExtensionHost();
    const ctxSpa = makeRuntimeCtx(vfs, {
      platform: {
        kind: "web",
        label: "Web",
        canRunShell: false,
        canMountNativeDir: false,
        getFetch: () =>
          (async (input) => {
            const urlStr = String(input);
            if (urlStr.startsWith("https://r.jina.ai/")) {
              return new Response(
                "Title: 深度解析\n\nMarkdown 正文：企业落地需要完善的权限矩阵、沙箱隔离与可审计流水线，确保密钥零泄漏与变更可控。",
                { status: 200 }
              );
            }
            return new Response(spaHtml, { status: 200 });
          }) as typeof fetch,
        sessionRequest: async () => ({ status: 200, ok: true, text: "" }),
        exportFile: async () => undefined,
        pickNativeDirectory: async () => null,
      },
    });
    const fetchToolSpa = host.compile(ctxSpa).tools.find((t) => t.name === "fetch_url")!;
    const spaRes = await fetchToolSpa.execute("tc_spa", { url: "https://example.com/news/1" });
    expect(spaRes.isError).not.toBe(true);
    expect((spaRes.content[0] as { text: string }).text).toContain("权限矩阵");

    // 2. 遇到人机验证拦截页，严禁调用阅读器绕过，直接报错
    let jinaCalledOnCaptcha = false;
    const ctxCaptcha = makeRuntimeCtx(vfs, {
      platform: {
        kind: "web",
        label: "Web",
        canRunShell: false,
        canMountNativeDir: false,
        getFetch: () =>
          (async (input) => {
            const urlStr = String(input);
            if (urlStr.startsWith("https://r.jina.ai/")) {
              jinaCalledOnCaptcha = true;
            }
            return new Response(
              "<html><body>Please complete the captcha (cf-turnstile) to verify you are human</body></html>",
              { status: 200 }
            );
          }) as typeof fetch,
        sessionRequest: async () => ({ status: 200, ok: true, text: "" }),
        exportFile: async () => undefined,
        pickNativeDirectory: async () => null,
      },
    });
    const fetchToolCaptcha = host.compile(ctxCaptcha).tools.find((t) => t.name === "fetch_url")!;
    const captchaRes = await fetchToolCaptcha.execute("tc_cap", {
      url: "https://example.com/protected",
    });
    expect(captchaRes.isError).toBe(true);
    expect((captchaRes.content[0] as { text: string }).text).toContain("人机验证");
    expect(jinaCalledOnCaptcha).toBe(false);
  });

  it("resolveWorkspaceHref 精确解析中文/编码工作区文件链接并屏蔽外链与脚本链接", () => {
    const files: Pick<WorkspaceFileMeta, "path" | "name">[] = [
      { path: "示例_产品季度汇报.slides.html", name: "示例_产品季度汇报.slides.html" },
      { path: "docs/月报.docx", name: "月报.docx" },
    ];
    expect(resolveWorkspaceHref("示例_产品季度汇报.slides.html", files)).toBe(
      "示例_产品季度汇报.slides.html"
    );
    expect(resolveWorkspaceHref("./示例_产品季度汇报.slides.html#page=2", files)).toBe(
      "示例_产品季度汇报.slides.html"
    );
    expect(resolveWorkspaceHref("sandbox:/docs/%E6%9C%88%E6%8A%A5.docx", files)).toBe(
      "docs/月报.docx"
    );
    expect(resolveWorkspaceHref("月报.docx", files)).toBe("docs/月报.docx");
    expect(resolveWorkspaceHref("https://example.com/a.html", files)).toBeNull();
    expect(resolveWorkspaceHref("javascript:alert(1)", files)).toBeNull();
    expect(resolveWorkspaceHref("不存在的文件.pdf", files)).toBeNull();
  });
});
