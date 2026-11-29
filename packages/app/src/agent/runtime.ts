import { Agent, type AgentEvent, type AgentMessage, type StreamFn } from "@earendil-works/pi-agent-core";
import type {
  Api,
  AssistantMessage,
  ImageContent,
  Model,
  TextContent,
  ThinkingContent,
  ToolCall,
} from "@earendil-works/pi-ai";
import { inferModelMetadata, toPiModel } from "../newapi/client";
import { createNewApiStreamFn } from "../newapi/stream";
import { getPlatformAdapter } from "../platform";
import type { WorkspaceVFS } from "../storage/workspace-vfs";
import type {
  AppSettings,
  ApprovalRequest,
  HandoffPayload,
  MessageUsage,
  ModelInfo,
  NewApiConfig,
  PermissionMode,
  QuestionnaireRequest,
  SessionFileChange,
  SkillTemplate,
  TodoItem,
  TokenBurdenReport,
  ToolCallRecord,
  UiMessage,
} from "../types";
import {
  createDefaultExtensionHost,
  estimateTokenBurden,
  readMemoryScopes,
  type ExtensionRuntimeContext,
} from "./extensions";
import { evaluateToolPermission, isWriteOrMutatingTool } from "./permission";
import { loadProjectInstructions } from "./project-instructions";
import { buildSystemPrompt } from "./system-prompt";
import { buildAgentTools } from "./tools";

export interface RunnerCallbacks {
  onAssistantUpdate: (sessionId: string, msg: UiMessage) => void;
  onToolModifiedFile: (path: string, sessionId?: string) => void;
  onSessionFileChanged?: (sessionId: string, change: SessionFileChange) => void;
  onAllowToolForSession?: (sessionId: string, toolName: string) => void;
  onRequestApproval: (req: ApprovalRequest) => void;
  /** 当运行被取消或中断时通知 UI 主动关闭对应审批弹窗 */
  onCancelApproval?: (approvalId: string) => void;
  onUpdateTodos?: (sessionId: string, todos: TodoItem[]) => void;
  onRequestQuestionnaire?: (req: QuestionnaireRequest) => void;
  onCancelQuestionnaire?: (id: string) => void;
  onHandoffSession?: (payload: HandoffPayload) => void | Promise<void>;
  onTokenBurdenUpdate?: (report: TokenBurdenReport) => void;
  onSubagentUsage?: (sessionId: string, usage: MessageUsage) => void;
  onRunFinished: (sessionId: string) => void;
}

const MAX_TOOL_RESULT_CHARS = 24000;

interface AssistantRoundState {
  text: string;
  thinking: string;
  usage?: MessageUsage;
  ended: boolean;
}

function extractTextAndThinking(content: AssistantMessage["content"]): {
  text: string;
  thinking: string;
  toolCallsFromBlocks: ToolCall[];
} {
  let text = "";
  let thinking = "";
  const toolCallsFromBlocks: ToolCall[] = [];
  for (const block of content) {
    if (block.type === "text") {
      text += (block as TextContent).text;
    } else if (block.type === "thinking") {
      thinking += (block as ThinkingContent).thinking;
    } else if (block.type === "toolCall") {
      toolCallsFromBlocks.push(block as ToolCall);
    }
  }
  return { text, thinking, toolCallsFromBlocks };
}

/** 估算单条消息字符数（图片按约 3000 字符折算，避免 base64 失真） */
function estimateContentChars(content: unknown): number {
  if (typeof content === "string") {
    return content.length;
  }
  if (!Array.isArray(content)) {
    return 0;
  }
  let chars = 0;
  for (const block of content) {
    if (!block || typeof block !== "object") continue;
    const item = block as {
      type?: string;
      text?: string;
      thinking?: string;
      name?: string;
      arguments?: unknown;
    };
    if (item.type === "text" && typeof item.text === "string") {
      chars += item.text.length;
    } else if (item.type === "thinking" && typeof item.thinking === "string") {
      chars += item.thinking.length;
    } else if (item.type === "toolCall") {
      chars += (item.name || "").length + JSON.stringify(item.arguments || {}).length;
    } else if (item.type === "image") {
      chars += 3000;
    } else {
      chars += JSON.stringify(block).length;
    }
  }
  return chars;
}

/** 按约 3 字符 / token 估算单条 AgentMessage 的 token 占用 */
function estimateMessageTokens(msg: AgentMessage): number {
  let chars = estimateContentChars((msg as { content?: unknown }).content);
  if (msg.role === "system" && msg.sections) {
    for (const val of Object.values(msg.sections)) {
      if (typeof val === "string") chars += val.length;
    }
  }
  // 预留角色与结构元信息开销
  chars += 12;
  return Math.max(1, Math.ceil(chars / 3));
}

function truncateTextToChars(text: string, maxChars: number): string {
  if (text.length <= maxChars) return text;
  const suffix = "\n...(历史内容已按上下文预算截断)";
  if (maxChars <= suffix.length + 12) {
    return text.slice(0, Math.max(1, maxChars));
  }
  return `${text.slice(0, maxChars - suffix.length)}${suffix}`;
}

function truncateMessageToTokens(msg: AgentMessage, maxTokens: number): AgentMessage {
  const maxChars = Math.max(24, maxTokens * 3 - 12);
  if (msg.role === "user") {
    if (typeof msg.content === "string") {
      return { ...msg, content: truncateTextToChars(msg.content, maxChars) };
    }
    if (Array.isArray(msg.content)) {
      let remaining = maxChars;
      const nextContent = msg.content.map((block) => {
        if (block.type === "text") {
          const sliced = truncateTextToChars(block.text, Math.max(12, remaining));
          remaining = Math.max(0, remaining - sliced.length);
          return { ...block, text: sliced };
        }
        return block;
      });
      return { ...msg, content: nextContent };
    }
  }
  if (msg.role === "assistant") {
    let remaining = maxChars;
    const nextContent = msg.content.map((block) => {
      if (block.type === "text") {
        const sliced = truncateTextToChars(block.text, Math.max(12, remaining));
        remaining = Math.max(0, remaining - sliced.length);
        return { ...block, text: sliced };
      }
      if (block.type === "thinking") {
        const sliced = truncateTextToChars(block.thinking, Math.max(12, remaining));
        remaining = Math.max(0, remaining - sliced.length);
        return { ...block, thinking: sliced };
      }
      return block;
    });
    return { ...msg, content: nextContent };
  }
  return msg;
}

/**
 * 将历史对话裁剪至目标上下文窗口预算内（约 3 chars/token）：
 * - 上限为 Math.max(8000, Math.floor(contextWindow * 0.65))
 * - 保留首条系统上下文说明（若有）与最近完整对话轮次
 */
export function trimHistoryToBudget(
  messages: AgentMessage[],
  contextWindow: number
): AgentMessage[] {
  if (!messages || messages.length === 0) return [];

  const safeWindow =
    Number.isFinite(contextWindow) && contextWindow > 0 ? contextWindow : 128000;
  const maxBudgetTokens = Math.max(8000, Math.floor(safeWindow * 0.65));

  const totalTokens = messages.reduce((sum, m) => sum + estimateMessageTokens(m), 0);
  if (totalTokens <= maxBudgetTokens) {
    return messages.slice();
  }

  const hasLeadingSystem = messages[0]?.role === "system";
  const head: AgentMessage[] = hasLeadingSystem ? [messages[0]] : [];
  const body = hasLeadingSystem ? messages.slice(1) : messages;

  // 按用户提问为起点切分为完整对话轮次，避免截断工具调用配对或产生孤立助手消息
  const turns: AgentMessage[][] = [];
  let currentTurn: AgentMessage[] = [];
  for (const msg of body) {
    if (msg.role === "user") {
      if (currentTurn.length > 0) {
        turns.push(currentTurn);
      }
      currentTurn = [msg];
    } else {
      currentTurn.push(msg);
    }
  }
  if (currentTurn.length > 0) {
    turns.push(currentTurn);
  }

  let usedTokens = head.reduce((sum, m) => sum + estimateMessageTokens(m), 0);
  const keptTurns: AgentMessage[][] = [];

  for (let i = turns.length - 1; i >= 0; i--) {
    const turn = turns[i];
    const turnTokens = turn.reduce((sum, m) => sum + estimateMessageTokens(m), 0);
    if (usedTokens + turnTokens <= maxBudgetTokens) {
      keptTurns.unshift(turn);
      usedTokens += turnTokens;
      continue;
    }

    // 若最新一轮本身即超出预算，按剩余预算裁切内容以保底保留最新轮次且总量受控
    if (keptTurns.length === 0) {
      const remainingTokens = Math.max(64, maxBudgetTokens - usedTokens);
      const perMsgBudget = Math.max(32, Math.floor(remainingTokens / Math.max(1, turn.length)));
      const fittedTurn: AgentMessage[] = [];
      let fittedTokens = 0;
      for (const m of turn) {
        const candidate = truncateMessageToTokens(m, perMsgBudget);
        const candTokens = estimateMessageTokens(candidate);
        if (fittedTokens + candTokens <= remainingTokens || fittedTurn.length === 0) {
          fittedTurn.push(candidate);
          fittedTokens += candTokens;
        }
      }
      if (fittedTurn.length > 0) {
        keptTurns.unshift(fittedTurn);
      }
    }
    break;
  }

  return [...head, ...keptTurns.flat()];
}

export function uiMessagesToPiMessages(
  history: UiMessage[],
  targetModel?: Model<Api>
): AgentMessage[] {
  const out: AgentMessage[] = [];
  for (const m of history) {
    if (m.role === "user") {
      const attachNote = m.attachments?.length
        ? `\n\n[用户附带工作区文件: ${m.attachments.map((a) => a.path).join(", ")}]`
        : "";
      const imageNote = m.images?.length
        ? `\n\n[用户附带图片: ${m.images.map((img) => img.name || "image").join(", ")}]`
        : "";
      const baseText = m.content.trim()
        ? m.content
        : m.images?.length
          ? "请查看并分析我发送的图片内容。"
          : m.attachments?.length
            ? "请读取并分析我附带的工作区文件。"
            : "";
      out.push({
        role: "user",
        content: `${baseText}${attachNote}${imageNote}`,
        timestamp: m.createdAt,
      });
    } else if (m.role === "assistant") {
      const toolSummaries = (m.toolCalls || [])
        .filter((tc) => Boolean(tc.name))
        .map((tc) => {
          const argPath =
            tc.args && typeof tc.args.path === "string" ? tc.args.path : undefined;
          const target = tc.modifiedPath || argPath;
          const suffix = tc.status === "error" ? " (失败)" : "";
          return target
            ? `[历史工具操作: ${tc.name} -> ${target}${suffix}]`
            : `[历史工具操作: ${tc.name}${suffix}]`;
        });
      const combined = [m.content.trim(), ...toolSummaries].filter(Boolean).join("\n\n");
      if (combined) {
        out.push({
          role: "assistant",
          content: [{ type: "text", text: combined }],
          api: targetModel?.api ?? "openai-completions",
          provider: targetModel?.provider ?? "openai",
          model: m.modelId || targetModel?.id || "history",
          usage: {
            input: m.usage?.inputTokens || 0,
            output: m.usage?.outputTokens || 0,
            cacheRead: m.usage?.cacheReadTokens || 0,
            cacheWrite: 0,
            totalTokens: m.usage?.totalTokens || 0,
            cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, total: 0 },
          },
          stopReason: "stop",
          timestamp: m.createdAt,
        });
      }
    }
  }
  return out;
}

export class PiAgentRunner {
  private agent: Agent | null = null;
  private activeSessionId: string | null = null;
  private runSeq = 0;
  private activeRunSeq = 0;
  private vfs: WorkspaceVFS;
  private callbacks: RunnerCallbacks;
  private customStreamFn?: StreamFn;

  constructor(vfs: WorkspaceVFS, callbacks: RunnerCallbacks, customStreamFn?: StreamFn) {
    this.vfs = vfs;
    this.callbacks = callbacks;
    this.customStreamFn = customStreamFn;
  }

  isRunning(): boolean {
    return Boolean(this.agent?.state.isStreaming);
  }

  abort(options?: { discardResult?: boolean }): void {
    if (options?.discardResult === true) {
      // 丢弃当前轮次后续状态通知，消除重发/删会话/重置期间的窄时间窗回写竞态
      this.activeRunSeq = ++this.runSeq;
      this.activeSessionId = null;
    }
    this.agent?.abort();
  }

  steer(text: string): void {
    if (!this.agent || !this.agent.state.isStreaming) return;
    this.agent.steer({
      role: "user",
      content: text,
      timestamp: Date.now(),
    });
  }

  async runTurn(options: {
    sessionId: string;
    userMessage: UiMessage;
    historyBeforeUser: UiMessage[];
    config: NewApiConfig;
    models: ModelInfo[];
    settings: AppSettings;
    activeSkill?: SkillTemplate;
    images?: ImageContent[];
    initialTodos?: TodoItem[];
    permissionMode?: PermissionMode;
    sessionAllowedTools?: string[];
  }): Promise<void> {
    // 在任何异步等待前先抢占运行序号并中止旧运行，防止并发启动时状态串写
    const runSeq = ++this.runSeq;
    this.activeRunSeq = runSeq;
    this.activeSessionId = options.sessionId;
    this.agent?.abort();

    const effectivePermissionMode: PermissionMode =
      options.permissionMode ?? options.settings.permissionMode ?? "auto-edits";
    const sessionAllowedSet = new Set<string>(options.sessionAllowedTools || []);

    const platform = getPlatformAdapter();
    const files = await this.vfs.listFiles();
    if (this.activeRunSeq !== runSeq) {
      return;
    }

    const projectInstructions = await loadProjectInstructions(this.vfs, files);
    if (this.activeRunSeq !== runSeq) {
      return;
    }

    const modelInfo =
      options.models.find((m) => m.id === options.config.selectedModelId) ??
      inferModelMetadata(options.config.selectedModelId || "gpt-4o", options.config);
    const piModel = toPiModel(modelInfo, options.config);

    const baseTools = buildAgentTools(this.vfs);
    const streamFn = this.customStreamFn ?? createNewApiStreamFn(() => platform.getFetch());
    const extensionHost = createDefaultExtensionHost();

    const extCtx: ExtensionRuntimeContext = {
      sessionId: options.sessionId,
      vfs: this.vfs,
      config: options.config,
      settings: options.settings,
      permissionMode: effectivePermissionMode,
      sessionAllowedTools: sessionAllowedSet,
      model: piModel,
      modelInfo,
      models: options.models,
      streamFn,
      platform,
      subagentDepth: 0,
      todos: [...(options.initialTodos || [])],
      updateTodos: (nextTodos) => {
        if (this.activeRunSeq !== runSeq) return;
        this.callbacks.onUpdateTodos?.(options.sessionId, nextTodos);
      },
      requestQuestionnaire: (req) => {
        this.callbacks.onRequestQuestionnaire?.({
          ...req,
          sessionId: req.sessionId || options.sessionId,
        });
      },
      cancelQuestionnaire: (id) => {
        this.callbacks.onCancelQuestionnaire?.(id);
      },
      requestApproval: (req) => {
        const origResolve = req.resolve;
        this.callbacks.onRequestApproval({
          ...req,
          sessionId: req.sessionId || options.sessionId,
          resolve: (approved, resolveOpts) => {
            if (approved && resolveOpts?.rememberForSession) {
              sessionAllowedSet.add(req.toolName);
              this.callbacks.onAllowToolForSession?.(options.sessionId, req.toolName);
            }
            origResolve(approved, resolveOpts);
          },
        });
      },
      cancelApproval: (id) => {
        this.callbacks.onCancelApproval?.(id);
      },
      onHandoff: async (payload) => {
        await this.callbacks.onHandoffSession?.(payload);
      },
      onSubagentUsage: (usage) => {
        this.callbacks.onSubagentUsage?.(options.sessionId, usage);
      },
    };

    const compiledExt = extensionHost.compile(extCtx);
    const tools = [...baseTools, ...compiledExt.tools];

    // 将长期记忆静态拼入系统提示词前缀，避免每轮请求在消息头动态插入 user 消息破坏 Prompt Cache
    const staticHints = [...compiledExt.promptSnippets];
    if (options.settings.enabledPlugins?.["pi-gl-mem"] !== false) {
      const mem = await readMemoryScopes(this.vfs, "both").catch(() => ({
        globalMemory: "",
        workspaceMemory: "",
      }));
      if (this.activeRunSeq !== runSeq) {
        return;
      }
      const joinedMem = [
        mem.globalMemory ? `[全局长期记忆]\n${mem.globalMemory}` : "",
        mem.workspaceMemory ? `[工作区记忆]\n${mem.workspaceMemory}` : "",
      ]
        .filter(Boolean)
        .join("\n\n");
      if (joinedMem) {
        const clippedMem =
          joinedMem.length > 2000 ? `${joinedMem.slice(0, 2000)}\n...(已截断)` : joinedMem;
        staticHints.push(`[长期记忆 MEMORY] 以下为用户跨会话长期偏好与项目背景，请遵循：\n${clippedMem}`);
      }
      extCtx.memoryInjectedInSystemPrompt = true;
    }

    const systemPrompt = buildSystemPrompt({
      brandName: options.config.brandName,
      platformKind: platform.kind,
      files,
      activeSkill: options.activeSkill,
      customSystemPrompt: options.settings.customSystemPrompt,
      extensionHints: staticHints,
      permissionMode: effectivePermissionMode,
      projectInstructions,
    });

    const assistantMsgId = `msg_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    const toolMap = new Map<string, ToolCallRecord>();
    const roundMap = new Map<number, AssistantRoundState>();
    const pendingMutationMeta = new Map<
      string,
      { path: string; existedBefore: boolean; prevLatestSnapId?: string; isDelete: boolean }
    >();
    const pendingChangePromises: Promise<void>[] = [];
    let activeRoundIndex = -1;

    let currentAssistant: UiMessage = {
      id: assistantMsgId,
      role: "assistant",
      content: "",
      thinking: "",
      toolCalls: [],
      modelId: piModel.id,
      ...(effectivePermissionMode === "plan" ? { planMode: true } : {}),
      createdAt: Date.now(),
      isStreaming: true,
    };

    const syncRoundsToAssistant = () => {
      const ordered = Array.from(roundMap.entries())
        .sort((a, b) => a[0] - b[0])
        .map(([, round]) => round);

      const nonEmptyTexts = ordered.filter((r) => r.text.trim().length > 0);
      currentAssistant.content = nonEmptyTexts
        .map((r, idx) =>
          r.ended || idx < nonEmptyTexts.length - 1
            ? r.text.trim()
            : r.text.replace(/^\n+/, "")
        )
        .join("\n\n");

      const nonEmptyThinkings = ordered.filter((r) => r.thinking.trim().length > 0);
      const joinedThinking = nonEmptyThinkings
        .map((r, idx) =>
          r.ended || idx < nonEmptyThinkings.length - 1
            ? r.thinking.trim()
            : r.thinking.replace(/^\n+/, "")
        )
        .join("\n\n");
      currentAssistant.thinking = joinedThinking || undefined;

      // 累计多轮工具调用过程中每轮结束时的 Token 消耗，并记录最近一轮真实上下文峰值
      let hasUsage = false;
      let inputTokens = 0;
      let outputTokens = 0;
      let cacheReadTokens = 0;
      let cacheWriteTokens = 0;
      let totalTokens = 0;
      let lastPromptTokens = 0;
      let roundCount = 0;
      for (const round of ordered) {
        if (round.usage) {
          hasUsage = true;
          roundCount += 1;
          inputTokens += round.usage.inputTokens;
          outputTokens += round.usage.outputTokens;
          cacheReadTokens += round.usage.cacheReadTokens || 0;
          cacheWriteTokens += round.usage.cacheWriteTokens || 0;
          totalTokens += round.usage.totalTokens;
          const promptSize =
            round.usage.inputTokens +
            (round.usage.cacheReadTokens || 0) +
            (round.usage.cacheWriteTokens || 0);
          if (promptSize > 0) {
            lastPromptTokens = promptSize;
          }
        }
      }
      if (hasUsage) {
        currentAssistant.usage = {
          inputTokens,
          outputTokens,
          cacheReadTokens,
          ...(cacheWriteTokens > 0 ? { cacheWriteTokens } : {}),
          totalTokens,
          ...(lastPromptTokens > 0 ? { lastPromptTokens } : {}),
          roundCount,
        };
      }
    };

    const emitUpdate = () => {
      if (this.activeRunSeq !== runSeq) return;
      currentAssistant = {
        ...currentAssistant,
        toolCalls: [...toolMap.values()],
      };
      this.callbacks.onAssistantUpdate(options.sessionId, currentAssistant);
    };

    const historyMessages = trimHistoryToBudget(
      uiMessagesToPiMessages(options.historyBeforeUser, piModel),
      piModel.contextWindow
    );

    const reportBurden = () => {
      if (this.activeRunSeq !== runSeq) return;
      if (options.settings.enabledPlugins?.["pi-token-burden"] === false) return;
      const liveMessages =
        this.agent?.state.messages && this.agent.state.messages.length > 0
          ? this.agent.state.messages
          : [
              ...historyMessages,
              {
                role: "user" as const,
                content: options.userMessage.content,
                timestamp: options.userMessage.createdAt,
              },
            ];
      this.callbacks.onTokenBurdenUpdate?.(
        estimateTokenBurden({
          systemPrompt,
          tools,
          historyMessages: liveMessages,
          uiMessages: [...options.historyBeforeUser, options.userMessage, currentAssistant],
          contextWindow: piModel.contextWindow,
          modelId: piModel.id,
          perPluginToolTokens: compiledExt.perPluginToolTokens,
          measuredContextTokens: currentAssistant.usage?.lastPromptTokens,
        })
      );
    };

    reportBurden();

    this.agent = new Agent({
      initialState: {
        systemPrompt,
        model: piModel,
        thinkingLevel: options.config.thinkingLevel,
        tools,
        messages: historyMessages,
      },
      streamFn,
      getApiKey: () => options.config.apiKey.trim(),
      transformContext: async (messages, signal) => {
        if (compiledExt.transformHooks.length === 0) return messages;
        return await extensionHost.runTransformContext(
          compiledExt.transformHooks,
          messages,
          extCtx,
          signal
        );
      },
      afterToolCall: async (context, signal) => {
        const hookRes =
          compiledExt.afterHooks.length > 0
            ? await extensionHost.runAfterToolCall(
                compiledExt.afterHooks,
                context,
                extCtx,
                signal
              )
            : undefined;
        const baseContent = hookRes?.content ?? context.result.content;
        const totalTextChars = baseContent.reduce(
          (sum, blk) =>
            sum + (blk.type === "text" && typeof blk.text === "string" ? blk.text.length : 0),
          0
        );
        if (totalTextChars <= MAX_TOOL_RESULT_CHARS) {
          return hookRes;
        }
        const notice =
          "\n\n...(单次工具返回内容过长，已按上下文预算截断以节省 Token；如需后续细节请传页码/行号分页读取)";
        let remaining = Math.max(512, MAX_TOOL_RESULT_CHARS - notice.length);
        const clippedContent = baseContent
          .map((blk) => {
            if (blk.type !== "text" || typeof blk.text !== "string") {
              return blk;
            }
            if (remaining <= 0) {
              return { ...blk, text: "" };
            }
            if (blk.text.length <= remaining) {
              remaining -= blk.text.length;
              return blk;
            }
            const sliced = blk.text.slice(0, remaining);
            remaining = 0;
            return { ...blk, text: `${sliced}${notice}` };
          })
          .filter((blk) => blk.type !== "text" || Boolean(blk.text));

        return {
          ...(hookRes || {}),
          content: clippedContent,
        };
      },
      beforeToolCall: async (context, signal) => {
        const { toolCall, args } = context;
        const rawArgs = (args && typeof args === "object" ? args : undefined) as
          | Record<string, unknown>
          | undefined;
        if (signal?.aborted) {
          return { block: true, reason: "用户已终止执行" };
        }

        // Plan 只读规划模式下，在一切插件审批弹窗前直接硬性拦截写/删/命令操作
        if (effectivePermissionMode === "plan" && isWriteOrMutatingTool(toolCall.name, rawArgs)) {
          const planDecision = evaluateToolPermission({
            toolName: toolCall.name,
            args: rawArgs,
            mode: "plan",
          });
          if (planDecision.decision === "block") {
            return { block: true, reason: planDecision.reason };
          }
        }

        if (compiledExt.beforeHooks.length > 0) {
          const hookRes = await extensionHost.runBeforeToolCall(
            compiledExt.beforeHooks,
            context,
            extCtx,
            signal
          );
          if (hookRes?.block) {
            return hookRes;
          }
        }

        // mcp_proxy(call_tool) 的权限评估与审批弹窗已由 mcp-adapter 钩子处理（支持 full-auto 与 sessionAllowedTools）
        if (toolCall.name !== "mcp_proxy") {
          const decision = evaluateToolPermission({
            toolName: toolCall.name,
            args: rawArgs,
            mode: effectivePermissionMode,
            sessionAllowedTools: sessionAllowedSet,
            autoApproveDelete: options.settings.autoApproveDelete,
          });

          if (decision.decision === "block") {
            return { block: true, reason: decision.reason };
          }

          if (decision.decision === "ask") {
            const approvalRes = await new Promise<{
              approved: boolean;
              rememberForSession?: boolean;
            }>((resolve) => {
              let settled = false;
              const cleanup = () => {
                signal?.removeEventListener("abort", onAbort);
              };
              const safeResolve = (
                value: boolean,
                resolveOpts?: { rememberForSession?: boolean }
              ) => {
                if (settled) return;
                settled = true;
                cleanup();
                resolve({ approved: value, rememberForSession: resolveOpts?.rememberForSession });
              };
              const onAbort = () => {
                this.callbacks.onCancelApproval?.(toolCall.id);
                safeResolve(false);
              };

              // 监听中断信号，确保用户在等待审批时点击停止不会造成 Promise 永久挂起死锁
              signal?.addEventListener("abort", onAbort, { once: true });
              if (signal?.aborted) {
                onAbort();
                return;
              }

              this.callbacks.onRequestApproval({
                id: toolCall.id,
                sessionId: options.sessionId,
                toolName: toolCall.name,
                title: decision.title,
                description: decision.description,
                argsPreview: JSON.stringify(args, null, 2),
                allowSessionToolOption: decision.allowSessionToolOption,
                resolve: safeResolve,
              });
            });

            if (!approvalRes.approved || signal?.aborted) {
              return {
                block: true,
                reason: signal?.aborted ? "用户已终止执行" : "用户在界面拒绝了该高危操作",
              };
            }

            if (approvalRes.rememberForSession) {
              sessionAllowedSet.add(toolCall.name);
              this.callbacks.onAllowToolForSession?.(options.sessionId, toolCall.name);
            }
          }
        }

        // 记录执行前目标文件状态与最新快照，用于工具结束后构建会话 Diff Review 基线
        if (isWriteOrMutatingTool(toolCall.name, rawArgs)) {
          const rawTarget =
            (typeof rawArgs?.path === "string" && rawArgs.path.trim()) ||
            (typeof rawArgs?.outputPath === "string" && rawArgs.outputPath.trim()) ||
            "";
          if (rawTarget) {
            const existedBefore = await this.vfs.exists(rawTarget).catch(() => false);
            const prevSnaps = existedBefore
              ? await this.vfs.getSnapshots(rawTarget).catch(() => [])
              : [];
            pendingMutationMeta.set(toolCall.id, {
              path: rawTarget,
              existedBefore,
              prevLatestSnapId: prevSnaps[0]?.id,
              isDelete: toolCall.name === "delete_file",
            });
          }
        }

        return undefined;
      },
    });

    const unsubscribe = this.agent.subscribe((event: AgentEvent) => {
      if (this.activeSessionId !== options.sessionId || this.activeRunSeq !== runSeq) return;

      if (event.type === "message_start" && event.message.role === "assistant") {
        activeRoundIndex += 1;
        const parsed = extractTextAndThinking((event.message as AssistantMessage).content);
        roundMap.set(activeRoundIndex, {
          text: parsed.text,
          thinking: parsed.thinking,
          ended: false,
        });
        syncRoundsToAssistant();
        emitUpdate();
      } else if (event.type === "message_update" && event.message.role === "assistant") {
        if (activeRoundIndex < 0) activeRoundIndex = 0;
        const parsed = extractTextAndThinking((event.message as AssistantMessage).content);
        const prev = roundMap.get(activeRoundIndex);
        roundMap.set(activeRoundIndex, {
          text: parsed.text,
          thinking: parsed.thinking,
          usage: prev?.usage,
          ended: false,
        });
        syncRoundsToAssistant();
        emitUpdate();
      } else if (event.type === "message_end" && event.message.role === "assistant") {
        if (activeRoundIndex < 0) activeRoundIndex = 0;
        const am = event.message as AssistantMessage;
        const parsed = extractTextAndThinking(am.content);
        const inputAmt = am.usage?.input || 0;
        const outputAmt = am.usage?.output || 0;
        const cacheReadAmt = am.usage?.cacheRead || 0;
        const cacheWriteAmt = am.usage?.cacheWrite || 0;
        const roundUsage: MessageUsage | undefined = am.usage
          ? {
              inputTokens: inputAmt,
              outputTokens: outputAmt,
              cacheReadTokens: cacheReadAmt,
              cacheWriteTokens: cacheWriteAmt,
              totalTokens:
                am.usage.totalTokens ||
                inputAmt + outputAmt + cacheReadAmt + cacheWriteAmt,
            }
          : undefined;
        roundMap.set(activeRoundIndex, {
          text: parsed.text,
          thinking: parsed.thinking,
          usage: roundUsage,
          ended: true,
        });
        syncRoundsToAssistant();
        if (am.errorMessage) {
          currentAssistant.errorMessage = am.errorMessage;
        }
        emitUpdate();
        reportBurden();
      } else if (event.type === "tool_execution_start") {
        toolMap.set(event.toolCallId, {
          id: event.toolCallId,
          name: event.toolName,
          args: (event.args as Record<string, unknown>) || {},
          status: "running",
        });
        emitUpdate();
      } else if (event.type === "tool_execution_end") {
        const prev = toolMap.get(event.toolCallId);
        const resObj = event.result as
          | {
              content?: Array<{ type: string; text?: string }>;
              details?: {
                modifiedPath?: string;
                deletedPath?: string;
                changeSummary?: string;
                rollbackSnapshotId?: string;
                rollbackPath?: string;
              };
            }
          | undefined;
        const resultText = resObj?.content
          ?.filter((c) => c.type === "text" && c.text)
          .map((c) => c.text)
          .join("\n");
        const modifiedPath = resObj?.details?.modifiedPath;
        if (modifiedPath && !event.isError) {
          this.callbacks.onToolModifiedFile(modifiedPath, options.sessionId);
        }
        const preMeta = pendingMutationMeta.get(event.toolCallId);
        pendingMutationMeta.delete(event.toolCallId);
        const changedTargetPath = modifiedPath || resObj?.details?.deletedPath || preMeta?.path;
        if (!event.isError && changedTargetPath && this.callbacks.onSessionFileChanged) {
          const onSessionFileChanged = this.callbacks.onSessionFileChanged;
          const isDelete = event.toolName === "delete_file" || Boolean(preMeta?.isDelete);
          const task = (async () => {
            if (this.activeRunSeq !== runSeq) return;
            const snaps = await this.vfs.getSnapshots(changedTargetPath).catch(() => []);
            const latestSnapId = snaps[0]?.id;
            const beforeSnapshotId =
              resObj?.details?.rollbackSnapshotId ||
              (latestSnapId && latestSnapId !== preMeta?.prevLatestSnapId
                ? latestSnapId
                : preMeta?.prevLatestSnapId);
            const existedBefore = preMeta ? preMeta.existedBefore : Boolean(beforeSnapshotId);
            const action: SessionFileChange["action"] = isDelete
              ? "deleted"
              : existedBefore
                ? "modified"
                : "created";
            onSessionFileChanged(options.sessionId, {
              path: changedTargetPath,
              action,
              toolName: event.toolName,
              summary: resObj?.details?.changeSummary,
              beforeSnapshotId,
              existedBefore,
              updatedAt: Date.now(),
            });
          })();
          pendingChangePromises.push(task);
        }
        toolMap.set(event.toolCallId, {
          id: event.toolCallId,
          name: event.toolName,
          args: prev?.args || {},
          status: event.isError ? "error" : "success",
          resultText,
          durationMs: event.durationMs,
          modifiedPath,
          changeSummary: resObj?.details?.changeSummary,
          rollbackSnapshotId: resObj?.details?.rollbackSnapshotId,
          rollbackPath: resObj?.details?.rollbackPath || modifiedPath,
        });
        emitUpdate();
      }
    });

    try {
      emitUpdate();
      const basePromptText = options.userMessage.content.trim()
        ? options.userMessage.content
        : options.images && options.images.length > 0
          ? "请查看并分析我发送的图片内容。"
          : "请读取并分析我附带的工作区文件。";
      const attachNote = options.userMessage.attachments?.length
        ? `\n\n[用户本次附带文件: ${options.userMessage.attachments.map((a) => a.path).join(", ")}]`
        : "";
      await this.agent.prompt(`${basePromptText}${attachNote}`, options.images);
      await this.agent.waitForIdle();
      await Promise.allSettled(pendingChangePromises);
      reportBurden();
    } catch (err) {
      currentAssistant.errorMessage = err instanceof Error ? err.message : String(err);
    } finally {
      unsubscribe();
      currentAssistant.isStreaming = false;
      // 仅当仍是当前最新活跃轮次时才提交收尾更新与结束回调，避免已被新轮次取代的旧运行串写消息或提前关闭流式状态
      if (this.activeRunSeq === runSeq) {
        emitUpdate();
        this.activeSessionId = null;
        this.agent = null;
        this.callbacks.onRunFinished(options.sessionId);
      }
    }
  }
}
