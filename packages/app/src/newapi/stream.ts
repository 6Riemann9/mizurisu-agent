import type { StreamFn } from "@earendil-works/pi-agent-core";
import type {
  Api,
  AssistantMessage,
  AssistantMessageEvent,
  Model,
  SimpleStreamOptions,
  TranscriptContext,
} from "@earendil-works/pi-ai";
import { AssistantMessageEventStream } from "@earendil-works/pi-ai/utils/event-stream";

type ApiModule = {
  streamSimple: (
    model: Model<Api>,
    context: TranscriptContext,
    options?: SimpleStreamOptions
  ) => AssistantMessageEventStream;
};

export interface StreamRetryOptions {
  maxRetries?: number;
  retryDelaysMs?: number[];
  loadApi?: (api: Api) => Promise<ApiModule>;
}

const RETRYABLE_STREAM_ERROR_RE =
  /(?:upstream\s+http\/?2\s+stream|http\/?2\s+stream|stream\s+failed|rst_stream|goaway|stream\s+closed|unexpected\s+eof|socket\s+disconnected|tls\s+connection|tls\s*握手|econnreset|etimedout|epipe|connection\s+reset|failed\s+to\s+fetch|network\s*error|network\s+request\s+failed|load\s+failed|502\s+bad\s+gateway|503\s+service|504\s+gateway|upstream.*(?:reset|closed|timeout|eof|failed))/i;

/**
 * 判断流式请求失败信息是否属于上游 HTTP/2 流波动、TLS 断连或网关瞬时中断
 */
export function isRetryableStreamError(message: string): boolean {
  return RETRYABLE_STREAM_ERROR_RE.test(message || "");
}

function eventCarriesSubstantiveContent(event: AssistantMessageEvent): boolean {
  switch (event.type) {
    case "text_delta":
    case "thinking_delta":
      return Boolean(event.delta);
    case "text_end":
    case "thinking_end":
      return Boolean(event.content);
    case "toolcall_start":
    case "toolcall_delta":
    case "toolcall_end":
    case "done":
      return true;
    default:
      return false;
  }
}

async function sleepWithSignal(ms: number, signal?: AbortSignal): Promise<void> {
  if (signal?.aborted) {
    throw new Error("请求已取消");
  }
  if (ms <= 0) return;
  await new Promise<void>((resolve, reject) => {
    const onAbort = () => {
      clearTimeout(timer);
      reject(new Error("请求已取消"));
    };
    const timer = setTimeout(() => {
      signal?.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    signal?.addEventListener("abort", onAbort, { once: true });
  });
}

async function loadBrowserSafeApi(api: Api): Promise<ApiModule> {
  switch (api) {
    case "openai-responses":
      return (await import("@earendil-works/pi-ai/api/openai-responses")) as unknown as ApiModule;
    case "anthropic-messages":
      return (await import("@earendil-works/pi-ai/api/anthropic-messages")) as unknown as ApiModule;
    case "google-generative-ai":
      return (await import("@earendil-works/pi-ai/api/google-generative-ai")) as unknown as ApiModule;
    case "openai-completions":
    default:
      return (await import("@earendil-works/pi-ai/api/openai-completions")) as unknown as ApiModule;
  }
}

function makeErrorAssistantMessage(
  model: Model<Api>,
  errorMessage: string,
  reason: "error" | "aborted"
): AssistantMessage {
  return {
    role: "assistant",
    content: [],
    api: model.api,
    provider: model.provider,
    model: model.id,
    usage: {
      input: 0,
      output: 0,
      cacheRead: 0,
      cacheWrite: 0,
      totalTokens: 0,
      cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, total: 0 },
    },
    stopReason: reason,
    errorMessage,
    timestamp: Date.now(),
  };
}

/**
 * 构建供 Pi Agent 使用的浏览器安全 StreamFn：
 * - 按 model.api 动态按需加载 4 个浏览器原生安全的 pi-ai 子模块
 * - 注入平台原生 fetch（Tauri / Capacitor 自动绕过 CORS）
 * - 在尚未向前端吐出任何实质内容前遭遇 HTTP/2 流中断/TLS/网关瞬断时自动退避重连
 * - 严格遵守 StreamFn 契约：绝不向外抛异常，错误通过 EventStream 发送
 */
export function createNewApiStreamFn(
  getFetch: () => typeof fetch,
  retryOptions: StreamRetryOptions = {}
): StreamFn {
  const maxRetries = retryOptions.maxRetries ?? 2;
  const retryDelays = retryOptions.retryDelaysMs ?? [800, 1800];
  const resolveApiModule = retryOptions.loadApi ?? loadBrowserSafeApi;

  return (model, context, options) => {
    const outer = new AssistantMessageEventStream();

    (async () => {
      if (!model.baseUrl) {
        throw new Error("未配置 New-API 站点地址，请先在设置中填写");
      }
      if (!options?.apiKey) {
        throw new Error("未配置 New-API Key，请先在设置中填写");
      }

      const apiMod = await resolveApiModule(model.api);

      for (let attempt = 0; attempt <= maxRetries; attempt++) {
        let hasEmittedContent = false;
        const bufferedPreEvents: AssistantMessageEvent[] = [];
        let finalMessage: AssistantMessage | undefined;
        let retryErrorMsg: string | null = null;

        try {
          const inner = apiMod.streamSimple(model, context, {
            ...options,
            fetch: options.fetch ?? getFetch(),
          });

          for await (const event of inner) {
            if (event.type === "error") {
              finalMessage = event.error;
              const errMsg = event.error?.errorMessage || "";
              if (
                !hasEmittedContent &&
                event.reason !== "aborted" &&
                !options?.signal?.aborted &&
                attempt < maxRetries &&
                isRetryableStreamError(errMsg)
              ) {
                retryErrorMsg = errMsg;
                break;
              }
              for (const pre of bufferedPreEvents) {
                outer.push(pre);
              }
              bufferedPreEvents.length = 0;
              outer.push(event);
              outer.end(finalMessage);
              return;
            }

            if (!hasEmittedContent && !eventCarriesSubstantiveContent(event)) {
              bufferedPreEvents.push(event);
              continue;
            }

            if (!hasEmittedContent) {
              hasEmittedContent = true;
              for (const pre of bufferedPreEvents) {
                outer.push(pre);
              }
              bufferedPreEvents.length = 0;
            }

            outer.push(event);
            if (event.type === "done") {
              finalMessage = event.message;
            }
          }

          if (retryErrorMsg !== null) {
            await sleepWithSignal(retryDelays[Math.min(attempt, retryDelays.length - 1)] ?? 800, options?.signal);
            continue;
          }

          if (!finalMessage && typeof inner.result === "function") {
            finalMessage = await inner.result();
          }

          if (!hasEmittedContent && bufferedPreEvents.length > 0) {
            for (const pre of bufferedPreEvents) {
              outer.push(pre);
            }
            bufferedPreEvents.length = 0;
          }

          outer.end(finalMessage);
          return;
        } catch (err) {
          const errMsg = err instanceof Error ? err.message : String(err);
          if (
            !hasEmittedContent &&
            !options?.signal?.aborted &&
            attempt < maxRetries &&
            isRetryableStreamError(errMsg)
          ) {
            await sleepWithSignal(retryDelays[Math.min(attempt, retryDelays.length - 1)] ?? 800, options?.signal);
            continue;
          }
          for (const pre of bufferedPreEvents) {
            outer.push(pre);
          }
          throw err;
        }
      }
    })().catch((err) => {
      const reason = options?.signal?.aborted ? "aborted" : "error";
      const message = makeErrorAssistantMessage(
        model,
        err instanceof Error ? err.message : String(err),
        reason
      );
      outer.push({ type: "error", reason, error: message });
      outer.end(message);
    });

    return outer;
  };
}
