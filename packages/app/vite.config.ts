import type { IncomingMessage, ServerResponse } from "node:http";
import https from "node:https";
import { defineConfig, loadEnv, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";

const MAX_LOCAL_PROXY_BYTES = 1536 * 1024;

function isPrivateIpv4(host: string): boolean {
  const parts = host.split(".");
  if (parts.length !== 4 || !parts.every((p) => /^\d{1,3}$/.test(p))) return false;
  const nums = parts.map(Number);
  if (nums.some((n) => n < 0 || n > 255)) return true;
  const [a, b] = nums;
  if (a === 0 || a === 10 || a === 127) return true;
  if (a === 169 && b === 254) return true;
  if (a === 172 && b >= 16 && b <= 31) return true;
  if (a === 192 && b === 168) return true;
  if (a === 100 && b >= 64 && b <= 127) return true;
  if (a >= 224) return true;
  return false;
}

function isSafePublicProxyTarget(rawUrl: string): URL | null {
  try {
    const parsed = new URL(rawUrl.trim());
    if (parsed.protocol !== "http:" && parsed.protocol !== "https:") return null;
    if (parsed.username || parsed.password) return null;
    const host = parsed.hostname.replace(/^\[|\]$/g, "").replace(/\.$/, "").toLowerCase();
    if (!host) return null;
    if (
      host === "localhost" ||
      host.endsWith(".localhost") ||
      host.endsWith(".local") ||
      host.endsWith(".internal")
    ) {
      return null;
    }
    if (isPrivateIpv4(host)) return null;
    if (
      host.includes(":") &&
      (host === "::" ||
        host === "::1" ||
        host.startsWith("fe80:") ||
        host.startsWith("fc") ||
        host.startsWith("fd") ||
        host.startsWith("::ffff:"))
    ) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

async function fetchPublicUrlWithSafeRedirects(initialUrl: URL): Promise<Response> {
  let current = initialUrl;
  for (let hop = 0; hop <= 3; hop++) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 15000);
    try {
      const res = await fetch(current.toString(), {
        method: "GET",
        redirect: "manual",
        signal: controller.signal,
        headers: {
          "User-Agent":
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
          Accept:
            "text/html,application/xhtml+xml,application/xml;q=0.9,application/json;q=0.8,*/*;q=0.5",
          "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
        },
      });
      if (res.status >= 300 && res.status < 400) {
        const loc = res.headers.get("location");
        if (!loc || hop === 3) return res;
        const resolved = new URL(loc, current).toString();
        const safeNext = isSafePublicProxyTarget(resolved);
        if (!safeNext) {
          throw new Error("重定向目标命中本地或内网地址限制");
        }
        current = safeNext;
        continue;
      }
      return res;
    } finally {
      clearTimeout(timer);
    }
  }
  throw new Error("网页重定向次数过多");
}

/** 仅限本地开发态使用的只读网页代理（绕过纯浏览器 CORS，带严格公网/SSRF 校验） */
function mizurisuLocalWebProxyPlugin(): Plugin {
  return {
    name: "mizurisu-local-web-proxy",
    configureServer(server) {
      server.middlewares.use(
        "/api/web-proxy",
        async (req: IncomingMessage, res: ServerResponse) => {
          if ((req.method || "GET").toUpperCase() !== "GET") {
            res.writeHead(405, { "Content-Type": "application/json; charset=utf-8" });
            res.end(JSON.stringify({ error: "仅支持 GET 请求" }));
            return;
          }

          const reqUrl = new URL(req.url || "/", "http://127.0.0.1");
          const rawTarget = reqUrl.searchParams.get("url") || "";
          const safeTarget = isSafePublicProxyTarget(rawTarget);
          if (!safeTarget) {
            res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
            res.end(JSON.stringify({ error: "目标 URL 不合法或命中本地/内网地址保护规则" }));
            return;
          }

          try {
            const upstream = await fetchPublicUrlWithSafeRedirects(safeTarget);
            const reader = upstream.body?.getReader();
            const chunks: Uint8Array[] = [];
            let total = 0;
            if (reader) {
              while (true) {
                const { done, value } = await reader.read();
                if (done) break;
                if (!value) continue;
                const remain = MAX_LOCAL_PROXY_BYTES - total;
                if (remain <= 0) {
                  await reader.cancel().catch(() => undefined);
                  break;
                }
                const slice = value.byteLength > remain ? value.subarray(0, remain) : value;
                chunks.push(slice);
                total += slice.byteLength;
                if (value.byteLength > remain) {
                  await reader.cancel().catch(() => undefined);
                  break;
                }
              }
            }
            const merged = new Uint8Array(total);
            let offset = 0;
            for (const c of chunks) {
              merged.set(c, offset);
              offset += c.byteLength;
            }
            const text = new TextDecoder("utf-8", { fatal: false }).decode(merged);
            res.writeHead(upstream.status, {
              "Content-Type": "text/plain; charset=utf-8",
            });
            res.end(text);
          } catch (err) {
            const msg = err instanceof Error ? err.message : String(err);
            const status = msg.includes("内网地址") ? 403 : 502;
            res.writeHead(status, { "Content-Type": "application/json; charset=utf-8" });
            res.end(JSON.stringify({ error: `本地网页抓取代理请求失败: ${msg}` }));
          }
        }
      );
    },
  };
}

function rewriteProxyCookies(proxyRes: { headers: Record<string, unknown> }) {
  const raw = proxyRes.headers["set-cookie"];
  if (!raw) return;
  const list = Array.isArray(raw) ? raw : [String(raw)];
  proxyRes.headers["set-cookie"] = list.map((cookie) =>
    String(cookie)
      .replace(/;\s*Domain=[^;]+/gi, "")
      .replace(/;\s*Secure/gi, "")
      .replace(/;\s*SameSite=Strict/gi, "; SameSite=Lax")
  );
}

export default defineConfig(({ mode }) => {
  const env = loadEnv(mode, process.cwd(), "");
  const defaultProxyTarget = (
    env.VITE_DEFAULT_NEWAPI_URL ||
    process.env.VITE_DEFAULT_NEWAPI_URL ||
    "https://www.mizurisu.com"
  ).trim();

  // 本地开发代理禁用 keepAlive 并固定 IPv4，避免 TUN/Cloudflare 复用半开连接触发 TLS 断连
  const proxyAgent = defaultProxyTarget.toLowerCase().startsWith("https://")
    ? new https.Agent({ keepAlive: false, family: 4 })
    : undefined;

  const sharedProxy = defaultProxyTarget
    ? {
        target: defaultProxyTarget,
        changeOrigin: true,
        secure: true,
        agent: proxyAgent,
        proxyTimeout: 30000,
        timeout: 30000,
        configure: (proxy: {
          on: (event: string, cb: (...args: unknown[]) => void) => void;
        }) => {
          proxy.on("proxyRes", (proxyRes) => {
            rewriteProxyCookies(proxyRes as { headers: Record<string, unknown> });
          });
          proxy.on("error", (err, _req, res) => {
            const error = err as Error;
            const serverRes = res as ServerResponse | undefined;
            if (serverRes && !serverRes.headersSent && typeof serverRes.writeHead === "function") {
              serverRes.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
              serverRes.end(
                JSON.stringify({
                  error: {
                    message: `代理连接上游站点网络/TLS 握手失败（请稍后重试或检查本机代理节点）: ${error?.message || "连接断开"}`,
                  },
                })
              );
            }
          });
        },
      }
    : undefined;

  return {
    base: "./",
    plugins: [react(), tailwindcss(), mizurisuLocalWebProxyPlugin()],
    resolve: {
      alias: {
        "@": "/src",
      },
    },
    server: sharedProxy
      ? {
          proxy: {
            "/api": sharedProxy,
            "/v1": sharedProxy,
            "/v1beta": sharedProxy,
          },
        }
      : undefined,
    build: {
      target: "es2022",
      chunkSizeWarningLimit: 2500,
    },
  };
});
