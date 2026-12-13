import {
  Archive,
  ArrowUpRight,
  Check,
  ChevronDown,
  ChevronRight,
  ExternalLink,
  FileDown,
  FolderOpen,
  Loader2,
  Lock,
  LogOut,
  MessageSquare,
  MessageSquarePlus,
  Pencil,
  Plus,
  RefreshCw,
  ScrollText,
  Search,
  Settings,
  ShieldAlert,
  Trash2,
  Unlock,
  Upload,
  Wand2,
  X,
} from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { matchesProtectedPath } from "../../agent/extensions";
import { BUILTIN_SKILLS } from "../../agent/skills";
import { formatQuotaDisplay, maskApiKey } from "../../newapi/auth";
import { getMizurisuConsoleLinks } from "../../newapi/client";
import {
  buildSlidesHtmlDocument,
  createExcelWorkbook,
  createWordDocument,
} from "../../office";
import { getPlatformAdapter } from "../../platform";
import { workspaceVfs } from "../../storage/workspace-vfs";
import { useAppStore } from "../../store/useAppStore";
import type { ChatSession, WorkspaceFileMeta } from "../../types";
import { FileIcon, formatFileSize } from "../common/FileBadge";
import { Button, Kbd, Tooltip, cn } from "../ui";

/** 生成工作区不重名的目标文件路径（如 新建表格.xlsx -> 新建表格_2.xlsx） */
async function resolveUniqueWorkspacePath(
  baseName: string,
  ext: string
): Promise<string> {
  const initialPath = `${baseName}${ext}`;
  if (!(await workspaceVfs.exists(initialPath))) {
    return initialPath;
  }
  let index = 2;
  while (index < 1000) {
    const candidate = `${baseName}_${index}${ext}`;
    if (!(await workspaceVfs.exists(candidate))) {
      return candidate;
    }
    index += 1;
  }
  return `${baseName}_${Date.now()}${ext}`;
}

export function Sidebar({
  className = "",
  onUseSkillPrompt,
}: {
  className?: string;
  onUseSkillPrompt?: (prompt: string, skillId: string) => void;
}) {
  const {
    config,
    settings,
    billing,
    billingLoading,
    authSession,
    authBusy,
    sessions,
    activeSessionId,
    runningSessionIds,
    unreadCompletedSessionIds,
    pendingApprovalsBySession,
    pendingQuestionnairesBySession,
    projectInstructionPath,
    files,
    activePreviewPath,
    customSkills,
    activeSkillId,
    createSession,
    selectSession,
    deleteSession,
    renameSession,
    exportSessionMarkdown,
    openPreview,
    openOrCreateProjectInstructions,
    uploadFilesToWorkspace,
    deleteWorkspaceFile,
    renameWorkspaceFile,
    exportWorkspaceZip,
    refreshBilling,
    refreshAccountSession,
    setActiveSkill,
    setSettingsOpen,
    setCommandPaletteOpen,
    mountNativeDirectory,
    workspaces,
    activeWorkspaceId,
    createWorkspace,
    switchWorkspace,
    openNativeFolderWorkspace,
    toggleProtectedPath,
    pushToast,
    logout,
  } = useAppStore();

  const fileInputRef = useRef<HTMLInputElement>(null);
  const createMenuRef = useRef<HTMLDivElement>(null);
  const workspaceMenuRef = useRef<HTMLDivElement>(null);
  const [filesOpen, setFilesOpen] = useState(true);
  const [chatsOpen, setChatsOpen] = useState(true);
  // 默认折叠低频办公技能分组，减少首屏侧栏视觉噪声
  const [skillsOpen, setSkillsOpen] = useState(false);
  const [dragOverFiles, setDragOverFiles] = useState(false);
  const [createMenuOpen, setCreateMenuOpen] = useState(false);
  const [workspaceMenuOpen, setWorkspaceMenuOpen] = useState(false);
  const [creatingWorkspace, setCreatingWorkspace] = useState(false);
  const [newWorkspaceName, setNewWorkspaceName] = useState("");
  const [creatingDoc, setCreatingDoc] = useState(false);

  // 工作区搜索、ZIP 导出、防误删二次确认与文件/会话行内重命名状态
  const [fileQuery, setFileQuery] = useState("");
  const [exportingZip, setExportingZip] = useState(false);
  const [confirmDeletePath, setConfirmDeletePath] = useState<string | null>(null);
  const confirmDeleteTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const [editingFilePath, setEditingFilePath] = useState<string | null>(null);
  const [editingFileName, setEditingFileName] = useState("");
  const [renamingFile, setRenamingFile] = useState(false);
  const [editingSessionId, setEditingSessionId] = useState<string | null>(null);
  const [editingSessionTitle, setEditingSessionTitle] = useState("");
  const [renamingSession, setRenamingSession] = useState(false);

  useEffect(() => {
    return () => {
      if (confirmDeleteTimerRef.current) {
        clearTimeout(confirmDeleteTimerRef.current);
      }
    };
  }, []);

  // 点击外部或按 Esc 时关闭新建文档/工作区切换下拉菜单
  useEffect(() => {
    if (!createMenuOpen && !workspaceMenuOpen) return;
    const handleMouseDown = (e: MouseEvent) => {
      if (createMenuRef.current && !createMenuRef.current.contains(e.target as Node)) {
        setCreateMenuOpen(false);
      }
      if (workspaceMenuRef.current && !workspaceMenuRef.current.contains(e.target as Node)) {
        setWorkspaceMenuOpen(false);
        setCreatingWorkspace(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") {
        e.preventDefault();
        setCreateMenuOpen(false);
        setWorkspaceMenuOpen(false);
        setCreatingWorkspace(false);
      }
    };
    document.addEventListener("mousedown", handleMouseDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handleMouseDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [createMenuOpen, workspaceMenuOpen]);

  /** 一键新建工作区 Office / Markdown 文档并立即在右侧工作台打开 */
  const handleCreateDocument = async (
    kind: "excel" | "word" | "slides" | "markdown"
  ) => {
    if (creatingDoc) return;
    setCreateMenuOpen(false);
    setCreatingDoc(true);
    try {
      let newPath = "";
      if (kind === "excel") {
        newPath = await resolveUniqueWorkspacePath("新建表格", ".xlsx");
        const bytes = await createExcelWorkbook({
          sheets: [
            {
              name: "工作表1",
              headers: ["项目", "负责人", "金额", "状态"],
              rows: [
                ["示例项目 A", "张三", 12800, "进行中"],
                ["示例项目 B", "李四", 24600, "已完成"],
                ["合计", "-", { formula: "SUM(C2:C3)", result: 37400 }, "汇总"],
              ],
              freezeHeader: true,
              columnWidths: [20, 14, 16, 14],
              numberFormats: { 2: "#,##0.00" },
            },
          ],
        });
        await workspaceVfs.writeBytes(newPath, bytes, {
          snapshotNote: "新建 Excel 表格",
        });
      } else if (kind === "word") {
        newPath = await resolveUniqueWorkspacePath("新建文档", ".docx");
        const docTitle = newPath.replace(/\.docx$/i, "");
        const bytes = await createWordDocument({
          title: docTitle,
          subtitle: "Mizurisu Agent 协同文档 · 支持在线排版与导出",
          headerText: docTitle,
          showPageNumbers: true,
          blocks: [
            { type: "heading", level: 2, text: "一、背景与目标" },
            {
              type: "paragraph",
              text: "在此补充文档背景、核心目标或工作进展，也可以在左侧对话区让 AI 协助扩写与润色。",
            },
            { type: "heading", level: 2, text: "二、任务清单" },
            {
              type: "table",
              headers: ["事项", "负责人", "时间节点", "备注"],
              rows: [
                ["", "", "", ""],
                ["", "", "", ""],
              ],
            },
            { type: "heading", level: 2, text: "三、结论与下一步" },
            {
              type: "paragraph",
              text: "在此填写阶段总结与下一步计划。",
            },
          ],
        });
        await workspaceVfs.writeBytes(newPath, bytes, {
          snapshotNote: "新建 Word 文档",
        });
      } else if (kind === "slides") {
        newPath = await resolveUniqueWorkspacePath("新建演示", ".slides.html");
        const deckTitle = newPath.replace(/\.slides\.html$/i, "");
        const themeId =
          settings.theme === "light" ? "swiss-editorial" : "apple-keynote";
        const html = buildSlidesHtmlDocument({
          title: deckTitle,
          theme: themeId,
          slides: [
            {
              title: deckTitle,
              archetype: "cover-editorial",
              notes: "封面页：开启顶部「双击改字」即可直接修改标题、副题与指标，右侧线框随 5 套高定风格自动切换。",
              html: `
<div class="cover-editorial">
  <div class="cover-editorial-grid">
    <div class="cover-editorial-main">
      <div class="slide-kicker" style="margin-bottom: 36px;">ISSUE 01 &nbsp;&middot;&nbsp; EXECUTIVE BRIEFING</div>
      <h1 class="slide-h1" style="margin-bottom: 24px;">${deckTitle}</h1>
      <div class="font-code" style="font-size: 13px; letter-spacing: 0.12em; color: var(--slide-accent); margin-bottom: 34px;">
        ARCHITECTURAL CLARITY &middot; 1280×720 EDITORIAL GRID
      </div>
      <p class="slide-lead" style="max-width: 480px; margin-top: 0;">
        剥离冗余圆角卡片与装饰线。可直接切换 5 套高定主题、双击改字并一键导出原生可编辑 PPTX。
      </p>
    </div>

    <div class="cover-editorial-visual">
      <svg viewBox="0 0 440 490" width="440" height="490" aria-label="16:9 编辑部结构网格线框">
        <rect x="0.5" y="0.5" width="439" height="489" fill="none" class="svg-rule" stroke-width="1" />
        <line x1="220" y1="0" x2="220" y2="490" class="svg-rule" stroke-width="0.75" />
        <line x1="0" y1="245" x2="440" y2="245" class="svg-rule" stroke-width="0.75" stroke-dasharray="3 4" />
        <rect x="44" y="68" width="286" height="161" class="svg-surface svg-rule-strong" fill-opacity="0.55" stroke-width="1" />
        <rect x="110" y="138" width="286" height="161" fill="none" class="svg-rule-strong" stroke-width="1" />
        <text x="58" y="92" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.4" class="svg-subtle">40% WHITESPACE</text>
        <rect x="308" y="314" width="88" height="124" class="svg-accent" />
        <text x="318" y="424" font-family="JetBrains Mono, Consolas, monospace" font-size="10" letter-spacing="1.2" class="svg-inverse-ink">FOCUS 01</text>
      </svg>
    </div>
  </div>

  <div class="cover-editorial-meta">
    <span>MIZURISU AGENT</span>
    <span>EDITORIAL TEMPLATE</span>
    <span>01 / 02</span>
  </div>
</div>`,
            },
            {
              title: "核心结论与关键指标达成",
              archetype: "metric-strip",
              notes: "内容页：无框发丝线指标带，双击舞台任意文字即可直接改写并失焦保存。",
              html: `
<div class="running-header">
  <span>01 &nbsp;&middot;&nbsp; KEY METRICS</span>
  <span>BENCHMARK OVERVIEW</span>
</div>

<div style="flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 32px;">
  <div>
    <div class="slide-kicker">EXECUTIVE SUMMARY</div>
    <h2 class="slide-h2">在此撰写直给结论的 Action Title，单页专注一项核心洞察</h2>
  </div>

  <div class="metric-strip">
    <div class="metric-col">
      <div class="metric-index">01 / BASELINE</div>
      <div class="metric-value">42%</div>
      <div class="metric-title">核心占比指标</div>
      <p class="metric-desc">可双击直接修改指标数值、口径标题与一句简明结论说明。</p>
    </div>

    <div class="metric-col">
      <div class="metric-index is-accent">02 / HIGHLIGHT</div>
      <div class="metric-value is-accent">+24.0%</div>
      <div class="metric-title">唯一焦点增长项</div>
      <p class="metric-desc">全页仅在核心决策数字点亮主题焦点色，建立清晰第一视觉入口。</p>
    </div>

    <div class="metric-col">
      <div class="metric-index">03 / NEXT STEP</div>
      <div class="metric-value">Q3</div>
      <div class="metric-title">下阶段关键节点</div>
      <p class="metric-desc">详细论据与数据溯源请沉淀至底部「演讲者备注」栏。</p>
    </div>
  </div>

  <div class="insight-line">
    <strong style="color: var(--slide-text);">提示：</strong>开启顶部「双击改字」即可就地编辑，完成后点「导出 PPTX」交付原生演示文件。
  </div>
</div>

<div class="running-footer">
  <span>${deckTitle}</span>
  <span>02 / 02</span>
</div>`,
            },
          ],
        });
        await workspaceVfs.writeText(newPath, html, {
          snapshotNote: "新建幻灯片模板",
        });
      } else {
        newPath = await resolveUniqueWorkspacePath("新建笔记", ".md");
        await workspaceVfs.writeText(newPath, "# 标题\n\n", {
          snapshotNote: "新建 Markdown 文档",
        });
      }

      setFilesOpen(true);
      openPreview(newPath);
      pushToast(`已创建 ${newPath}`, "success");
    } catch (err) {
      pushToast(
        `创建文档失败：${err instanceof Error ? err.message : String(err)}`,
        "error"
      );
    } finally {
      setCreatingDoc(false);
    }
  };

  const clearDeleteConfirm = () => {
    if (confirmDeleteTimerRef.current) {
      clearTimeout(confirmDeleteTimerRef.current);
      confirmDeleteTimerRef.current = null;
    }
    setConfirmDeletePath(null);
  };

  const armDeleteConfirm = (path: string) => {
    if (confirmDeleteTimerRef.current) {
      clearTimeout(confirmDeleteTimerRef.current);
    }
    setConfirmDeletePath(path);
    confirmDeleteTimerRef.current = setTimeout(() => {
      setConfirmDeletePath((cur) => (cur === path ? null : cur));
      confirmDeleteTimerRef.current = null;
    }, 3000);
  };

  const platform = getPlatformAdapter();
  const allSkills = [...BUILTIN_SKILLS, ...customSkills];
  const consoleLinks = getMizurisuConsoleLinks(config.baseUrl);
  const isNonGuest = Boolean(authSession && authSession.mode !== "guest");

  const normalizedFileQuery = fileQuery.trim().toLowerCase();
  const filteredFiles = normalizedFileQuery
    ? files.filter(
        (f) =>
          f.name.toLowerCase().includes(normalizedFileQuery) ||
          f.path.toLowerCase().includes(normalizedFileQuery)
      )
    : files;

  const uploadWorkspaceBatch = async (fileList: FileList) => {
    try {
      await uploadFilesToWorkspace(fileList);
    } catch (err) {
      pushToast(
        `导入文件失败：${err instanceof Error ? err.message : String(err)}`,
        "error"
      );
    }
  };

  const handleUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files?.length) {
      try {
        await uploadWorkspaceBatch(e.target.files);
      } finally {
        e.target.value = "";
      }
    }
  };

  const handleDeleteFile = async (path: string) => {
    clearDeleteConfirm();
    try {
      await deleteWorkspaceFile(path);
    } catch (err) {
      pushToast(
        `删除文件失败：${err instanceof Error ? err.message : String(err)}`,
        "error"
      );
    }
  };

  const handleDeleteSession = async (id: string) => {
    try {
      await deleteSession(id);
    } catch (err) {
      pushToast(
        `删除会话失败：${err instanceof Error ? err.message : String(err)}`,
        "error"
      );
    }
  };

  const handleExportZip = async () => {
    if (files.length === 0 || exportingZip) return;
    setExportingZip(true);
    try {
      await exportWorkspaceZip();
    } catch (err) {
      pushToast(err instanceof Error ? err.message : String(err), "error");
    } finally {
      setExportingZip(false);
    }
  };

  const startFileRename = (file: WorkspaceFileMeta) => {
    clearDeleteConfirm();
    setEditingSessionId(null);
    setEditingFilePath(file.path);
    setEditingFileName(file.name);
  };

  const cancelFileRename = () => {
    if (renamingFile) return;
    setEditingFilePath(null);
    setEditingFileName("");
  };

  const commitFileRename = async (file: WorkspaceFileMeta) => {
    if (renamingFile) return;
    const trimmed = editingFileName.trim();
    if (!trimmed) {
      pushToast("文件名不能为空", "error");
      return;
    }
    const parentDir = file.path.includes("/")
      ? file.path.slice(0, file.path.lastIndexOf("/") + 1)
      : "";
    const nextPath = trimmed.includes("/") ? trimmed : `${parentDir}${trimmed}`;
    if (nextPath === file.path) {
      setEditingFilePath(null);
      return;
    }
    setRenamingFile(true);
    try {
      await renameWorkspaceFile(file.path, nextPath);
      setEditingFilePath(null);
    } catch (err) {
      pushToast(err instanceof Error ? err.message : String(err), "error");
    } finally {
      setRenamingFile(false);
    }
  };

  const startSessionRename = (session: ChatSession) => {
    setEditingFilePath(null);
    setEditingSessionId(session.id);
    setEditingSessionTitle(session.title);
  };

  const cancelSessionRename = () => {
    if (renamingSession) return;
    setEditingSessionId(null);
    setEditingSessionTitle("");
  };

  const commitSessionRename = async (session: ChatSession) => {
    if (renamingSession) return;
    const nextTitle = editingSessionTitle.trim();
    if (!nextTitle) {
      pushToast("会话名称不能为空", "error");
      return;
    }
    if (nextTitle === session.title) {
      setEditingSessionId(null);
      return;
    }
    setRenamingSession(true);
    try {
      await renameSession(session.id, nextTitle);
      setEditingSessionId(null);
      pushToast("会话名称已更新", "success");
    } catch (err) {
      pushToast(err instanceof Error ? err.message : String(err), "error");
    } finally {
      setRenamingSession(false);
    }
  };

  const activeToken = authSession?.tokens.find(
    (t) => t.id === authSession.activeTokenId
  );

  const userName =
    authSession?.user?.displayName ||
    authSession?.user?.username ||
    authSession?.username ||
    (authSession?.mode === "guest" ? "离线访客" : "API Key 用户");

  const quotaDisplay = (() => {
    if (authSession?.mode === "guest") return "离线体验";
    if (authSession?.user) {
      return formatQuotaDisplay(
        authSession.user.quota,
        authSession.siteStatus
      );
    }
    if (billing?.supported && billing.remainingUsd !== undefined) {
      return `$${billing.remainingUsd.toFixed(2)}`;
    }
    if (config.apiKey) return "已连接";
    return "未配置";
  })();

  const tokenSubtitle = (() => {
    if (authSession?.mode === "guest") return "本地沙箱工作台";
    if (activeToken) {
      return `${activeToken.name} · ${maskApiKey(activeToken.key || activeToken.maskedKey)}`;
    }
    if (authSession?.activeApiKey) {
      return maskApiKey(authSession.activeApiKey);
    }
    if (config.apiKey) {
      return maskApiKey(config.apiKey);
    }
    return "无活动令牌";
  })();

  const isConnected = Boolean(authSession && authSession.mode !== "guest" && config.apiKey);
  const currentWorkspace =
    workspaces.find((w) => w.id === activeWorkspaceId) ?? workspaces[0];
  const workspaceSessions = sessions.filter(
    (s) => (s.workspaceId || "default") === activeWorkspaceId
  );

  // 侧栏紧凑列表项样式（28px 行高、线性中等字重选中态与左侧 2px 强调竖条）
  const listRowBaseClass =
    "relative group h-7 px-2 rounded-[5px] flex items-center justify-between gap-1.5 text-[12px] cursor-pointer transition-colors duration-150";
  const listRowActiveClass =
    "bg-[var(--bg-active)] text-[var(--text-primary)] font-linear-medium before:content-[''] before:absolute before:left-0 before:top-1.5 before:bottom-1.5 before:w-[2px] before:rounded-full before:bg-[var(--accent)]";
  const listRowIdleClass =
    "text-[var(--text-secondary)] hover:bg-[var(--bg-hover)] hover:text-[var(--text-primary)]";
  const sectionCountBadgeClass =
    "px-1.5 py-px rounded-full bg-[var(--surface-subtle)] border border-[var(--border-hairline)]/70 text-[10px] tabular-nums text-[var(--text-muted)] leading-tight shrink-0";

  return (
    <aside
      className={cn(
        "flex flex-col bg-[var(--bg-sidebar)] border-r border-[var(--border-hairline)] h-full min-h-0 select-none",
        className
      )}
    >
      {/* 顶部动作：多项目工作区切换 + 新建会话与 ⌘K 搜索入口 */}
      <div className="p-2 space-y-1 border-b border-[var(--border-hairline)]/60 shrink-0">
        <div className="relative" ref={workspaceMenuRef}>
          <button
            type="button"
            onClick={() => setWorkspaceMenuOpen((v) => !v)}
            aria-expanded={workspaceMenuOpen}
            className="w-full h-7 px-2 rounded-md border border-[var(--border-hairline)] bg-[var(--bg-canvas)] hover:border-[var(--border-strong)] flex items-center justify-between gap-1.5 text-[11.5px] transition cursor-pointer linear-focus-ring"
          >
            <span className="flex items-center gap-1.5 min-w-0">
              <FolderOpen className="w-3.5 h-3.5 text-[var(--accent)] shrink-0" />
              <span className="font-linear-medium text-[var(--text-primary)] truncate">
                {currentWorkspace?.name || "默认工作区"}
              </span>
              {currentWorkspace?.nativeDir && (
                <span className="text-[9.5px] px-1 rounded bg-[var(--accent-soft)] text-[var(--accent)] shrink-0">
                  本地
                </span>
              )}
            </span>
            <ChevronDown className="w-3 h-3 text-[var(--text-muted)] shrink-0" />
          </button>

          {workspaceMenuOpen && (
            <div className="absolute left-0 right-0 top-8 rounded-lg border border-[var(--border-strong)] bg-[var(--bg-elevated)] shadow-[var(--shadow-popover)] z-40 p-1 space-y-0.5">
              <div className="px-2 py-1 text-[10px] font-linear-medium text-[var(--text-muted)] border-b border-[var(--border-hairline)]/60">
                切换项目工作区
              </div>
              <div className="max-h-40 overflow-y-auto space-y-0.5 pt-0.5">
                {workspaces.map((ws) => {
                  const isCurrent = ws.id === activeWorkspaceId;
                  return (
                    <button
                      key={ws.id}
                      type="button"
                      onClick={() => {
                        setWorkspaceMenuOpen(false);
                        void switchWorkspace(ws.id);
                      }}
                      className={cn(
                        "w-full h-7 px-2 rounded flex items-center justify-between gap-2 text-left text-[11.5px] transition cursor-pointer",
                        isCurrent
                          ? "bg-[var(--bg-active)] text-[var(--text-primary)] font-linear-medium"
                          : "text-[var(--text-secondary)] hover:bg-[var(--bg-hover)] hover:text-[var(--text-primary)]"
                      )}
                    >
                      <span className="truncate">{ws.name}</span>
                      <span className="flex items-center gap-1 shrink-0">
                        {ws.nativeDir && (
                          <span className="text-[9.5px] font-mono text-[var(--text-muted)]">
                            磁盘
                          </span>
                        )}
                        {isCurrent && <Check className="w-3 h-3 text-[var(--accent)]" />}
                      </span>
                    </button>
                  );
                })}
              </div>

              <div className="pt-1 border-t border-[var(--border-hairline)]/60 space-y-1">
                {!creatingWorkspace ? (
                  <button
                    type="button"
                    onClick={() => setCreatingWorkspace(true)}
                    className="w-full h-7 px-2 rounded flex items-center gap-1.5 text-[11.5px] text-[var(--text-secondary)] hover:bg-[var(--bg-hover)] hover:text-[var(--text-primary)] cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>新建隔离工作区</span>
                  </button>
                ) : (
                  <div className="flex items-center gap-1 p-1">
                    <input
                      type="text"
                      autoFocus
                      value={newWorkspaceName}
                      onChange={(e) => setNewWorkspaceName(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === "Enter" && newWorkspaceName.trim()) {
                          const name = newWorkspaceName.trim();
                          setNewWorkspaceName("");
                          setCreatingWorkspace(false);
                          setWorkspaceMenuOpen(false);
                          void createWorkspace(name);
                        }
                      }}
                      placeholder="输入项目名称..."
                      className="flex-1 min-w-0 h-6 px-1.5 rounded border border-[var(--border-hairline)] bg-[var(--bg-canvas)] text-[11px] outline-none"
                    />
                    <Button
                      variant="primary"
                      size="xs"
                      onClick={() => {
                        if (!newWorkspaceName.trim()) return;
                        const name = newWorkspaceName.trim();
                        setNewWorkspaceName("");
                        setCreatingWorkspace(false);
                        setWorkspaceMenuOpen(false);
                        void createWorkspace(name);
                      }}
                    >
                      创建
                    </Button>
                  </div>
                )}

                {platform.canMountNativeDir && (
                  <button
                    type="button"
                    onClick={() => {
                      setWorkspaceMenuOpen(false);
                      void openNativeFolderWorkspace();
                    }}
                    className="w-full h-7 px-2 rounded flex items-center gap-1.5 text-[11.5px] text-[var(--accent)] hover:bg-[var(--accent-soft)] cursor-pointer"
                  >
                    <FolderOpen className="w-3.5 h-3.5" />
                    <span>打开本机文件夹工作区...</span>
                  </button>
                )}
              </div>
            </div>
          )}
        </div>

        <Tooltip content="新建会话并聚焦输入框" shortcut="C" side="right">
          <Button
            variant="secondary"
            size="sm"
            onClick={() => {
              createSession()
                .then(() =>
                  setTimeout(() => {
                    window.dispatchEvent(new CustomEvent("mizurisu:focus-composer"));
                  }, 30)
                )
                .catch(() => undefined);
            }}
            className="w-full justify-start px-2 text-[12px]"
          >
            <MessageSquarePlus className="w-3.5 h-3.5 text-[var(--text-secondary)] shrink-0" />
            <span>新建会话</span>
          </Button>
        </Tooltip>

        <Button
          variant="ghost"
          size="sm"
          onClick={() => setCommandPaletteOpen(true)}
          className="w-full justify-between px-2 text-[12px] text-[var(--text-muted)] hover:text-[var(--text-secondary)]"
        >
          <span className="flex items-center gap-2 min-w-0 truncate">
            <Search className="w-3.5 h-3.5 shrink-0" />
            <span className="truncate">快速跳转 / 命令</span>
          </span>
          <Kbd keys={["Mod", "K"]} />
        </Button>
      </div>

      {/* 中部：扁平分区折叠列表 (28px h-7 精密行高) */}
      <div className="flex-1 overflow-y-auto px-1.5 py-2 space-y-3 min-h-0">
        {/* 分区 1：工作区文件 */}
        <section
          onDragOver={(e) => {
            e.preventDefault();
            setDragOverFiles(true);
          }}
          onDragLeave={() => setDragOverFiles(false)}
          onDrop={async (e) => {
            e.preventDefault();
            setDragOverFiles(false);
            if (e.dataTransfer.files?.length) {
              await uploadWorkspaceBatch(e.dataTransfer.files);
            }
          }}
          className={cn(
            "rounded-md transition-colors",
            dragOverFiles && "ring-1 ring-[var(--accent)] bg-[var(--accent-soft)]"
          )}
        >
          <div
            onClick={() => setFilesOpen((v) => !v)}
            className="h-6 px-1.5 flex items-center justify-between gap-1 text-[11px] font-linear-medium text-[var(--text-muted)] hover:text-[var(--text-secondary)] cursor-pointer"
          >
            <div className="flex items-center gap-1.5 min-w-0">
              {filesOpen ? (
                <ChevronDown className="w-3 h-3 shrink-0" />
              ) : (
                <ChevronRight className="w-3 h-3 shrink-0" />
              )}
              <span className="truncate">工作区文件</span>
              <span className={sectionCountBadgeClass}>{files.length}</span>
            </div>
            <div
              ref={createMenuRef}
              className="relative flex items-center gap-0.5 shrink-0"
              onClick={(e) => e.stopPropagation()}
            >
              <Tooltip content="新建 Excel / Word / 幻灯片 / Markdown" side="top">
                <Button
                  variant={createMenuOpen ? "secondary" : "ghost"}
                  size="xs"
                  disabled={creatingDoc}
                  onClick={() => setCreateMenuOpen((v) => !v)}
                  aria-haspopup="menu"
                  aria-expanded={createMenuOpen}
                  aria-label="新建文档"
                  className={cn(
                    "h-5 px-1.5 rounded-[4px] gap-0.5 text-[11px]",
                    createMenuOpen
                      ? "bg-[var(--bg-active)] text-[var(--text-primary)]"
                      : "text-[var(--text-secondary)] hover:text-[var(--text-primary)]"
                  )}
                >
                  {creatingDoc ? (
                    <Loader2 className="w-3 h-3 animate-spin shrink-0" />
                  ) : (
                    <Plus className="w-3 h-3 shrink-0" />
                  )}
                  <span>新建</span>
                </Button>
              </Tooltip>
              <input
                ref={fileInputRef}
                type="file"
                multiple
                accept=".xlsx,.xls,.csv,.tsv,.docx,.pptx,.pdf,.md,.txt,.json,.png,.jpg,.jpeg,.webp"
                onChange={handleUpload}
                className="hidden"
              />
              <Tooltip content="导入 Office / 文档" side="top">
                <Button
                  variant="ghost"
                  size="icon-sm"
                  onClick={() => fileInputRef.current?.click()}
                  aria-label="导入 Office / 文档"
                  className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                >
                  <Upload className="w-3 h-3" />
                </Button>
              </Tooltip>
              <Tooltip
                content={files.length === 0 ? "暂无文件可打包" : "打包导出 ZIP"}
                side="top"
              >
                <span className="inline-flex">
                  <Button
                    variant="ghost"
                    size="icon-sm"
                    disabled={files.length === 0 || exportingZip}
                    onClick={() => void handleExportZip()}
                    aria-label="打包导出 ZIP"
                    className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                  >
                    {exportingZip ? (
                      <Loader2 className="w-3 h-3 animate-spin" />
                    ) : (
                      <Archive className="w-3 h-3" />
                    )}
                  </Button>
                </span>
              </Tooltip>
              {platform.canMountNativeDir && (
                <Tooltip content="挂载本地目录" side="top">
                  <Button
                    variant="ghost"
                    size="icon-sm"
                    onClick={() => mountNativeDirectory()}
                    aria-label="挂载本地目录"
                    className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                  >
                    <FolderOpen className="w-3 h-3" />
                  </Button>
                </Tooltip>
              )}

              {createMenuOpen && (
                <div
                  role="menu"
                  aria-label="新建文档类型"
                  className="absolute right-0 top-6 w-48 rounded-lg border border-[var(--border-strong)] bg-[var(--bg-elevated)] shadow-[var(--shadow-popover)] z-30 py-1 overflow-hidden"
                >
                  <div className="px-2.5 py-1 text-[10px] font-linear-medium text-[var(--text-muted)] border-b border-[var(--border-hairline)]/70">
                    新建工作区文档
                  </div>
                  {(
                    [
                      {
                        kind: "excel",
                        category: "excel",
                        label: "Excel 表格",
                        ext: ".xlsx",
                      },
                      {
                        kind: "word",
                        category: "word",
                        label: "Word 文档",
                        ext: ".docx",
                      },
                      {
                        kind: "slides",
                        category: "slides",
                        label: "高颜值幻灯片",
                        ext: ".slides.html",
                      },
                      {
                        kind: "markdown",
                        category: "markdown",
                        label: "Markdown 文档",
                        ext: ".md",
                      },
                    ] as const
                  ).map((item) => (
                    <button
                      key={item.kind}
                      type="button"
                      role="menuitem"
                      onClick={() => void handleCreateDocument(item.kind)}
                      className="w-full px-2.5 py-1.5 flex items-center justify-between gap-2 text-left text-[12px] text-[var(--text-primary)] hover:bg-[var(--bg-hover)] transition-colors cursor-pointer linear-focus-ring"
                    >
                      <span className="flex items-center gap-2 min-w-0">
                        <FileIcon category={item.category} className="w-3.5 h-3.5 shrink-0" />
                        <span className="truncate">{item.label}</span>
                      </span>
                      <span className="text-[10px] font-mono text-[var(--text-muted)] shrink-0">
                        {item.ext}
                      </span>
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>

          {filesOpen && (
            <div className="mt-1 space-y-1">
              <div className="px-1">
                <Tooltip
                  content={
                    projectInstructionPath
                      ? `每次对话自动加载此规范文件 (${projectInstructionPath})，点击编辑`
                      : "创建 MIZURISU.md，每次对话自动加载项目口径与约束"
                  }
                  side="right"
                >
                  <button
                    type="button"
                    onClick={() => void openOrCreateProjectInstructions()}
                    className={cn(
                      "w-full h-6 px-2 rounded-[5px] flex items-center justify-between gap-1.5 text-[11px] transition cursor-pointer border",
                      projectInstructionPath
                        ? "border-[var(--accent)]/30 bg-[var(--accent-soft)]/50 text-[var(--accent)] hover:bg-[var(--accent-soft)]"
                        : "border-transparent bg-[var(--surface-subtle)] text-[var(--text-muted)] hover:bg-[var(--bg-hover)] hover:text-[var(--text-primary)]"
                    )}
                  >
                    <span className="flex items-center gap-1.5 min-w-0">
                      <ScrollText className="w-3 h-3 shrink-0" />
                      <span className="truncate font-mono">
                        {projectInstructionPath || "MIZURISU.md"}
                      </span>
                    </span>
                    <span className="text-[9.5px] shrink-0">
                      {projectInstructionPath ? "规范已加载" : "+ 新建规范"}
                    </span>
                  </button>
                </Tooltip>
              </div>
              {files.length > 0 && (
                <div className="px-1">
                  {/* 降低搜索框常态存在感，仅在悬停或聚焦时显现细边框 */}
                  <div className="h-7 px-2 rounded-[5px] bg-[var(--surface-subtle)] border border-transparent hover:bg-[var(--bg-hover)] focus-within:bg-[var(--bg-surface)] focus-within:border-[var(--border-hairline)] flex items-center gap-1.5 transition-colors">
                    <Search className="w-3 h-3 text-[var(--text-dim)] shrink-0" />
                    <input
                      type="text"
                      value={fileQuery}
                      onChange={(e) => setFileQuery(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === "Escape" && fileQuery) {
                          e.stopPropagation();
                          setFileQuery("");
                        }
                      }}
                      placeholder="筛选工作区文件..."
                      aria-label="搜索工作区文件"
                      className="w-full min-w-0 bg-transparent text-[11px] text-[var(--text-primary)] placeholder:text-[var(--text-dim)] outline-none"
                    />
                    {fileQuery && (
                      <Tooltip content="清空搜索" side="top">
                        <Button
                          variant="ghost"
                          size="icon-sm"
                          onClick={() => setFileQuery("")}
                          aria-label="清空搜索"
                          className="size-4 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                        >
                          <X className="w-2.5 h-2.5" />
                        </Button>
                      </Tooltip>
                    )}
                  </div>
                </div>
              )}

              <div className="space-y-0.5">
                {files.length === 0 ? (
                  <div className="px-2 py-2 text-[11px] text-[var(--text-muted)]">
                    拖拽或点击右上角导入文档
                  </div>
                ) : filteredFiles.length === 0 ? (
                  <div className="px-2 py-3 text-center space-y-1">
                    <div className="text-[11px] text-[var(--text-muted)] truncate">
                      未找到匹配「{fileQuery.trim()}」的文件
                    </div>
                    <Button
                      variant="ghost"
                      size="xs"
                      onClick={() => setFileQuery("")}
                      className="text-[var(--accent)] hover:text-[var(--accent-hover)]"
                    >
                      清空筛选
                    </Button>
                  </div>
                ) : (
                  filteredFiles.map((f) => {
                    const active = activePreviewPath === f.path;
                    const isEditing = editingFilePath === f.path;

                    if (isEditing) {
                      return (
                        <div
                          key={f.path}
                          onClick={(e) => e.stopPropagation()}
                          className="h-7 px-1.5 rounded-[5px] flex items-center gap-1 bg-[var(--bg-active)] border border-[var(--border-strong)]"
                        >
                          <FileIcon category={f.category} className="w-3.5 h-3.5 shrink-0" />
                          <input
                            type="text"
                            value={editingFileName}
                            autoFocus
                            disabled={renamingFile}
                            onFocus={(e) => {
                              const dotIdx = e.currentTarget.value.lastIndexOf(".");
                              if (dotIdx > 0) {
                                e.currentTarget.setSelectionRange(0, dotIdx);
                              } else {
                                e.currentTarget.select();
                              }
                            }}
                            onChange={(e) => setEditingFileName(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === "Enter") {
                                e.preventDefault();
                                void commitFileRename(f);
                              } else if (e.key === "Escape") {
                                e.preventDefault();
                                cancelFileRename();
                              }
                            }}
                            onBlur={cancelFileRename}
                            className="flex-1 min-w-0 bg-transparent text-[12px] text-[var(--text-primary)] outline-none"
                            aria-label={`重命名文件 ${f.name}`}
                          />
                          <Tooltip content="确认重命名" side="top">
                            <Button
                              variant="ghost"
                              size="icon-sm"
                              disabled={renamingFile}
                              onMouseDown={(e) => e.preventDefault()}
                              onClick={() => void commitFileRename(f)}
                              aria-label="确认重命名"
                              className="size-5 rounded-[4px] text-[var(--accent)]"
                            >
                              <Check className="w-3 h-3" />
                            </Button>
                          </Tooltip>
                          <Tooltip content="取消" side="top">
                            <Button
                              variant="ghost"
                              size="icon-sm"
                              disabled={renamingFile}
                              onMouseDown={(e) => e.preventDefault()}
                              onClick={cancelFileRename}
                              aria-label="取消重命名"
                              className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                            >
                              <X className="w-3 h-3" />
                            </Button>
                          </Tooltip>
                        </div>
                      );
                    }

                    const isConfirmingDelete = confirmDeletePath === f.path;
                    const isProtected = matchesProtectedPath(
                      f.path,
                      settings.protectedPaths || []
                    );

                    return (
                      <div
                        key={f.path}
                        onClick={() => {
                          if (!isConfirmingDelete) {
                            openPreview(f.path);
                          }
                        }}
                        className={cn(
                          listRowBaseClass,
                          active ? listRowActiveClass : listRowIdleClass
                        )}
                      >
                        <Tooltip content={isProtected ? `${f.path}（已开启只读保护）` : f.path} side="right" delayMs={450}>
                          <div className="flex items-center gap-2 min-w-0 flex-1">
                            <FileIcon category={f.category} className="w-3.5 h-3.5 shrink-0" />
                            <span className="truncate">{f.name}</span>
                            {isProtected && (
                              <Lock className="w-3 h-3 text-[var(--status-warning)] shrink-0" />
                            )}
                          </div>
                        </Tooltip>
                        {isConfirmingDelete ? (
                          <div
                            className="flex items-center gap-1 shrink-0"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <Tooltip content="再次点击确认删除该文件" side="top">
                              <Button
                                variant="danger"
                                size="xs"
                                onClick={() => void handleDeleteFile(f.path)}
                                className="h-5 px-1.5 rounded-[4px] bg-[var(--status-danger)] text-white border-transparent text-[10px] hover:bg-[var(--status-danger)] hover:opacity-90"
                              >
                                确认删除
                              </Button>
                            </Tooltip>
                            <Tooltip content="取消删除" side="top">
                              <Button
                                variant="ghost"
                                size="icon-sm"
                                onClick={clearDeleteConfirm}
                                aria-label="取消删除"
                                className="size-5 rounded-[4px] hover:bg-[var(--bg-active)] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                              >
                                <X className="w-3 h-3" />
                              </Button>
                            </Tooltip>
                          </div>
                        ) : (
                          <>
                            <span className="hidden md:inline text-[10px] text-[var(--text-muted)] tabular-nums shrink-0 md:group-hover:hidden md:group-focus-within:hidden">
                              {formatFileSize(f.size)}
                            </span>
                            <div className="flex md:hidden md:group-hover:flex md:group-focus-within:flex items-center gap-0.5 shrink-0">
                              <Tooltip
                                content={isProtected ? "解除原件保护" : "设为只读保护（防 AI 误改）"}
                                side="top"
                              >
                                <Button
                                  variant="ghost"
                                  size="icon-sm"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    void toggleProtectedPath(f.path).then((locked) => {
                                      pushToast(
                                        locked
                                          ? `已锁定保护原件：${f.path}`
                                          : `已解除保护：${f.path}`,
                                        "info"
                                      );
                                    });
                                  }}
                                  aria-label={isProtected ? `解除保护 ${f.name}` : `锁定保护 ${f.name}`}
                                  className={cn(
                                    "size-5 rounded-[4px] hover:bg-[var(--bg-active)]",
                                    isProtected
                                      ? "text-[var(--status-warning)]"
                                      : "text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                                  )}
                                >
                                  {isProtected ? (
                                    <Unlock className="w-3 h-3" />
                                  ) : (
                                    <Lock className="w-3 h-3" />
                                  )}
                                </Button>
                              </Tooltip>
                              <Tooltip content="重命名文件" side="top">
                                <Button
                                  variant="ghost"
                                  size="icon-sm"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    startFileRename(f);
                                  }}
                                  aria-label={`重命名文件 ${f.name}`}
                                  className="size-5 rounded-[4px] hover:bg-[var(--bg-active)] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                                >
                                  <Pencil className="w-3 h-3" />
                                </Button>
                              </Tooltip>
                              <Tooltip content="删除文件" side="top">
                                <Button
                                  variant="ghost"
                                  size="icon-sm"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    armDeleteConfirm(f.path);
                                  }}
                                  aria-label={`删除文件 ${f.name}`}
                                  className="size-5 rounded-[4px] hover:bg-[var(--bg-active)] text-[var(--text-muted)] hover:text-[var(--status-danger)]"
                                >
                                  <Trash2 className="w-3 h-3" />
                                </Button>
                              </Tooltip>
                            </div>
                          </>
                        )}
                      </div>
                    );
                  })
                )}
              </div>
            </div>
          )}
        </section>

        {/* 分区 2：会话历史 */}
        <section>
          <div
            onClick={() => setChatsOpen((v) => !v)}
            className="h-6 px-1.5 flex items-center justify-between text-[11px] font-linear-medium text-[var(--text-muted)] hover:text-[var(--text-secondary)] cursor-pointer"
          >
            <div className="flex items-center gap-1.5 min-w-0">
              {chatsOpen ? (
                <ChevronDown className="w-3 h-3 shrink-0" />
              ) : (
                <ChevronRight className="w-3 h-3 shrink-0" />
              )}
              <span className="truncate">会话历史</span>
              <span className={sectionCountBadgeClass}>{workspaceSessions.length}</span>
            </div>
          </div>

          {chatsOpen && (
            <div className="mt-0.5 space-y-0.5">
              {workspaceSessions.map((s) => {
                const active = s.id === activeSessionId;
                const isEditing = editingSessionId === s.id;

                if (isEditing) {
                  return (
                    <div
                      key={s.id}
                      onClick={(e) => e.stopPropagation()}
                      className="h-7 px-1.5 rounded-[5px] flex items-center gap-1 bg-[var(--bg-active)] border border-[var(--border-strong)]"
                    >
                      <MessageSquare className="w-3.5 h-3.5 text-[var(--text-muted)] shrink-0" />
                      <input
                        type="text"
                        value={editingSessionTitle}
                        autoFocus
                        disabled={renamingSession}
                        onFocus={(e) => e.currentTarget.select()}
                        onChange={(e) => setEditingSessionTitle(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.key === "Enter") {
                            e.preventDefault();
                            void commitSessionRename(s);
                          } else if (e.key === "Escape") {
                            e.preventDefault();
                            cancelSessionRename();
                          }
                        }}
                        onBlur={cancelSessionRename}
                        className="flex-1 min-w-0 bg-transparent text-[12px] text-[var(--text-primary)] outline-none"
                        aria-label={`重命名会话 ${s.title}`}
                      />
                      <Tooltip content="保存名称" side="top">
                        <Button
                          variant="ghost"
                          size="icon-sm"
                          disabled={renamingSession}
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => void commitSessionRename(s)}
                          aria-label="保存名称"
                          className="size-5 rounded-[4px] text-[var(--accent)]"
                        >
                          <Check className="w-3 h-3" />
                        </Button>
                      </Tooltip>
                      <Tooltip content="取消" side="top">
                        <Button
                          variant="ghost"
                          size="icon-sm"
                          disabled={renamingSession}
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={cancelSessionRename}
                          aria-label="取消重命名"
                          className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                        >
                          <X className="w-3 h-3" />
                        </Button>
                      </Tooltip>
                    </div>
                  );
                }

                return (
                  <div
                    key={s.id}
                    onClick={() => selectSession(s.id)}
                    className={cn(
                      listRowBaseClass,
                      active ? listRowActiveClass : listRowIdleClass
                    )}
                  >
                    {(() => {
                      const isWaiting = Boolean(
                        pendingApprovalsBySession[s.id] || pendingQuestionnairesBySession[s.id]
                      );
                      const isRunning = Boolean(runningSessionIds[s.id]);
                      const isUnreadDone = Boolean(unreadCompletedSessionIds[s.id]);
                      return (
                        <>
                          <div className="flex items-center gap-2 min-w-0 flex-1">
                            {isWaiting ? (
                              <ShieldAlert className="w-3.5 h-3.5 text-[var(--status-warning)] animate-pulse shrink-0" />
                            ) : isRunning ? (
                              <Loader2 className="w-3.5 h-3.5 text-[var(--accent)] animate-spin shrink-0" />
                            ) : (
                              <MessageSquare
                                className={cn(
                                  "w-3.5 h-3.5 shrink-0",
                                  active ? "text-[var(--text-primary)]" : "text-[var(--text-muted)]"
                                )}
                              />
                            )}
                            <span className="truncate">{s.title}</span>
                          </div>
                          <span className="hidden md:inline-flex items-center gap-1 text-[10px] text-[var(--text-muted)] tabular-nums shrink-0 md:group-hover:hidden md:group-focus-within:hidden">
                            {isWaiting ? (
                              <span className="px-1 py-px rounded bg-[var(--status-warning)]/15 text-[var(--status-warning)] text-[9.5px]">
                                待批
                              </span>
                            ) : isUnreadDone ? (
                              <span
                                aria-label="后台已完成"
                                className="w-2 h-2 rounded-full bg-[var(--status-success)]"
                              />
                            ) : (
                              s.messages.length
                            )}
                          </span>
                        </>
                      );
                    })()}
                    <div className="flex md:hidden md:group-hover:flex md:group-focus-within:flex items-center gap-0.5 shrink-0">
                      <Tooltip content="重命名会话" side="top">
                        <Button
                          variant="ghost"
                          size="icon-sm"
                          onClick={(e) => {
                            e.stopPropagation();
                            startSessionRename(s);
                          }}
                          aria-label={`重命名会话 ${s.title}`}
                          className="size-5 rounded-[4px] hover:bg-[var(--bg-active)] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                        >
                          <Pencil className="w-3 h-3" />
                        </Button>
                      </Tooltip>
                      <Tooltip content="导出 Markdown" side="top">
                        <Button
                          variant="ghost"
                          size="icon-sm"
                          onClick={(e) => {
                            e.stopPropagation();
                            exportSessionMarkdown(s.id).catch((err) => {
                              pushToast(
                                err instanceof Error ? err.message : String(err),
                                "error"
                              );
                            });
                          }}
                          aria-label={`导出会话 ${s.title}`}
                          className="size-5 rounded-[4px] hover:bg-[var(--bg-active)] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                        >
                          <FileDown className="w-3 h-3" />
                        </Button>
                      </Tooltip>
                      <Tooltip content="删除会话" side="top">
                        <Button
                          variant="ghost"
                          size="icon-sm"
                          onClick={(e) => {
                            e.stopPropagation();
                            void handleDeleteSession(s.id);
                          }}
                          aria-label={`删除会话 ${s.title}`}
                          className="size-5 rounded-[4px] hover:bg-[var(--bg-active)] text-[var(--text-muted)] hover:text-[var(--status-danger)]"
                        >
                          <Trash2 className="w-3 h-3" />
                        </Button>
                      </Tooltip>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </section>

        {/* 分区 3：办公技能（默认折叠以保持静谧侧栏） */}
        <section>
          <div
            onClick={() => setSkillsOpen((v) => !v)}
            className="h-6 px-1.5 flex items-center justify-between text-[11px] font-linear-medium text-[var(--text-muted)] hover:text-[var(--text-secondary)] cursor-pointer"
          >
            <div className="flex items-center gap-1.5 min-w-0">
              {skillsOpen ? (
                <ChevronDown className="w-3 h-3 shrink-0" />
              ) : (
                <ChevronRight className="w-3 h-3 shrink-0" />
              )}
              <span className="truncate">办公技能</span>
              <span className={sectionCountBadgeClass}>{allSkills.length}</span>
              {!skillsOpen && activeSkillId && (
                <span
                  aria-label="已挂载办公技能"
                  className="w-1.5 h-1.5 rounded-full bg-[var(--accent)] shrink-0"
                />
              )}
            </div>
          </div>

          {skillsOpen && (
            <div className="mt-0.5 space-y-0.5">
              {allSkills.map((sk) => {
                const active = activeSkillId === sk.id;
                return (
                  <div
                    key={sk.id}
                    onClick={() => setActiveSkill(active ? undefined : sk.id)}
                    className={cn(
                      listRowBaseClass,
                      active ? listRowActiveClass : listRowIdleClass
                    )}
                  >
                    <Tooltip
                      content={sk.description}
                      side="right"
                      delayMs={350}
                      className="max-w-[260px] whitespace-normal"
                    >
                      <div className="flex items-center gap-2 min-w-0 flex-1">
                        <Wand2
                          className={cn(
                            "w-3.5 h-3.5 shrink-0",
                            active ? "text-[var(--accent)]" : "text-[var(--text-muted)]"
                          )}
                        />
                        <span className="truncate">{sk.name}</span>
                      </div>
                    </Tooltip>
                    <div className="flex items-center gap-1 shrink-0">
                      {active && (
                        <span className="w-1.5 h-1.5 rounded-full bg-[var(--accent)]" />
                      )}
                      {onUseSkillPrompt && (
                        <Tooltip content="挂载并填入提示词" side="right">
                          <Button
                            variant="ghost"
                            size="icon-sm"
                            onClick={(e) => {
                              e.stopPropagation();
                              setActiveSkill(sk.id);
                              onUseSkillPrompt(sk.prompt, sk.id);
                            }}
                            aria-label={`使用技能 ${sk.name}`}
                            className="opacity-75 md:opacity-0 md:group-hover:opacity-100 md:group-focus-within:opacity-100 size-5 rounded-[4px] hover:bg-[var(--bg-active)] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                          >
                            <ArrowUpRight className="w-3 h-3" />
                          </Button>
                        </Tooltip>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </section>
      </div>

      {/* 底部固定极简账户条 */}
      <div className="shrink-0 border-t border-[var(--border-hairline)]/60 px-2.5 py-2 bg-[var(--bg-sidebar)]">
        <div className="flex items-center justify-between gap-2 text-[12px]">
          <div className="flex items-center gap-1.5 min-w-0">
            <span
              className={cn(
                "w-1.5 h-1.5 rounded-full shrink-0",
                isConnected ? "bg-[var(--status-success)]" : "bg-[var(--text-muted)]"
              )}
            />
            <span className="font-linear-medium text-[var(--text-primary)] truncate">
              {userName}
            </span>
          </div>
          <span className="font-mono text-[11px] text-[var(--text-secondary)] tabular-nums shrink-0">
            {quotaDisplay}
          </span>
        </div>

        <div className="mt-1 flex items-center justify-between gap-1">
          <span className="font-mono text-[10px] text-[var(--text-muted)] truncate">
            {tokenSubtitle}
          </span>
          <div className="flex items-center gap-0.5 shrink-0">
            {isNonGuest && (
              <Tooltip content="刷新余额与会话" side="top">
                <Button
                  variant="ghost"
                  size="icon-sm"
                  onClick={() => {
                    refreshAccountSession().catch(() => refreshBilling());
                  }}
                  aria-label="刷新余额与会话"
                  className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
                >
                  <RefreshCw
                    className={cn(
                      "w-3 h-3",
                      (billingLoading || authBusy) && "animate-spin"
                    )}
                  />
                </Button>
              </Tooltip>
            )}
            <Tooltip content="账号与工作台设置" shortcut={["Mod", ","]} side="top">
              <Button
                variant="ghost"
                size="icon-sm"
                onClick={() => setSettingsOpen(true)}
                aria-label="设置"
                className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--text-primary)]"
              >
                <Settings className="w-3 h-3" />
              </Button>
            </Tooltip>
            <Tooltip content="退出登录" side="top">
              <Button
                variant="ghost"
                size="icon-sm"
                onClick={() => logout()}
                aria-label="退出登录"
                className="size-5 rounded-[4px] text-[var(--text-muted)] hover:text-[var(--status-danger)]"
              >
                <LogOut className="w-3 h-3" />
              </Button>
            </Tooltip>
          </div>
        </div>

        <Tooltip
          content={isNonGuest ? "前往站点控制台管理令牌与充值" : "前往站点控制台登录或充值"}
          side="top"
        >
          <a
            href={consoleLinks.topupUrl}
            target="_blank"
            rel="noreferrer"
            className={
              isNonGuest
                ? "mt-2 h-6.5 px-2 rounded-[5px] border border-[var(--border-hairline)]/80 bg-[var(--surface-subtle)] hover:bg-[var(--bg-hover)] hover:border-[var(--border-strong)] flex items-center justify-between text-[11px] font-linear-medium text-[var(--text-secondary)] hover:text-[var(--text-primary)] transition-colors linear-focus-ring"
                : "mt-1.5 h-6 px-1.5 rounded-[5px] flex items-center justify-between text-[11px] text-[var(--text-muted)] hover:text-[var(--text-secondary)] hover:bg-[var(--bg-hover)] transition-colors linear-focus-ring"
            }
          >
            <span className="truncate">前往控制台 / 充值</span>
            <ExternalLink className="w-3 h-3 shrink-0" />
          </a>
        </Tooltip>
      </div>
    </aside>
  );
}
