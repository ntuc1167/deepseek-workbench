import { useEffect, useState } from "react";
import { useMutation, useQuery, useQueryClient } from "@tanstack/react-query";
import { bytesToBase64, SafeAreaTopScrim } from "@hatch/space-sdk/client";
import { actionFields } from "@hatch/space-sdk/fields" with { type: "macro" };
import { api, type ApiResponse } from "./api";
import type { Actions } from "../../server/src/actions";

const FIELDS = actionFields<typeof Actions>();

type Status = ApiResponse<typeof api, "getStatus">;
type Task = ApiResponse<typeof api, "listTasks">["tasks"][number];
type RunResult = ApiResponse<typeof api, "runChat">;
type Mode = Task["mode"];

const MODE_LABELS: Record<Mode, string> = {
  write: "寫文字",
  code: "寫程式",
  research: "查資料",
};

const MODE_HINTS: Record<Mode, string> = {
  write: "例如：幫我寫一封向學校申請經費的公文，語氣正式、條列清楚",
  code: "例如：用 Python 寫一個把 CSV 依欄位分組統計的程式，或用 HTML 做一個可以打勾的待辦清單網頁",
  research: "例如：DeepSeek V4 和上一代比有哪些改進？",
};

// Display names for the live API model ids, per DeepSeek's current catalog
// (verified 2026-11-29 against the live /models list and the connector doc).
// The picker and API calls always use the id; the friendly name is shown
// first so the current model generation is what the user reads.
const MODEL_INFO: Record<string, { name: string; note: string }> = {
  "deepseek-flash": {
    name: "DeepSeek-V4.1-Flash-1017",
    note: "速度快、價格低，支援圖片理解",
  },
  "deepseek-v4-pro": {
    name: "DeepSeek-V4-Pro-0813",
    note: "旗艦模型，能力最強、價格較高",
  },
};

function modelDisplayName(id: string): string {
  return MODEL_INFO[id]?.name ?? id;
}

const STATUS_LABELS: Record<Task["status"], string> = {
  queued: "待執行",
  running: "執行中",
  done: "已完成",
  failed: "失敗",
};

const STATUS_COLORS: Record<Task["status"], string> = {
  queued: "var(--warn)",
  running: "var(--accent)",
  done: "var(--ok)",
  failed: "var(--bad)",
};

type AttachmentInput = {
  name: string;
  mimeType: string;
  dataBase64: string;
};

const ATTACHMENT_ACCEPT = ".docx,.pdf,.md,.markdown,.xlsx,.pptx,.jpg,.jpeg";
const ATTACHMENT_EXTS = new Set([
  "docx",
  "pdf",
  "md",
  "markdown",
  "xlsx",
  "pptx",
  "jpg",
  "jpeg",
]);
const MAX_FILE_BYTES = 30 * 1024 * 1024;

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  return bytesToBase64(new Uint8Array(buffer));
}

function base64ToBytes(dataBase64: string): Uint8Array {
  const binary = atob(dataBase64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

function downloadBytes(filename: string, mimeType: string, bytes: Uint8Array) {
  const url = URL.createObjectURL(
    new Blob([bytes.buffer as ArrayBuffer], { type: mimeType }),
  );
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

type ExportFormat = "docx" | "md" | "txt" | "xlsx" | "html";
const EXPORT_FORMATS: { format: ExportFormat; label: string }[] = [
  { format: "docx", label: "DOCX" },
  { format: "md", label: "MD" },
  { format: "txt", label: "TXT" },
  { format: "xlsx", label: "XLSX" },
  { format: "html", label: "HTML" },
];

function formatTime(iso: string): string {
  return new Date(iso).toLocaleString([], {
    month: "numeric",
    day: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

// Pulls a renderable HTML document out of a code-mode result: either the
// contents of a ```html fenced block or a bare full HTML document.
function extractHtml(content: string): string | null {
  const fenced = content.match(/```html[^\n]*\n([\s\S]*?)```/i);
  if (fenced?.[1]) {
    const inner = fenced[1].trim();
    if (inner) return inner;
  }
  const trimmed = content.trim();
  if (/^<!doctype html/i.test(trimmed) || /^<html[\s>]/i.test(trimmed)) {
    return trimmed;
  }
  return null;
}

function ResultBlock({
  content,
  reasoning,
  sources,
  mono,
  htmlPreview = false,
  exportTitle,
}: {
  content: string;
  reasoning?: string | null;
  sources: { title: string; url: string }[];
  mono: boolean;
  htmlPreview?: boolean;
  exportTitle?: string;
}) {
  const html = htmlPreview ? extractHtml(content) : null;
  const [view, setView] = useState<"preview" | "code">("preview");
  const [exportError, setExportError] = useState<string | null>(null);
  const showingPreview = html !== null && view === "preview";

  const exporter = useMutation({
    mutationFn: async (format: ExportFormat) =>
      await api.exportResult({
        content,
        format,
        title: exportTitle,
      }),
    onSuccess: (file) => {
      setExportError(null);
      downloadBytes(file.filename, file.mimeType, base64ToBytes(file.dataBase64));
    },
    onError: (e) =>
      setExportError(e instanceof Error ? e.message : String(e)),
  });

  function downloadHtml() {
    if (!html) return;
    const url = URL.createObjectURL(
      new Blob([html], { type: "text/html;charset=utf-8" }),
    );
    const a = document.createElement("a");
    a.href = url;
    a.download = "deepseek-page.html";
    a.click();
    URL.revokeObjectURL(url);
  }

  return (
    <div>
      {reasoning && (
        <details className="mb-3 rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface-alt)]">
          <summary className="cursor-pointer px-3 py-2 text-sm font-medium text-[var(--dim)]">
            思維鏈（模型的思考過程，點開查看）
          </summary>
          <div className="whitespace-pre-wrap break-words px-3 pb-3 text-sm leading-6 text-[var(--dim)]">
            {reasoning}
          </div>
        </details>
      )}
      {html && (
        <div className="mb-2 flex flex-wrap items-center gap-2">
          <div
            role="tablist"
            aria-label="HTML 顯示方式"
            className="flex gap-1 rounded-lg bg-[var(--surface-alt)] p-1"
          >
            <button
              type="button"
              role="tab"
              aria-selected={view === "preview"}
              onClick={() => setView("preview")}
              className={`rounded-md px-3 py-1 text-sm font-medium ${
                view === "preview"
                  ? "bg-[var(--surface)] shadow-sm"
                  : "text-[var(--dim)]"
              }`}
            >
              預覽
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={view === "code"}
              onClick={() => setView("code")}
              className={`rounded-md px-3 py-1 text-sm font-medium ${
                view === "code"
                  ? "bg-[var(--surface)] shadow-sm"
                  : "text-[var(--dim)]"
              }`}
            >
              HTML 原始碼
            </button>
          </div>
          <button
            type="button"
            onClick={downloadHtml}
            className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium"
          >
            下載 HTML
          </button>
        </div>
      )}
      {showingPreview ? (
        <iframe
          title="HTML 預覽"
          sandbox=""
          srcDoc={html ?? undefined}
          className="h-[480px] w-full rounded-[var(--radius)] border border-[var(--border)] bg-white"
        />
      ) : (
        <div
          className={`whitespace-pre-wrap break-words rounded-[var(--radius)] bg-[var(--surface-alt)] p-3 text-[var(--text)] ${
            mono ? "font-mono text-sm leading-6" : "text-base leading-7"
          }`}
        >
          {content}
        </div>
      )}
      <div className="mt-3 flex flex-wrap items-center gap-2">
        <span className="text-sm font-medium text-[var(--dim)]">下載結果</span>
        {EXPORT_FORMATS.map((f) => (
          <button
            key={f.format}
            type="button"
            onClick={() => exporter.mutate(f.format)}
            disabled={exporter.isPending}
            className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium disabled:opacity-50"
          >
            {exporter.isPending && exporter.variables === f.format
              ? "產生中…"
              : f.label}
          </button>
        ))}
      </div>
      {exportError && (
        <p className="mt-1 text-sm text-[var(--bad)]">{exportError}</p>
      )}
      {sources.length > 0 && (
        <div className="mt-3">
          <p className="text-sm font-medium text-[var(--dim)]">資料來源</p>
          <ol className="mt-1 list-decimal space-y-1 pl-5 text-sm">
            {sources.map((s, i) => (
              <li key={`${s.url}-${i}`}>
                <a
                  href={s.url}
                  target="_blank"
                  rel="noreferrer"
                  className="text-[var(--accent)] underline underline-offset-2"
                >
                  {s.title}
                </a>
              </li>
            ))}
          </ol>
        </div>
      )}
    </div>
  );
}

export function App() {
  const queryClient = useQueryClient();
  const status = useQuery({
    queryKey: ["status"],
    queryFn: () => api.getStatus({}),
  });
  const tasks = useQuery({
    queryKey: ["tasks"],
    queryFn: () => api.listTasks({ limit: 50 }),
    refetchInterval: (query) =>
      query.state.data?.tasks.some((t) => t.status === "running")
        ? 3000
        : false,
  });

  const [keyInput, setKeyInput] = useState("");
  const [keyError, setKeyError] = useState<string | null>(null);
  const [showKeyForm, setShowKeyForm] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);

  const [mode, setMode] = useState<Mode>("write");
  const [model, setModel] = useState("");
  const [title, setTitle] = useState("");
  const [prompt, setPrompt] = useState("");
  const [promptError, setPromptError] = useState<string | null>(null);
  const [attachment, setAttachment] = useState<AttachmentInput | null>(null);
  const [includeAttachment, setIncludeAttachment] = useState(true);
  const [codeFormat, setCodeFormat] = useState<"general" | "html">("general");
  const [fileError, setFileError] = useState<string | null>(null);
  const [temperature, setTemperature] = useState<number | null>(null);
  const [thinking, setThinking] = useState(true);
  const [effort, setEffort] = useState<"low" | "high" | "max">("high");
  const [runError, setRunError] = useState<string | null>(null);
  const [lastResult, setLastResult] = useState<{
    result: RunResult;
    mode: Mode;
  } | null>(null);
  const [expandedId, setExpandedId] = useState<number | null>(null);

  const models = status.data?.models ?? [];
  useEffect(() => {
    if (models.length > 0 && !models.includes(model)) {
      setModel(models[0] ?? "");
    }
  }, [models, model]);

  const invalidateStatus = () =>
    queryClient.invalidateQueries({ queryKey: ["status"] });
  const invalidateTasks = () =>
    queryClient.invalidateQueries({ queryKey: ["tasks"] });

  const saveKey = useMutation({
    mutationFn: (apiKey: string) => api.saveKey({ apiKey }),
    onSuccess: () => {
      setKeyInput("");
      setKeyError(null);
      setShowKeyForm(false);
      invalidateStatus();
    },
    onError: (e) => setKeyError(e instanceof Error ? e.message : String(e)),
  });

  const refresh = useMutation({
    mutationFn: () => api.refreshConnection({}),
    onSuccess: () => {
      setKeyError(null);
      invalidateStatus();
    },
    onError: (e) => setKeyError(e instanceof Error ? e.message : String(e)),
  });

  const clearKey = useMutation({
    mutationFn: () => api.clearKey({}),
    onSuccess: () => {
      setConfirmClear(false);
      setLastResult(null);
      invalidateStatus();
    },
    onError: (e) => setKeyError(e instanceof Error ? e.message : String(e)),
  });

  async function handleFile(file: File | undefined) {
    if (!file) return;
    const ext = file.name.split(".").pop()?.toLowerCase() ?? "";
    if (!ATTACHMENT_EXTS.has(ext)) {
      setFileError(
        `「${file.name}」的格式不支援。目前可上傳 DOCX、PDF、MD、XLSX、PPTX、JPG。`,
      );
      return;
    }
    if (file.size > MAX_FILE_BYTES) {
      setFileError(`「${file.name}」超過 30MB 上限，請換小一點的檔案。`);
      return;
    }
    try {
      const buffer = await file.arrayBuffer();
      setAttachment({
        name: file.name,
        mimeType: file.type,
        dataBase64: arrayBufferToBase64(buffer),
      });
      setFileError(null);
    } catch {
      setFileError(`讀取「${file.name}」失敗，請再試一次。`);
    }
  }

  // In code mode with the HTML output selected, the instruction rides
  // along in the prompt itself so queued tasks keep it too.
  function effectivePrompt(): string {
    const base = prompt.trim();
    if (mode === "code" && codeFormat === "html") {
      return `${base}\n\n（請輸出單一完整的 HTML 檔案，CSS 與 JavaScript 全部內嵌，整份 HTML 放在一個 \`\`\`html code block 中）`;
    }
    return base;
  }

  // Thinking on makes DeepSeek ignore temperature, so the creativity
  // value is only sent when thinking is off.
  const sentTemperature =
    !thinking && temperature !== null ? temperature : undefined;
  const sentAttachment =
    attachment && includeAttachment ? attachment : undefined;

  const runNow = useMutation({
    mutationFn: async () =>
      await api.runChat({
        mode,
        model,
        prompt: effectivePrompt(),
        attachment: sentAttachment,
        temperature: sentTemperature,
        thinking,
        reasoningEffort: effort,
      }),
    onSuccess: (result) => {
      setRunError(null);
      setLastResult({ result, mode });
    },
    onError: (e) => setRunError(e instanceof Error ? e.message : String(e)),
  });

  const addTask = useMutation({
    mutationFn: async () =>
      await api.createTask({
        mode,
        model,
        prompt: effectivePrompt(),
        title: title.trim() ? title.trim() : undefined,
        attachment: sentAttachment,
        temperature: sentTemperature,
        thinking,
        reasoningEffort: effort,
      }),
    onSuccess: () => {
      setRunError(null);
      setTitle("");
      setAttachment(null);
      invalidateTasks();
    },
    onError: (e) => setRunError(e instanceof Error ? e.message : String(e)),
  });

  const runTask = useMutation({
    mutationFn: (id: number) => api.runTask({ id }),
    onSuccess: (_data, id) => {
      setExpandedId(id);
      invalidateTasks();
    },
    onError: () => invalidateTasks(),
  });

  const deleteTask = useMutation({
    mutationFn: (id: number) => api.deleteTask({ id }),
    onSuccess: () => invalidateTasks(),
    onError: () => invalidateTasks(),
  });

  const connected = status.data?.connected ?? false;

  function submitPrompt(which: "now" | "queue") {
    if (!prompt.trim()) {
      setPromptError("先寫下要處理的內容，這裡不能空白。");
      return;
    }
    setPromptError(null);
    if (!model) {
      setRunError("尚未取得模型列表，請先確認 API Key 已連接。");
      return;
    }
    if (which === "now") runNow.mutate();
    else addTask.mutate();
  }

  return (
    <div className="min-h-screen bg-[var(--bg)] text-[var(--text)]">
      <SafeAreaTopScrim backgroundColor="var(--bg)" />
      <main className="mx-auto w-full max-w-3xl px-4 pb-10">
        {/* Connection strip */}
        <section aria-label="DeepSeek 連接狀態" className="pt-5">
          {status.isPending ? (
            <p className="text-sm text-[var(--dim)]">正在讀取連接狀態…</p>
          ) : status.error ? (
            <p className="text-sm text-[var(--bad)]">
              讀取連接狀態失敗，請重新整理頁面再試。
            </p>
          ) : connected && !showKeyForm ? (
            <div className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-4">
              <div className="flex flex-wrap items-center gap-x-3 gap-y-2">
                <span className="flex items-center gap-2 text-base font-semibold">
                  <span
                    aria-hidden
                    className="inline-block h-2.5 w-2.5 rounded-full bg-[var(--ok)]"
                  />
                  已連接 DeepSeek
                </span>
                <span className="font-mono text-sm text-[var(--dim)]">
                  Key ••••{status.data?.keyLast4 ?? "????"}
                </span>
                {status.data?.balance && (
                  <span className="text-sm text-[var(--dim)]">
                    餘額 {status.data.balance.currency}{" "}
                    {status.data.balance.total}
                  </span>
                )}
                <span className="text-sm text-[var(--dim)]">
                  {models.length} 個可用模型
                </span>
              </div>
              <div className="mt-3 space-y-1.5">
                {models.map((m) => (
                  <p key={m} className="text-sm">
                    <span className="font-medium">{modelDisplayName(m)}</span>
                    <span className="ml-2 font-mono text-[var(--dim)]">
                      {m}
                    </span>
                    {MODEL_INFO[m] && (
                      <span className="text-[var(--dim)]">
                        {" "}
                        — {MODEL_INFO[m].note}
                      </span>
                    )}
                  </p>
                ))}
              </div>
              <div className="mt-3 flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => refresh.mutate()}
                  disabled={refresh.isPending}
                  className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium disabled:opacity-50"
                >
                  {refresh.isPending ? "更新中…" : "更新模型列表"}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowKeyForm(true);
                    setKeyError(null);
                  }}
                  className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium"
                >
                  更換 Key
                </button>
                {confirmClear ? (
                  <>
                    <button
                      type="button"
                      onClick={() => clearKey.mutate()}
                      disabled={clearKey.isPending}
                      className="rounded-lg bg-[var(--bad)] px-3 py-1.5 text-sm font-medium text-white disabled:opacity-50"
                    >
                      確認移除
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmClear(false)}
                      className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium"
                    >
                      取消
                    </button>
                  </>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmClear(true)}
                    className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium text-[var(--bad)]"
                  >
                    移除 Key
                  </button>
                )}
              </div>
              {keyError && (
                <p className="mt-2 text-sm text-[var(--bad)]">{keyError}</p>
              )}
            </div>
          ) : (
            <form
              className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-4"
              onSubmit={(e) => {
                e.preventDefault();
                if (!keyInput.trim()) {
                  setKeyError("先貼上 DeepSeek API Key，這裡不能空白。");
                  return;
                }
                setKeyError(null);
                saveKey.mutate(keyInput.trim());
              }}
            >
              <label
                htmlFor="api-key"
                className="text-base font-semibold"
              >
                DeepSeek API Key
              </label>
              <p className="mt-1 text-sm leading-6 text-[var(--dim)]">
                到{" "}
                <a
                  href="https://platform.deepseek.com/"
                  target="_blank"
                  rel="noreferrer"
                  className="text-[var(--accent)] underline underline-offset-2"
                >
                  platform.deepseek.com
                </a>{" "}
                建立一把 Key 貼到這裡。儲存時會真的呼叫 DeepSeek
                驗證並抓回你這把 Key 可用的模型列表；Key
                只存在工作台的伺服器端，畫面只會顯示末四碼。
              </p>
              <div className="mt-3 flex flex-col gap-2 sm:flex-row">
                <input
                  id="api-key"
                  {...FIELDS.saveKey.apiKey}
                  type="password"
                  autoComplete="off"
                  placeholder="sk-…"
                  value={keyInput}
                  onChange={(e) => setKeyInput(e.target.value)}
                  className="w-full flex-1 rounded-lg border border-[var(--border)] bg-[var(--bg)] px-3 py-2 font-mono text-sm"
                />
                <button
                  type="submit"
                  disabled={saveKey.isPending}
                  className="rounded-lg bg-[var(--accent)] px-4 py-2 text-sm font-semibold text-[var(--accent-ink)] disabled:opacity-50"
                >
                  {saveKey.isPending ? "驗證中…" : "儲存並驗證"}
                </button>
                {connected && (
                  <button
                    type="button"
                    onClick={() => setShowKeyForm(false)}
                    className="rounded-lg border border-[var(--border)] px-4 py-2 text-sm font-medium"
                  >
                    取消
                  </button>
                )}
              </div>
              {keyError && (
                <p className="mt-2 text-sm text-[var(--bad)]">{keyError}</p>
              )}
            </form>
          )}
        </section>

        {/* Composer */}
        <section aria-label="工作區" className="mt-6">
          <div
            role="tablist"
            aria-label="模式"
            className="flex gap-1 rounded-[var(--radius)] bg-[var(--surface-alt)] p-1"
          >
            {(Object.keys(MODE_LABELS) as Mode[]).map((m) => (
              <button
                key={m}
                role="tab"
                aria-selected={mode === m}
                onClick={() => setMode(m)}
                className={`flex-1 rounded-lg px-3 py-2 text-base font-medium ${
                  mode === m
                    ? "bg-[var(--surface)] shadow-sm"
                    : "text-[var(--dim)]"
                }`}
              >
                {MODE_LABELS[m]}
              </button>
            ))}
          </div>

          <div className="mt-3 rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-4">
            <div className="flex flex-col gap-2 sm:flex-row">
              <div className="flex-1">
                <label htmlFor="task-title" className="text-sm text-[var(--dim)]">
                  任務標題（加入佇列時用，可留空）
                </label>
                <input
                  id="task-title"
                  {...FIELDS.createTask.title}
                  value={title}
                  onChange={(e) => setTitle(e.target.value)}
                  placeholder="留空會用內容前幾個字當標題"
                  className="mt-1 w-full rounded-lg border border-[var(--border)] bg-[var(--bg)] px-3 py-2 text-sm"
                />
              </div>
              <div className="sm:w-64">
                <label
                  htmlFor="temperature"
                  className="text-sm text-[var(--dim)]"
                >
                  創意度（temperature）：
                  {thinking
                    ? "思考開啟時不生效"
                    : temperature === null
                      ? "預設"
                      : temperature.toFixed(2).replace(/0$/, "")}
                </label>
                <div className="mt-1 flex items-center gap-2">
                  <input
                    id="temperature"
                    {...FIELDS.runChat.temperature}
                    type="range"
                    step={0.05}
                    value={temperature ?? 0.7}
                    disabled={thinking || temperature === null}
                    onChange={(e) => setTemperature(Number(e.target.value))}
                    className="w-full disabled:opacity-40"
                  />
                  <button
                    type="button"
                    onClick={() =>
                      setTemperature(temperature === null ? 0.7 : null)
                    }
                    disabled={thinking}
                    className="shrink-0 rounded-lg border border-[var(--border)] px-2.5 py-1 text-sm font-medium disabled:opacity-40"
                  >
                    {temperature === null ? "自訂" : "預設"}
                  </button>
                </div>
              </div>
              <div className="sm:w-56">
                <label htmlFor="model" className="text-sm text-[var(--dim)]">
                  模型
                </label>
                <select
                  id="model"
                  value={model}
                  onChange={(e) => setModel(e.target.value)}
                  disabled={!connected || models.length === 0}
                  className="mt-1 w-full rounded-lg border border-[var(--border)] bg-[var(--bg)] px-3 py-2 font-mono text-sm disabled:opacity-50"
                >
                  {models.length === 0 ? (
                    <option value="">尚未連接</option>
                  ) : (
                    models.map((m) => (
                      <option key={m} value={m}>
                        {MODEL_INFO[m]
                          ? `${MODEL_INFO[m].name}（${m}）`
                          : m}
                      </option>
                    ))
                  )}
                </select>
              </div>
            </div>

            <div className="mt-3 flex flex-wrap items-center gap-x-5 gap-y-2">
              <div className="flex items-center gap-2">
                <span className="text-sm text-[var(--dim)]">思考模式</span>
                <div
                  role="group"
                  aria-label="思考模式開關"
                  className="flex gap-1 rounded-lg bg-[var(--surface-alt)] p-1"
                >
                  {(
                    [
                      { label: "開", value: true },
                      { label: "關", value: false },
                    ] as const
                  ).map((o) => (
                    <button
                      key={o.label}
                      type="button"
                      aria-pressed={thinking === o.value}
                      onClick={() => setThinking(o.value)}
                      className={`rounded-md px-3 py-1 text-sm font-medium ${
                        thinking === o.value
                          ? "bg-[var(--surface)] shadow-sm"
                          : "text-[var(--dim)]"
                      }`}
                    >
                      {o.label}
                    </button>
                  ))}
                </div>
              </div>
              <div className="flex items-center gap-2">
                <span className="text-sm text-[var(--dim)]">思考強度</span>
                <div
                  role="group"
                  aria-label="思考強度"
                  className="flex gap-1 rounded-lg bg-[var(--surface-alt)] p-1"
                >
                  {(
                    [
                      { label: "低", value: "low" },
                      { label: "高", value: "high" },
                      { label: "最高", value: "max" },
                    ] as const
                  ).map((o) => (
                    <button
                      key={o.value}
                      type="button"
                      aria-pressed={effort === o.value}
                      disabled={!thinking}
                      onClick={() => setEffort(o.value)}
                      className={`rounded-md px-3 py-1 text-sm font-medium disabled:opacity-40 ${
                        effort === o.value
                          ? "bg-[var(--surface)] shadow-sm"
                          : "text-[var(--dim)]"
                      }`}
                    >
                      {o.label}
                    </button>
                  ))}
                </div>
              </div>
            </div>
            <p className="mt-2 text-sm leading-6 text-[var(--dim)]">
              思考模式開啟時，DeepSeek
              會忽略創意度，所以滑桿會自動停用；要調整創意度，先把思考關閉。思考強度越高想得越深、回覆也越慢，模型的思考過程會收在結果上方的「思維鏈」折疊區塊裡，預設收起。
            </p>

            {mode === "code" && (
              <div className="mt-3 flex flex-wrap items-center gap-x-4 gap-y-2">
                <div className="flex items-center gap-2">
                  <span className="text-sm text-[var(--dim)]">輸出格式</span>
                  <div
                    role="group"
                    aria-label="程式輸出格式"
                    className="flex gap-1 rounded-lg bg-[var(--surface-alt)] p-1"
                  >
                    {(
                      [
                        { label: "一般程式碼", value: "general" },
                        { label: "HTML 網頁", value: "html" },
                      ] as const
                    ).map((o) => (
                      <button
                        key={o.value}
                        type="button"
                        aria-pressed={codeFormat === o.value}
                        onClick={() => setCodeFormat(o.value)}
                        className={`rounded-md px-3 py-1 text-sm font-medium ${
                          codeFormat === o.value
                            ? "bg-[var(--surface)] shadow-sm"
                            : "text-[var(--dim)]"
                        }`}
                      >
                        {o.label}
                      </button>
                    ))}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setCodeFormat("html");
                    if (!prompt.trim()) {
                      setPrompt("做一個網頁：");
                      setPromptError(null);
                    }
                  }}
                  className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium"
                >
                  套用「做一個網頁」範本
                </button>
                {codeFormat === "html" && (
                  <span className="text-sm text-[var(--dim)]">
                    生成後可在結果區直接預覽渲染，也能下載 .html。
                  </span>
                )}
              </div>
            )}

            <label htmlFor="prompt" className="mt-3 block text-sm text-[var(--dim)]">
              {mode === "research" ? "想查什麼" : "要處理的內容"}
            </label>
            <textarea
              id="prompt"
              {...FIELDS.runChat.prompt}
              value={prompt}
              onChange={(e) => setPrompt(e.target.value)}
              placeholder={MODE_HINTS[mode]}
              rows={6}
              className="mt-1 w-full rounded-lg border border-[var(--border)] bg-[var(--bg)] px-3 py-2 text-base leading-7"
            />
            {promptError && (
              <p className="mt-1 text-sm text-[var(--bad)]">{promptError}</p>
            )}
            <div className="mt-3 flex flex-wrap items-center gap-2">
              <label className="cursor-pointer rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium">
                附加檔案
                <input
                  type="file"
                  accept={ATTACHMENT_ACCEPT}
                  className="sr-only"
                  onChange={(e) => {
                    void handleFile(e.target.files?.[0]);
                    e.target.value = "";
                  }}
                />
              </label>
              {attachment ? (
                <span className="flex flex-wrap items-center gap-2">
                  <span className="flex items-center gap-2 rounded-lg bg-[var(--surface-alt)] px-3 py-1.5 text-sm">
                    <span className="max-w-56 truncate">{attachment.name}</span>
                    <button
                      type="button"
                      onClick={() => setAttachment(null)}
                      className="font-medium text-[var(--bad)]"
                    >
                      移除
                    </button>
                  </span>
                  <label className="flex cursor-pointer items-center gap-2 text-sm">
                    <input
                      type="checkbox"
                      checked={includeAttachment}
                      onChange={(e) => setIncludeAttachment(e.target.checked)}
                      className="h-4 w-4"
                    />
                    把檔案內容當作上下文送給模型
                  </label>
                </span>
              ) : (
                <span className="text-sm text-[var(--dim)]">
                  可上傳 DOCX、PDF、MD、XLSX、PPTX、JPG（上限
                  30MB）；文件會在伺服器端抽出文字、JPG 由 Flash 模型看圖
                </span>
              )}
            </div>
            {fileError && (
              <p className="mt-1 text-sm text-[var(--bad)]">{fileError}</p>
            )}
            {mode === "research" && (
              <p className="mt-2 text-sm leading-6 text-[var(--dim)]">
                查資料會先即時搜尋網路，再由 DeepSeek
                根據搜尋結果整理回答並附來源連結。
              </p>
            )}
            <div className="mt-3 flex flex-wrap gap-2">
              <button
                type="button"
                onClick={() => submitPrompt("now")}
                disabled={!connected || runNow.isPending}
                className="rounded-lg bg-[var(--accent)] px-4 py-2 text-base font-semibold text-[var(--accent-ink)] disabled:opacity-50"
              >
                {runNow.isPending ? "執行中…" : "立即執行"}
              </button>
              <button
                type="button"
                onClick={() => submitPrompt("queue")}
                disabled={!connected || addTask.isPending}
                className="rounded-lg border border-[var(--accent)] px-4 py-2 text-base font-semibold text-[var(--accent)] disabled:opacity-50"
              >
                {addTask.isPending ? "加入中…" : "加入佇列"}
              </button>
              {!connected && (
                <span className="self-center text-sm text-[var(--dim)]">
                  先在上方貼上 API Key 才能執行。
                </span>
              )}
            </div>
            {runError && (
              <p className="mt-2 text-sm text-[var(--bad)]">{runError}</p>
            )}

            {lastResult && (
              <div className="mt-4 border-t border-[var(--border)] pt-4">
                <p className="mb-2 flex flex-wrap items-baseline gap-x-3 text-sm text-[var(--dim)]">
                  <span className="font-medium text-[var(--text)]">
                    {MODE_LABELS[lastResult.mode]}結果
                  </span>
                  {lastResult.result.totalTokens != null && (
                    <span className="font-mono">
                      {lastResult.result.totalTokens} tokens
                    </span>
                  )}
                </p>
                <ResultBlock
                  content={lastResult.result.content}
                  reasoning={lastResult.result.reasoning}
                  sources={lastResult.result.sources}
                  mono={lastResult.mode === "code"}
                  htmlPreview={lastResult.mode === "code"}
                  exportTitle={title.trim() || undefined}
                />
              </div>
            )}
          </div>
        </section>

        {/* Task queue */}
        <section aria-label="任務佇列" className="mt-8">
          <h2 className="text-lg font-semibold">
            任務佇列
            {tasks.data && tasks.data.tasks.length > 0 && (
              <span className="ml-2 text-sm font-normal text-[var(--dim)]">
                共 {tasks.data.tasks.length} 件 · 待執行{" "}
                {tasks.data.tasks.filter((t) => t.status === "queued").length}{" "}
                件
              </span>
            )}
          </h2>
          {tasks.isPending ? (
            <p className="mt-3 text-sm text-[var(--dim)]">正在讀取佇列…</p>
          ) : tasks.error ? (
            <p className="mt-3 text-sm text-[var(--bad)]">
              讀取佇列失敗，請重新整理頁面再試。
            </p>
          ) : tasks.data && tasks.data.tasks.length === 0 ? (
            <p className="mt-3 rounded-[var(--radius)] border border-dashed border-[var(--border)] p-4 text-sm leading-6 text-[var(--dim)]">
              佇列是空的。在上方寫好內容、選好模式與模型，按「加入佇列」就會出現在這裡，之後可以一件一件執行、重跑或刪除。
            </p>
          ) : (
            <ul className="mt-3 space-y-3">
              {tasks.data?.tasks.map((t) => (
                <li
                  key={t.id}
                  className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-4"
                >
                  <div className="flex flex-wrap items-baseline gap-x-3 gap-y-1">
                    <span className="text-base font-semibold">{t.title}</span>
                    <span
                      className="text-sm font-medium"
                      style={{ color: STATUS_COLORS[t.status] }}
                    >
                      {STATUS_LABELS[t.status]}
                    </span>
                  </div>
                  <p className="mt-1 text-sm text-[var(--dim)]">
                    {MODE_LABELS[t.mode]} · {modelDisplayName(t.model)} ·{" "}
                    {formatTime(t.createdAt)}
                    {t.totalTokens != null && (
                      <>
                        {" "}
                        · <span className="font-mono">{t.totalTokens} tokens</span>
                      </>
                    )}
                    {t.attachmentName && <> · 附件：{t.attachmentName}</>}
                    {t.temperature !== null && (
                      <> · 創意度 {t.temperature}</>
                    )}
                    {t.thinking === false && <> · 思考關閉</>}
                    {t.thinking === true && t.reasoningEffort && (
                      <>
                        {" "}
                        · 思考強度{" "}
                        {t.reasoningEffort === "low"
                          ? "低"
                          : t.reasoningEffort === "max"
                            ? "最高"
                            : "高"}
                      </>
                    )}
                  </p>
                  <p className="mt-2 line-clamp-2 whitespace-pre-wrap text-sm leading-6 text-[var(--dim)]">
                    {t.prompt}
                  </p>
                  {t.status === "failed" && t.error && (
                    <p className="mt-2 text-sm text-[var(--bad)]">{t.error}</p>
                  )}
                  {expandedId === t.id && t.result && (
                    <div className="mt-3">
                      <ResultBlock
                        content={t.result}
                        reasoning={t.reasoning}
                        sources={t.sources}
                        mono={t.mode === "code"}
                        htmlPreview={t.mode === "code"}
                        exportTitle={t.title}
                      />
                    </div>
                  )}
                  <div className="mt-3 flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={() => runTask.mutate(t.id)}
                      disabled={
                        !connected ||
                        t.status === "running" ||
                        (runTask.isPending && runTask.variables === t.id)
                      }
                      className="rounded-lg bg-[var(--accent)] px-3 py-1.5 text-sm font-semibold text-[var(--accent-ink)] disabled:opacity-50"
                    >
                      {runTask.isPending && runTask.variables === t.id
                        ? "執行中…"
                        : t.status === "done" || t.status === "failed"
                          ? "重新執行"
                          : "執行"}
                    </button>
                    {t.result && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedId(expandedId === t.id ? null : t.id)
                        }
                        className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium"
                      >
                        {expandedId === t.id ? "收起結果" : "查看結果"}
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => deleteTask.mutate(t.id)}
                      disabled={t.status === "running"}
                      className="rounded-lg border border-[var(--border)] px-3 py-1.5 text-sm font-medium text-[var(--bad)] disabled:opacity-50"
                    >
                      刪除
                    </button>
                  </div>
                </li>
              ))}
            </ul>
          )}
        </section>
      </main>
    </div>
  );
}
