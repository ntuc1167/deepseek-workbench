// DeepSeek workbench actions.
//
// The user's DeepSeek API key is stored server-side in the settings table
// and is only ever sent to https://api.deepseek.com as a Bearer header.
// The client receives only the key's last 4 characters, the live model
// list, and the balance — never the key itself.

import {
defineAction,
z,
type ActionsModule,
type Ctx,
} from "@hatch/space-sdk";
import { desc, eq } from "drizzle-orm";
import { extractText as extractPdfText, getDocumentProxy } from "unpdf";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import * as schema from "./schema";

const API_BASE = "https://api.deepseek.com";

const modeEnum = z.enum(["write", "code", "research"]);

const balanceSchema = z.object({
  currency: z.string(),
  total: z.string(),
  granted: z.string(),
  toppedUp: z.string(),
});

const statusResponse = z.object({
  connected: z.boolean(),
  keyLast4: z.string().nullable(),
  models: z.array(z.string()),
  balance: balanceSchema.nullable(),
  updatedAt: z.string().nullable(),
});
type StatusResponse = z.infer<typeof statusResponse>;

const sourceSchema = z.object({ title: z.string(), url: z.string() });

const attachmentArg = z.object({
  name: z.string().trim().min(1).max(200),
  mimeType: z.string().trim().max(120),
  dataBase64: z.string().min(1).max(41_000_000),
});

const taskSchema = z.object({
  id: z.number(),
  mode: modeEnum,
  title: z.string(),
  prompt: z.string(),
  model: z.string(),
  temperature: z.number().nullable(),
  thinking: z.boolean().nullable(),
  reasoningEffort: z.enum(["low", "high", "max"]).nullable(),
  status: z.enum(["queued", "running", "done", "failed"]),
  result: z.string().nullable(),
  reasoning: z.string().nullable(),
  attachmentName: z.string().nullable(),
  sources: z.array(sourceSchema),
  error: z.string().nullable(),
  totalTokens: z.number().nullable(),
  createdAt: z.string(),
  updatedAt: z.string(),
  finishedAt: z.string().nullable(),
});
type TaskRow = z.infer<typeof taskSchema>;

type StoredSettings = typeof schema.settings.$inferSelect;
type StoredTask = typeof schema.tasks.$inferSelect;

function parseJsonArray(raw: string | null): string[] {
  if (!raw) return [];
  try {
    const v: unknown = JSON.parse(raw);
    return Array.isArray(v)
      ? v.filter((x): x is string => typeof x === "string")
      : [];
  } catch {
    return [];
  }
}

function parseBalance(
  raw: string | null,
): z.infer<typeof balanceSchema> | null {
  if (!raw) return null;
  try {
    const parsed = balanceSchema.safeParse(JSON.parse(raw));
    return parsed.success ? parsed.data : null;
  } catch {
    return null;
  }
}

function parseSources(raw: string | null): { title: string; url: string }[] {
  if (!raw) return [];
  try {
    const v: unknown = JSON.parse(raw);
    if (!Array.isArray(v)) return [];
    return v.flatMap((x) => {
      if (
        x != null &&
        typeof x === "object" &&
        "title" in x &&
        "url" in x &&
        typeof (x as { title: unknown }).title === "string" &&
        typeof (x as { url: unknown }).url === "string"
      ) {
        return [
          {
            title: (x as { title: string }).title,
            url: (x as { url: string }).url,
          },
        ];
      }
      return [];
    });
  } catch {
    return [];
  }
}

async function loadSettings(ctx: Ctx): Promise<StoredSettings | null> {
  const db = ctx.db<typeof schema>();
  const rows = await db
    .select()
    .from(schema.settings)
    .where(eq(schema.settings.id, 1));
  return rows[0] ?? null;
}

function toStatus(s: StoredSettings | null): StatusResponse {
  if (!s || !s.apiKey) {
    return {
      connected: false,
      keyLast4: null,
      models: [],
      balance: null,
      updatedAt: null,
    };
  }
  return {
    connected: true,
    keyLast4: s.keyLast4,
    models: parseJsonArray(s.modelsJson),
    balance: parseBalance(s.balanceJson),
    updatedAt: s.updatedAt.toISOString(),
  };
}

function httpErrorMessage(status: number): string {
  if (status === 401 || status === 403)
    return `DeepSeek 回應 ${status}：API Key 無效或未被授權，請確認 Key 是否正確。`;
  if (status === 402)
    return "DeepSeek 回應 402：帳戶餘額不足，請先到 platform.deepseek.com 儲值。";
  if (status === 429)
    return "DeepSeek 回應 429：請求太頻繁或額度受限，請稍後再試。";
  return `DeepSeek 回應 ${status}，請稍後再試。`;
}

async function fetchModelsAndBalance(
  apiKey: string,
): Promise<{ models: string[]; balance: z.infer<typeof balanceSchema> }> {
  const headers = { Authorization: `Bearer ${apiKey}` };
  let modelsRes: Response;
  try {
    modelsRes = await fetch(`${API_BASE}/models`, {
      headers,
      signal: AbortSignal.timeout(30_000),
    });
  } catch {
    throw new Error("連不上 DeepSeek API（api.deepseek.com），請檢查網路後再試。");
  }
  if (!modelsRes.ok) throw new Error(httpErrorMessage(modelsRes.status));
  const modelsJson: unknown = await modelsRes.json();
  const data =
    modelsJson != null &&
    typeof modelsJson === "object" &&
    "data" in modelsJson
      ? (modelsJson as { data: unknown }).data
      : null;
  const models = Array.isArray(data)
    ? data.flatMap((m) =>
        m != null &&
        typeof m === "object" &&
        "id" in m &&
        typeof (m as { id: unknown }).id === "string"
          ? [(m as { id: string }).id]
          : [],
      )
    : [];
  if (models.length === 0)
    throw new Error("DeepSeek 有回應，但模型列表是空的，請稍後再試。");

  let balance: z.infer<typeof balanceSchema> = {
    currency: "USD",
    total: "—",
    granted: "—",
    toppedUp: "—",
  };
  try {
    const balRes = await fetch(`${API_BASE}/user/balance`, {
      headers,
      signal: AbortSignal.timeout(30_000),
    });
    if (balRes.ok) {
      const balJson: unknown = await balRes.json();
      const infos =
        balJson != null &&
        typeof balJson === "object" &&
        "balance_infos" in balJson
          ? (balJson as { balance_infos: unknown }).balance_infos
          : null;
      const first = Array.isArray(infos) ? infos[0] : null;
      if (first != null && typeof first === "object") {
        const f = first as Record<string, unknown>;
        balance = {
          currency: typeof f.currency === "string" ? f.currency : "USD",
          total: typeof f.total_balance === "string" ? f.total_balance : "—",
          granted:
            typeof f.granted_balance === "string" ? f.granted_balance : "—",
          toppedUp:
            typeof f.topped_up_balance === "string"
              ? f.topped_up_balance
              : "—",
        };
      }
    }
  } catch {
    // Balance is a nice-to-have; a models success still proves the key.
  }
  return { models, balance };
}

async function storeConnection(
  ctx: Ctx,
  apiKey: string,
  models: string[],
  balance: z.infer<typeof balanceSchema>,
): Promise<StatusResponse> {
  const db = ctx.db<typeof schema>();
  const now = new Date();
  const values = {
    id: 1,
    apiKey,
    keyLast4: apiKey.slice(-4),
    modelsJson: JSON.stringify(models),
    balanceJson: JSON.stringify(balance),
    updatedAt: now,
  };
  const existing = await loadSettings(ctx);
  if (existing) {
    await db
      .update(schema.settings)
      .set(values)
      .where(eq(schema.settings.id, 1));
  } else {
    await db.insert(schema.settings).values(values);
  }
  return {
    connected: true,
    keyLast4: values.keyLast4,
    models,
    balance,
    updatedAt: now.toISOString(),
  };
}

const SYSTEM_PROMPTS: Record<z.infer<typeof modeEnum>, string> = {
  write:
    "你是一位繁體中文寫作助理。依使用者的需求撰寫、改寫或潤飾文字，語氣自然、用字精準。直接輸出成品本身，不要加「好的，以下是」之類的開場白或多餘解說。",
  code: "你是一位資深軟體工程師。用繁體中文簡短解說，程式碼放在 code block 中並標明語言；給出可直接使用的完整程式碼，必要時說明用法、邊界情況與注意事項。若使用者要的是網頁、介面或 HTML，請輸出單一一個完整的 HTML 檔案：CSS 與 JavaScript 全部內嵌在同一個檔案中，整份 HTML 只放在一個 ```html code block 裡（含 <!DOCTYPE html>），簡短解說放在 code block 之外，讓使用者可以直接預覽與下載使用。",
  research:
    "你是一位研究助理。只能根據使用者提供的搜尋結果回答，用繁體中文條理清晰地整理重點，引用事實時在句尾標註來源編號（例如 [1]、[2]）。搜尋結果不足以回答的部分要明說，不要編造。",
};

interface WorkResult {
  content: string;
  reasoning: string | null;
  sources: { title: string; url: string }[];
  totalTokens: number | null;
}

// An uploaded file, prepared for the model: documents become extracted
// text; JPG images stay as base64 for the vision-capable flash model.
interface PreparedAttachment {
  name: string;
  text: string | null;
  imageData: string | null;
  imageMime: string | null;
}

const MAX_ATTACHMENT_TEXT = 24_000;
const IMAGE_MIMES = new Set(["image/jpeg", "image/jpg"]);

function fileExtension(name: string): string {
  const dot = name.lastIndexOf(".");
  return dot >= 0 ? name.slice(dot + 1).toLowerCase() : "";
}

function decodeBase64(dataBase64: string): Buffer {
  return Buffer.from(dataBase64.replace(/\s+/g, ""), "base64");
}

function unescapeXml(s: string): string {
  return s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

// DOCX text via JSZip + word/document.xml: mammoth's {buffer} input is not
// recognized by the browser build of mammoth that the server bundler
// resolves, so parse the XML directly like the PPTX path does.
async function extractDocxText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const docFile = zip.files["word/document.xml"];
  if (!docFile) throw new Error("DOCX 裡找不到 word/document.xml");
  const xml = await docFile.async("string");
  const paragraphs = xml.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) ?? [];
  const lines = paragraphs
    .map((p) =>
      [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)]
        .map((m) => unescapeXml(m[1] ?? ""))
        .join(""),
    )
    .filter((line) => line.trim().length > 0);
  if (lines.length === 0) {
    // Fall back to every text run in document order.
    return [...xml.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)]
      .map((m) => unescapeXml(m[1] ?? ""))
      .join("");
  }
  return lines.join("\n");
}

async function extractPptxText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const slidePaths = Object.keys(zip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))
    .sort(
      (a, b) =>
        Number(a.match(/(\d+)\.xml$/)?.[1] ?? 0) -
        Number(b.match(/(\d+)\.xml$/)?.[1] ?? 0),
    );
  const slides: string[] = [];
  for (const path of slidePaths) {
    const file = zip.files[path];
    if (!file) continue;
    const xml = await file.async("string");
    const runs = [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) =>
      (m[1] ?? "")
        .replace(/&lt;/g, "<")
        .replace(/&gt;/g, ">")
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, "&"),
    );
    if (runs.length > 0) slides.push(runs.join(" "));
  }
  return slides
    .map((s, i) => `【投影片 ${i + 1}】${s}`)
    .join("\n");
}

async function prepareAttachment(
  att: z.infer<typeof attachmentArg>,
): Promise<PreparedAttachment> {
  const ext = fileExtension(att.name);
  const mime = att.mimeType.toLowerCase();
  const isImage =
    IMAGE_MIMES.has(mime) || ext === "jpg" || ext === "jpeg";
  if (isImage) {
    return {
      name: att.name,
      text: null,
      imageData: att.dataBase64.replace(/\s+/g, ""),
      imageMime: "image/jpeg",
    };
  }

  const buffer = decodeBase64(att.dataBase64);
  let text: string;
  try {
    if (ext === "md" || ext === "markdown" || mime === "text/markdown") {
      text = buffer.toString("utf-8");
    } else if (ext === "docx") {
      text = await extractDocxText(buffer);
    } else if (ext === "pdf" || mime === "application/pdf") {
      const pdf = await getDocumentProxy(new Uint8Array(buffer));
      const extracted = await extractPdfText(pdf, { mergePages: true });
      text = extracted.text;
    } else if (ext === "xlsx") {
      const wb = XLSX.read(new Uint8Array(buffer), { type: "array" });
      const parts: string[] = [];
      for (const sheetName of wb.SheetNames) {
        const sheet = wb.Sheets[sheetName];
        if (!sheet) continue;
        const csv = XLSX.utils.sheet_to_csv(sheet).trim();
        if (csv) parts.push(`【工作表：${sheetName}】\n${csv}`);
      }
      text = parts.join("\n\n");
    } else if (ext === "pptx") {
      text = await extractPptxText(buffer);
    } else {
      throw new Error(
        `不支援的檔案格式：${att.name}。目前可上傳 DOCX、PDF、MD、XLSX、PPTX、JPG。`,
      );
    }
  } catch (e) {
    if (e instanceof Error && e.message.startsWith("不支援的檔案格式")) {
      throw e;
    }
    throw new Error(
      `讀取檔案「${att.name}」失敗，檔案可能已損壞或格式不正確，請換一個檔案再試。`,
    );
  }
  text = text.trim();
  if (!text) {
    throw new Error(
      `檔案「${att.name}」抽不出文字內容（可能是掃描影像或空白文件），請換一個檔案再試。`,
    );
  }
  if (text.length > MAX_ATTACHMENT_TEXT) {
    text =
      text.slice(0, MAX_ATTACHMENT_TEXT) +
      "\n（檔案內容過長，以上為前段節錄）";
  }
  return { name: att.name, text, imageData: null, imageMime: null };
}

type ContentPart =
  | { type: "text"; text: string }
  | { type: "image_url"; image_url: { url: string } };

interface WorkOptions {
  attachment?: PreparedAttachment | null;
  temperature?: number | null;
  thinking?: boolean | null;
  reasoningEffort?: "low" | "high" | "max" | null;
}

async function executeWork(
  ctx: Ctx,
  apiKey: string,
  mode: z.infer<typeof modeEnum>,
  model: string,
  prompt: string,
  opts: WorkOptions = {},
): Promise<WorkResult> {
  const attachment = opts.attachment ?? null;
  const temperature = opts.temperature ?? null;
  let baseContent = prompt;
  if (attachment?.text) {
    baseContent = `（使用者附加了檔案「${attachment.name}」，內容如下）\n\n${attachment.text}\n\n（檔案內容結束）\n\n使用者需求：${prompt}`;
  }
  let userContent = baseContent;
  let sources: { title: string; url: string }[] = [];

  if (mode === "research") {
    const search = await ctx.tool.web_search(prompt);
    const results = (search.content.results ?? [])
      .filter((r) => r.url)
      .slice(0, 6);
    if (results.length === 0)
      throw new Error("搜尋沒有找到相關結果，請換個問法再試一次。");
    sources = results.map((r) => ({ title: r.title, url: r.url as string }));
    const context = results
      .map(
        (r, i) =>
          `[${i + 1}] ${r.title}\n來源：${r.source ?? ""}\n網址：${r.url}\n摘要：${r.snippet ?? ""}`,
      )
      .join("\n\n");
    userContent = `問題：${baseContent}\n\n以下是即時搜尋到的資料，請根據這些資料回答，並標註來源編號：\n\n${context}`;
  }

  let userMessageContent: string | ContentPart[] = userContent;
  if (attachment?.imageData) {
    if (!model.toLowerCase().includes("flash")) {
      throw new Error(
        "附加圖片需要支援圖片理解的模型，請改選 DeepSeek-V4.1-Flash-1017（deepseek-flash）再試。",
      );
    }
    userMessageContent = [
      { type: "text", text: userContent },
      {
        type: "image_url",
        image_url: {
          url: `data:${attachment.imageMime ?? "image/jpeg"};base64,${attachment.imageData}`,
        },
      },
    ];
  }

  // DeepSeek ignores temperature while thinking mode is on, so the
  // thinking toggle is the master switch: thinking on → temperature is
  // not sent at all (the client disables the slider in that state);
  // thinking off → a user-set temperature is sent. Legacy rows with no
  // stored toggle fall back to the old rule (temperature set ⇒ thinking
  // off) so re-running them behaves the same as when they were created.
  const requestBody: Record<string, unknown> = {
    model,
    messages: [
      { role: "system", content: SYSTEM_PROMPTS[mode] },
      { role: "user", content: userMessageContent },
    ],
    stream: false,
  };
  if (opts.thinking === true) {
    requestBody.thinking = { type: "enabled" };
    if (opts.reasoningEffort) {
      requestBody.reasoning_effort = opts.reasoningEffort;
    }
  } else if (opts.thinking === false) {
    requestBody.thinking = { type: "disabled" };
    if (temperature !== null) requestBody.temperature = temperature;
  } else if (temperature !== null) {
    requestBody.temperature = temperature;
    requestBody.thinking = { type: "disabled" };
  }

  let res: Response;
  try {
    res = await fetch(`${API_BASE}/chat/completions`, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${apiKey}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(requestBody),
      signal: AbortSignal.timeout(180_000),
    });
  } catch {
    throw new Error("連不上 DeepSeek API 或回應逾時，請稍後再試。");
  }
  if (!res.ok) throw new Error(httpErrorMessage(res.status));
  const json: unknown = await res.json();
  const root =
    json != null && typeof json === "object"
      ? (json as Record<string, unknown>)
      : {};
  const choices = Array.isArray(root.choices) ? root.choices : [];
  const first = choices[0];
  const message =
    first != null && typeof first === "object"
      ? (first as Record<string, unknown>).message
      : null;
  const content =
    message != null &&
    typeof message === "object" &&
    typeof (message as Record<string, unknown>).content === "string"
      ? ((message as Record<string, unknown>).content as string)
      : "";
  if (!content.trim())
    throw new Error("DeepSeek 回傳了空白內容，請再試一次。");
  const reasoningRaw =
    message != null && typeof message === "object"
      ? (message as Record<string, unknown>).reasoning_content
      : null;
  const reasoning =
    typeof reasoningRaw === "string" && reasoningRaw.trim()
      ? reasoningRaw
      : null;
  const usage =
    root.usage != null && typeof root.usage === "object"
      ? (root.usage as Record<string, unknown>)
      : {};
  const totalTokens =
    typeof usage.total_tokens === "number" ? usage.total_tokens : null;
  return { content, reasoning, sources, totalTokens };
}

function toTask(row: StoredTask): TaskRow {
  return {
    id: row.id,
    mode: row.mode,
    title: row.title,
    prompt: row.prompt,
    model: row.model,
    temperature: row.temperature,
    thinking: row.thinking === null ? null : row.thinking === 1,
    reasoningEffort: row.reasoningEffort,
    status: row.status,
    result: row.result,
    reasoning: row.reasoning,
    attachmentName: row.attachmentName,
    sources: parseSources(row.sourcesJson),
    error: row.error,
    totalTokens: row.totalTokens,
    createdAt: row.createdAt.toISOString(),
    updatedAt: row.updatedAt.toISOString(),
    finishedAt: row.finishedAt ? row.finishedAt.toISOString() : null,
  };
}

async function requireKey(ctx: Ctx): Promise<string> {
  const s = await loadSettings(ctx);
  if (!s?.apiKey)
    throw new Error("尚未設定 DeepSeek API Key，請先在上方貼上 Key 並儲存。");
  return s.apiKey;
}

// ---- Result export (DOCX / MD / TXT / XLSX / HTML) ----

type ExportFormat = "docx" | "md" | "txt" | "xlsx" | "html";

const EXPORT_MIME: Record<ExportFormat, string> = {
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  md: "text/markdown;charset=utf-8",
  txt: "text/plain;charset=utf-8",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  html: "text/html;charset=utf-8",
};

function escapeXml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function escapeHtmlText(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

// Same extraction rule as the client preview: a ```html fenced block, or a
// bare full HTML document; anything else is wrapped as preformatted text.
function contentToHtml(content: string, title: string): string {
  const fenced = content.match(/```html[^\n]*\n([\s\S]*?)```/i);
  if (fenced?.[1]?.trim()) return fenced[1].trim();
  const trimmed = content.trim();
  if (/^<!doctype html/i.test(trimmed) || /^<html[\s>]/i.test(trimmed)) {
    return trimmed;
  }
  return `<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<title>${escapeHtmlText(title)}</title>
</head>
<body>
<pre style="white-space:pre-wrap;font-family:inherit;line-height:1.7">${escapeHtmlText(content)}</pre>
</body>
</html>`;
}

async function buildDocx(content: string): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip
    .folder("_rels")
    ?.file(
      ".rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    );
  const paragraphs = content
    .split(/\r?\n/)
    .map(
      (line) =>
        `<w:p><w:r><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`,
    )
    .join("");
  zip
    .folder("word")
    ?.file(
      "document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paragraphs}</w:body></w:document>`,
    );
  return zip.generateAsync({ type: "nodebuffer" });
}

function buildXlsx(content: string): Buffer {
  const rows = content.split(/\r?\n/).map((line) => line.split("\t"));
  const ws = XLSX.utils.aoa_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "內容");
  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" }) as Buffer;
}

async function buildExport(
  content: string,
  format: ExportFormat,
  title: string,
): Promise<{ filename: string; mimeType: string; dataBase64: string }> {
  const safeTitle =
    title.replace(/[\\/:*?"<>|]/g, "").trim().slice(0, 60) || "deepseek-result";
  const filename = `${safeTitle}.${format}`;
  let bytes: Buffer;
  if (format === "docx") bytes = await buildDocx(content);
  else if (format === "xlsx") bytes = buildXlsx(content);
  else if (format === "html")
    bytes = Buffer.from(contentToHtml(content, safeTitle), "utf-8");
  else bytes = Buffer.from(content, "utf-8");
  return {
    filename,
    mimeType: EXPORT_MIME[format],
    dataBase64: bytes.toString("base64"),
  };
}

export const Actions = {
  getStatus: defineAction({
    description:
      "Returns whether a DeepSeek API key is saved, its last 4 characters, the live model list, and the balance snapshot.",
    request: z.object({}),
    response: statusResponse,
    async handler(ctx): Promise<StatusResponse> {
      return toStatus(await loadSettings(ctx));
    },
  }),

  saveKey: defineAction({
    description:
      "Validates a DeepSeek API key against the live API, fetches its model list and balance, and stores the key server-side.",
    request: z.object({
      apiKey: z.string().trim().min(8).max(200),
    }),
    response: statusResponse,
    async handler(ctx, args): Promise<StatusResponse> {
      const { models, balance } = await fetchModelsAndBalance(args.apiKey);
      return storeConnection(ctx, args.apiKey, models, balance);
    },
  }),

  refreshConnection: defineAction({
    description:
      "Re-fetches the model list and balance from DeepSeek using the saved key.",
    request: z.object({}),
    response: statusResponse,
    async handler(ctx): Promise<StatusResponse> {
      const apiKey = await requireKey(ctx);
      const { models, balance } = await fetchModelsAndBalance(apiKey);
      return storeConnection(ctx, apiKey, models, balance);
    },
  }),

  clearKey: defineAction({
    description:
      "Removes the saved DeepSeek API key and its cached model list.",
    request: z.object({}),
    response: statusResponse,
    async handler(ctx): Promise<StatusResponse> {
      const db = ctx.db<typeof schema>();
      await db
        .update(schema.settings)
        .set({
          apiKey: null,
          keyLast4: null,
          modelsJson: null,
          balanceJson: null,
          updatedAt: new Date(),
        })
        .where(eq(schema.settings.id, 1));
      return toStatus(null);
    },
  }),

  runChat: defineAction({
    description:
      "Runs one DeepSeek request immediately in write, code, or research mode, with an optional uploaded file (DOCX/PDF/MD/XLSX/PPTX text is extracted; JPG goes to the vision-capable flash model). Research mode searches the web first and returns cited sources.",
    request: z.object({
      mode: modeEnum,
      model: z.string().trim().min(1).max(100),
      prompt: z.string().trim().min(1).max(8000),
      attachment: attachmentArg.optional(),
      temperature: z.number().min(0).max(1.5).optional(),
      thinking: z.boolean().optional(),
      reasoningEffort: z.enum(["low", "high", "max"]).optional(),
    }),
    response: z.object({
      content: z.string(),
      reasoning: z.string().nullable(),
      sources: z.array(sourceSchema),
      totalTokens: z.number().nullable(),
    }),
    async handler(ctx, args) {
      const apiKey = await requireKey(ctx);
      const prepared = args.attachment
        ? await prepareAttachment(args.attachment)
        : null;
      return executeWork(ctx, apiKey, args.mode, args.model, args.prompt, {
        attachment: prepared,
        temperature: args.temperature ?? null,
        thinking: args.thinking ?? null,
        reasoningEffort: args.reasoningEffort ?? null,
      });
    },
  }),

  createTask: defineAction({
    description:
      "Adds a write, code, or research job to the task queue without running it; an optional uploaded file is parsed now and stored with the task.",
    request: z.object({
      mode: modeEnum,
      model: z.string().trim().min(1).max(100),
      title: z.string().trim().max(80).optional(),
      prompt: z.string().trim().min(1).max(8000),
      attachment: attachmentArg.optional(),
      temperature: z.number().min(0).max(1.5).optional(),
      thinking: z.boolean().optional(),
      reasoningEffort: z.enum(["low", "high", "max"]).optional(),
    }),
    response: z.object({ task: taskSchema }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const prepared = args.attachment
        ? await prepareAttachment(args.attachment)
        : null;
      const title =
        args.title && args.title.length > 0
          ? args.title
          : args.prompt.slice(0, 40);
      const inserted = await db
        .insert(schema.tasks)
        .values({
          mode: args.mode,
          title,
          prompt: args.prompt,
          model: args.model,
          temperature: args.temperature ?? null,
          thinking:
            args.thinking === undefined ? null : args.thinking ? 1 : 0,
          reasoningEffort: args.reasoningEffort ?? null,
          status: "queued",
          attachmentName: prepared?.name ?? null,
          attachmentText: prepared?.text ?? null,
          attachmentImage: prepared?.imageData ?? null,
          attachmentMime: prepared?.imageMime ?? null,
        })
        .returning();
      const row = inserted[0];
      if (!row) throw new Error("建立任務失敗，請再試一次。");
      return { task: toTask(row) };
    },
  }),

  listTasks: defineAction({
    description: "Lists task queue entries, newest first.",
    request: z.object({
      limit: z.number().int().positive().max(100).default(50),
    }),
    response: z.object({ tasks: z.array(taskSchema) }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const rows = await db
        .select()
        .from(schema.tasks)
        .orderBy(desc(schema.tasks.id))
        .limit(args.limit);
      return { tasks: rows.map(toTask) };
    },
  }),

  runTask: defineAction({
    description:
      "Runs (or re-runs) one queued task against DeepSeek and stores its result, sources, and token usage.",
    request: z.object({ id: z.number().int().positive() }),
    response: z.object({ task: taskSchema }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const apiKey = await requireKey(ctx);
      const rows = await db
        .select()
        .from(schema.tasks)
        .where(eq(schema.tasks.id, args.id));
      const task = rows[0];
      if (!task) throw new Error("找不到這個任務。");
      await db
        .update(schema.tasks)
        .set({
          status: "running",
          error: null,
          reasoning: null,
          updatedAt: new Date(),
        })
        .where(eq(schema.tasks.id, args.id));
      try {
        const prepared: PreparedAttachment | null = task.attachmentName
          ? {
              name: task.attachmentName,
              text: task.attachmentText,
              imageData: task.attachmentImage,
              imageMime: task.attachmentMime,
            }
          : null;
        const result = await executeWork(
          ctx,
          apiKey,
          task.mode,
          task.model,
          task.prompt,
          {
            attachment: prepared,
            temperature: task.temperature,
            thinking:
              task.thinking === null ? null : task.thinking === 1,
            reasoningEffort: task.reasoningEffort,
          },
        );
        const now = new Date();
        const updated = await db
          .update(schema.tasks)
          .set({
            status: "done",
            result: result.content,
            reasoning: result.reasoning,
            sourcesJson: JSON.stringify(result.sources),
            totalTokens: result.totalTokens,
            error: null,
            updatedAt: now,
            finishedAt: now,
          })
          .where(eq(schema.tasks.id, args.id))
          .returning();
        const row = updated[0];
        if (!row) throw new Error("任務已執行，但儲存結果失敗。");
        return { task: toTask(row) };
      } catch (e) {
        const message =
          e instanceof Error ? e.message : "執行失敗，請再試一次。";
        const now = new Date();
        await db
          .update(schema.tasks)
          .set({
            status: "failed",
            error: message,
            updatedAt: now,
            finishedAt: now,
          })
          .where(eq(schema.tasks.id, args.id));
        throw new Error(message);
      }
    },
  }),

  deleteTask: defineAction({
    description: "Deletes one task from the queue.",
    request: z.object({ id: z.number().int().positive() }),
    response: z.object({ ok: z.literal(true) }),
    async handler(ctx, args): Promise<{ ok: true }> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.tasks).where(eq(schema.tasks.id, args.id));
      return { ok: true };
    },
  }),

  exportResult: defineAction({
    description:
      "Converts a generated result text into a downloadable file (DOCX, MD, TXT, XLSX, or HTML) and returns it as base64.",
    request: z.object({
      content: z.string().min(1).max(300_000),
      format: z.enum(["docx", "md", "txt", "xlsx", "html"]),
      title: z.string().trim().max(80).optional(),
    }),
    response: z.object({
      filename: z.string(),
      mimeType: z.string(),
      dataBase64: z.string(),
    }),
    async handler(_ctx, args) {
      return buildExport(args.content, args.format, args.title ?? "");
    },
  }),
} satisfies ActionsModule;
