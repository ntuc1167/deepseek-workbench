// Drizzle schema for the DeepSeek workbench.
//
// settings: single-row table (id = 1) holding the user's DeepSeek API key
// (server-side only; the client only ever sees its last 4 characters), the
// model list fetched from the API, and the last balance snapshot.
// tasks: the workbench task queue — one row per queued/run/finished job.

import { integer, real, sqliteTable, text } from "drizzle-orm/sqlite-core";

export const settings = sqliteTable("settings", {
  id: integer("id").primaryKey(),
  apiKey: text("api_key"),
  keyLast4: text("key_last4"),
  modelsJson: text("models_json"),
  balanceJson: text("balance_json"),
  updatedAt: integer("updated_at", { mode: "timestamp_ms" })
    .notNull()
    .$defaultFn(() => new Date()),
});

export const tasks = sqliteTable("tasks", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  mode: text("mode", { enum: ["write", "code", "research"] }).notNull(),
  title: text("title").notNull(),
  prompt: text("prompt").notNull(),
  model: text("model").notNull(),
  temperature: real("temperature"),
  thinking: integer("thinking"),
  reasoningEffort: text("reasoning_effort", {
    enum: ["low", "high", "max"],
  }),
  status: text("status", {
    enum: ["queued", "running", "done", "failed"],
  })
    .notNull()
    .default("queued"),
  result: text("result"),
  reasoning: text("reasoning"),
  attachmentName: text("attachment_name"),
  attachmentText: text("attachment_text"),
  attachmentImage: text("attachment_image"),
  attachmentMime: text("attachment_mime"),
  sourcesJson: text("sources_json"),
  error: text("error"),
  totalTokens: integer("total_tokens"),
  createdAt: integer("created_at", { mode: "timestamp_ms" })
    .notNull()
    .$defaultFn(() => new Date()),
  updatedAt: integer("updated_at", { mode: "timestamp_ms" })
    .notNull()
    .$defaultFn(() => new Date()),
  finishedAt: integer("finished_at", { mode: "timestamp_ms" }),
});
