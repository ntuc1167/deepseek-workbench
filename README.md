# DeepSeek Workbench

A web workbench for working with the DeepSeek API, built in November 2026.

## What it does
- Three modes: **writing**, **coding**, and **research**, plus a task queue
- Fetches the model list live from the DeepSeek API
- Coding mode outputs a single self-contained HTML page, with rendered preview and download
- File upload (DOCX / PDF / MD / XLSX / PPTX / JPG, up to 30 MB) as model context; JPG is read by the Flash model
- Thinking-mode controls (off / low / high / max) and a temperature slider
- Results export to DOCX / MD / TXT / XLSX / HTML
- Task queue: run immediately or queue, re-run, inspect token usage, delete

## Stack
TypeScript · React 19 · Bun · Drizzle ORM · Tailwind CSS

## About this repo
This is the source of a workbench built as a Muse Space (full-stack TypeScript). The server uses the Muse Space SDK, so it runs inside a Muse Space; the code is published as-is for reading and reference.

The DeepSeek API key is entered in the workbench UI and stored server-side. It is never committed to this repo.
