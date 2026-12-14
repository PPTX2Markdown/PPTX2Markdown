// Long-lived kordoc worker for the Python benchmarks (benchmarks/kordoc_adapter.py).
//
// One JSON request per stdin line: {"id": 1, "path": "/abs/deck.pptx", "options": {...}}.
// One JSON response per stdout line, in the same order:
//   {"id": 1, "ok": true, "markdown": "...", "elapsed_ms": 3.2, "raw": {...}}
//   {"id": 1, "ok": false, "error": "...", "elapsed_ms": 1.0}
// `raw` is kordoc's whole ParseResult with image bytes replaced by their size, so the
// benchmark can keep kordoc's own output (blocks, warnings, metadata) next to the Markdown.
// elapsed_ms times parse() alone: reading the file, parsing and rendering Markdown.
// Keeping the process alive means Node's start-up and module loading are not timed,
// as the Python converters are timed without their import.

import { readFile } from "node:fs/promises"
import { createInterface } from "node:readline"
import { performance } from "node:perf_hooks"
import { parse, VERSION } from "kordoc"

function withoutBytes(value) {
  return JSON.parse(
    JSON.stringify(value, (key, item) => {
      if (item instanceof Uint8Array) return { bytes: item.length }
      if (item && item.type === "Buffer" && Array.isArray(item.data)) return { bytes: item.data.length }
      return item
    }),
  )
}

process.stdout.write(JSON.stringify({ ready: true, version: VERSION, node: process.version }) + "\n")

const lines = createInterface({ input: process.stdin, crlfDelay: Infinity })
for await (const line of lines) {
  if (!line.trim()) continue
  const request = JSON.parse(line)
  const started = performance.now()
  let response
  try {
    // Read the bytes here, as the Python converters read their file inside the timed call.
    const data = await readFile(request.path)
    const result = await parse(data, request.options ?? {})
    const elapsed = performance.now() - started
    response = result.success
      ? { id: request.id, ok: true, markdown: result.markdown ?? "", elapsed_ms: elapsed, raw: withoutBytes(result) }
      : { id: request.id, ok: false, error: result.error ?? "parse failed", elapsed_ms: elapsed, raw: withoutBytes(result) }
  } catch (error) {
    response = {
      id: request.id,
      ok: false,
      error: error instanceof Error ? `${error.name}: ${error.message}` : String(error),
      elapsed_ms: performance.now() - started,
    }
  }
  process.stdout.write(JSON.stringify(response) + "\n")
}
