"""Run kordoc (a Node.js library) as a benchmark converter.

kordoc is installed, pinned, under ``benchmarks/kordoc`` (``npm ci --omit=optional --omit=peer`` there). One
long-lived ``node kordoc/worker.mjs`` process per configuration parses every deck,
so Node's start-up and module loading stay out of the timings, as the Python
converters' imports do. The worker calls kordoc's public ``parse()`` on the file's
bytes and returns its Markdown; the full ``ParseResult`` (blocks, pages, warnings,
metadata, with image bytes replaced by their size) is kept as ``converter.last_raw``
so the benchmarks can store kordoc's own output next to the Markdown.
"""

from __future__ import annotations

import atexit
import json
import shutil
import subprocess
from pathlib import Path
from typing import Any

KORDOC_DIR = Path(__file__).resolve().parent / "kordoc"
WORKER = KORDOC_DIR / "worker.mjs"

# kordoc's documented options for retrieval use: chart values as tables and every
# table as a GFM pipe table (a vertically merged value repeated on each covered row).
RAG_OPTIONS: dict[str, Any] = {"charts": True, "tableFormat": "gfm"}


def installed_version() -> str:
    """The kordoc version installed under benchmarks/kordoc, or '?'."""

    manifest = KORDOC_DIR / "node_modules" / "kordoc" / "package.json"
    try:
        return json.loads(manifest.read_text(encoding="utf-8"))["version"]
    except (OSError, ValueError, KeyError):
        return "?"


def node_version() -> str:
    node = shutil.which("node")
    if node is None:
        return "?"
    return subprocess.run([node, "--version"], capture_output=True, text=True).stdout.strip()


class KordocConverter:
    """``Path -> Markdown`` through a kordoc worker process, with the raw result kept."""

    def __init__(self, options: dict[str, Any] | None = None) -> None:
        node = shutil.which("node")
        if node is None:
            raise ImportError("kordoc needs Node.js >= 20 on PATH")
        if not (KORDOC_DIR / "node_modules" / "kordoc").is_dir():
            raise ImportError(
                "kordoc is not installed: run `npm ci --omit=optional --omit=peer` in benchmarks/kordoc"
            )
        self.options = dict(options or {})
        self._process = subprocess.Popen(
            [node, str(WORKER)],
            cwd=KORDOC_DIR,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            bufsize=1,
        )
        ready = json.loads(self._readline())
        self.version: str = ready["version"]
        self.node: str = ready["node"]
        self._next_id = 0
        self.last_raw: dict[str, Any] | None = None
        self.last_elapsed_ms: float | None = None
        atexit.register(self.close)

    def _readline(self) -> str:
        assert self._process.stdout is not None
        line = self._process.stdout.readline()
        if not line:
            error = self._process.stderr.read() if self._process.stderr else ""
            raise RuntimeError(f"kordoc worker exited: {error.strip()}")
        return line

    def __call__(self, path: Path) -> str:
        assert self._process.stdin is not None
        self._next_id += 1
        request = {"id": self._next_id, "path": str(Path(path).resolve()), "options": self.options}
        self._process.stdin.write(json.dumps(request) + "\n")
        self._process.stdin.flush()
        response = json.loads(self._readline())
        self.last_raw = response.get("raw")
        self.last_elapsed_ms = response.get("elapsed_ms")
        if not response["ok"]:
            raise RuntimeError(f"kordoc: {response['error']}")
        return response["markdown"]

    def close(self) -> None:
        if self._process.poll() is None:
            if self._process.stdin is not None:
                self._process.stdin.close()
            try:
                self._process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                self._process.kill()


__all__ = ["KordocConverter", "RAG_OPTIONS", "installed_version", "node_version"]
