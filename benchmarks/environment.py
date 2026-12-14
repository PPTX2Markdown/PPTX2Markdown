"""The machine, runtimes and converter versions a benchmark ran with."""

from __future__ import annotations

import os
import platform
import subprocess
import sys
from importlib import metadata
from pathlib import Path

from kordoc_adapter import KORDOC_DIR, installed_version, node_version

REPO = Path(__file__).resolve().parent.parent


def _run(*command: str) -> str:
    try:
        return subprocess.run(command, capture_output=True, text=True, timeout=10).stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return "?"


def _cpu() -> str:
    if sys.platform == "darwin":
        return _run("sysctl", "-n", "machdep.cpu.brand_string")
    try:
        for line in Path("/proc/cpuinfo").read_text().splitlines():
            if line.startswith("model name"):
                return line.split(":", 1)[1].strip()
    except OSError:
        pass
    return platform.processor() or "?"


def _memory_gb() -> float | str:
    if sys.platform == "darwin":
        value = _run("sysctl", "-n", "hw.memsize")
        return round(int(value) / 2**30, 1) if value.isdigit() else "?"
    try:
        pages, size = os.sysconf("SC_PHYS_PAGES"), os.sysconf("SC_PAGE_SIZE")
        return round(pages * size / 2**30, 1)
    except (ValueError, OSError, AttributeError):
        return "?"


def _package(name: str) -> str:
    try:
        return metadata.version(name)
    except metadata.PackageNotFoundError:
        return "-"


def environment() -> dict[str, object]:
    return {
        "os": platform.platform(),
        "machine": platform.machine(),
        "cpu": _cpu(),
        "cpu_count": os.cpu_count(),
        "memory_gb": _memory_gb(),
        "python": sys.version.split()[0],
        "python_executable": sys.executable,
        "node": node_version(),
        "pptx2markdown_commit": _run("git", "-C", str(REPO), "rev-parse", "HEAD"),
        "packages": {
            name: _package(name)
            for name in (
                "pptx2markdown",
                "markitdown",
                "firecrawl-anydoc",
                "python-pptx",
                "lxml",
            )
        },
        "kordoc": {
            "version": installed_version(),
            "install": "npm ci --omit=optional --omit=peer in benchmarks/kordoc (package.json pins kordoc; "
            "optional and peer dependencies omitted: OCR, image codecs, PDF rendering)",
            "lockfile": str((KORDOC_DIR / "package-lock.json").relative_to(REPO)),
        },
    }


__all__ = ["environment"]
