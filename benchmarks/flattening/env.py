"""Tokenizers and the pinned environment every result records.

Tokenizers
- ``o200k_base`` and ``cl100k_base`` (tiktoken; GPT-4o / GPT-4 vocabularies).
- ``tekken`` (Mistral ``tekken_240911.json`` shipped in ``mistral-common``).

tiktoken downloads its vocabulary on first use. Where that host is unreachable, set
``FLATTEN_TIKTOKEN_DIR`` to a folder holding ``<name>.tiktoken`` and
``<name>.meta.json`` (see ``fetch_tokenizers.py``); the vocabulary hash is checked
against tiktoken's published SHA-256 either way.
"""

from __future__ import annotations

import base64
import hashlib
import importlib.metadata as metadata
import json
import os
import platform
import subprocess
import sys
from functools import cache
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPO = HERE.parent.parent

# tiktoken's published hashes for the vocabulary files.
TIKTOKEN_SHA256 = {
    "cl100k_base": "223921b76ee99bde995b7ff738513eef100fb51d18c93597a113bcffe865b2a7",
    "o200k_base": "446a9538cb6c348e3516120d7c08b09f57c36495e2acfffe59a5bf8b0cfb1a2d",
}
TOKENIZERS = ("o200k_base", "cl100k_base", "tekken")
PRIMARY = "o200k_base"


@cache
def _tiktoken(name: str):
    import tiktoken

    folder = os.environ.get("FLATTEN_TIKTOKEN_DIR")
    if not folder:
        return tiktoken.get_encoding(name)
    data = (Path(folder) / f"{name}.tiktoken").read_bytes()
    digest = hashlib.sha256(data).hexdigest()
    if digest != TIKTOKEN_SHA256[name]:
        raise RuntimeError(f"{name}.tiktoken hash {digest} differs from tiktoken's")
    ranks = {
        base64.b64decode(token): int(rank)
        for token, rank in (line.split() for line in data.decode().splitlines() if line)
    }
    meta = json.loads((Path(folder) / f"{name}.meta.json").read_text())
    return tiktoken.Encoding(
        name=name,
        pat_str=meta["pat_str"],
        mergeable_ranks=ranks,
        special_tokens=meta["special_tokens"],
    )


@cache
def _tekken():
    import mistral_common
    from mistral_common.tokens.tokenizers.tekken import Tekkenizer

    path = Path(mistral_common.__file__).parent / "data" / "tekken_240911.json"
    return Tekkenizer.from_file(path)


@cache
def count(text: str, tokenizer: str = PRIMARY) -> int:
    if not text:
        return 0
    if tokenizer == "tekken":
        return len(_tekken().encode(text, bos=False, eos=False))
    return len(_tiktoken(tokenizer).encode(text, disallowed_special=()))


def counts(text: str) -> dict[str, int]:
    return {name: count(text, name) for name in TOKENIZERS}


def _version(package: str) -> str | None:
    try:
        return metadata.version(package)
    except metadata.PackageNotFoundError:
        return None


def _git(*args: str) -> str | None:
    try:
        return subprocess.run(
            ["git", "-C", str(REPO), *args], capture_output=True, text=True, check=True
        ).stdout.strip()
    except (OSError, subprocess.CalledProcessError):
        return None


def environment() -> dict:
    """Everything needed to say which code and tokenizers produced a result."""

    tokenizers = {
        "o200k_base": {
            "library": "tiktoken",
            "version": _version("tiktoken"),
            "vocab_sha256": TIKTOKEN_SHA256["o200k_base"],
        },
        "cl100k_base": {
            "library": "tiktoken",
            "version": _version("tiktoken"),
            "vocab_sha256": TIKTOKEN_SHA256["cl100k_base"],
        },
        "tekken": {
            "library": "mistral-common",
            "version": _version("mistral-common"),
            "vocab": "tekken_240911.json",
        },
    }
    return {
        "git_commit": _git("rev-parse", "HEAD"),
        "git_dirty_src": bool(_git("status", "--porcelain", "--", "src")),
        "pptx2markdown": _version("pptx2markdown"),
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "packages": {
            name: _version(name)
            for name in (
                "pydantic",
                "python-pptx",
                "lxml",
                "matplotlib",
                "tiktoken",
                "mistral-common",
            )
        },
        "tokenizers": tokenizers,
        "primary_tokenizer": PRIMARY,
    }
