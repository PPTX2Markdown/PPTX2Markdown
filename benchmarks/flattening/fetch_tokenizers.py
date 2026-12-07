"""Fetch tiktoken vocabularies when tiktoken's own download host is unreachable.

    python benchmarks/flattening/fetch_tokenizers.py DIR
    export FLATTEN_TIKTOKEN_DIR=DIR

Unpacks the ``js-tiktoken`` npm package (which ships the same ranks in a compact
form), writes ``<name>.tiktoken`` and ``<name>.meta.json`` and checks each file
against tiktoken's published SHA-256, so the result is byte-identical to the
official vocabulary. Needs ``npm`` on PATH.
"""

from __future__ import annotations

import base64
import hashlib
import json
import subprocess
import sys
import tarfile
import tempfile
from pathlib import Path

from env import TIKTOKEN_SHA256

JS_TIKTOKEN = "js-tiktoken@1.0.21"


def main() -> None:
    target = Path(sys.argv[1] if len(sys.argv) > 1 else "tokenizers").resolve()
    target.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["npm", "pack", JS_TIKTOKEN], cwd=tmp, check=True, capture_output=True)
        archive = next(Path(tmp).glob("js-tiktoken-*.tgz"))
        with tarfile.open(archive) as tar:
            tar.extractall(tmp, filter="data")
        for name, expected in TIKTOKEN_SHA256.items():
            source = (Path(tmp) / "package" / "dist" / "ranks" / f"{name}.js").read_text()
            data = json.loads(source[source.index("{") : source.rindex("}") + 1])
            ranks: dict[bytes, int] = {}
            for line in data["bpe_ranks"].split("\n"):
                if not line:
                    continue
                _, offset, *tokens = line.split(" ")
                for index, token in enumerate(tokens):
                    ranks[base64.b64decode(token)] = int(offset) + index
            body = "".join(
                f"{base64.b64encode(token).decode()} {rank}\n"
                for token, rank in sorted(ranks.items(), key=lambda item: item[1])
            )
            digest = hashlib.sha256(body.encode()).hexdigest()
            if digest != expected:
                raise SystemExit(f"{name}: hash {digest} differs from tiktoken's {expected}")
            (target / f"{name}.tiktoken").write_text(body)
            (target / f"{name}.meta.json").write_text(
                json.dumps({"pat_str": data["pat_str"], "special_tokens": data["special_tokens"]})
            )
            print(f"{name}: ok ({len(ranks)} ranks, sha256 {digest[:12]}…)")


if __name__ == "__main__":
    main()
