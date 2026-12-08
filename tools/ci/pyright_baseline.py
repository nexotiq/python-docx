"""Fail when pyright reports more errors in any file than the recorded baseline.

Upstream python-docx is not yet clean under its own `pyright --strict` configuration, so
a plain pyright run always fails. This script runs pyright over `src/docx` and `tests`,
counts errors per file, and compares the counts with `pyright-baseline.json`, which lives
next to this script. It fails if any file has more errors than its baseline count, and
reports files that improved so the baseline can be tightened.

Limitation: only per-file counts are compared, so a change that fixes one existing error
and introduces a different one in the same file is not caught. Counts keep the baseline
small and stable across line-number shifts; review pyright output for files you touch.

Usage::

    python tools/ci/pyright_baseline.py            # check against the baseline
    python tools/ci/pyright_baseline.py --update   # rewrite the baseline from this run
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
BASELINE = Path(__file__).resolve().parent / "pyright-baseline.json"
TARGETS = ["src/docx", "tests"]


def _error_counts() -> Counter[str]:
    """Return the number of pyright errors per file, keyed by repo-relative POSIX path."""
    proc = subprocess.run(
        ["pyright", "--outputjson", "--pythonpath", sys.executable, *TARGETS],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=False,
    )
    # -- pyright exits 0 (no errors) or 1 (errors found) after a completed analysis; any
    # -- other status (fatal error, bad config, bad arguments) means the run is unusable --
    if proc.returncode not in (0, 1):
        sys.stderr.write(proc.stdout + proc.stderr)
        raise SystemExit(f"pyright failed with exit status {proc.returncode}")
    try:
        report = json.loads(proc.stdout)
    except json.JSONDecodeError:
        sys.stderr.write(proc.stdout + proc.stderr)
        raise SystemExit("pyright did not produce a JSON report") from None
    diagnostics = report.get("generalDiagnostics")
    files_analyzed = report.get("summary", {}).get("filesAnalyzed", 0)
    if not isinstance(diagnostics, list) or files_analyzed == 0:
        raise SystemExit("pyright report is incomplete (no diagnostics list or no files)")
    counts: Counter[str] = Counter()
    for diag in diagnostics:
        if diag.get("severity") == "error":
            path = Path(os.path.relpath(diag["file"], ROOT)).as_posix()
            counts[path] += 1
    return counts


def main(argv: list[str]) -> int:
    counts = _error_counts()
    if "--update" in argv:
        if not counts:
            raise SystemExit("refusing to write an empty baseline")
        BASELINE.write_text(json.dumps(dict(sorted(counts.items())), indent=1) + "\n")
        print(f"baseline written: {sum(counts.values())} errors in {len(counts)} files")
        return 0

    baseline: dict[str, int] = json.loads(BASELINE.read_text())
    worse = {f: (baseline.get(f, 0), n) for f, n in counts.items() if n > baseline.get(f, 0)}
    better = {f: (b, counts.get(f, 0)) for f, b in baseline.items() if counts.get(f, 0) < b}

    for f, (old, new) in sorted(better.items()):
        print(f"improved: {f}: {old} -> {new} (run with --update to tighten the baseline)")
    for f, (old, new) in sorted(worse.items()):
        print(f"NEW ERRORS: {f}: {old} -> {new}")
    print(f"pyright errors: {sum(counts.values())} (baseline {sum(baseline.values())})")
    if worse:
        print("Run `pyright <file>` to see the new errors.")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
