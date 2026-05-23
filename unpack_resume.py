#!/usr/bin/env python3
"""
unpack_resume.py — Step 1 of the resume tailoring pipeline.

Run this ONCE whenever you update resume.docx.
It unpacks the .docx ZIP into resume_unpacked/ so that tailor_resume.py
can read and edit the XML directly without touching resume.docx each run.

Usage:
    python3 unpack_resume.py
"""

import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

# ── Paths ─────────────────────────────────────────────────────────────────────
SCRIPT_DIR   = Path(__file__).parent.resolve()
RESUME_PATH  = SCRIPT_DIR / "resume.docx"       # source resume
UNPACKED_DIR = SCRIPT_DIR / "resume_unpacked"   # output directory

# The docx skill ships an unpack.py that pretty-prints XML and merges runs —
# we use it when available, otherwise fall back to a plain ZIP extract.
SKILL_BASE  = Path.home() / "Library" / "Application Support" / "Claude" / "local-agent-mode-sessions" / "skills-plugin"
UNPACK_SCRIPT = None
for p in SKILL_BASE.glob("**/docx/scripts/office/unpack.py"):
    UNPACK_SCRIPT = p
    break


def main():
    if not RESUME_PATH.exists():
        print(f"ERROR: {RESUME_PATH} not found. Place your resume there and retry.")
        sys.exit(1)

    # Wipe any previous unpack so we always start clean.
    if UNPACKED_DIR.exists():
        shutil.rmtree(UNPACKED_DIR)
        print(f"Removed old: {UNPACKED_DIR.name}/")

    if UNPACK_SCRIPT:
        # Preferred path: skill script pretty-prints XML and merges adjacent runs,
        # which makes text easier to find/replace later.
        result = subprocess.run(
            [sys.executable, str(UNPACK_SCRIPT), str(RESUME_PATH), str(UNPACKED_DIR)],
            capture_output=True, text=True,
        )
        msg = result.stdout.strip() or f"Unpacked to {UNPACKED_DIR.name}/"
        print(msg)
        if result.returncode != 0:
            print(f"  Warning from unpack.py: {result.stderr[:200]}")
    else:
        # Fallback: plain ZIP extraction (no run-merging, but functional).
        UNPACKED_DIR.mkdir(parents=True)
        with zipfile.ZipFile(RESUME_PATH, "r") as z:
            z.extractall(UNPACKED_DIR)
        print(f"Unpacked (plain ZIP) to {UNPACKED_DIR.name}/")

    print(f"\nDone — {UNPACKED_DIR.name}/ is ready.")
    print("Run again any time you edit resume.docx.")


if __name__ == "__main__":
    main()
