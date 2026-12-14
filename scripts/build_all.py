"""
build_all.py (v3.0 — Unified 10-Theme 4-Sheet Build Pipeline)
LOCKED ASSETS: Does NOT run any vector generator over assets/cats/, assets/dogs/,
or assets/backgrounds/. Reads Astra's high-res PNG assets strictly read-only.

Pipeline:
  1. build_templates.py    -> 40 clean 4-sheet workbooks (10 themes x 4 editions, NO _Database)
  2. excel_com_enhancer.py -> Anime banners + 8 Pastel Rounded Pill Shapes + SPR_HERO_S0..S5
  3. verify_and_preview.py -> 40/40 Excel 16.0 audit + crisp PNG previews
"""

import subprocess
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent

PIPELINE = [
    "build_templates.py",
    "excel_com_enhancer.py",
    "verify_and_preview.py",
]


def main():
    extra_args = sys.argv[1:]
    for script in PIPELINE:
        print(f"\n{'='*60}\nRunning {script} {' '.join(extra_args)}...\n{'='*60}")
        res = subprocess.run([sys.executable, str(SCRIPTS / script), *extra_args], check=False)
        if res.returncode != 0:
            raise SystemExit(f"Pipeline stopped: {script} exited with code {res.returncode}")
    print("\nALL DONE! Workbooks built, enhanced, audited (0 errors), and previewed cleanly.")


if __name__ == "__main__":
    main()
