"""Validate staged form bundles before git commit."""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from validate_rules import validate_form_bundle  # noqa: E402


def main() -> int:
    proc = subprocess.run(
        ["git", "-C", str(ROOT), "diff", "--cached", "--name-only", "--diff-filter=ACM"],
        capture_output=True,
        text=True,
    )
    if proc.returncode != 0:
        return 0
    changed_dirs = set()
    for rel in proc.stdout.splitlines():
        p = Path(rel)
        if len(p.parts) >= 4 and p.parts[0] == "forms":
            changed_dirs.add(ROOT / p.parts[0] / p.parts[1] / p.parts[2])

    failed = False
    for fdir in sorted(changed_dirs):
        if (fdir / "rules.json").exists():
            ok, errs, warns = validate_form_bundle(fdir, require_approved=False, strict_sha=True)
            for w in warns:
                print(f"[pre-commit WARN] {w}")
            if not ok:
                failed = True
                for e in errs:
                    print(f"[pre-commit ERROR] {e}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
