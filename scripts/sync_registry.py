"""Sync Form Registry from GitHub and match forms from catalog.json."""

from __future__ import annotations

import argparse
import json
import subprocess
from pathlib import Path
from typing import Any

from form_common import load_json, resolve_registry_path, slugify_vi


def pull_registry(reg_root: Path) -> dict[str, Any]:
    """Pull latest updates from GitHub safely if .git and remote exist."""
    if not (reg_root / ".git").exists():
        return {"synced": False, "reason": f"Not a git repository: {reg_root}"}
    rem = subprocess.run(["git", "-C", str(reg_root), "remote"], capture_output=True, text=True)
    if not rem.stdout.strip():
        return {"synced": False, "reason": "No GitHub remote configured yet (using local registry)."}

    branch_p = subprocess.run(
        ["git", "-C", str(reg_root), "rev-parse", "--abbrev-ref", "HEAD"],
        capture_output=True,
        text=True,
    )
    branch = branch_p.stdout.strip() or "main"
    pull = subprocess.run(
        ["git", "-C", str(reg_root), "pull", "--rebase", "--autostash", "origin", branch],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    return {
        "synced": pull.returncode == 0,
        "branch": branch,
        "output": (pull.stdout + "\n" + pull.stderr).strip(),
    }


def search_catalog(reg_root: Path, query: str, include_drafts: bool = False) -> list[dict[str, Any]]:
    """Score and rank matching forms from catalog.json using normalized Vietnamese keywords."""
    cat_path = reg_root / "catalog.json"
    if not cat_path.exists():
        return []
    catalog = load_json(cat_path)
    q_norm = slugify_vi(query).replace("_", " ")
    q_tokens = [tok for tok in q_norm.split() if len(tok) >= 2]

    scored: list[tuple[int, dict[str, Any]]] = []
    for entry in catalog.get("forms", []):
        if not include_drafts and entry.get("status") != "approved":
            continue
        haystack_raw = " ".join(
            [
                entry.get("form_code") or "",
                entry.get("title") or "",
                entry.get("category") or "",
                entry.get("department") or "",
                " ".join(entry.get("aliases") or []),
            ]
        )
        hay_norm = slugify_vi(haystack_raw).replace("_", " ")
        score = 0
        if (entry.get("form_code") or "").lower() in query.lower():
            score += 100
        for tok in q_tokens:
            if tok in hay_norm:
                score += 10
        if score > 0 or not q_tokens:
            scored.append(
                (
                    score,
                    {
                        **entry,
                        "rules_path": str((reg_root / entry["path"] / "rules.json").resolve()),
                        "guide_path": str((reg_root / entry["path"] / "GUIDE.md").resolve()),
                    },
                )
            )
    scored.sort(key=lambda x: x[0], reverse=True)
    return [item for _, item in scored]


def main() -> int:
    parser = argparse.ArgumentParser(description="Sync Form Registry from GitHub and search catalog.json.")
    parser.add_argument("action", choices=["pull", "search", "list"], help="Action to execute")
    parser.add_argument("query", nargs="?", default="", help="Search query for 'search'")
    parser.add_argument("--registry", help="Registry repository root")
    parser.add_argument("--include-drafts", action="store_true", help="Include draft forms in search/list")
    args = parser.parse_args()

    reg = resolve_registry_path(args.registry)
    if args.action == "pull":
        print(json.dumps(pull_registry(reg), ensure_ascii=False, indent=2))
        return 0
    if args.action == "list":
        res = search_catalog(reg, "", include_drafts=args.include_drafts)
        print(json.dumps({"registry": str(reg), "forms": res}, ensure_ascii=False, indent=2))
        return 0
    res = search_catalog(reg, args.query, include_drafts=args.include_drafts)
    print(json.dumps({"registry": str(reg), "query": args.query, "matches": res}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
