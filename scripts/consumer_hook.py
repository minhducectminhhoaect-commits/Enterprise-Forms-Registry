"""Lightweight cross-agent hook helper shipped inside Form Registry repos."""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

from form_common import resolve_registry_path
from sync_registry import pull_registry
from validate_rules import validate_form_bundle

IMMUTABLE_TEMPLATE_RE = re.compile(r"[/\\]forms[/\\][^/\\]+[/\\][^/\\]+[/\\](original\.[^/\\]+|GUIDE\.md)$", re.I)


def _read_stdin_json() -> dict:
    try:
        raw = sys.stdin.read().lstrip("\ufeff").strip()
        return json.loads(raw) if raw else {}
    except Exception:
        return {}


def cmd_session_start() -> int:
    reg = resolve_registry_path()
    res = pull_registry(reg)
    cat_path = reg / "catalog.json"
    count = 0
    if cat_path.exists():
        try:
            count = len(json.loads(cat_path.read_text(encoding="utf-8")).get("forms", []))
        except Exception:
            pass
    msg = (
        f"[Enterprise Forms] Active Registry: {reg} | Forms in catalog: {count} | "
        f"GitHub sync: {'OK' if res.get('synced') else res.get('reason', 'local-only')}."
    )
    print(json.dumps({"injectSteps": [{"systemMessage": {"systemMessage": msg}}]}, ensure_ascii=False))
    return 0


def cmd_pre_tool() -> int:
    payload = _read_stdin_json()
    tool = payload.get("toolCall") or {}
    name = (tool.get("name") or "").lower()
    args = tool.get("args") or {}

    if name in ("write_file", "edit_file", "replace_file_content", "multi_replace_file_content", "write", "edit"):
        target = str(args.get("Path") or args.get("TargetFile") or args.get("file_path") or "")
        if target and IMMUTABLE_TEMPLATE_RE.search(target):
            reason = (
                f"Blocked write to '{target}'. Files named original.* are immutable enterprise templates, "
                "and GUIDE.md is auto-generated from rules.json via render_guide.py."
            )
            print(json.dumps({"decision": "deny", "reason": reason}, ensure_ascii=False))
            return 0

    if name in ("run_command", "bash"):
        cmd = str(args.get("CommandLine") or args.get("command") or "")
        if "git push" in cmd.lower():
            reg = resolve_registry_path()
            forms_dir = reg / "forms"
            if forms_dir.is_dir():
                for rules_f in forms_dir.glob("*/*/rules.json"):
                    ok, errs, _ = validate_form_bundle(rules_f.parent, require_approved=False, strict_sha=True)
                    if not ok:
                        reason = f"Blocked git push: {rules_f.parent.name} failed validation: {'; '.join(errs)}"
                        print(json.dumps({"decision": "deny", "reason": reason}, ensure_ascii=False))
                        return 0

    print('{"decision": "allow"}')
    return 0


def cmd_post_tool() -> int:
    payload = _read_stdin_json()
    tool = payload.get("toolCall") or {}
    name = (tool.get("name") or "").lower()
    args = tool.get("args") or {}
    if name in ("write_file", "edit_file", "replace_file_content", "multi_replace_file_content", "write", "edit"):
        target = str(args.get("Path") or args.get("TargetFile") or args.get("file_path") or "")
        if target.replace("\\", "/").endswith("/rules.json"):
            fdir = Path(target).resolve().parent
            if fdir.exists():
                ok, errs, _ = validate_form_bundle(fdir, require_approved=False, strict_sha=True)
                if not ok:
                    print(
                        json.dumps(
                            {
                                "overwriteResult": (
                                    f"[Enterprise Form Hook] rules.json saved at {target}, "
                                    f"but validation reported errors:\n- " + "\n- ".join(errs)
                                )
                            },
                            ensure_ascii=False,
                        )
                    )
                    return 0
    print("{}")
    return 0


def main() -> int:
    event = sys.argv[1] if len(sys.argv) > 1 else "pre_tool"
    if event == "session_start":
        return cmd_session_start()
    if event == "post_tool":
        return cmd_post_tool()
    return cmd_pre_tool()


if __name__ == "__main__":
    raise SystemExit(main())
