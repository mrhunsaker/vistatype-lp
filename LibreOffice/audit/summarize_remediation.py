# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Validate and re-summarize LibreOffice/bug_remediation.json.

Run after marking an item complete::

    python audit/summarize_remediation.py            # check only
    python audit/summarize_remediation.py --write    # also refresh "summary"

Exit status is non-zero when the file breaks the completion protocol
(for example a complete item without a resolution, or a complete item whose
dependency is still open).
"""
import argparse
import json
import os
import sys

PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "bug_remediation.json")
STATES = {"open", "in_progress", "complete", "wont_fix", "blocked"}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--write", action="store_true")
    args = ap.parse_args()
    with open(PATH, encoding="utf-8") as fh:
        data = json.load(fh)
    problems = []
    by_id = {i["id"]: i for i in data["issues"]}
    for kind in ("issues", "gaps"):
        for item in data[kind]:
            iid, st = item["id"], item.get("status")
            if st not in STATES:
                problems.append("%s: bad status %r" % (iid, st))
            done = st == "complete"
            if done != bool(item.get("completed")):
                problems.append("%s: 'completed' flag disagrees with status" % iid)
            if done:
                for f in ("completed_at", "resolution", "changelog_entry"):
                    if not item.get(f):
                        problems.append("%s: complete but '%s' is empty" % (iid, f))
                for dep in item.get("depends_on", []):
                    if by_id.get(dep, {}).get("status") != "complete":
                        problems.append("%s: complete before dependency %s" % (iid, dep))
            if st in ("wont_fix", "blocked") and not item.get("resolution"):
                problems.append("%s: %s needs a resolution" % (iid, st))
    summary = {
        "issues_total": len(data["issues"]),
        "issues_open": sum(i["status"] not in ("complete", "wont_fix") for i in data["issues"]),
        "issues_complete": sum(i["status"] == "complete" for i in data["issues"]),
        "gaps_total": len(data["gaps"]),
        "gaps_open": sum(g["status"] not in ("complete", "wont_fix") for g in data["gaps"]),
        "gaps_complete": sum(g["status"] == "complete" for g in data["gaps"]),
    }
    print(json.dumps(summary, indent=2))
    if args.write:
        data["summary"] = summary
        with open(PATH, "w", encoding="utf-8") as fh:
            json.dump(data, fh, indent=2, ensure_ascii=False)
            fh.write("\n")
    for p in problems:
        print("PROBLEM:", p)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
