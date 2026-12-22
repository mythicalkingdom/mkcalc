#!/usr/bin/env python3
"""An example helper for mkcalc (docs/HELPERS.md): one value, and blocks that fill several cells."""
import datetime
import json
import sys


def describe():
    return {"protocol": 1, "name": "Example Helper", "actions": [
        {"id": "now", "label": "Time Stamp (one value)"},
        {"id": "table", "label": "Times Table (fills the selection)"},
        {"id": "summary", "label": "Summary of the Selection"},
    ]}


def run(action, request):
    cells = request.get("cells", {})
    if action == "now":
        return {"ok": True, "value": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    if action == "table":
        rows, cols = cells.get("rows", 1), cells.get("columns", 1)
        if rows == 1 and cols == 1:
            rows = cols = 10
        return {"ok": True, "values": [[(r + 1) * (c + 1) for c in range(cols)] for r in range(rows)],
                "notice": "%d x %d times table" % (rows, cols)}
    if action == "summary":
        numbers = [v for row in cells.get("values", []) for v in row
                   if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if not numbers:
            return {"ok": False, "error": "Select some cells with numbers first."}
        return {"ok": True, "values": [
            ["Count", len(numbers)],
            ["Total", sum(numbers)],
            ["Average", sum(numbers) / len(numbers)],
            ["Smallest", min(numbers)],
            ["Largest", max(numbers)]]}
    return {"ok": False, "error": "unknown action: " + action}


if __name__ == "__main__":
    if sys.argv[1:2] == ["describe"]:
        print(json.dumps(describe()))
    elif len(sys.argv) > 2 and sys.argv[1] == "run":
        print(json.dumps(run(sys.argv[2], json.load(sys.stdin))))
    else:
        sys.exit("usage: example.py describe | run <action>")
