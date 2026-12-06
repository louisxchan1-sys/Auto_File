"""離線驗證 config/routing.json（演算法與 Invoke-AutoFile.ps1 相同）。用法：python tests/test_rules.py"""
import json, re, sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
cfg = json.loads((ROOT / "config/routing.json").read_text(encoding="utf-8"))
cases = json.loads((ROOT / "tests/cases.json").read_text(encoding="utf-8"))

def has(text, pats):
    t = text.lower()
    return any(p and p.lower() in t for p in (pats or []))

def scope(name, last):
    s = cfg["scope"]
    if has(name, s["strongCurrent"]): return "2627"
    if has(name, s["old"]): return "old"
    if has(name, s["weakCurrent"]): return "2627"
    return "2627" if last >= date.fromisoformat(s["cutoffDate"]) else "old"

def category(text):
    hits, b, ctx = [], None, False
    for c in cfg["categories"]:
        if c.get("context") and not has(text, c["context"]): continue
        if c["group"] == "B": ctx = True
        if not has(text, c["keywords"]): continue
        if c["group"] == "B":
            b = b or c
        else:
            hits.append(c)
    if b: hits.append(b)
    elif ctx: hits.append({"id": "B-THS（未分子類）"})
    if len(hits) == 1 and hits[0]["id"] == "B-THS（未分子類）": return "", False
    if len(hits) == 1: return hits[0]["id"], False
    return "", len(hits) > 1

def version_base(name):
    stem, dot, ext = name.rpartition(".")
    b = stem.strip()
    changed = True
    while changed:
        changed = False
        for rx in cfg["archiveRules"]["versionMarkers"]:
            n = re.sub(rx, "", b, flags=re.I).strip()
            if n != b and n:
                b, changed = n, True
    return (b + dot + ext).lower()

fails = 0
for c in cases["cases"]:
    sc = scope(c["name"], date.fromisoformat(c["lastWrite"]))
    cat, amb = category(c["name"]) if sc == "2627" else ("", False)
    ok = sc == c["scope"] and cat == c["category"] and amb == c.get("ambiguous", False)
    fails += not ok
    print(("PASS" if ok else "FAIL"), c["name"], "→", sc, cat or ("（多重符合）" if amb else "（待用戶指派）"))
for src, want in cases["versionCases"]:
    got = version_base(src)
    ok = got == want
    fails += not ok
    print(("PASS" if ok else "FAIL"), "版本基名", src, "→", got)
ids = [c["id"] for c in cfg["categories"]]
assert len(ids) == len(set(ids)), "類別 id 重複"
print(f"\n{'全部通過' if not fails else f'{fails} 項失敗'}")
sys.exit(1 if fails else 0)
