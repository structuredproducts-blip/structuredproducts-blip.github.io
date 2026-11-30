# -*- coding: utf-8 -*-
"""postfix_units.py — 修正 watchlist.json 文案单位 bug(deepseek-chat 常犯,提示词挡不住)。
(A) 港股 营收/净利 错标「万亿」(实为百亿,大了约100倍)→ 改成正确的「亿」(数字×100)。
    仅作用于港股(.HK)的 营收/收入/净利/利润 关键词后紧跟的数字;
    美股的「万亿美元」市值合法、不动(TSM 的乱数据另议)。
(B) 阿里(09988)市值文案「万亿美元」→「万亿港元」(台积电的「万亿美元」是对的)。
只改 bullets + report 文本字段,结构化数字字段不动。幂等。
用法: python postfix_units.py   (在 generate_watchlist.py 之后、git 之前跑)
"""
import sys, os, re, json
sys.stdout.reconfigure(encoding="utf-8")
_DIR = os.path.dirname(os.path.abspath(__file__))
JPATH = os.path.join(_DIR, "watchlist.json")

REV_RE = re.compile(r'(营收|营业收入|收入|净利润|净利|利润)(约)?\s*(\d+(?:\.\d+)?)\s*万亿')
def _fix_rev(m):
    kw, approx, num = m.group(1), m.group(2) or "", m.group(3)
    v = float(num) * 100
    vs = str(int(v)) if abs(v - int(v)) < 1e-9 else f"{v:.0f}"
    return f"{kw}{approx}{vs}亿"

def fix_text(t, code):
    if not isinstance(t, str): return t, 0
    orig = t
    if str(code).endswith(".HK"):                 # (A) 仅港股
        t = REV_RE.sub(_fix_rev, t)
    if str(code).startswith("09988"):             # (B) 仅阿里
        t = t.replace("万亿美元", "万亿港元")
    return t, (1 if t != orig else 0)

def walk(obj, code):
    if isinstance(obj, str): return fix_text(obj, code)
    if isinstance(obj, list):
        n = 0; out = []
        for x in obj:
            nx, c = walk(x, code); out.append(nx); n += c
        return out, n
    if isinstance(obj, dict):
        n = 0; out = {}
        for k, v in obj.items():
            nv, c = walk(v, code); out[k] = nv; n += c
        return out, n
    return obj, 0

def main():
    d = json.load(open(JPATH, encoding="utf-8"))
    total = 0; touched = []
    for s in d.get("stocks", []):
        code = s.get("code")
        nb, c1 = walk(s.get("bullets"), code); s["bullets"] = nb
        if s.get("report") is not None:
            nr, c2 = walk(s.get("report"), code); s["report"] = nr
        else: c2 = 0
        if c1 + c2:
            touched.append((code, s.get("name"), c1 + c2)); total += c1 + c2
    json.dump(d, open(JPATH, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(f"[postfix_units] 修正文本片段 {total}")
    for c, n, cnt in touched: print(f"  {c} {n}: {cnt} 处")
    resid = [s.get("code") for s in d["stocks"]
             if any(REV_RE.search(b) for b in (s.get("bullets") or [])[:2])]
    print("  残留(营收/净利仍带万亿):", resid if resid else "无 ✓")

if __name__ == "__main__":
    main()
