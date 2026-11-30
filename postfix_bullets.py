# -*- coding: utf-8 -*-
"""postfix_bullets.py — 把 watchlist.json 每只标的的 bullets(第4部分卡片要点)
改成客观中性:去除分析师共识/评级/目标价,禁用悲观评价性措辞,要点②换客观主题。
deepseek-chat 常无视提示词里的这些规则,故用本确定性后处理兜底。只改 bullets,
report/hotspot/calendar 一律不动。建议在 postfix_units.py 之后跑(读到的是已修正单位的资料)。
用法: python postfix_bullets.py   (在 generate_watchlist.py / postfix_units.py 之后、git 之前跑)
"""
import sys, os, re, json, time
sys.stdout.reconfigure(encoding="utf-8")
from openai import OpenAI
import json_repair

_DIR = os.path.dirname(os.path.abspath(__file__))
JPATH = os.path.join(_DIR, "watchlist.json")
API_BASE = "https://api.deepseek.com"
MODEL = "deepseek-chat"

key = os.environ.get("DEEPSEEK_API_KEY")
if not key:
    with open(os.path.join(_DIR, "deepseek_key.txt"), encoding="utf-8") as f:
        key = f.read().strip()
client = OpenAI(api_key=key, base_url=API_BASE)

BANNED = ['分析师','共识','评级','目标价','机构','上涨空间','下跌空间','看多','看空',
          '仅','但','大幅','放缓','承压','疲软','疲弱','逊色','下行','担忧','隐忧',
          '高估','泡沫','下滑','下降','利空','疲态']

def strip_html(t): return re.sub(r'<[^>]+>', '', str(t or '')).strip()

def facts_of(s):
    r = s.get('report') or {}; parts = []
    if r.get('intro'): parts.append("速览:" + strip_html(r['intro']))
    for card in (r.get('B') or [])[:3]:            # B[0..2]:业务/地位/财务;跳过 B[3]市场怎么看
        if isinstance(card, list) and len(card) >= 2:
            parts.append(card[0] + ":" + strip_html(card[1]))
    for b in (s.get('bullets') or []):
        parts.append("要点原文:" + b)
    return "\n".join(parts)[:2600]

SYS = "你是香港私人银行结构化产品分析师。严格只输出一个 JSON 对象,不输出任何其他文字。"

def build_prompt(s, facts, extra=""):
    return f"""下面是关于某公司的客观资料(均已核实)。请据此为 FCN「标的每周精选」卡片提炼【正好两条】投资要点。

公司:{s.get('name')}({str(s.get('code'))}) 行业:{s.get('industry','')}

严格要求:
- 每条 ≤40 字,结论先行,含具体数据,客观中性、不带立场。
- 两条主题必须不同:要点① 以最新财务为主(营收/净利及同比,用「同比 +X%」或「同比 −X%」中性表述);要点② 换一个不同的客观主题,从以下取材——业务规模/市场地位/毛利率净利率/经营现金流/估值倍数(如 Forward P/E)/营收结构/产能/股息。要点② 不要重复要点① 已给出的营收数字。
- 严禁出现任何第三方预期类内容:分析师、共识、评级、目标价、机构观点、上涨空间、下跌空间。
- 严禁悲观或评价性措辞:仅、但、大幅、放缓、增速放缓、承压、疲软、疲弱、逊色、下行、担忧、隐忧、高估、泡沫、压力、下滑、下降、利空。负增长一律用「同比 −X%」。
- 币种与原资料一致(港股用港元,美股用美元),不得改币种。只使用上面资料中出现的事实,不得编造数字。{extra}

资料:
{facts}

输出格式(严格): {{"bullets": ["要点①", "要点②"]}}"""

def parse_obj(txt):
    txt = re.sub(r'^```(?:json)?\s*', '', txt.strip(), flags=re.M)
    txt = re.sub(r'\s*```\s*$', '', txt, flags=re.M)
    m = re.search(r'\{[\s\S]*\}', txt); raw = m.group() if m else txt
    try: o = json.loads(raw)
    except Exception: o = json_repair.repair_json(raw, return_objects=True)
    if isinstance(o, dict) and isinstance(o.get('bullets'), list):
        return [str(x).strip() for x in o['bullets'] if str(x).strip()][:2]
    return None

def call(s, facts, extra=""):
    for attempt in range(3):
        try:
            resp = client.chat.completions.create(
                model=MODEL, max_tokens=600, temperature=0.4,
                messages=[{"role":"system","content":SYS},
                          {"role":"user","content":build_prompt(s, facts, extra)}])
            r = parse_obj(resp.choices[0].message.content)
            if r and len(r) == 2: return r
        except Exception as e:
            print(f"    API重试 {attempt+1}: {e}"); time.sleep(2**attempt*4)
    return None

def violations(bullets):
    j = " ".join(bullets); return [w for w in BANNED if w in j]

def dedup_revenue(bullets):
    """去掉要点② 里重复营收的「、年营收规模X」尾巴(偶发)。"""
    if len(bullets) >= 2:
        nb = re.sub(r'[，、,]\s*年营收规模[^，。；]*', '', bullets[1]).rstrip('，、,。；. ')
        bullets[1] = nb
    return bullets

def main():
    d = json.load(open(JPATH, encoding="utf-8"))
    stocks = d.get("stocks", [])
    changed = 0; failed = []
    for i, s in enumerate(stocks, 1):
        facts = facts_of(s)
        new = call(s, facts)
        if new and violations(new):
            v = violations(new)
            new2 = call(s, facts, extra=f"\n- 上一版仍出现了禁用词 {v},请彻底改写去除。")
            if new2: new = new2
        if new and len(new) == 2:
            s["bullets"] = dedup_revenue(new); changed += 1
            flag = "仍含:"+",".join(violations(s["bullets"])) if violations(s["bullets"]) else "OK"
            print(f"[{i}/{len(stocks)}] {s.get('code')} {flag}")
        else:
            failed.append(s.get('code')); print(f"[{i}/{len(stocks)}] {s.get('code')} 失败保留原文")
        time.sleep(0.3)
    json.dump(d, open(JPATH, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(f"[postfix_bullets] 改写 {changed}/{len(stocks)}  失败:{failed}")
    resid = [(s.get('code'), violations((s.get('bullets') or [])[:2])) for s in stocks
             if violations((s.get('bullets') or [])[:2])]
    print("  残留禁用词:", resid if resid else "无 ✓")

if __name__ == "__main__":
    main()
