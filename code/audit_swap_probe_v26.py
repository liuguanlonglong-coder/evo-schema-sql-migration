# -*- coding: utf-8 -*-
"""为审稿意见5补做交换探针的统计口径与失败类型审计。

不调用模型：只读 results/m7_new_rungs_table.jsonl 里已生成的 SQL，
按 m7_segment_swap.py 的原样逻辑交换两个分段表达式，重执行并按 Section 4.3 判定。

产出 results/audit_swap_probe_v26.json，含：
  - 54/86 比例、Wilson 95% CI、相对 50% 的精确二项检验
  - 交换后仍失败的 32 例按失败类型分解
  - 探针是否改动其他字段的逐题核验（只交换两个 SUBSTR，其余字节不变）
"""
import collections
import json
import math
import os
import re
import sqlite3
import time
from math import comb

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)
EVO = "data/evolved_merge"


def run_sql(path, sql):
    if not sql or not sql.strip():
        return None, "empty"
    con = sqlite3.connect(f"file:{path}?mode=ro", uri=True)
    t0 = time.time()
    con.set_progress_handler(lambda: 1 if time.time() - t0 > 6.0 else 0, 2000)
    try:
        return con.execute(sql).fetchall(), None
    except Exception as e:
        return None, str(e)[:150]
    finally:
        con.close()


def cell(v):
    return ("S", "") if v is None else ("S", str(v))


def key(rows):
    return tuple(sorted(tuple(cell(v) for v in r) for r in rows))


def agree(g, p):
    return g is not None and p is not None and key(g) == key(p)


def segments(sql):
    out, i, low = [], 0, sql.lower()
    while True:
        j = low.find("substr(", i)
        if j < 0:
            break
        p, depth, k = j + 7, 1, j + 7
        while k < len(sql) and depth:
            if sql[k] == "(":
                depth += 1
            elif sql[k] == ")":
                depth -= 1
            k += 1
        inner = sql[p:k - 1].strip()
        kind = None
        if re.search(r"-\s*1\s*$", inner) and re.search(r",\s*1\s*,", inner):
            kind = 0
        elif re.search(r"\+\s*1\s*$", inner):
            kind = 1
        out.append((j, k, kind))
        i = k
    return out


def swap(sql):
    """与 m7_segment_swap.py 逐字一致；额外返回所有被替换段的原文。"""
    segs = [s for s in segments(sql) if s[2] is not None]
    if len(segs) < 2:
        return None, None
    m = re.search(r"([A-Za-z0-9_.`\"]*attr_\d+)", sql)
    if not m:
        return None, None
    col = m.group(1)
    s0 = f"SUBSTR({col},1,INSTR({col},CHAR(31))-1)"
    s1 = f"SUBSTR({col},INSTR({col},CHAR(31))+1)"
    res = sql
    for st, en, kind in sorted(segs, key=lambda x: -x[0]):
        res = res[:st] + ("@@S1@@" if kind == 0 else "@@S0@@") + res[en:]
    # 记录全部被替换区间（可能多于两段），按出现顺序
    seg_sorted = sorted(segs, key=lambda x: x[0])
    orig = [sql[st:en] for st, en, _ in seg_sorted]
    res = res.replace("@@S0@@", s0).replace("@@S1@@", s1)
    return (res if res != sql else None), orig


def wilson(k, n, z=1.959963984540054):
    ph = k / n
    den = 1 + z * z / n
    ctr = (ph + z * z / (2 * n)) / den
    hw = z * math.sqrt(ph * (1 - ph) / n + z * z / (4 * n * n)) / den
    return ctr - hw, ctr + hw


man = {}
for l in open("data/manifest_v3.jsonl", encoding="utf-8"):
    m = json.loads(l)
    if m["evo_type"] == "merge_col":
        man[m["id"]] = m
gold = {}
for i, m in man.items():
    rows, _ = run_sql(os.path.join(EVO, f"{m['db_id']}.sqlite"), m["new_sql"])
    gold[i] = rows

src = [json.loads(l) for l in open("results/m7_new_rungs_table.jsonl", encoding="utf-8")]
by = collections.defaultdict(dict)
for r in src:
    if r["cond"] == "c3np":
        by[r["cond"]][r["id"]] = r
rows_c3x = by["c3np"]
fails = [i for i, r in rows_c3x.items() if not r["r0_EX"]]

detail = []
for i in sorted(fails):
    sql = rows_c3x[i]["pred_sql"]
    sw, orig = swap(sql or "")
    if sw is None:
        continue
    out, err = run_sql(os.path.join(EVO, f"{man[i]['db_id']}.sqlite"), sw)
    repaired = agree(gold[i], out)
    # 失败类型：先看是否执行出错，再看是否结果不等；并标记是否仅两处 SUBSTR 不同
    if repaired:
        kind = "repaired_by_swap"
    elif err:
        kind = "execution_error_after_swap"
    else:
        kind = "wrong_result_after_swap"
    # 逐字节核验：把所有 SUBSTR(...) 片段替换为占位符后，SQL 骨架是否逐字节相同。
    # 这样可区分「只改写分段表达式」与「连谓词/连接/聚合结构也改了」。
    def skeleton(s):
        ss = segments(s)  # 全部 SUBSTR 片段，含 kind=None
        for st, en, _ in sorted(ss, key=lambda x: -x[0]):
            s = s[:st] + "@@SEG@@" + s[en:]
        return s
    only_segments_changed = (skeleton(sw) == skeleton(sql))
    n_segs = len(orig)
    detail.append({"id": i, "db": man[i]["db_id"], "kind": kind,
                   "err": err, "only_two_substr_changed": only_segments_changed,
                   "orig_segments": orig, "swapped_sql": sw})

rescued = sum(1 for d in detail if d["kind"] == "repaired_by_swap")
n_sw = len(detail)
lo, hi = wilson(rescued, n_sw)
p_one = sum(comb(n_sw, i) for i in range(rescued, n_sw + 1)) / 2 ** n_sw
p_two = min(1.0, 2 * p_one)
kinds = collections.Counter(d["kind"] for d in detail)
non_repaired = [d for d in detail if d["kind"] != "repaired_by_swap"]
non_kinds = collections.Counter(d["kind"] for d in non_repaired)
err_kinds = collections.Counter(d["err"] for d in non_repaired if d["err"])

out = {
    "version": "audit-swap-v26",
    "source": "results/m7_new_rungs_table.jsonl + results/m7_segment_swap.py logic; no model calls",
    "c3x": {
        "items": len(rows_c3x), "fails": len(fails),
        "fails_without_two_segments": len(fails) - n_sw,
        "swappable": n_sw, "rescued": rescued,
        "rate": round(100.0 * rescued / n_sw, 1),
        "wilson95": [round(100 * lo, 1), round(100 * hi, 1)],
        "random_expected": n_sw / 2.0,
        "exact_binomial_two_sided_p": round(p_two, 6),
        "non_repaired": len(non_repaired),
        "non_repaired_kinds": dict(non_kinds),
        "non_repaired_errors": dict(err_kinds),
        "only_two_substr_changed_all": all(d["only_two_substr_changed"] for d in detail),
        "only_two_substr_changed_count": sum(1 for d in detail if d["only_two_substr_changed"]),
    },
    "detail": detail,
}
json.dump(out, open("results/audit_swap_probe_v26.json", "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)
print(json.dumps(out["c3x"], ensure_ascii=False, indent=1))
