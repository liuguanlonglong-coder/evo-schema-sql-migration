# -*- coding: utf-8 -*-
"""对重复实验各轮做统一重评分 + 事件级符号检验。

口径与 m7_new_rungs.py 一致：
  gold = new_sql 在演化后库执行；pred = 模型 SQL 在同一库执行；
  一致 = 归一化多重集相等（NULL 等同空串、行序不计）。
不使用各分片自带的 outcome，避免判定标准漂移。

条件名映射（r0 用 c3o，重跑用 c3mp_nat，是同一个提示）：
  C2=c2, C3m=c3m, C3d=c3md, C3x=c3np, C3o=c3o|c3mp_nat, C3mp=c3mp

用法：python score_repeats.py --rounds 1          # 只评 r1
      python score_repeats.py --rounds 1,2        # 评 r1+r2
"""
import argparse
import collections
import glob
import json
import os
import sqlite3
import time
from math import comb

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)
EVO = "data/evolved_merge"
TIMEOUT = 6.0

# (重跑条件名, 标签, r0 条件名)
PAIR = [("c2", "C2", "c2"), ("c3m", "C3m", "c3m"), ("c3md", "C3d", "c3md"),
        ("c3np", "C3x", "c3np"), ("c3mp_nat", "C3o", "c3o"), ("c3mp", "C3mp", "c3mp")]
LABEL = {p[1]: (p[0], p[2]) for p in PAIR}
LABEL_VALS = {p[0] for p in PAIR}


def run(db, sql):
    if not sql or not sql.strip():
        return None
    p = os.path.join(EVO, db + ".sqlite")
    if not os.path.exists(p):
        return None
    try:
        con = sqlite3.connect("file:" + p + "?mode=ro", uri=True)
    except Exception:
        return None
    t0 = time.time()
    con.set_progress_handler(lambda: 1 if time.time() - t0 > TIMEOUT else 0, 2000)
    try:
        return con.execute(sql).fetchall()
    except Exception:
        return None
    finally:
        con.close()


def key_rows(rows):
    return tuple(sorted(tuple(("S", "") if v is None else ("S", str(v)) for v in r) for r in rows))


def agree(g, p):
    return g is not None and p is not None and key_rows(g) == key_rows(p)


def sign_p(k, n):
    if n == 0:
        return 1.0
    return min(1.0, 2 * sum(comb(n, i) for i in range(0, min(k, n - k) + 1)) / 2 ** n)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rounds", default="1")
    args = ap.parse_args()
    rounds = [int(x) for x in args.rounds.split(",") if x.strip()]

    man = {}
    for l in open("data/manifest_v3.jsonl", encoding="utf-8"):
        r = json.loads(l)
        if r["evo_type"] == "merge_col":
            man[r["id"]] = r
    gold = {i: run(m["db_id"], m["new_sql"]) for i, m in man.items()}
    print("gold ok %d / %d" % (sum(1 for v in gold.values() if v is not None), len(gold)))

    # 事件键 = (db, table, 目标列集合)
    ev = {}
    for i, m in man.items():
        ev[i] = (m["db_id"], m["ops"][0][1], tuple(sorted(o[2] for o in m["ops"])))
    events = collections.defaultdict(list)
    for i, e in ev.items():
        events[e].append(i)
    print("events:", len(events))

    # r0
    r0 = collections.defaultdict(dict)
    for l in open("results/m7_new_rungs_table.jsonl", encoding="utf-8"):
        r = json.loads(l)
        r0[r["cond"]][r["id"]] = bool(r["r0_EX"])

    # 各轮
    runs = {}
    for rnd in rounds:
        files = glob.glob("results/e1_rep_r%d_*.jsonl" % rnd)
        print("round %d files: %d" % (rnd, len(files)))
        d = collections.defaultdict(dict)
        for f in files:
            for l in open(f, encoding="utf-8"):
                l = l.strip()
                if not l:
                    continue
                try:
                    r = json.loads(l)
                except Exception:
                    continue
                if r["id"] in d[r["cond"]]:
                    continue
                d[r["cond"]][r["id"]] = agree(gold.get(r["id"]),
                                              run(r["db_id"], r.get("sql") or r.get("pred_sql")))
        runs[rnd] = d

    # ---------- 表 1：档位率 ----------
    print("\n%-6s %5s %14s %s" % ("档", "n", "r0", " ".join("r%-13d" % x for x in rounds)))
    summary = {}
    for lab, (rk, k0) in LABEL.items():
        ids = sorted(set(r0[k0]))
        for rnd in rounds:
            ids = [i for i in ids if i in runs[rnd][rk]]
        n = len(ids)
        a = sum(1 for i in ids if r0[k0][i])
        row = {"n": n, "r0": a, "r0_pct": round(100 * a / n, 1), "rounds": {}}
        cells = ["%d/%.1f%%" % (a, 100 * a / n)]
        for rnd in rounds:
            b = sum(1 for i in ids if runs[rnd][rk][i])
            row["rounds"][rnd] = {"ex": b, "pct": round(100 * b / n, 1),
                                  "delta_pt": round(100 * (b - a) / n, 1)}
            cells.append("%d/%.1f%%(%+.1f)" % (b, 100 * b / n, 100 * (b - a) / n))
        summary[lab] = row
        print("%-6s %5d %14s %s" % (lab, n, cells[0], " ".join(cells[1:])))

    # ---------- 表 2：步长复现 ----------
    print("\n步长复现（r0 vs 各轮）")
    steps = []
    for x, y in (("C3m", "C3d"), ("C3d", "C3x"), ("C3x", "C3mp"), ("C3o", "C3mp"), ("C2", "C3m")):
        s0 = summary[y]["r0_pct"] - summary[x]["r0_pct"]
        line = "  %-4s->%-5s r0 %+6.1f" % (x, y, s0)
        rec = {"step": "%s->%s" % (x, y), "r0": round(s0, 1)}
        for rnd in rounds:
            s1 = summary[y]["rounds"][rnd]["pct"] - summary[x]["rounds"][rnd]["pct"]
            line += "  r%d %+6.1f (差 %+.1f)" % (rnd, s1, s1 - s0)
            rec["r%d" % rnd] = round(s1, 1)
        print(line)
        steps.append(rec)

    # ---------- 表 3：事件级符号检验 ----------
    print("\n事件级符号检验（同一事件内比 EX 计数）")
    evres = []
    for a_lab, b_lab in (("C2", "C3m"), ("C3m", "C3d"), ("C3d", "C3x"), ("C3x", "C3mp"), ("C3o", "C3mp"), ("C3m", "C3mp")):
        ra, ka = LABEL[a_lab]
        rb, kb = LABEL[b_lab]
        for tag, src in [("r0", None)] + [("r%d" % x, x) for x in rounds]:
            pos = neg = tie = 0
            for e, ids in events.items():
                if src is None:
                    va = [r0[ka][i] for i in ids if i in r0[ka]]
                    vb = [r0[kb][i] for i in ids if i in r0[kb]]
                else:
                    va = [runs[src][ra][i] for i in ids if i in runs[src][ra]]
                    vb = [runs[src][rb][i] for i in ids if i in runs[src][rb]]
                if not va or not vb or len(va) != len(vb):
                    continue
                sa, sb = sum(va), sum(vb)
                if sb > sa:
                    pos += 1
                elif sb < sa:
                    neg += 1
                else:
                    tie += 1
            n = pos + neg
            p = sign_p(min(pos, neg), n)
            print("  %-4s->%-5s %-3s  +%d / -%d / =%d  p=%.4f" % (a_lab, b_lab, tag, pos, neg, tie, p))
            evres.append({"pair": "%s->%s" % (a_lab, b_lab), "run": tag,
                          "pos": pos, "neg": neg, "tie": tie, "p": round(p, 4)})
        print()

    # 逐题结果存档（便于事后重算任意对比，不必再执行 SQL）
    peritem = {"r0": {k: {i: bool(v) for i, v in d.items()} for k, d in r0.items()}}
    for rnd in rounds:
        peritem["r%d" % rnd] = {k: {i: bool(v) for i, v in d.items() if k in LABEL_VALS}
                                for k, d in runs[rnd].items() if k in LABEL_VALS}
    json.dump({"rounds": rounds, "summary": summary, "steps": steps, "event_sign": evres,
               "per_item": peritem},
              open("results/repeat_scored_r%s.json" % "_".join(map(str, rounds)), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    print("saved results/repeat_scored_r%s.json" % "_".join(map(str, rounds)))


if __name__ == "__main__":
    main()
