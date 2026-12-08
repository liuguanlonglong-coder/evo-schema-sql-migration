# -*- coding: utf-8 -*-
"""把补跑的两个控制档统一到主表口径，并做配对与事件级统计。

口径与 m4_master_table.py 完全一致：
  gold = new_sql 在演化后库执行；pred = 模型 SQL 在同库执行；
  一致 = 归一化多重集相等（NULL ≡ 空串、行序不计、列序计入）。
不用各分片自带的 native outcome —— 只用它做交叉核对。

输出：
  results/m7_new_rungs.json        汇总（六档 + 配对 + 事件级）
  results/m7_new_rungs_table.jsonl 逐条统一表（供 SI 复算）
"""
import collections
import json
import os
import re
import sqlite3
import time

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)

EVO = "data/evolved_merge"
QUERY_TIMEOUT = 6.0
PIECES = ["c3v2_schools", "c3v2_f1", "c3v2_sc", "c3v2_fin", "c3v2_tp"]


def run_sql(path, sql):
    if not sql or not sql.strip():
        return None, "empty"
    try:
        con = sqlite3.connect(f"file:{path}?mode=ro", uri=True)
    except Exception as e:
        return None, str(e)[:200]
    t0 = time.time()
    con.set_progress_handler(lambda: 1 if time.time() - t0 > QUERY_TIMEOUT else 0, 2000)
    try:
        return con.execute(sql).fetchall(), None
    except Exception as e:
        return None, str(e)[:200]
    finally:
        con.close()


def cell(v):
    return ("S", "") if v is None else ("S", str(v))


def key_rows(rows):
    return tuple(sorted(tuple(cell(v) for v in r) for r in rows))


def agree(gold, pred):
    if gold is None or pred is None:
        return False
    return key_rows(gold) == key_rows(pred)


def binom_two_sided(k, n):
    """精确符号检验双侧 p（无平局，k 为正向数，n 为不一致对）。"""
    from math import comb
    if n == 0:
        return 1.0
    tail = sum(comb(n, i) for i in range(0, min(k, n - k) + 1)) / 2 ** n
    return min(1.0, 2 * tail)


def main():
    man = {}
    for l in open("data/manifest_v3.jsonl", encoding="utf-8"):
        r = json.loads(l)
        if r["evo_type"] == "merge_col":
            man[r["id"]] = r

    # 主表五档（c1/c2/c3m/c3o/c3mp）
    main_tab = {}
    for l in open("results/m4_master_data_table.jsonl", encoding="utf-8"):
        r = json.loads(l)
        main_tab.setdefault(r["cond"], {})[r["id"]] = r

    # 新档逐条
    new_tab = {}
    native = {}
    for p in PIECES:
        f = f"results/e1_{p}.jsonl"
        assert os.path.exists(f), f
        for l in open(f, encoding="utf-8"):
            r = json.loads(l)
            new_tab.setdefault(r["cond"], {})[r["id"]] = r
            native[(r["cond"], r["id"])] = r["outcome"]

    gold = {}
    for i, m in man.items():
        gold[i] = run_sql(os.path.join(EVO, f"{m['db_id']}.sqlite"), m["new_sql"])[0]

    ids = sorted(man)
    assert len(ids) == 230, len(ids)
    for c in ("c3md", "c3np"):
        assert len(new_tab.get(c, {})) == 230, (c, len(new_tab.get(c, {})))
    for c in ("c1", "c2", "c3m", "c3o", "c3mp"):
        assert len(main_tab.get(c, {})) == 230, (c, len(main_tab.get(c, {})))

    # 统一重评分
    table = []
    for c in ("c1", "c2", "c3m", "c3md", "c3np", "c3o", "c3mp"):
        for i in ids:
            if c in ("c3md", "c3np"):
                rec = new_tab[c][i]
                sql = rec["sql"]
                n_out = native[(c, i)]
            else:
                rec = main_tab[c][i]
                sql = rec["pred_sql"]
                n_out = rec["frozen_outcome"]
            pred, err = run_sql(os.path.join(EVO, f"{man[i]['db_id']}.sqlite"), sql)
            ex = agree(gold[i], pred)
            table.append({"id": i, "cond": c, "db_id": man[i]["db_id"],
                          "pred_sql": sql, "r0_EX": ex, "native_outcome": n_out,
                          "exec_error": err,
                          "db": man[i]["db_id"]})

    with open("results/m7_new_rungs_table.jsonl", "w", encoding="utf-8") as f:
        for r in table:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")

    by = collections.defaultdict(dict)
    for r in table:
        by[r["cond"]][r["id"]] = r

    summary = {}
    for c, d in by.items():
        n = len(d)
        ex = sum(1 for r in d.values() if r["r0_EX"])
        out = collections.Counter(r["native_outcome"] for r in d.values())
        summary[c] = {"n": n, "EX": ex, "EX_pct": round(100 * ex / n, 1),
                      "SILENT": out["SILENT"], "ERROR": out["ERROR"],
                      "OVER_ABSTAIN": out["OVER_ABSTAIN"],
                      "native_EX": out["EX"]}

    # 事件键：段位档 = (db, table, 新列)，每库一个事件
    def event_key(i):
        m = man[i]
        return m["db_id"]

    events = collections.defaultdict(list)
    for i in ids:
        events[event_key(i)].append(i)
    assert len(events) == 5, len(events)

    def paired(a, b, level="item"):
        """level="item"：逐题配对；level="event"：同一事件内比较 EX 计数
        （与 audit_ext_paired.py 的 rule="rate" 同口径：同一事件内题数相同，
        直接比 EX 计数；事件内计数相等才算平局）。"""
        if level == "item":
            wins = losses = ties = 0
            for i in ids:
                xa, xb = by[a][i]["r0_EX"], by[b][i]["r0_EX"]
                if xa and not xb:
                    wins += 1
                elif xb and not xa:
                    losses += 1
                else:
                    ties += 1
            n = len(ids)
        else:
            wins = losses = ties = 0
            detail = []
            for db, items in sorted(events.items()):
                na = sum(1 for i in items if by[a][i]["r0_EX"])
                nb = sum(1 for i in items if by[b][i]["r0_EX"])
                if na > nb:
                    wins += 1
                    detail.append((db, na, nb, "+"))
                elif na < nb:
                    losses += 1
                    detail.append((db, na, nb, "-"))
                else:
                    ties += 1
                    detail.append((db, na, nb, "="))
            n = len(events)
            out = {"a": a, "b": b, "level": level, "n": n,
                   "a_only": wins, "b_only": losses, "tied": ties,
                   "discordant": wins + losses,
                   "p_two_sided": round(binom_two_sided(wins, wins + losses), 4),
                   "detail": [{"event": d, "a_EX": x, "b_EX": y, "side": s}
                              for d, x, y, s in detail]}
            return out
        return {"a": a, "b": b, "level": level, "n": n,
                "a_only": wins, "b_only": losses, "tied": ties,
                "discordant": wins + losses,
                "diff_pp": round(100 * (wins - losses) / n, 1),
                "p_two_sided": round(binom_two_sided(wins, wins + losses), 4)}

    comps = [("c2", "c3m"), ("c3m", "c3md"), ("c3md", "c3np"),
             ("c3np", "c3mp"), ("c3m", "c3np"), ("c3m", "c3mp"),
             ("c3o", "c3np"), ("c3np", "c3mp")]
    pairs = []
    for a, b in comps:
        pairs.append(paired(a, b, "item"))
        pairs.append(paired(a, b, "event"))

    # 与 native outcome 的交叉核对：新档重评分 EX 必须等于 native EX
    for c in ("c3md", "c3np"):
        assert summary[c]["EX"] == summary[c]["native_EX"], (
            c, summary[c]["EX"], summary[c]["native_EX"])

    out = {"judge": "r0 归一化多重集（与 m4_master_table.py 同口径）",
           "items": len(ids), "events": len(events),
           "summary": summary, "pairs": pairs}
    json.dump(out, open("results/m7_new_rungs.json", "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)

    print(f"{'cond':6s} {'n':>4s} {'EX':>4s} {'EX%':>6s} {'SILENT':>7s} "
          f"{'ERROR':>6s} {'OVAB':>5s}  nativeEX")
    for c in ("c1", "c2", "c3m", "c3md", "c3np", "c3o", "c3mp"):
        s = summary[c]
        print(f"{c:6s} {s['n']:4d} {s['EX']:4d} {s['EX_pct']:6.1f} {s['SILENT']:7d} "
              f"{s['ERROR']:6d} {s['OVER_ABSTAIN']:5d} {s['native_EX']:8d}")
    print()
    for p in pairs:
        if p["level"] == "event":
            print(f"{p['a']:5s} -> {p['b']:5s} [event] n={p['n']:3d} "
                  f"+{p['a_only']} -{p['b_only']} ={p['tied']} p={p['p_two_sided']:.4f}  "
                  + " ".join(f"{d['event'].split('_')[0][:6]}:{d['a_EX']}/{d['b_EX']}"
                             for d in p["detail"]))
        else:
            print(f"{p['a']:5s} -> {p['b']:5s} [item ] n={p['n']:3d} "
                  f"+{p['a_only']} -{p['b_only']} ={p['tied']} "
                  f"Δ={p['diff_pp']:+.1f}pp p={p['p_two_sided']:.4f}")


if __name__ == "__main__":
    main()
