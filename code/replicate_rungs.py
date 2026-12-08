# -*- coding: utf-8 -*-
"""重复实验：六档 × 230 题 × k 轮，测运行方差。

铁律（踩过的坑）：
  1) --cache 参数无效（设置在 import llm_client 之后，CACHE_PATH 已固化），
     必须用**进程级环境变量** LLM_CACHE_PATH 隔离缓存，否则重跑命中旧缓存 →
     得到 100% 相同的"假重复"。
  2) 每轮一个独立缓存文件，轮内共享（保证同轮同提示只调一次、可断点续跑）。
  3) 并发 4 路：单次约 8.5s → 约 28 次/分，低于实测限速峰值。

用法：
  python replicate_rungs.py --round 1 --workers 4
  python replicate_rungs.py --round 1 --workers 1 --conds c3m --dbs california_schools  # 试水
"""
import argparse
import collections
import concurrent.futures as cf
import json
import os
import subprocess
import sys
import time

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)

# 档名 -> 脚本条件名（C3o 必须用 c3mp_nat，写成 c3o 会渲染成 C1）
RUNG = {"C2": "c2", "C3m": "c3m", "C3d": "c3md", "C3x": "c3np", "C3o": "c3mp_nat", "C3mp": "c3mp"}
NEW_SCRIPT = {"c3md", "c3np"}          # 走 run_c3np_c3md.py
MAIN_SCRIPT = {"c2", "c3m", "c3mp_nat", "c3mp"}


def merge_rows():
    rows = [json.loads(l) for l in open("data/manifest_v3.jsonl", encoding="utf-8")]
    return [r for r in rows if r["evo_type"] == "merge_col" and r.get("check_pass", True)]


def run_one(cond, db, tag, cache, timeout=5400):
    cmd = ([sys.executable, "run_c3np_c3md.py"] if cond in NEW_SCRIPT
           else [sys.executable, "run_c1c2c3.py", "--split", "all", "--manifest", "data/manifest_v3.jsonl",
                 "--evo", "merge_col"])
    if cond in NEW_SCRIPT:
        cmd += ["--cond", cond, "--db", db, "--tag", tag]
    else:
        cmd += ["--cond", cond, "--db", db, "--tag", tag]
    env = dict(os.environ, LLM_CACHE_PATH=cache, PYTHONIOENCODING="utf-8")
    t0 = time.time()
    p = subprocess.run(cmd, env=env, capture_output=True, text=True, timeout=timeout)
    ok = p.returncode == 0
    return dict(cond=cond, db=db, tag=tag, ok=ok, sec=round(time.time() - t0, 1),
                err=(p.stderr or "")[-400:] if not ok else "")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--round", type=int, required=True)
    ap.add_argument("--workers", type=int, default=4)
    ap.add_argument("--conds", default=",".join(RUNG))
    ap.add_argument("--dbs", default="")
    args = ap.parse_args()

    rows = merge_rows()
    dbs = [d for d in dict.fromkeys(r["db_id"] for r in rows)]
    if args.dbs:
        keep = {x.strip() for x in args.dbs.split(",")}
        dbs = [d for d in dbs if d in keep]
    conds = [RUNG[x.strip()] for x in args.conds.split(",") if x.strip() in RUNG]
    assert conds, "no valid cond"

    cache = f"results/rep_r{args.round}_cache.jsonl"
    tasks = [(c, d) for c in conds for d in dbs]
    print(f"round {args.round} | {len(tasks)} tasks | workers {args.workers} | cache {cache}", flush=True)

    res = []
    t0 = time.time()
    with cf.ThreadPoolExecutor(max_workers=args.workers) as ex:
        futs = {ex.submit(run_one, c, d, f"rep_r{args.round}_{c}_{d}", cache): (c, d) for c, d in tasks}
        for i, f in enumerate(cf.as_completed(futs), 1):
            r = f.result()
            res.append(r)
            print(f"  [{i}/{len(tasks)}] {r['cond']:8s} {r['db']:22s} {'OK' if r['ok'] else 'FAIL'} "
                  f"{r['sec']:6.1f}s", flush=True)
            if not r["ok"]:
                print("     err:", r["err"][-200:], flush=True)

    json.dump(dict(round=args.round, cache=cache, elapsed=round(time.time() - t0, 1), tasks=res),
              open(f"results/rep_r{args.round}_manifest.json", "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    bad = [r for r in res if not r["ok"]]
    print(f"done in {time.time()-t0:.0f}s | fail {len(bad)}")


if __name__ == "__main__":
    main()
