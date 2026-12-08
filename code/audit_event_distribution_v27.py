# -*- coding: utf-8 -*-
"""P0：修正 S-66 事件级百分点差的归一化分母错误。

错误：旧脚本用 n_pass（通过校验的题数）作分母，分子 ex_c3mp-ex_c3m
      却是按 n（全部题）统计的 → 出现 200.0 点，数学上不可能。
正解：Δ_e = 100 × (EX_C3mp,e / n_e − EX_C3m,e / n_e)，|Δ_e| ≤ 100。

口径：
  - 28 constructed events：含 3 个 n=0 的事件，无法计算比率，
    只计入符号表（tie），分布统计只对 25 个有题事件计算。
  - 25 events with items：n>0，主检验口径。
  - 22 validated events：n_pass>0。
产出 results/audit_event_distribution_v27.json。
"""
import json
import statistics as st

BASE = __import__("os").path.dirname(__import__("os").path.abspath(__file__))
d = json.load(open(f"{BASE}/results/audit_ext_paired.json", encoding="utf-8"))
ev = d["per_event"]


def describe(sel):
    dif = sorted(100.0 * (e["ex_c3mp"] - e["ex_c3m"]) / e["n"] for e in sel if e["n"] > 0)
    q = st.quantiles(dif, n=4, method="inclusive")
    return {
        "n_events": len(dif),
        "positive": sum(1 for x in dif if x > 0),
        "negative": sum(1 for x in dif if x < 0),
        "tie": sum(1 for x in dif if x == 0),
        "median": round(st.median(dif), 1),
        "q1": round(q[0], 1),
        "q3": round(q[2], 1),
        "iqr": round(q[2] - q[0], 1),
        "min": round(dif[0], 1),
        "max": round(dif[-1], 1),
    }


sets = {
    "28_constructed": [e for e in ev],
    "25_with_items": [e for e in ev if e["n"] > 0],
    "22_validated": [e for e in ev if e["n_pass"] > 0],
}
out = {"version": "audit-event-dist-v27", "formula": "100*(EX_C3mp,e/n_e - EX_C3m,e/n_e)",
       "source": "results/audit_ext_paired.json", "sets": {}}
for k, v in sets.items():
    out["sets"][k] = describe(v)

# 28 事件口径：符号计数含 3 个 n=0 的 tie，分布统计只对 25 有题事件
out["sets"]["28_constructed"]["note"] = (
    "3 of the 28 constructed events carry no items (n=0) and cannot yield a rate; "
    "they are counted as ties in the sign table. Distribution statistics use the 25 events with items."
)

# 记录错误公式及其影响，供审计留痕
old_valid = [100.0 * (e["ex_c3mp"] - e["ex_c3m"]) / e["n_pass"] for e in sets["22_validated"]]
out["deprecated"] = {
    "formula": "100*(EX_C3mp,e - EX_C3m,e)/n_pass",
    "error": "numerator counts over n, denominator uses n_pass; produces impossible values >100",
    "old_22_validated_max": round(max(old_valid), 1),
    "old_22_validated_median": round(st.median(old_valid), 1),
}

json.dump(out, open(f"{BASE}/results/audit_event_distribution_v27.json", "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)
for k, v in out["sets"].items():
    print(k, v)
print("deprecated:", out["deprecated"])
