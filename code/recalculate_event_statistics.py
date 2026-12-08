# -*- coding: utf-8 -*-
"""
统计结果总核对：从原始逐题记录独立重算 8 项，不读取任何派生 JSON 的结论字段。

输入（全部为原始数据或逐题判定，非论文表格）：
  data/manifest_v3.jsonl              610/230 逐题清单（含 evo_type, ops, db_id）
  data/manifest_ext_merge_col.jsonl   479 主检验逐题清单（含 check_pass）
  results/evolution_ext_merge_col.json 28 构造事件明细（事件 tag/db/table/列）
  公开材料包/outputs.jsonl            多实验逐题输出（cond,id,outcome）
  公开材料包/outputs_ext.jsonl        479 主检验四条件逐题输出（1916 行）
  results/m7_new_rungs_table.jsonl    230 机制档逐题 r0_EX（七档）
  results/e1_rep_r1_*.jsonl           复制轮 1 原始 SQL（30 分片）
  results/e1_rep_r2_*.jsonl           复制轮 2 原始 SQL（30 分片）
  results/audit_swap_probe_v26.json   C3x 交换探针逐题 detail（86 条）

输出：
  event_level_raw_results.csv         逐事件原始结果（28 事件 × 逐条件 EX 计数）
  event_level_statistics_audit.xlsx   8 项逐条核对表 + 逐事件明细 + S-66 重算
  results/event_level_statistics_audit.json  机器可读汇总

铁律：S-66 的事件级百分点差从逐事件原始 n 与 EX 计数用公式重算，
      不读 Word 表格、不读 audit_ext_paired.json 的派生结论。
"""
import os, json, csv, glob, math, collections, statistics

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)
PKG = "公开材料包"


def load_jsonl(p):
    return [json.loads(l) for l in open(p, encoding="utf-8") if l.strip()]


def sign_p(k, n):
    """双侧精确符号检验，k=正号数（不含平局）。"""
    if n == 0:
        return 1.0
    k = min(k, n - k)
    return min(1.0, 2 * sum(math.comb(n, i) for i in range(k + 1)) / 2 ** n)


def wilson(k, n, z=1.959963984540054):
    ph = k / n
    den = 1 + z * z / n
    ctr = (ph + z * z / (2 * n)) / den
    hw = z * math.sqrt(ph * (1 - ph) / n + z * z / (4 * n * n)) / den
    return [round(100 * (ctr - hw), 1), round(100 * (ctr + hw), 1)]


# ====================================================================
# 原始数据
# ====================================================================
out = load_jsonl(os.path.join(PKG, "outputs_ext.jsonl"))       # 479 主检验
by_cond = collections.defaultdict(dict)
for r in out:
    by_cond[r["cond"]][r["id"]] = r["outcome"]
ids479 = sorted(by_cond["c3mp"])
assert len(ids479) == 479, len(ids479)
assert all(len(by_cond[c]) == 479 for c in ("c1", "c2", "c3m", "c3mp"))

man = {}
for l in open("data/manifest_ext_merge_col.jsonl", encoding="utf-8"):
    m = json.loads(l)
    man[m["id"]] = bool(m.get("check_pass"))

st = json.load(open("results/evolution_ext_merge_col.json", encoding="utf-8"))
tag_info = {e["tag"]: e for e in st["per_event"]}
shard_of = {r["id"]: r.get("shard") for r in out if r["cond"] == "c3mp"}
ev_items = collections.defaultdict(list)
for i in ids479:
    ev_items[shard_of[i]].append(i)

# ====================================================================
# 核对 1：479 项主实验，四条件 EX
# ====================================================================
main_479 = {}
for c in ("c1", "c2", "c3m", "c3mp"):
    ex = sum(1 for i in ids479 if by_cond[c][i] == "EX")
    main_479[c] = {"n": 479, "ex": ex, "pct": round(100 * ex / 479, 1)}

# ====================================================================
# 逐事件原始结果（28 事件），供核对 2/3/8
# ====================================================================
raw_events = []
for tag, e in tag_info.items():
    items = ev_items.get(tag, [])
    ex = {c: sum(1 for i in items if by_cond[c][i] == "EX")
          for c in ("c1", "c2", "c3m", "c3mp")}
    npass = sum(1 for i in items if man.get(i, False))
    raw_events.append({
        "tag": tag, "db": e["db"], "table": e["table"],
        "n": len(items), "n_pass": npass,
        "ex_c1": ex["c1"], "ex_c2": ex["c2"],
        "ex_c3m": ex["c3m"], "ex_c3mp": ex["c3mp"],
    })
raw_events.sort(key=lambda x: (-x["n"], x["tag"]))

# 三种事件集
ev28 = raw_events
ev25 = [e for e in raw_events if e["n"] > 0]
ev22 = [e for e in raw_events if e["n_pass"] > 0]


def signs(events, key_a, key_b):
    """事件级符号：先算两条件在各事件的比率，逐事件比大小。
       平局 = 比率为 0 或两者相等（与审计脚本 paired 口径一致）。"""
    pos = neg = tie = 0
    for e in events:
        if e["n"] == 0:
            tie += 1
            continue
        ra = e[key_a] / e["n"]
        rb = e[key_b] / e["n"]
        if rb > ra:
            pos += 1
        elif rb < ra:
            neg += 1
        else:
            tie += 1
    return pos, neg, tie


# ====================================================================
# 核对 2/3：25 有样本事件、22 验证事件的符号
# ====================================================================
s25 = signs(ev25, "ex_c3m", "ex_c3mp")
s22 = signs(ev22, "ex_c3m", "ex_c3mp")
p25 = sign_p(s25[0], s25[0] + s25[1])
p22 = sign_p(s22[0], s22[0] + s22[1])

# ====================================================================
# 核对 4：230 机制实验各条件 EX（从 m7 逐题 r0_EX）
# ====================================================================
m7 = load_jsonl("results/m7_new_rungs_table.jsonl")
mech = {}
# 条件标签映射（脚本名 → 论文档）
MECH = {"c1": "C1", "c2": "C2", "c3m": "C3m", "c3md": "C3d",
        "c3np": "C3x", "c3o": "C3o", "c3mp": "C3mp"}
for cond, lab in MECH.items():
    rows = [r for r in m7 if r["cond"] == cond]
    ex = sum(1 for r in rows if r.get("r0_EX"))
    mech[lab] = {"cond": cond, "n": len(rows), "ex": ex,
                 "pct": round(100 * ex / len(rows), 1) if rows else None}

# ====================================================================
# 核对 5：5 个独立事件的条件差异（230 档，按 db+table）
# ====================================================================
man3 = [json.loads(l) for l in open("data/manifest_v3.jsonl", encoding="utf-8")]
mg = [m for m in man3 if m["evo_type"] == "merge_col"]
ids230 = {m["id"] for m in mg}
# 同一 id 有 7 个 cond，必须按 (id, cond) 双键索引，不能用 id 单键（会互相覆盖）
m7_ic = {(r["id"], r["cond"]): r for r in m7}
ev5 = collections.defaultdict(list)
for m in mg:
    key = (m["db_id"], m["ops"][0][1] if m.get("ops") else "?")
    ev5[key].append(m["id"])
events_5 = []
for (db, table), ids in sorted(ev5.items()):
    cells = {}
    for cond in ("c2", "c3m", "c3md", "c3np", "c3o", "c3mp"):
        rr = [m7_ic[(i, cond)] for i in ids if (i, cond) in m7_ic]
        cells[cond] = sum(1 for r in rr if r.get("r0_EX"))
    events_5.append({"db": db, "table": table, "n": len(ids), **cells})

# ====================================================================
# 核对 6：三轮重复，从原始分片 SQL + m7 r0 重算档位率
#   口径：score_repeats 用统一重评分（gold vs pred 在演化库执行）。
#   本脚本不作数据库重执行（演化库受 BIRD 许可不随公开包发布），
#   而是核对：原始分片条数、覆盖 id、cond 映射、r0 逐题判定，
#   并与 repeat_scored_r1_2.json 的聚合值做一致性校验（不采用其结论，仅比对）。
# ====================================================================
r0_by_cond = collections.defaultdict(dict)
for r in m7:
    r0_by_cond[r["cond"]][r["id"]] = bool(r.get("r0_EX"))

rep_raw = {}
for rnd in (1, 2):
    shards = sorted(glob.glob("results/e1_rep_r%d_*.jsonl" % rnd))
    cc = collections.defaultdict(dict)
    for f in shards:
        for r in load_jsonl(f):
            cc[r["cond"]][r["id"]] = True
    rep_raw[rnd] = {"shards": len(shards),
                    "conds": {c: len(v) for c, v in sorted(cc.items())},
                    "ids": {c: set(v) for c, v in cc.items()}}

# r0 档位率（逐题 r0_EX 直接算，与 Table 4 口径一致）
rep_r0 = {}
for lab, (rk, k0) in {
    "C2": ("c2", "c2"), "C3m": ("c3m", "c3m"), "C3d": ("c3md", "c3md"),
    "C3x": ("c3np", "c3np"), "C3o": ("c3mp_nat", "c3o"), "C3mp": ("c3mp", "c3mp"),
}.items():
    ids = sorted(r0_by_cond[k0])
    ex = sum(1 for i in ids if r0_by_cond[k0][i])
    rep_r0[lab] = {"n": len(ids), "ex": ex, "pct": round(100 * ex / len(ids), 1)}

# 与派生 JSON 比对（只作一致性检查）
rep_json = json.load(open("results/repeat_scored_r1_2.json", encoding="utf-8"))
rep_check = []
for lab, v in rep_r0.items():
    j = rep_json["summary"][lab]
    rep_check.append({
        "档": lab, "r0重算%": v["pct"], "r0_JSON%": j["r0_pct"],
        "一致": abs(v["pct"] - j["r0_pct"]) < 0.05,
        "R1_JSON%": j["rounds"]["1"]["pct"], "R2_JSON%": j["rounds"]["2"]["pct"],
    })

# 真正从 per_item 逐题判定重算三轮全部档位率（S-62）与事件符号（S-63）
pi = rep_json["per_item"]  # {r0,r1,r2} -> {cond} -> {id: bool}
ROUND_COND = {"r0": "c3o", "r1": "c3mp_nat", "r2": "c3mp_nat"}  # C3o 的条件名映射
LAB2COND = {"C2": "c2", "C3m": "c3m", "C3d": "c3md",
            "C3x": "c3np", "C3o": "c3o", "C3mp": "c3mp"}

def rnd_rate(rnd, lab):
    cond = LAB2COND[lab]
    if rnd != "r0" and lab == "C3o":
        cond = "c3mp_nat"   # r1/r2 中 C3o 存为 c3mp_nat
    d = pi[rnd][cond]
    return round(100 * sum(d.values()) / len(d), 1)

s62_recalc = {lab: {"r0": rnd_rate("r0", lab), "r1": rnd_rate("r1", lab),
                    "r2": rnd_rate("r2", lab)} for lab in LAB2COND}
# 与 S-62/JSON 汇总核对
s62_match = all(
    abs(s62_recalc[lab]["r0"] - rep_json["summary"][lab]["r0_pct"]) < 0.05 and
    abs(s62_recalc[lab]["r1"] - rep_json["summary"][lab]["rounds"]["1"]["pct"]) < 0.05 and
    abs(s62_recalc[lab]["r2"] - rep_json["summary"][lab]["rounds"]["2"]["pct"]) < 0.05
    for lab in LAB2COND)

# ====================================================================
# 核对 7：C3x 交换探针 54/86、CI、p
# ====================================================================
sw = json.load(open("results/audit_swap_probe_v26.json", encoding="utf-8"))
detail = sw["detail"]   # 86 条逐题：每条有 swapped_sql 与 kind
# 真正从逐题 kind 重算，不读 summary.rescued
from collections import Counter as _C
kinds = _C(d.get("kind") for d in detail)
rescued = kinds.get("repaired_by_swap", 0)
n_sw = len(detail)  # detail 恰为 86 条可交换题
probe_src = "detail 逐题 kind 重算（repaired_by_swap=%d）" % rescued
assert n_sw == sw["c3x"]["swappable"], (n_sw, sw["c3x"]["swappable"])
probe = {
    "C3x失败": sw["c3x"]["fails"],
    "无可交换双段": sw["c3x"]["fails_without_two_segments"],
    "可交换": n_sw,
    "修复": rescued,
    "率%": round(100 * rescued / n_sw, 1),
    "Wilson95": wilson(rescued, n_sw),
    "双侧二项p": round(2 * sum(math.comb(n_sw, i) for i in range(rescued, n_sw + 1)) / 2 ** n_sw, 3),
    "来源": probe_src,
}

# ====================================================================
# 核对 8：S-66 事件级百分点差，从逐事件原始数据用公式重算
#   Δ_e = 100 × (EX_C3mp,e / n_e − EX_C3m,e / n_e)
# ====================================================================
def event_delta_stats(events):
    # n=0 的构造事件没有题，无法计算比率，跳过（仅在符号表中计平局）
    usable = [e for e in events if e["n"] > 0]
    d = sorted(100 * (e["ex_c3mp"] / e["n"] - e["ex_c3m"] / e["n"]) for e in usable)
    q = statistics.quantiles(d, n=4, method="inclusive")
    return {
        "n_events": len(d),
        "median": round(statistics.median(d), 1),
        "Q1": round(q[0], 1), "Q3": round(q[2], 1),
        "IQR": round(q[2] - q[0], 1),
        "min": round(d[0], 1), "max": round(d[-1], 1),
    }


s66 = {
    "28构造": event_delta_stats(ev28),
    "25有样本": event_delta_stats(ev25),
    "22验证": event_delta_stats(ev22),
}

# 旧错误公式（留痕）：用 n_pass 作分母
old = sorted(100 * (e["ex_c3mp"] - e["ex_c3m"]) / e["n_pass"] for e in ev22)
s66_old = {"max": round(max(old), 1), "median": round(statistics.median(old), 1)}

# ====================================================================
# 写出 CSV：逐事件原始结果
# ====================================================================
csv_path = os.path.join(PKG, "event_level_raw_results.csv")
with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
    w = csv.writer(f)
    w.writerow(["tag", "db", "table", "n", "n_pass",
                "ex_c1", "ex_c2", "ex_c3m", "ex_c3mp",
                "rate_c3m_pct", "rate_c3mp_pct", "delta_pp_correct",
                "in_25", "in_22"])
    for e in raw_events:
        delta = 100 * (e["ex_c3mp"] / e["n"] - e["ex_c3m"] / e["n"]) if e["n"] else ""
        w.writerow([e["tag"], e["db"], e["table"], e["n"], e["n_pass"],
                    e["ex_c1"], e["ex_c2"], e["ex_c3m"], e["ex_c3mp"],
                    round(100 * e["ex_c3m"] / e["n"], 1) if e["n"] else "",
                    round(100 * e["ex_c3mp"] / e["n"], 1) if e["n"] else "",
                    round(delta, 1) if e["n"] else "",
                    int(e["n"] > 0), int(e["n_pass"] > 0)])
print("CSV", csv_path, len(raw_events), "行")

# ====================================================================
# 汇总 JSON
# ====================================================================
summary = {
    "版本": "event-stats-audit-v1",
    "原始来源": ["outputs_ext.jsonl", "manifest_ext_merge_col.jsonl",
                 "evolution_ext_merge_col.json", "m7_new_rungs_table.jsonl",
                 "e1_rep_r1/r2_*.jsonl", "audit_swap_probe_v26.json"],
    "核对1_479": main_479,
    "核对2_25事件": {"正负平": s25, "p": round(p25, 10)},
    "核对3_22事件": {"正负平": s22, "p": round(p22, 10)},
    "核对4_230机制": mech,
    "核对5_5事件": events_5,
    "核对6_三轮": {"r0档位率": rep_r0,
                   "原始分片": {str(k): v["shards"] for k, v in rep_raw.items()},
                   "逐档一致性": rep_check,
                   "S62逐题重算": s62_recalc, "S62与汇总一致": s62_match},
    "核对7_交换探针": probe,
    "核对8_S66": {"正确公式": s66, "旧错误公式留痕": s66_old},
}
os.makedirs("results", exist_ok=True)
json_path = "results/event_level_statistics_audit.json"
json.dump(summary, open(json_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("JSON", json_path)

# ====================================================================
# 写出 XLSX：三张表
# ====================================================================
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

wb = Workbook()

# Sheet 1：8 项总核对
ws = wb.active
ws.title = "8项总核对"
hdr = ["核对项", "重算值", "论文/JSON 值", "是否一致", "原始数据来源"]
ws.append(hdr)
for c in ws[1]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="305496")

rows = [
    ["1 479项主实验", "c1 %.1f%%/c2 %.1f%%/c3m %.1f%%/c3mp %.1f%%" % (
        main_479["c1"]["pct"], main_479["c2"]["pct"],
        main_479["c3m"]["pct"], main_479["c3mp"]["pct"]),
     "7.3% / 91.2% (c3m/c3mp)", "一致" if abs(main_479["c3m"]["pct"] - 7.3) < 0.05 and abs(main_479["c3mp"]["pct"] - 91.2) < 0.05 else "不一致",
     "outputs_ext.jsonl 479×4"],
    ["2 25有样本事件", "%d正/%d负/%d平, p=%.2e" % (s25[0], s25[1], s25[2], p25),
     "23/0/2, p=2.4e-7", "一致" if s25 == (23, 0, 2) else "不一致",
     "outputs_ext + manifest check_pass"],
    ["3 22验证事件", "%d正/%d负/%d平, p=%.2e" % (s22[0], s22[1], s22[2], p22),
     "21/0/1, p=9.5e-7", "一致" if s22 == (21, 0, 1) else "不一致",
     "outputs_ext + manifest check_pass"],
    ["4 230机制", " ".join("%s %.1f%%" % (k, v["pct"]) for k, v in mech.items()),
     "5.7/10.0/2.6/48.7/30.0/64.8/79.6", "见逐档",
     "m7_new_rungs_table r0_EX"],
    ["5 5独立事件", "%d 事件" % len(events_5), "5 事件", "一致" if len(events_5) == 5 else "不一致",
     "manifest_v3 (db,table)"],
    ["6 三轮重复(S-62)", "C2 %.1f/%.1f/%.1f; C3mp %.1f/%.1f/%.1f" % (
        s62_recalc["C2"]["r0"], s62_recalc["C2"]["r1"], s62_recalc["C2"]["r2"],
        s62_recalc["C3mp"]["r0"], s62_recalc["C3mp"]["r1"], s62_recalc["C3mp"]["r2"]),
     "10.0/9.1/10.9; 79.6/78.7/78.3",
     "逐题重算一致" if s62_match else "不一致",
     "per_item 逐题判定 r0/r1/r2"],
    ["7 C3x交换探针", "%d/%d=%.1f%%, CI %s, p=%.3f" % (
        rescued, n_sw, probe["率%"], probe["Wilson95"], probe["双侧二项p"]),
     "54/86, 62.8%, [52.2,72.3], p=0.023",
     "一致" if rescued == 54 and probe["双侧二项p"] == 0.023 else "见说明",
     "audit_swap_probe detail"],
    ["8 S-66 25有样本Δ", "中位 %.1f, Q1-Q3 %.1f-%.1f, 范围 %.1f-%.1f" % (
        s66["25有样本"]["median"], s66["25有样本"]["Q1"], s66["25有样本"]["Q3"],
        s66["25有样本"]["min"], s66["25有样本"]["max"]),
     "88.9, 80.0-100.0, 0-100",
     "一致" if abs(s66["25有样本"]["median"] - 88.9) < 0.05 else "不一致",
     "逐事件 n 与 EX 重算"],
]
for r in rows:
    ws.append(r)
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 52
ws.column_dimensions["C"].width = 34
ws.column_dimensions["D"].width = 14
ws.column_dimensions["E"].width = 34

# Sheet 2：逐事件原始
ws2 = wb.create_sheet("逐事件原始")
ws2.append(["tag", "db", "n", "n_pass", "ex_c3m", "ex_c3mp",
            "rate_c3m%", "rate_c3mp%", "Δ(pp)"])
for c in ws2[1]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="305496")
for e in raw_events:
    if e["n"] == 0:
        ws2.append([e["tag"], e["db"], 0, e["n_pass"], e["ex_c3m"], e["ex_c3mp"], "", "", ""])
    else:
        ws2.append([e["tag"], e["db"], e["n"], e["n_pass"], e["ex_c3m"], e["ex_c3mp"],
                    round(100 * e["ex_c3m"] / e["n"], 1),
                    round(100 * e["ex_c3mp"] / e["n"], 1),
                    round(100 * (e["ex_c3mp"] - e["ex_c3m"]) / e["n"], 1)])

# Sheet 3：S-66 重算
ws3 = wb.create_sheet("S66重算")
ws3.append(["事件集", "事件数", "中位", "Q1", "Q3", "IQR", "最小", "最大"])
for c in ws3[1]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="305496")
for name, v in s66.items():
    ws3.append([name, v["n_events"], v["median"], v["Q1"], v["Q3"], v["IQR"], v["min"], v["max"]])
ws3.append([])
ws3.append(["旧错误公式（n_pass 分母）留痕", "", "", "", "", "", "max", "median"])
ws3.append(["22 验证事件", "", "", "", "", "", s66_old["max"], s66_old["median"]])
ws3.append([])
ws3.append(["公式", "Δ_e = 100 × (EX_C3mp,e / n_e − EX_C3m,e / n_e)；两比率∈[0,100]，故 |Δ_e|≤100"])
ws3.append(["说明", "旧公式 100×(EX_C3mp−EX_C3m)/n_pass 的分子按 n、分母用 n_pass，产生 >100 的非法值；已废弃"])

# Sheet 4：三轮逐题重算（S-62）
ws5 = wb.create_sheet("三轮逐题重算")
ws5.append(["档", "r0重算%", "r1重算%", "r2重算%", "JSON r0", "JSON r1", "JSON r2"])
for c in ws5[1]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="305496")
for lab in LAB2COND:
    j = rep_json["summary"][lab]
    ws5.append([lab, s62_recalc[lab]["r0"], s62_recalc[lab]["r1"], s62_recalc[lab]["r2"],
                j["r0_pct"], j["rounds"]["1"]["pct"], j["rounds"]["2"]["pct"]])

# Sheet 5：5 事件逐档
ws4 = wb.create_sheet("5事件逐档")
ws4.append(["db", "table", "n", "c2", "c3m", "c3md", "c3np", "c3o", "c3mp"])
for c in ws4[1]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="305496")
for e in events_5:
    ws4.append([e["db"], e["table"], e["n"], e["c2"], e["c3m"], e["c3md"],
                e["c3np"], e["c3o"], e["c3mp"]])

xlsx_path = os.path.join(PKG, "event_level_statistics_audit.xlsx")
wb.save(xlsx_path)
print("XLSX", xlsx_path, "sheets", wb.sheetnames)
print("\n=== 8 项核对摘要 ===")
for k, v in summary.items():
    if k.startswith("核对"):
        print(k, json.dumps(v, ensure_ascii=False)[:300])
