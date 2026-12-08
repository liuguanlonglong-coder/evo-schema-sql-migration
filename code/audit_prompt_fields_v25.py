# -*- coding: utf-8 -*-
"""P0-1 逐字段审计：从真实生成器导出 C3o(c3mp_nat) 与 C3mp 的完整提示，逐字段比对。
不调用模型；只读 manifest、演化库 schema 与已有推断谱系。"""
import hashlib
import json
import os
import importlib.util
import re

BASE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("rc", os.path.join(BASE, "run_c1c2c3.py"))
RC = importlib.util.module_from_spec(spec)
spec.loader.exec_module(RC)

MAN = {}
for line in open(os.path.join(BASE, "data/manifest_v3.jsonl"), encoding="utf-8"):
    r = json.loads(line)
    MAN[r["id"]] = r
IDS = [x.strip() for x in open(os.path.join(BASE, "data/ids_ms.txt"), encoding="utf-8") if x.strip()]
IDS = [x for x in IDS if MAN[x]["evo_type"] == "merge_col"]
assert len(IDS) == 230, len(IDS)

HEAD = "### Schema lineage (what changed since the example was written)"


def blocks_of(prompt):
    """按 ### 段首切块，返回 [(头, 正文)]。"""
    parts = re.split(r"(?m)^### ", prompt)
    out = []
    for p in parts[1:]:
        head, _, body = p.partition("\n")
        out.append((head.strip(), body))
    return out


def split_fields(line):
    """从一条谱系行抽取八项字段，全部为字符串判定，不做语义推断。"""
    f = {
        "old_column": None, "target_column": None, "segment_ordinal": None,
        "segment_count": None, "separator": None, "ownership": None,
        "expression": None, "extraction_position": None,
    }
    m = re.search(r"^- ([\w\s]+?)\.([\w\s]+?) (?:was merged into|and friends were merged)", line)
    if m:
        f["old_column"] = m.group(2).strip()
    m = re.search(r"was merged into ([\w]+)", line)
    if m:
        f["target_column"] = m.group(1)
    for w, v in (("first", 0), ("second", 1), ("third", 2), ("fourth", 3)):
        if re.search(r"\b" + w + r"\b", line, re.I):
            f["segment_ordinal"] = v
    m = re.search(r"of (\d+) segments", line)
    if m:
        f["segment_count"] = int(m.group(1))
    m = re.search(r"CHAR\((\d+)\)", line)
    if m:
        f["separator"] = "CHAR(%s)" % m.group(1)
    if f["old_column"] and (f["target_column"] or "SUBSTR" in line):
        f["ownership"] = f["old_column"] + " -> " + (f["target_column"] or "expression")
    m = re.search(r"(SUBSTR\([^)]*\)(?:,INSTR\([^)]*\))*)", line)
    if m:
        f["expression"] = m.group(1)
        f["extraction_position"] = "encoded in expression" if "INSTR" in line else "literal-offset"
    return f


rows, nonline_mismatch, line_count_mismatch = [], [], []
for i, qid in enumerate(IDS):
    r = MAN[qid]
    schema = RC.load_schema(RC.db_path(r["evo_type"], r["db_id"]))
    p_o = RC.build_prompt(r, "c3mp_nat", schema)   # C3o
    p_m = RC.build_prompt(r, "c3mp", schema)       # C3mp
    b_o, b_m = blocks_of(p_o), blocks_of(p_m)
    # 去掉谱系块后逐字节比较
    ro = [b for b in b_o if b[0] != "Schema lineage (what changed since the example was written)"]
    rm = [b for b in b_m if b[0] != "Schema lineage (what changed since the example was written)"]
    rest_eq = (ro == rm)
    if not rest_eq:
        nonline_mismatch.append(qid)
    lo = [b for b in b_o if b[0] == "Schema lineage (what changed since the example was written)"]
    lm = [b for b in b_m if b[0] == "Schema lineage (what changed since the example was written)"]
    no = len(lo[0][1].strip().splitlines()) if lo else 0
    nm = len(lm[0][1].strip().splitlines()) if lm else 0
    if no != nm:
        line_count_mismatch.append(qid)
    line_o = lo[0][1].strip().splitlines()[0] if lo else ""
    line_m = lm[0][1].strip().splitlines()[0] if lm else ""
    ro_f, rm_f = split_fields(line_o), split_fields(line_m)
    rows.append({
        "id": qid, "db_id": r["db_id"],
        "prompt_chars_o": len(p_o), "prompt_chars_m": len(p_m),
        "delta_chars": len(p_m) - len(p_o),
        "non_lineage_blocks_identical": rest_eq,
        "lineage_line_count": [no, nm],
        "line_o": line_o, "line_m": line_m,
        "fields_o": ro_f, "fields_m": rm_f,
    })

# 字段级汇总：在 230 题上逐字段比对
def stat(field):
    both = sum(1 for x in rows if x["fields_o"][field] is not None and x["fields_m"][field] is not None)
    only_o = sum(1 for x in rows if x["fields_o"][field] is not None and x["fields_m"][field] is None)
    only_m = sum(1 for x in rows if x["fields_o"][field] is None and x["fields_m"][field] is not None)
    same = sum(1 for x in rows if x["fields_o"][field] == x["fields_m"][field] and x["fields_o"][field] is not None)
    return {"both_present": both, "only_C3o": only_o, "only_C3mp": only_m,
            "same_value_when_both": same, "n": len(rows)}

fields = ["old_column", "target_column", "segment_ordinal", "segment_count",
          "separator", "ownership", "expression", "extraction_position"]
summary = {f: stat(f) for f in fields}
deltas = [x["delta_chars"] for x in rows]
out = {
    "version": "prompt-field-audit-v1",
    "n": len(rows),
    "non_lineage_blocks_identical": len(rows) - len(nonline_mismatch),
    "lineage_line_count_equal": len(rows) - len(line_count_mismatch),
    "char_delta": {"min": min(deltas), "max": max(deltas),
                   "all_C3mp_shorter": all(d < 0 for d in deltas)},
    "field_summary": summary,
    "mismatched_ids": nonline_mismatch[:10],
    "rows": rows,
}
path = os.path.join(BASE, "results/audit_prompt_fields_v25.json")
json.dump(out, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("saved", path)
print("n", out["n"], "rest identical", out["non_lineage_blocks_identical"],
      "line count equal", out["lineage_line_count_equal"], "char delta", out["char_delta"])
for f, s in summary.items():
    print(f, s)
print("SAMPLE O:", rows[0]["line_o"])
print("SAMPLE M:", rows[0]["line_m"])
