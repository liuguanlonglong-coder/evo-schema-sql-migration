# 公开材料包 v1.0

本目录收录结果部分的全部可公开复现材料。**不含数据库文件**（BIRD 以 CC BY-SA 4.0 发布，
请从其官方渠道获取），仅含清单、规则、提示、逐题输出与统计产物。

对应论文：*Structured Segmentation Evidence for SQL Rewriting under Controlled Schema Evolution*
（中文题：受控 schema 演化下 SQL 重写的结构化分段证据）。

| 投稿文档 | 规模 | 生成脚本 | 随包发布 |
|---|---|---|---|
| `01_Main_Manuscript_V31.docx` | 6 张主表（表 1–表 6）、摘要 242 词 | 见下方追溯表 | 否 |
| `04_Supplementary_Materials_V25.docx` | 67 张表（表 S-1 至表 S-67） | 见下方追溯表 | 否 |
| `APIN-D-26-17633_Response_to_Reviewers_v19.docx` | 33 条意见，四环节论证结构 | — | 否 |

投稿文档由外部排版脚本生成、不随包发布，因此**本归档不承诺逐字节重建这两份 docx**；
它提供的是重算其中每一条读数所需的数据、脚本与统计产物。第十三节给出逐项追溯表。

| 文件 | 内容 |
|---|---|
| `items.csv` | 4031 条演化项的逐题清单：题目、旧/新 SQL、演化 op、所属面板、`check_pass` |
| `items_holdout.csv` | 165 条留出库条目的逐题清单（BIRD train 划分，未参与开发） |
| `outputs.jsonl` | 4490 条 (条件, 题号) 的逐题输出：判定标签与生成 SQL（含主实验与留出库） |
| `outputs_ext.jsonl` | 1916 条扩充事件集逐题输出（独立文件；与 outputs.jsonl 属两套构造，不可相加） |
| `evoschema_cols.csv` | 在 EvoSchema 公开列级样本上的逐条列引用 F1（C1/C2/C3m） |
| `prompts.md` | 系统提示、各条件证据块、同一道题在五个条件下的实际渲染示例 |
| `prompt_lengths.json` | 各面板各条件的提示长度（字符），用于核对「c_rw 提示更长」 |
| `evolution_rules.md` | 三类演化规则与构建期、谱系抽取、判定器的全部阈值 |
| `code/` | 全部生成脚本本体（评审第七节点名：只给 sha1 无法重算，故随包发布） |
| `ENVIRONMENT.md` | 运行环境、依赖版本、数据获取方式与逐产物复现命令 |
| `stats/*.json` | 全部统计产物：区间与覆盖率、聚类、四层分析单位与跨档池化、判定敏感性、留出审计、留出库结果、EvoSchema 外部对照与其结构统计、规则基线配对、EvoSchema 事件级重算、反事实探针、真实数据边界、留出筛选漏斗 |
| `stats/m7_new_rungs.json`、`stats/m7_new_rungs_table.jsonl` | 七档阶梯的汇总与**逐条统一表**（230 题 × 六档，gold 与 pred 在同一演化库重算，口径与主表一致）。Table 4、Table 5 的每一格，以及 S-62、S-63 的三轮读数，都可由该逐条表复算 |
| `code/m7_new_rungs.py` | 生成上述两份产物的脚本。S-67 表注所指的原始依据即此表；此前未随包发布，本轮补入 |
| `MANIFEST.json` | 上述每个文件与每个生成脚本的 sha1 与字节数 |

复现顺序（主实验）：`paired_ci.py` → `paired_coverage.py` → `stats_cluster.py` →
`stats_ch7_v5.py` → `judge_sensitivity.py` → `op_level.py` → `holdout_audit.py`。

复现顺序（留出库确认）：`select_holdout_dbs.py` → `build_evolution_v2.py`（`BIRD_ROOT`
指向 train 划分、输出加 `_holdout` 后缀）→ `holdout_manifest.py` → `holdout_sample.py`
→ `run_c1c2c3.py`（逐库并行）→ `holdout_stats.py`。

复现顺序（EvoSchema 外部对照）：`evoschema_eval.py` → `merge_evoschema.py` →
`evoschema_struct.py`，产物为 `evoschema_eval.json` 与 `evoschema_struct.json`。

复现顺序（确定性重写基线）：`rule_rewrite.py`（四档一次跑完）→ `rule_vs_llm.py`，
产物为 `rule_rewrite.json`、`rule_rewrite_items.jsonl` 与 `rule_vs_llm.json`。

复现顺序（外部对照的事件级重算）：`evoschema_events.py` → `evoschema_events.json`。

复现顺序（编码边界）：`probe_counterfactual.py`（隔离库探针，不读真实库）→
`data_bounds.py`（真实库全表扫描）→ `probe_counterfactual.json`、`data_bounds.json`。
三段以上压力测试：`probe_encoding_bounds_v2.py`（默认走生产 `m1_part.to_expr`，
nseg 2–6 × 5 分隔符 × 8 情形 × 60 行）→ `encoding_bounds_v2.json`；
加 `--legacy` 复现修正前 `to_expr` 末段写法 → `encoding_bounds_v2_legacy.json`，
两者用于对照 `sep_in_last` 从 20.0% 到 100.0% 的实现修正。
留出库 M1 直接表达式评估：`m1_holdout_eval.py` → `m1_holdout_eval.json`
（需 BIRD train 划分的 `dev_databases` 同级目录，见 ENVIRONMENT.md）；
判定器全严复核：`judge_strict_audit.py` → `judge_strict_audit.json`。
注意：`m1_part.py` 的 `to_expr` 已修正 nseg>=3 末段分支，两段表达式逐字不变。

留出筛选漏斗：`holdout_funnel.py` → `holdout_funnel.json`。

## 文档生成链（内部章节稿，顺序不可颠倒；投稿文档另由 `make_final_cn_v4.py` 与
`make_supp_v4.py` 生成）

1. `make_chapter7_v11.py` → 生成**完整版**《投稿版_第7章_实验结果_v11.docx》
   （表数随入稿增长，当前 64 表）；
2. `slim_chapter7.py` → 以完整版为输入，输出**主文 23 表**（文件名不变）、
   《补充材料_第7章_v11.docx》（当前 S-1 至 S-41）与
   《第7章_v11_完整版_49表.docx》备份（文件名沿用历史约定，实际 64 表，内容随入稿增长）；
3. `make_front_matter_v11.py` → 摘要 / 标题 / 贡献点 / 结论 / 投稿信，
   其 `_T()` 同时反查主文与补充材料的表号。

只跑第 1 步会得到瘦身前的完整版；只跑第 3 步会因缺少补充材料 docx 而报错。
`slim_chapter7.py` 按内容哈希判断是否需要刷新素材库备份，因此新增表格后
只要追加在正文末尾（不插入中间），KEEP 的主文表号就无需改动，
新增表自动落到补充材料末尾；若在正文中间插表，则须整体平移 KEEP 表号与 S 号。
所有数值均由脚本从 `results/*.jsonl` 与 `data/manifest_v3.jsonl`、
`data/manifest_holdout_sample.jsonl` 重算，章节文档不含手写常量；
`MANIFEST.json` 的 sha1 用于核对材料版本与正文一致。

第 17 轮补入的三项 A 层复核（全严判定规则 / 留出库 M1 直接表达式 /
段位编码压力测试 v2）数值分别来自
`judge_strict_audit.json`、`m1_holdout_eval.json`、
`encoding_bounds_v2.json` 与 `encoding_bounds_v2_legacy.json`；
`--legacy` 模式复现 `to_expr` 修正前的对照，用于核对 20.0% → 100.0% 的变化。

## 归档与引用

| 文件 | 内容 |
|---|---|
| `CITATION.cff` | 引用元数据（作者、题名、年份、仓库 DOI 占位） |
| `LICENSE` | 数据与文档 CC BY 4.0 / 代码 MIT，发布前需作者确认 |
| `DAS.md` | Data Availability Statement 中英模板 |
| `UPLOAD_CHECKLIST.md` | GitHub 与 Zenodo 分步上传清单 |

归档完成前，`DAS.md` 中的 `[REPOSITORY_DOI]` 为占位符，**不得作为已发布声明**；
投稿信相应写为「将在发表前完成公开归档」。

**DOI 回填链（顺序不可颠倒）**：Zenodo 发布后文件与 DOI 都不可修改，因此必须
「草稿阶段预留 DOI → 回填 → 上传 → Publish」，不能反过来。
`fill_doi.py` 写 `archive_info.json` 并重建全部材料；`prepare_archive.py` 与
`make_front_matter_v11.py` 都读同一份文件，故 CITATION.cff、DAS.md、
UPLOAD_CHECKLIST.md、投稿信、标题页与正文声明，口径一次同步。

    python fill_doi.py --doi 10.5281/zenodo.XXXXXXX --repo-name NAME --repo-url URL --author-family 姓 --author-given 名
    python fill_doi.py --status deposited --date-released YYYY-MM-DD   # Publish 后
    python fill_doi.py --reset                       # 回到未归档状态

`status=reserved` 时 CITATION.cff 已写入真实 DOI（供上传），但稿件中的 DAS 与
投稿信仍保持「将归档」口径——这是刻意设计，不是漏改。

## 两组外部数据的边界

1. 留出库取自 BIRD **train** 划分的 7 个库（合并 6、拆分 5，其中 movie_3 的拆分因
   删列后外键失效而未施加），每库每档按 id 哈希取前 15 条，共 165 条。
   它检验的是「方向是否可迁移」，样本量不足以把主实验升级为留出测试。
2. EvoSchema 公开样本（84 条，去重 81）只提供新旧 DDL 与 gold SQL，**不提供演化后的库文件**，
   因此只评列引用 F1，不评执行等价；其涉及的 8 个库全部与本章 dev 的 11 个库重叠，
   属「换构造者、不换库」的外部检查。

## 八、第 22 轮新增：七份只读审计产物

本轮回应审稿的 12 条意见，新增七个「只读重算」脚本与对应产物。它们的共同特点是
**只读既有的逐条判定，不重新调用模型**，因此任何人可以在几分钟内复算出正文读数：

| 产物 | 脚本 | 回答哪一条 |
|---|---|---|
| `stats/audit_units_v3.json` | `audit_units_v3.py` | ① 事件数／题数／op 数四层口径 |
| `stats/audit_cluster_v3.json` | `audit_cluster_v3.py` | ③ 条目／事件／库级符号检验、LOO、按库 bootstrap |
| `stats/audit_gap_v3.json` | `audit_gap_v3.py` | ⑧ 同模型对比与分层标准化 |
| `stats/sql_coverage_v3.json` | `audit_sqlcov_v3.py` | ⑦ 24 类 SQL 结构与目标列所在子句 |
| `stats/reversibility_v3.json` | `audit_reversibility_v3.py` | ⑥ 十类边界 × 五分隔符 × 2–6 段 + 准入检测器 |
| `stats/gold_independence_v3.json` | `audit_gold_indep_v3.py` | ② gold 同源性、信息补贴、表达形式消融 |
| `stats/repeat_consistency_v3.json` | `audit_repeat_v3.py` | ⑨ 跨批次重复判定一致性 |

另有两份与事故直接相关：`stats/lineage_injection_audit.json`（逐事件比对应注入表与实际注入表）
与 `stats/ext_eval_merge_col.json`（修正后重算的扩充集汇总，version = ext-eval-v2；
其 `provenance` 字段写明哪一份产物被取代）。

**作废产物不要用**：`archive/` 目录收录了 44.9% 那一批输出，仅供事故核查，见 `ARCHIVE.md`。


## 九、三轮重复实验（包版本 v12，2026-12-08 新增）

主稿 §5.2 的「六档各跑三次」不是把同一份缓存读三遍，而是三次独立的模型调用。
下列产物覆盖 6 档 × 230 题 × 3 次（含首轮 r0），共 60 个运行分片与两份独立响应缓存；
首轮的原始输出同时仍在 `outputs.jsonl` 中，三轮汇总表可逐题重算。

| 产物 | 内容 |
|---|---|
| `runs/rep_r1_cache.jsonl`、`runs/rep_r2_cache.jsonl` | 第 1、2 轮的响应缓存，每轮独立文件，互不读取 |
| `runs/e1_rep_r1_*.jsonl`（30 个）、`runs/e1_rep_r2_*.jsonl`（30 个） | 两轮的逐库逐条件运行分片，共 60 个，按 `(cond, db)` 命名 |
| `stats/repeat_scored_r1_2.json` | 三轮统一重评分汇总，含 `summary` / `steps` / `event_sign` / `per_item` |
| `code/replicate_rungs.py`、`code/score_repeats.py` | 运行与重评分脚本本体 |

**缓存隔离铁律**：`run_c1c2c3.py --cache` 参数无效——它在 `import llm_client` 之后才设置
`os.environ`，而 `CACHE_PATH` 在导入时已固化。若沿用该参数，三轮会 100% 命中旧缓存并返回
同一 SQL，产生「零方差」的假重复（曾实测 3/3 逐字相同）。正确做法是以进程级环境变量
`LLM_CACHE_PATH=results/rep_rN_cache.jsonl` 启动每一轮。

**统一重评分口径**：gold 为 `new_sql` 在 `data/evolved_merge/*.sqlite` 上的执行结果，
比较归一化结果多重集（NULL 与空串同义、行序不计）；**不使用分片自带的 outcome 字段**，
以免不同批次写入时的口径差异混入方差。

| 档位 | r0 | r1 | r2 | 极差 |
|---|---|---|---|---|
| C2 | 10.0% | 9.1% | 10.9% | 1.8 |
| C3m | 2.6% | 2.6% | 2.2% | 0.4 |
| C3d | 48.7% | 48.3% | 47.0% | 1.7 |
| C3x | 30.0% | 27.0% | 30.4% | 3.4 |
| C3o | 64.8% | 64.3% | 61.3% | 3.5 |
| C3mp | 79.6% | 78.7% | 78.3% | 1.3 |

单档最大极差 3.5 点，最小步长 7.4 点；信噪比（步长 ÷ 两侧档位极差较大者）最小 4.1、
最大 27。事件级多数方向三轮不变，但 **C3o→C3mp 三轮均不显著**
（3:1 / 3:2 / 3:1，双侧精确 p = 0.625 / 1.000 / 0.625，见 `stats/repeat_scored_r1_2.json`
的 `event_sign` 与 Online Resource 1 的 Table S-63），因此不把这个步长写成已分辨的效应。

复现顺序：`python replicate_rungs.py --round 1`（重复至 2）→
`python score_repeats.py`。注意方差只在七档阶梯的六个模型档上测过，
扩充集（479 题）与留出集（165 题）未重跑，不能把这里的稳定性外推过去。

## 十、提示逐字段审计（P0-1，v13 新增）

`stats/audit_prompt_fields_v25.json` 由 `code/audit_prompt_fields_v25.py` 从真实提示生成器导出，
对 230 道合并题分别渲染 C3o（`c3mp_nat`）与 C3mp（`c3mp`）的完整输入并逐字段比对，不调用模型。
结果：非谱系块 230/230 逐字节相同、谱系行数相同；旧列名与分隔符字面量两档同值；
但目标列名、段序号与段数只在 C3o 显式出现，可执行表达式与提取位置只在 C3mp 出现，
且 C3mp 在每道题上短 18–53 字符。两条件因此是「同一分段事实的两种已实现表示」，
不是「只差表达式语法」的纯因素操纵；正文与答复信据审计结果已收窄为条件级对比。

## 十一、交换探针统计审计（v14 新增）

`stats/audit_swap_probe_v26.json` 由 `code/audit_swap_probe_v26.py` 从已生成的 SQL 重执行得到，不调用模型。C3x 的 54/86 交换修复率为 62.8%（Wilson 95% CI 52.2–72.3），相对 50% 随机基线双侧精确二项检验 p=0.023；32 例未修复分为 31 例结果仍错与 1 例别名作用域报错。86/86 题的 SQL 骨架（所有 SUBSTR 片段替换为占位符后）逐字节不变，证明探针只交换两个分段表达式，未改提示、gold、执行器或判定规则。该探针定位为 diagnostic probe，不是独立因果证据。

## 十二、事件级差异分母修正（v15 新增）

旧版 S-66 的 200.0 点来自分母错误：分子 EX_C3mp−EX_C3m 按全部题数 n 计，分母却用通过校验的 n_pass，二者不可相除。正确公式为 Δ_e = 100 × (EX_C3mp,e/n_e − EX_C3m,e/n_e)，两比率均在 [0,100]，故 |Δ_e| ≤ 100。重算后 25 有题事件：中位 88.9、Q1–Q3 80.0–100.0、范围 0.0–100.0；22 验证事件：中位 87.3、Q1–Q3 80.5–100.0。符号计数与 p 值不受影响（23/0/2，p=2.4e-7）。脚本 stats/audit_event_distribution_v27.json 与 code/audit_event_distribution_v27.py 保留旧公式与错误值作审计留痕。


## 十三、关键结果追溯表（风险4闭环，v16 新增）

下表把主稿与答复信中每个承载论证的数字，映射到本包内**可直接读取**的统计产物和生成脚本。
读者按此表可从论文读到文件、再重算回论文，无需询问作者。所有路径均相对本包根目录。

| 论文位置 | 关键读数 | 本包统计文件 | 生成 / 复算脚本 |
|---|---|---|---|
| 摘要、§4.1 | 610 items / 90 op / 61 event | `stats/audit_independence.json` | `code/audit_independence.py` |
| 摘要、§4.1 | 抽取层 992 items / 527 base questions（九个分层） | SI 表 S-46（分层构成，本包不含该 docx；分项可在 `items.csv` + `outputs.jsonl` 逐层核对） | `code/audit_units_v3.py` |
| Table 3、Fig. 4 图注、S-64 | C3o 与 C3mp 逐字段差异、230/230 非谱系块相同 | `stats/audit_prompt_fields_v25.json` | `code/audit_prompt_fields_v25.py` |
| Table 4、Fig. 4 | 七档 5.7 / 10.0 / 2.6 / 48.7 / 30.0 / 64.8 / 79.6 | `stats/rule_vs_llm.json`（groups.merge.rates） | `code/run_c1c2c3.py` |
| §5.2 三轮重复、S-62/S-63 | 三轮各档率、极差 ≤3.5、最小信噪比 4.1 | `stats/repeat_scored_r1_2.json` | `code/replicate_rungs.py`、`code/score_repeats.py` |
| §5.1、S-36～S-38 | 主检验 479 queries / 25 events / 7.3% → 91.2% | `stats/ext_eval_merge_col.json` | `code/run_ext_eval.py` |
| §5.1、S-66 | 23 正 / 0 负 / 2 平，双侧精确 p = 2.4×10⁻⁷ | `stats/audit_ext_paired.json`（paired.c3mp-c3m） | `code/audit_ext_paired.py` |
| S-66 | 事件级 Δ 中位 88.9 / 87.3，范围 0–100（分母修正后） | `stats/audit_event_distribution_v27.json` | `code/audit_event_distribution_v27.py` |
| §4.3、Table 5 | 确定性重写器 0.9% 与 100.0%（构造上界） | `stats/rule_vs_llm.json`（groups.merge.rates.c3r_name / c3r_gt） | `code/rule_rewrite.py`、`code/rule_vs_llm.py` |
| §5.1 | split 两档同为 77.9% | `stats/rule_vs_llm.json`（groups.split.rates） | `code/rule_vs_llm.py` |
| §5.3、Table 6 | 留出集 165 queries / 12 事件单元 | `stats/holdout_stats.json`、`items_holdout.csv` | `code/holdout_stats.py`、`code/holdout_manifest.py` |
| §5.3、M1 | 抽取器 14/16 op、6/8 event（未见库） | `stats/m1_holdout_eval.json` | `code/m1_holdout_eval.py` |
| §5.2、S-67 | 交换探针 54/86，Wilson CI 52.2–72.3，p = 0.023 | `stats/audit_swap_probe_v26.json` | `code/audit_swap_probe_v26.py` |

### 复核约定

1. **逐题输出是共同底稿**：`outputs.jsonl`（主实验）、`outputs_ext.jsonl`（扩展集）、
   `runs/e1_rep_r1_*.jsonl` 与 `runs/e1_rep_r2_*.jsonl`（两轮重复）保存每题的条件、预测 SQL 与判定，
   所有 stats 文件均由这些逐题记录或重执行结果聚合而来。
2. **三轮缓存映射**：`stats/repeat_scored_r1_2.json` 中的 `r0` 即 Table 4 所报的主实验运行
   （原缓存 `nhanes/llm_cache.jsonl`，不随包发布），`rounds` 的 1、2 是两次新跑，分别使用
   `runs/rep_r1_cache.jsonl` 与 `runs/rep_r2_cache.jsonl`（两者为本包新建）。因此论文所说的
   “three runs” = 主实验 + 两次复制；三轮各自的 30 个原始分片都在 `runs/e1_rep_r1_*.jsonl`
   与 `runs/e1_rep_r2_*.jsonl`。脚本 `code/replicate_rungs.py` 用进程级 `LLM_CACHE_PATH`
   隔离缓存，命令行 `--cache` 参数在 `import llm_client` 之后设置、已失效，不能用。
3. **判定口径**：执行结果一致性（execution-result agreement），归一化多重集比较，
   保留重复行、列有序、行无序、浮点无容差、NULL 等同空串、空 gold 要求空预测。
4. **不可相加**：610 与 992 是两个不同层，题数不得相加；Table 4 的 5 个数据库单元与
   主检验的 6 个数据库单元分别对应机制实验与扩展实验，分母不可合并。
5. **校验**：`MANIFEST.json` 给出全部文件的 sha1 与字节数；下载后逐项比对即可确认材料未被改动。

本表取代 README 中任何按章节零散指向统计文件的旧表述；若论文读数与本表冲突，以 `stats/` 中产物为准。

## 十四、统计结果总核对三件套（v17 新增）

 从原始逐题记录独立重算论文 8 项关键统计，不读取任何派生 JSON 的结论字段：

| 文件 | 内容 |
|---|---|
| `code/recalculate_event_statistics.py` | 独立重算脚本，从原始逐题记录生成下列两表与 JSON |
| `event_level_raw_results.csv` | 28 个构造事件的逐事件原始结果（n、n_pass、四条件 EX 计数、按 n 的比率与 Δ） |
| `event_level_statistics_audit.xlsx` | 5 张表：8 项总核对、逐事件原始、S-66 重算、三轮逐题重算、5 事件逐档 |
| `stats/event_level_statistics_audit.json` | 机器可读汇总，含每项重算值与论文值的一致性判定 |

重算口径与结果：479 主检验 c3m 7.3%/c3mp 91.2%；25 有样本事件 23/0/2（p=2.4e-7）；22 验证事件 21/0/1（p=9.5e-7）；
230 机制档六档与 Table 4 逐档相同，5 个 db×table 事件的逐档 EX 合计等于机制档总数（23/6/112/69/149/183）；
三轮 S-62 六档 r0/r1/r2 由 `per_item` 逐题判定重算，与汇总表逐格一致；C3x 交换探针 54/86 = 62.8%、
Wilson CI 52.2–72.3、双侧精确二项 p=0.023，从 `detail` 的 54 条 `repaired_by_swap` 逐题数出；
S-66 事件级 Δ = 100×(EX_C3mp,e/n_e − EX_C3m,e/n_e)，25 有样本事件中位 88.9、范围 0–100。
旧公式 100×(EX_C3mp−EX_C3m)/n_pass（分子按 n、分母用 n_pass）产生 200.0 的非法值，仅在脚本注释与 JSON 的 `deprecated` 字段留痕。
