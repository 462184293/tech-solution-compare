# samples 目录说明

> **本目录所有内容均为虚构示例**：公开号统一为 `CN00000000XA/U`，申请人、权项、说明书、比对结论均为编造，不对应任何真实企业、产品或专利。仅用于演示输入格式与运行目录协议。

## 文件构成

| 路径 | 作用 |
|---|---|
| `标的方案.md` | 标的方案示例（汽车电动座椅长滑轨总成），演示「技术问题 / 手段 / 效果」三元写法 |
| `示例专利清单.md` | 专利清单示例（4 条），覆盖 有效 / 审中 / 失效 / 从权覆盖 / 权项不相关但说明书提及 等情形 |
| `run_demo/` | 完整运行目录示例，可直接出表 |

## run_demo 内容

| 文件 | 说明 |
|---|---|
| `patents_raw.json` | 4 条专利原文（`pub_no` / `applicant` / `legal_status_raw` / `brief` / `claim` / `desc_head`） |
| `results_batch_01.json` | 4 条比对结论（相似度 95 / 70 / 35 / 5，覆盖六级中的四档） |
| `dedup_report.json` | 去重报告（排除 2 件重复，供 F 页使用） |
| `patents_all.json` | 全量清单（供 F 页标注来源与同族） |
| `AGENT_BRIEF.md` | 批次任务书模板，**第七节为 `results_batch_*.json` 字段 schema** |
| `技术方案比对.xlsx` | 实跑产物，固定 8 页（A/B/C/D/E/G/门控/F） |

## 复现方式

```bash
cd tech-solution-compare
python scripts/build_run_xlsx.py --rundir samples/run_demo --out samples/run_demo/技术方案比对.xlsx
```

产物应与 `assets/output_sample_filled.xlsx` 版式一致（8 页页序、各页列头与列宽完全相同），可作为版式回归的基线。

## 换成真实数据时

1. 另建运行目录，不要把真实数据写进本目录；
2. 真实清单的 `patents_raw.json` 须含 `pub_no`、`legal_status_raw`、`claim`、`desc_head`、`brief` 字段；
3. E 页扫描必须由当场标的方案派生词簇后传入 `--terms`，扫描器不内置任何领域词表。
