# 批次任务书（AGENT_BRIEF）— 示例

> 本文件是**示例运行目录**的任务书，内容为虚构数据，仅演示格式。
> 真实运行时，任务书由 Agent 在「批次启动」这一步生成，与本文件结构相同。

## 一、批次概况

| 项 | 值 |
|---|---|
| 批次号 | run_demo |
| 来源清单 | 示例清单.xlsx（6 条原始记录，去重后 4 条） |
| 标的方案 | 汽车电动座椅长滑轨总成（见 `../标的方案.md`） |
| 分批 | 单批（4 篇，无需拆分） |
| 输出 | `技术方案比对.xlsx`（固定 8 页） |

## 二、标的方案要点

- 技术问题：长行程电动调节中，行程短、驱动力矩不足、末端锁止不可靠、存在夹伤风险。
- 技术手段：① 平行双地轨；② 丝杠螺母 + 齿轮箱 + 电机驱动；③ 锁止销插入定位孔；④ 电机电流判定遇阻并反向退让。
- 技术效果：长行程平稳滑移、位置保持可靠、遇阻自动退让。

## 三、本批清单

| # | 公开号 | 法律状态 | 主题 | 比对依据 |
|---|---|---|---|---|
| 1 | CN000000001A | 有效 | 电动座椅长滑轨总成 | 独权 + 说明书（R2） |
| 2 | CN000000002U | 失效（未缴年费） | 手动滑轨末端缓冲 | 说明书三元（R1） |
| 3 | CN000000003A | 审中 | 座椅旋转锁止机构 | 独权 + 说明书（R2） |
| 4 | CN000000004U | 审中 | 滑轨防尘罩卡扣 | 独权 + 说明书（R2） |

## 四、判定口径

- **R1**：失效类专利只按说明书「技术问题 / 手段 / 效果」三元比对，不细化独权。
- **R2**：有效 / 审中专利以独立权利要求为主，说明书为辅；状态空白按有效保守处理并标红。
- **R3**：权项只覆盖标的一个技术特征也判相似，不要求整体一致。
- **R7①**：每篇给六级等级 + ≤50 字简述，简述须点明该专利的实际技术主题。
- **R7②**：整表等级取最高风险档，简述须说明本表涉及哪几类技术方案。
- **R8**：权项与标的完全不相关、但说明书披露相关结构的，进 E 页仅陈列，不判相似度。

相似度锚点：95 实质相同 / 70 高度相似 / 35 部分相关 / 5 不相关 / N/A 无法判定。只可在区间内微调且须书面说明理由。

## 五、输出要求

每篇一条记录，写入 `results_batch_01.json`，须包含：

- 基础：`pub_no`、`similarity`、`relevance_level`、`relevance_note`、`confidence`、`same_points`、`diff_points`
- `block_b`：独权层面（`independent_claim_sim` / `same` / `diff` / `note`）
- `block_c`：命中从权时填（`dependent_claims` / `same` / `independent_check` / `suggestion`），未命中填 `null`
- `block_d`：差异化（`patent_features` / `target_missing_features` / `diff_judgment` / `clearance` / `note`）
- `desc_mention`：仅在「权项不相关但说明书提及」时填（`title` / `claim_unrelated_note` / `desc_excerpt` / `source_loc` / `note`）

## 六、禁则

1. 不得跳过失效专利：失效件是现有技术，必须比对。
2. 不得只比对整体而忽略单特征：单一特征对应即构成相似。
3. 不得把权项不相关的篇目直接丢弃：说明书有披露的进 E 页。
4. 不得只写「不相关」而不点明该专利实际主题。
5. 不得修改 `patents_raw.json` 中的原文；所有结论只写入 `results_batch_*.json`。

## 七、`results_batch_*.json` 字段 schema

```json
[
  {
    "pub_no": "CN000000001A",
    "similarity": 95,
    "relevance": "high",
    "relevance_level": "高",
    "relevance_note": "≤50字，须点明该专利实际技术主题与标的的对应关系",
    "confidence": "高",
    "same_points": "相似点，写清特征级对应",
    "diff_points": "不同点，写清专利有而标的无、或标的有的差异",
    "block_b": {
      "independent_claim_sim": 95,
      "same": "独权层面相同点",
      "diff": "独权层面不同点；失效件填「依 R1 仅按说明书三元比对」",
      "note": "补充说明"
    },
    "block_c": {
      "dependent_claims": "从权 4、6",
      "same": "从权与标的相同点",
      "independent_check": "否（独权已覆盖整体）",
      "suggestion": "处置建议"
    },
    "block_d": {
      "patent_features": "专利技术特征（独权/说明书）",
      "target_missing_features": "专利有·标的无的特征",
      "diff_judgment": "完全差异化（安全）/ 部分差异化 / 特征对应",
      "clearance": "不侵权 conclusion 或不侵权初判理由",
      "note": "备注"
    },
    "desc_mention": {
      "title": "该专利主题",
      "legal_status_raw": "审中",
      "claim_unrelated_note": "权项为何与标的无关",
      "desc_excerpt": "说明书相关段落摘录（≤200字）",
      "source_loc": "说明书[0015]",
      "note": "仅陈列不分析"
    }
  }
]
```

字段约束：

| 字段 | 取值 |
|---|---|
| `relevance_level` | 高 / 较高 / 适中 / 一般 / 较低 / 低（六级，必须为其中之一） |
| `relevance` | high / medium / low / irrelevant（供兜底推导用，有 `relevance_level` 时以等级为准） |
| `similarity` | 95 / 70 / 35 / 5 / null |
| `block_c` | 未命中从权时必须为 `null`，不能为空对象 |
| `diff_judgment` | 完全差异化（安全）/ 部分差异化 / 特征对应 |
| `relevance_note` | ≤50 字，超出会被截断 |
