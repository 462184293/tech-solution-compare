# 参与与修改指南

本项目的规则与版式说明见 `README.md` 与 `tech-solution-compare/references/`，本文只讲**动手改的时候**需要遵守什么。

---

## 一、环境

- Python 3.9+（本机验证环境为 3.13）
- `openpyxl`（唯一第三方依赖）：`pip install openpyxl`

```bash
git clone git@github.com:462184293/tech-solution-compare.git
cd tech-solution-compare
pip install openpyxl
```

> 若本机 `github.com:443` 不通（国内网络常见），可改用 SSH 走 443：在 `~/.ssh/config` 中配置
> `Host github.com` → `HostName ssh.github.com` / `Port 443`，其余不变。

---

## 二、目录职责

| 位置 | 职责 | 改动影响 |
|---|---|---|
| `tech-solution-compare/SKILL.md` | 技能入口：触发条件、六条核心原则、流程总览 | 改判据口径时必改 |
| `references/` | 判定规则与版式说明（7 份） | 规则细节的唯一文字来源 |
| `scripts/xlsx_layout.py` | **版式的唯一实现**（页序、列头、列宽、封锁窗格、样式） | 改这里等于改交付物 |
| `scripts/build_run_xlsx.py` | 主出表器，读运行目录出 8 页 xlsx | 日常数据走这里 |
| `scripts/scan_desc_mention.py` | E 页「说明书提及」词簇扫描 | 不内置任何领域词表，必须外部传 `--terms` |
| `scripts/export_xlsx.py` / `aggregate_results.py` | 版式验证器 / 旧格式兼容 | 不参与新流程 |
| `assets/` | 空白骨架 + 填写范例（由 `run_demo` 实跑产出） | 见下文红线 |
| `samples/` | 虚构示例数据，用于演示输入格式与运行目录协议 | 必须保持虚构 |

---

## 三、三条红线

1. **版式三处同步**：`scripts/xlsx_layout.py` > `references/output-template.md` > `assets/*.xlsx`。三者不一致时以**代码**为准，并回写另外两者。只改文档不改代码，视为无效改动。
2. **范例资产不许手工编辑**：`assets/output_sample_filled.xlsx` 由 `samples/run_demo` 实跑生成。改了示例数据或版式后重新生成，保证「资产 = 可复现产物」。
3. **示例数据必须是虚构的**：公开号统一 `CN00000000XA/U` 形式，不得使用真实公开号、真实申请人、真实在研方案。这条不是洁癖——真实数据带出去会涉及第三方条款与商业保密。

---

## 四、提交前自检

```bash
cd tech-solution-compare

# 1. 语法
python3 -m py_compile scripts/*.py

# 2. 版式一致（必须输出 []）
python3 -c "import sys; sys.path.insert(0,'scripts'); import xlsx_layout as L; print(L.template_mismatches())"

# 3. 实跑出表
python3 scripts/build_run_xlsx.py --rundir samples/run_demo --out /tmp/check.xlsx

# 4. 与范例对行数（应逐页一致）
python3 - <<'PY'
import openpyxl
a = openpyxl.load_workbook("/tmp/check.xlsx")
b = openpyxl.load_workbook("assets/output_sample_filled.xlsx")
print("页序一致:", a.sheetnames == b.sheetnames)
print("行数差异:", [(n, a[n].max_row, b[n].max_row) for n in a.sheetnames if a[n].max_row != b[n].max_row] or "无")
PY
```

改了示例数据、且出表结果无误后，再同步资产：

```bash
cp /tmp/check.xlsx assets/output_sample_filled.xlsx
```

---

## 五、提交规范

- 一个提交只做一件事：改规则 / 改代码 / 改文档 / 改示例，不要混在一起。
- 提交信息用 `<type>: <说明>`，`type` 取 `feat` / `fix` / `docs` / `refactor` / `chore`，说明写「改了什么 + 为什么」。
- 例：`fix: E 页扫描器在无 --terms 时改为拒绝运行，避免沿用旧领域词表导致漏检`
- 推送前跑一遍第四节自检，自检不过不要推。

---

## 六、不要提交

`.gitignore` 已覆盖，手动 `git add -A` 前仍请确认：

- `.workbuddy/`（工作日志与内部记录）
- `dist/`（打包产物）
- `__pycache__/`、`.DS_Store`
- 任何真实专利数据、真实方案文档、真实交付成品（`samples/run_2*` 这类真实运行目录同样排除）

---

## 七、范围说明

本项目只做**技术方案相似度的结构化初判**，定位是 FTO 前置筛查与人工精读排序。涉及新颖性、创造性的法律判断，以及等同侵权、权项解释、优先权等问题，不在本工具的能力范围内——这类改动请提 issue 讨论，不要直接改判据锚点。
