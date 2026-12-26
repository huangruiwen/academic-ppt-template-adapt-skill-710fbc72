# academic-ppt-template-adapt — 使用与方法说明

面向「学术 PPT 模板与格式适配」的 Agent 可调用 Skill。它把论文或已有演示稿迁移到目标 PowerPoint 模板，使母版/版式/主题继承真实可查，并为每页保留可回溯的证据定位与导出核验记录。

## 1. 用途与适用条件

- 适用：套用/迁移机构学术模板、整册字体与配色统一、图表等比适配、页脚/页码/标题位置批量一致性、模板是否真实套用的复核。
- 不适用：装饰性海报、通用营销幻灯片、从零重绘科研图、重写论文或推导新科学结论。
- 依赖：`python-pptx==1.0.2`、`Pillow`、`lxml`（均为常见环境预装；其余为 Python 标准库）。PDF/渲染后端可选：`LibreOffice/soffice`、`pdftoppm`、`pdftotext`、`pdfinfo`、`pdffonts`、`pypdf`、`PyMuPDF`。缺少渲染器时如实记录 `no_renderer`，不伪造 PDF/PNG。

## 2. 输入输出

输入（运行时契约）：
- `/input/case.json`：含 `case_id`、`task_instruction`、`output_contract`，以及可选页数/时长/受众/材料路径提示。
- `/input/task.md`：任务说明与约束。
- 同目录材料：目标模板 `.potx/.pptx`、论文 `.pdf/.md/.txt/.docx`、可选起始演示 `.pptx`、图片文件。

输出（`/app/output`）：
- `presentation.pptx`：唯一可编辑 PPTX，真实继承目标母版/版式/主题。
- `presentation.pdf` 与 `rendered/slide-*.png`：真实 Office 导出件（有后端时）。
- `result.json`：`case_id` + 原 `output_contract` 全字段 + `template_rule_map`、`font_color_layout_mapping`、`evidence_map`、`render`、`verification`、`audit_evidence`、`fit_match_rate`、`gain`、`sources`、`uncertainty`、`change_records`。
- `verification.json`、`consistency_report.json`、`deviations.json/.md`、`page_evidence_mapping.json`、`speaker-notes.md`、`evidence-map.md`、`template_catalog.json`、`layout_log.json`、`audit_evidence.json`、`gain.json`、`office-render.json`。

## 3. 调用步骤

```bash
export SKILL=/skills/weekly-skill
export PYTHONUTF8=1
mkdir -p /app/work /app/output
python "$SKILL/scripts/run.py" --input /input --out /app/output --work /app/work --deadline-seconds 700
```

单入口 `run.py` 顺序执行：
1. `contract.py` 先写 `result.json` 骨架（原 `output_contract` 全字段，不改名、不遗漏）。
2. `inputs.py` 按文件名+内容识别模板/起始稿/论文/图片，抽取带定位与 SHA-256 的材料索引。
3. `template_probe.py` 只读探查母版、版式、占位符几何、主题字体与主题色、页脚/日期/页码占位符、角色→版式推荐；`extract_figures.py` 从源 PDF 按 `Figure/Fig./图` 图注渲染并裁切真实图页（无裁切后端时如实标 `page_render`），写入 `figures_index.json`。
4. `plan.py` 基于材料生成页计划与逐页 `rule_map`（`template_original` 自动抄自探查报告）、`claim_evidence`、`claims[]`、`attribution`，并绑定图页证据；如存在 `/app/work/deck_plan_agent.json` 则合并 Agent 的科学内容判断并自动补齐规则映射。
5. `build.py` 以目标模板为基底生成 PPTX，恢复 `dt`/`ftr`/`sldNum` 占位符，应用字号阶梯、等比图片、原生表格和讲稿备注。
6. `audit.py` 独立回读 PPTX 做 C14N 部件一致性、继承链、数值/图号溯源、字号下限、图片宽高比、批量一致性检查，并在 `/app/work` 生成同计划无模板基线计算增益。
7. `render.py` 用真实后端导出 PDF/PNG（超过 24 页自动合成 contact sheet 防止图片数超限）并审计页数、可见文本与字体嵌入。
8. `contract.py` 回填终稿 `result.json`（原契约字段逐个精确/关键词映射，未知字段保型占位并写原因）。

**Agent 必做内容精修**：读取 `/app/work/materials_index.json`、`template_report.json`、`figures_index.json`、`deck_plan.json` 后，修改 `/app/work/deck_plan_agent.json`（schema 见 `references/contract-and-schema.md`），再运行 `python "$SKILL/scripts/run.py" --agent-plan /app/work/deck_plan_agent.json`。

## 4. 关键方法

- **真实继承**：以目标模板为基底 `add_slide(layout)`；C14N 校验母版/版式/主题部件未被改写；标题/正文无运行级字体覆盖时继承主题 `majorFont`/`minorFont` 的 latin/ea/cs。
- **可解释字号与溢出**：32/28/24/20/18/16/14/12/10 pt 阶梯，正文下限 14 pt、图注 10 pt、标题 ≤2 行；按 CJK 感知宽度模型保守估算，溢出先按阶梯降字号、触地板后把剩余要点移入备注并记录 `overflow_moved_to_notes`，禁用自动缩小。
- **图表适配**：按源像素宽高比 contain-fit，误差 ≤3%；短边下限 144 pt；图文、图表分区避免遮挡；图号/表号与正文引用逐字溯源。
- **批量一致性**：整册统一标题带、来源页脚矩形、页码原生域、图注字号与字号层级。
- **导出核验**：真实 PDF + 逐页 PNG；`pdftotext` 核对标题可见，`pdffonts` 核对字体嵌入与替换。

## 5. 异常处理与自查

异常处置表见 `SKILL.md` 与 `references/error-handling.md`。`uncertainty` 严格区分 `material_missing`、`cannot_judge`、`run_failed`；`status` 区分 `complete`、`partial`、`blocked`、`failed`。交付前自查清单见 `SKILL.md` 末尾。

## 6. 最小示例（示意，非正式案例）

`examples/synthetic/` 是显式标注为非实证的合成本地检查夹具，仅用于验证安装与接口，不代表官方案例或评分白板：

```bash
python "$SKILL/scripts/run.py" --input "$SKILL/examples/synthetic" \
    --out /app/work/example-out --work /app/work/example-work
```

示意输出为 `presentation.pptx`、`result.json` 及配套审计报告；数值只与合成 `source.md` 内部绑定。

## 7. 资源清单

- `SKILL.md`：调用协议与线性流程。
- `assets/layout-policy.json`：版本化字号/间距/对比度/宽度模型规则（v1.2.0）。
- `scripts/common.py`、`contract.py`、`inputs.py`、`template_probe.py`、`extract_figures.py`、`plan.py`、`build.py`、`audit.py`、`render.py`、`run.py`：完整处理与核验实现。
- `references/contract-and-schema.md`、`references/error-handling.md`：契约、页模型与故障恢复细则。
- `examples/synthetic/`：合成接口示例与最小调用说明。
- `SUBMISSION.md`、`GITHUB_URL.txt`：提交说明与公开作品链接。
