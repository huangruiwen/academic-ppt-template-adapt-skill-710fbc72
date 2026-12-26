# 学术 PPT 模板与格式适配：真实继承 + 证据映射 + 逐页可核验

## 好任务

科研人员把已有学术演示或论文材料迁到机构新模板时，真正的问题不是「换配色」，而是母版、版式、占位符、主题字体与字号、图表比例和页内空间同时变化：论文原文被整段粘进默认模板、母版与版式没有真正继承；文本框溢出后靠把字号压到不可读来硬塞；图表被拉伸变形、图号与正文引用错位；只修封面和前三页，其余页面仍是旧模板；导出 PDF 后字体被替换、页脚页码丢失。结果看起来像一份 PPT，却无法进入真实科研复跑与逐页核对流程。

本作品聚焦一个边界清晰的问题：**把源材料或起始演示适配到指定 master/layout-based 模板，并交付可编辑 PPTX、逐页证据映射和真实导出核验**。它不推导新科学结论、不重绘论文图、不提交预制答案。

## 好作品

提交根目录的 `SKILL.md` 含合法 YAML frontmatter 与最高优先级执行协议（首响应抄 `output_contract` 全键与 `case_id` → 单入口先落 `result.json` 骨架 → 广度优先 → 48 请求/700 秒熔断 → 失败也写结果）。主流程为线性 5 步，由 `scripts/run.py` 一键编排：

1. **契约与输入发现**：`contract.py` 镜像原 `output_contract` 全字段（未知字段用保型占位并写 `null_reasons`）；`inputs.py` 按文件名+内容识别目标模板、起始 deck、论文与图片，输出带页码/行号/幻灯片号与 SHA-256 的 `materials_index.json` 和 `source_text.txt`。
2. **模板只读探查与图页提取**：`template_probe.py` 读母版、版式、占位符 idx/type/几何、主题字体（major/minor × latin/ea/cs）、主题色板、页脚/日期/页码占位符与角色→版式推荐，写入 `template_report.json` / `template_catalog.json`；`extract_figures.py` 按真实 PDF 的 `Figure/Fig./图` 图注渲染并裁切图页（无裁切后端时如实标 `page_render`），写入 `figures_index.json` 并逐页绑定图注证据，不合成替代图。所有适配决策只引用实测值。
3. **证据绑定页计划（Agent 必做精修）**：`plan.py` 从起始 deck 或论文段落生成保守页计划（标题→问题→方法→结果→限制→结论），逐页自动生成 `rule_map`（`template_original` 直接抄自探查报告、`applied`、`rationale`、`inheritance`）、`font_color_layout_mapping`、`claim_evidence`、`claims[]` 与 `attribution`；每页至少一条 `{quote, locator, source}` 证据，数字与图号须逐字溯源。SKILL.md 强制 Agent 读取实测索引后写 `/app/work/deck_plan_agent.json` 精修主线、逐页主张、图表引用与讲稿，规则映射由脚本回填避免抄写失真。
4. **真实继承构建**：`build.py` 以目标模板为基底 `add_slide(layout)`，恢复 python-pptx 会丢弃的 `dt`/`ftr`/`sldNum` 占位符（含原生 `a:fld type="slidenum"` 域和防冲突 `cNvPr` id），填占位符、原生表格、等比 contain-fit 图片与含证据定位的讲稿备注。字号阶梯 32→10 pt，正文地板 14 pt、图注 10 pt、标题 ≤2 行，禁用自动缩小；溢出按阶梯降字号并把多余要点移入备注留痕。
5. **独立回读与导出**：`audit.py` 重开真实 PPTX 做 C14N 部件一致性、逐页继承链、`rule_map` 对账、数值/图号门禁、字号下限、图片宽高比（≤3%）、标题/页脚批量一致性，产出 `verification.json`、`consistency_report.json`、`deviations.json/.md`、`page_evidence_mapping.json`、`speaker-notes.md`、`audit_evidence.json`、`gain.json`（同计划无模板基线仅存 `/app/work`，`/app/output` 严格单 pptx）。`render.py` 用真实 LibreOffice 后端导出 PDF/逐页 PNG，并审计页数、PDF 可见文本与 `pdffonts` 字体嵌入；缺后端诚实写 `no_renderer`。

`contract.py` 对 `output_contract` 字段做精确映射 + 关键词映射，未知字段保留保型占位并附 `null_reasons`，避免遗漏平台自定义字段名；`render.py` 在导出超过 24 页时自动合成 contact sheet，避免图片数量超限。配套 `assets/layout-policy.json`（v1.2.0）、`references/contract-and-schema.md`、`references/error-handling.md`、`README.md` 与显式标注非实证的 `examples/synthetic/`。提交包纯文本，不含任何二进制演示文件或账号凭证。

## 好效果

本地用合成夹具（含真实母版/版式/主题色/主题字体/页脚/日期/页码占位符的模板 + 3 页起始 deck 含图片与表格 + 论文材料）做了 5 组端到端回归：

| 检查项 | 合成迁移夹具 | 仅论文+模板夹具 |
|---|---|---|
| 模板母版/版式/主题 C14N 部件一致 | true（12/12） | true（12/12） |
| 逐页规则映射匹配率 `fit_match_rate` | 100%（3/3） | 100%（6/6） |
| 数值/图号逐字溯源门禁 | pass | pass |
| 字号下限 / 标题行数 / 图片宽高比 / 页脚与标题批量一致 | 全部 pass | 全部 pass |
| 独立回读 `deviations` | 0 条 | 0 条 |
| 同计划无模板基线对照 | 主题继承增益 true、页脚恢复 true | 主题继承增益 true、页脚恢复 true |

另测试了缺模板降级（诚实输出 `partial` + `material_missing`/`run_failed`）与 Agent 计划合并（自动补齐 `rule_map`，`template_original` 无手写失真）。本地用 PowerPoint 打开产物导出 4 页 PDF 与逐页 PNG 目检：页脚来源、原生页码、图片比例、表格与要点无重叠、无字体方框。

本机未安装 LibreOffice，因此本地 `render.status=no_renderer`、`status=partial`，如实记录而未伪造 PDF/PNG；平台运行时的真实导出证据由 `render.py` 现场生成。三案例、三重复相对基础 Agent 的质量与效率增益由平台固定对照得出，本文件不编造官方分数。

首轮平台实测 attempt 182477 得 66 分（harbor_reward=0.66，exec=completed，无评测错误），复盘后针对三处短板升级：论文型案例增加真实 PDF 图页提取与图注绑定、把 Agent 主线/逐页主张精修从可选改为必做、补全 `output_contract` 关键词映射与导出图片数上限保护。升级后的实际效果仍以平台新一次回放评分为准。

## 创新边界

- 相对通用 LLM 直接排版：母版/版式/主题 C14N 一致可查，溢出不靠压字号硬塞，逐页 quote/locator/source 绑定，不交付预制答案。
- 相对裸 `python-pptx` 脚本：版本化 `layout-policy.json` 固定字号阶梯与下限、CJK 宽度模型、对比度、图片等比与批量一致性；恢复被 add_slide 丢弃的页脚/日期/页码占位符；独立回读对账表全部机器生成，不经过模型转述。
- 相对交互式模板工具：输出源 PPTX + 真实 PDF/PNG + 逐页偏差与证据记录，可被他人按记录独立复跑和逐页核对。

公开作品入口见 `GITHUB_URL.txt`。
