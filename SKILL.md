---
name: ppt-template-fitter
description: 把论文填进指定 PPT 模板或改编现成 deck：探测版式/占位符/主题字体，按锁定页数规划，保留完整数字与表格/图片，逐页体检、真实字体度量与导出 PDF 逐页 bbox 校验；交付 presentation.pptx、presentation.pdf 与 result.json，失败和降级均显式落盘。
---

# 学术 PPT 模板与格式适配（v0.11.19）

输入为模板 `.pptx` + 论文（Markdown/纯文本），或 `--adapt` 起始 deck。输出继承模板的成稿、逐页证据与 `result.json`。核心理念：做不到就显式 `failed`/`partial` 并写明 `failures`/`limits`，不静默 `pass`。

## 依赖与入口

依赖见 `requirements.txt`：`python-pptx==1.0.2`、`PyMuPDF==2.2`（可选，缺失时几何 `unknown`/`partial`）、`matplotlib`、`numpy`、`Pillow`、`lxml`。PyMuPDF 懒加载。

主命令（包根目录执行）：

```bash
python run_pipeline.py <template.pptx> <paper.md> <out_dir> \
  [--case-id ID] [--contract contract.json] [--slide-count N] \
  [--adapt <source.pptx>] [--converter auto|libreoffice|powerpoint-com|none] [--skip-baseline]
```

也可分步调用：`probe_template.py` → `plan_pages.py` → `fill_slots.py` → `batch_check.py` → `deviation_report.py` → `ooxml_verify.py` → `content_map.py` → `render_diff.py` → `baseline_compare.py`；细节与排障见 `USAGE.md`、`references/layout_rules.md`、`references/diagnostics.md`。

## 输入与输出契约

输入：`template.pptx`（必需）、`paper.md`（必需，除非 `--adapt`）、可选 `contract.json` 与 `case.json`。论文语法：`#` 题目，`##` 章节，`-` 要点，Markdown pipe table 为表格，`![](path)` 为图片（紧随 `**图 N.**` 为图注），`**表 N.**`/`**Table N.**` 为表题。

输出目录只允许三个最终文件：`presentation.pptx`、`presentation.pdf`、`result.json`；其余启动时移入 `work/quarantine/`。中间件在同级 `work/`（平台 `/app/output` 时为 `/app/work`）：`template_map.json`、`page_plan.json`、`fill_log.json`、`font_audit.json`、`deck_check.json`、`page_deviations.json`、`ooxml_chain.json`、`adaptation_evidence.json`、`render_diff.json`、`render/`、`result.json` 骨架。`result.json` 必填字段：`case_id`、`status`（`pass`/`partial`/`fail`/`failed`）、`all_pass`、`artifact_produced`、`pptx`、`pdf_path`、`export_pdf`、`pdf_page_count`、`page_count`、`pages`、`failures`、`limits`、`uncertainties`、`slide_count_target`、`page_count_target_met`、`output_hygiene`。`export_pdf` 指向 `/app/output/presentation.pdf`（本地为 `<out_dir>/presentation.pdf`）。提供 `contract.json` 时所有出口均按它补齐字段并用 `contract_guard` 校验；缺输入/非法 contract 写结构化 `status=failed` 并返回码 2。

成功路径只有 `status=pass` 且 `all_pass=true` 且 `failures=[]`、`limits=[]`、`uncertainties=[]`；任何降级（字体替换、缺占位符回退、无转换器/几何未测等）为 `partial` 且 `all_pass=false`；阻塞缺陷为 `fail`（或输入失败 `failed`）。

## 固定流程

1. 探测：读页面尺寸、`theme1.xml` 主题字体、版式与占位符；角色按占位符类型与几何打分，名字仅 tie-breaker，依据写入 `template_map.json.roles`。
2. 规划：固定 `--slide-count` 优先；封面→目录→章节/图片/表格/结论，表独立成页。显式列表优先，否则按句切分并保护小数、单位与数字 token（`10.6`/`15.1`/`18.1`/`0.87`/`2.4`/`0.63` 不拆、不丢）；空文档、零 section、无正文在生成前失败（`EMPTY_PAPER`/`NO_SECTION`），不造 `untitled` 页。记录 `template_gaps.missing_layouts` 与 `placeholder_gaps`。
3. 填充：`add_slide(layout)` 继承版式；标题用 major、正文用 minor，写 `a:latin/a:ea/a:cs`；`fit_text` 使用真实 FreeType advance/字体 bbox（缺字体回退模型并显式标记）；标题单行优先并在词边界断行；图片先清除 `insert_picture` 自动 `a:srcRect` 裁剪，再 contain 等比居中；表转原生 DrawingML 并记绑定；写入备注与原生页码域；缺占位符用比例替补框并记 `fill_log.fallbacks`。
4. 体检：查版式名、内容落位、空标题、继承比例、最小字号、溢出、越界、图片比例/裁剪/图号、页码、空占位符、标题正文重叠。
5. 继承与审计：`ooxml_verify` 校验 slide→layout→master→theme 链；占位符/母版版式继承警告与主题字体越界（run 字体不在主题声明中）为 blocking，不再是 diagnostic_only。
6. 导出与几何：`render_diff` 产出 PDF、逐页文本覆盖率/图片数量/标题断行，并用 PyMuPDF 逐页比较实际文本框与图片 bbox 对页面、形状与版式占位符边界，检测越界、重叠、丢词；PDF 复制并复验到 `out_dir/presentation.pdf`。支持 LibreOffice 与 Windows PowerPoint COM；Windows 无 fontconfig 时 `font_availability` 读系统字体注册表；无渲染器写 `unknown`/`partial`，转换器存在但失败为 `fail`。
7. 证据：`adaptation_evidence.json`、`render_diff.json`、`font_audit.json`、`ooxml_chain.json` 全部落盘；`gain_report` 标 `mode=non-agent`，无真实双 Agent 臂时使用增益为 0，脚本基线不当 Agent 臂。
8. 模板矩阵：`python template_matrix.py --repeat 3 --out <outside-dir>/template_matrix_results.json` 覆盖真正 16:9、4:3、缺正文占位符极简与缺字体四类模板；逐页记版式、bbox、图片比例误差、溢出、PDF 页数；缺字体/缺占位符强制 `partial`。单因素消融表见 `innovation.md` 与 `gain_report.json.ablation`，证据哈希绑定包内文件。

## 失败出口与门禁

- 缺输入/非法 contract：`status=failed`，`failures` 含 `bad_input`，`pages=[]` 且按契约补齐字段。
- 空论文/无有效 section：`EMPTY_PAPER`/`NO_SECTION`，不生成成稿。
- 模板缺目标版式（无可用标题版式）：`target_layout_missing`，拒绝在无关版式上造页（无 pptx/pdf）。
- 模板缺目标占位符：`placeholder_missing`（degraded）→ `partial`，记 `limits` 与回退清单。
- 字体缺失或主题字体替换：`font_substitution`（degraded）→ `partial`，`font_audit` 记请求/解析字体与引擎。
- 图表源无效：`invalid_image_source`/`missing_image_source` + 体检 blocking → `fail`。
- 长标题真实溢出：`batch_check` overflow 与 bbox/视觉检查 blocking → `fail`。
- 无转换器：`render_unmeasured`（degraded）→ `partial` + `geometry=unknown`/`limits`；转换器失败：blocking → `fail`。
- 12 页以上多页模板：必须完整清页后重建，`page_count_target_met=true`，PDF 页数与 `pages` 一致。

## 契约与产物检查

`contract_guard.validate(result, contract)` 对所有出口返回 `ok`；失败出口用 `apply_failure_defaults` 填 `pages=[]` 及全部必填字段、正确类型与合法枚举。验收须用外部独立回归（每案例至少 3 次）并保存 stdout/stderr、`result.json`、产物哈希与逐页 PDF 对照；包内 `selftest` 仅作自检，不计为外部验收。
