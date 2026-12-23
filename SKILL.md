---
name: ppt-template-fitter
description: 把论文（Markdown/纯文本/PDF/DOCX）填进 PPT 模板或改编 deck；支持 --case 与输入自动发现，探测版式/占位符/主题字体，规划页数，保留数字/表格/图片，逐页体检并交付 pptx、pdf 与 result.json。
---

# 学术 PPT 模板与格式适配（v0.11.23）

输入为模板 `.pptx` + 论文（Markdown/纯文本/PDF/DOCX）或 `--adapt` deck；`--case` 可读取模板/论文/契约/页数并自动发现输入。交付物质量与环境验证完成度分开报告：有效成稿保持 `pass`，限制与完整回退写入 `warnings`/`degradations`/`verification_limited`；真实缺陷才判 `fail`/`failed`。

## 入口与输入

依赖见 `requirements.txt`（`python-pptx==1.0.2`；`PyMuPDF==2.2` 可选，缺失时 PDF 文本按顺序回退到 `pdftotext`、环境清单工具或 `pypdf`，几何 `unknown` 记 `verification_limited`，不降级成稿）。包根执行：

```bash
python run_pipeline.py <template.pptx> <paper> [out_dir] \
  [--case case.json] [--out-dir DIR] [--case-id ID] [--contract contract.json] \
  [--slide-count N] [--adapt <source.pptx>] \
  [--converter auto|libreoffice|powerpoint-com|none] [--skip-baseline]
```

`out_dir` 依次取 `--out-dir`、位置参数、case `out_dir`、`PPT_FITTER_OUT_DIR`/`OUT_DIR`，默认 `/app/output`。位置参数兼容且与 `--case` 混用时显式优先。case 支持 `template/template_path/template_pptx`、`paper/paper_path/paper_pdf/paper_md/material`、`contract/output_contract`、`deck.max_pages/target_pages/slide_count`、`case_id`；相对路径按 case 目录解析，缺路径时递归找唯一候选并按 `template/paper/slide/deck` 名称优先，否则结构化 `bad_input` 列候选。未给模板/论文时探测 `/input/input/case.json` 与 `/input/case.json`。

Markdown/纯文本保持原语法：`#` 题目、`##` 章节、`-` 要点、pipe table 原生表格、`![](path)` 图片与 `**图/表 N.**` 题注；小数与数字 token 不拆不丢。PDF 依次用 PyMuPDF/fitz、`pdftotext -layout`、环境清单工具或 `pypdf` 抽取并推断标题；无文本层返回 `NO_TEXT_LAYER`（`bad_input`，rc=2）；题注只记文本锚点与 `source_has_figures_unavailable` 页码，不强行提图、不触发 `missing_image_source`。DOCX 读 zip 的 `word/document.xml`；`word/media` 仅在数量与图题一一对应时抽到 `work/assets`，否则记 limits 不造错图。抽取元数据缓存 `work/paper_source.json`，warnings 不降状态。

分步入口：`probe_template.py` → `plan_pages.py` → `fill_slots.py` → `batch_check.py` → `deviation_report.py` → `ooxml_verify.py` → `content_map.py` → `render_diff.py` → `baseline_compare.py`。字段与排障见 `USAGE.md` 与 `references/`。

## 输出与状态

输出目录只允许 `presentation.pptx`、`presentation.pdf` 与 `result.json`，其余移入 `work/quarantine/`；中间件在同级 `work/`。`result.json` 必填 `case_id`、`status`、`all_pass`、`pptx`、`pages`、`failures`、`warnings`、`degradations`、`limits`、`uncertainties`、`verification_limited`、`pdf_path`、`export_pdf`、`pdf_page_count`、`export_verified`、`pdf_status`、`page_count`、`pptx_slide_count`、`output_hygiene` 等字段（见 `references/diagnostics.md`）。`export_pdf`/`pdf_path` 指向 `presentation.pdf` 时须可读且页数复验；未生成时为空、`pdf_page_count=0`、`pdf_status=not_generated`、`export_verified=false`。有 contract 时按 `contract_guard` 补齐并校验；缺输入/非法 contract 写 `failed` 并返回 2。

状态语义：`presentation.pptx` 已生成且可由 python-pptx 打开、页数符合目标、slide→layout→master→theme 链与占位符继承有效、无 blocking 内容缺失/实际溢出/越界/缺图或拉伸、标题正文落位正确、输出卫生通过时，`status=pass`、`all_pass=true`、`failures=[]`。字体缺失/替换、缺 PyMuPDF、无转换器或 `render=unknown`、模板缺占位符后回退框完整填充、`fill_log.fallbacks` 非空、PDF/DOCX 抽取 warning，均写入 `warnings`/`degradations`/`uncertainties`/`limits`/`verification_limited`，不改 `partial` 或 blocking。只有成稿不存在或损坏、实际内容缺失、实际溢出/越界、主题结构链破坏、图片无效不可交付才为 `fail`/`failed`。

## 固定流程

1. 探测页面尺寸、主题字体、版式/占位符；角色按占位符类型与几何打分，名字仅 tie-breaker。
2. `--slide-count` 优先（缺省取 case deck 页数）；封面→目录→章节/图片/表格/结论，表独立成页；空论文/零 section/无正文在计划前失败（`EMPTY_PAPER`/`NO_SECTION`），不造 `untitled` 页；记录 `template_gaps`。
3. `add_slide(layout)` 继承版式；标题/正文写主题 major/minor 三族字体；`fit_text` 优先 FreeType 真实度量，缺字体回退 em 并记 `degradations`；标题按词边界断行；图片清除自动裁剪后 contain 等比居中；表转原生 DrawingML；写备注与原生页码域；缺占位符用回退框完整填充并记 `fallbacks`/`placeholder_missing`；正文回退框按目标页标题实际 bbox 下方安全间距、左右安全边与页脚/画布边界避让（含版心居中标题），封面缺副标题保留作者回退框。
4. 体检版式名、落位、空标题、字号、溢出、越界、图片比例/裁剪/图号、页码、空占位符、重叠；落位/溢出/越界/图片/重叠 blocking，其余 warning。`ooxml_verify` 校验结构链，破损 blocking；占位符/母版与主题字体审计 warning 非阻断。
5. `render_diff` 导出 PDF 并做逐页字符覆盖/图片数/标题断行与 PyMuPDF bbox；支持 LibreOffice/Windows COM 与 Windows 字体注册表；无渲染器/缺 PyMuPDF 写 `unknown` 与 `verification_limited`，有效 pptx 仍 `pass`；转换器失败 blocking。
6. 落盘 `adaptation_evidence.json`、`render_diff.json`、`font_audit.json`、`ooxml_chain.json`；`gain_report` 标 `mode=non-agent`、`usage_gain=0`，脚本基线不声称 Agent 增益。
7. `template_matrix.py --repeat 3` 覆盖 16:9、4:3、缺正文占位符极简与缺字体模板，逐页记版式/bbox/图片比例/溢出/PDF 页数；四类有效成稿均 `pass`，回退记 degradation/warning。消融表见 `innovation.md` 与 `gain_report.json.ablation`。

## 门禁与验收

- 缺输入/坏 contract/歧义或缺失 case 输入：`failed`，`bad_input`，`pages=[]`；PDF 无文本层：`NO_TEXT_LAYER`（rc=2）；空论文：`EMPTY_PAPER`/`NO_SECTION`，不造封面。
- 缺标题版式：`target_layout_missing`，拒绝造页。缺占位符完整回退记 `placeholder_missing`，PDF 图注/无法映射 DOCX 媒体记 `source_has_figures_unavailable`/`DOCX_MEDIA_UNMAPPED` warning/limits，仍 `pass`。
- 字体替换记 `font_substitution`；无转换器记 `render_unmeasured` + `verification_limited`，均仍 `pass`；转换器失败/真实溢出/越界/重叠/缺图/损坏成稿/母版链破坏/页数不符/输出不卫生 blocking → `fail`/`failed`。
- PDF 页数须与 `pages` 一致且 `page_count_target_met=true`；多页模板完整清页重建。

`contract_guard.validate` 接受受限 `pass`，warnings/degradations 非 blocking，拒绝非 blocking 条目混入 `failures`；失败出口自动补齐字段。验收须从冻结 zip 解压到只读临时副本独立复跑并保存日志、`result.json`、哈希与 PDF 对照，确认包树无新增缓存或改动；包内 `selftest` 仅作本机自检，不等于 PowerPoint 逐页视觉等价证明。