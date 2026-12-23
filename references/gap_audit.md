# 五维本地差距审计（v0.11.23，本地口径）

本文件是本地自审，只记录本包可复跑的本机证据。权重沿用 `RUBRIC.md` 的本地规划口径（实际效果 40、使用增益 25、创新 15、可靠 10、生态 10）。

## 1. 逐项差距与代码落点

| 维度 | 上一版主要缺口 | 本轮补齐 | 代码/字段 | 实测证据（示例论文 + 示例模板） |
| --- | --- | --- | --- | --- |
| 实际效果 40 | 只有文字/图片交付；没有把表格和备注纳入计划、填充与核对；审计证据分散 | 论文 Markdown 表格解析为独立 table 页，填充原生表格并保留表题/来源行；每页生成并写入演讲者备注；导出 PDF 和 OOXML 双向核对 | `pptlib.parse_paper()` 的 `tables`；`plan_pages._notes_for()`/`build_plan()`；`probe_template.ROLE_RULES` 的 `table`；`fill_slots._table_box()`/`add_table()`/`write_notes()`；`content_map.page_text()`/`table_shapes()`；`render_diff._pdf_page_fonts()`；`ooxml_verify._table_audit()`/`_notes_audit()` | 主示例 8 页 `status=pass`、`page_count=8`；表格边界样例 6 页 `table_count=1`、`table_plan_matches=1`、`notes_pages=6`、`content_delivery_rate=1.0`；示例 `content_delivery_rate=1.0`；三态同页计划六项判定 48/48、36/48、30/48 |
| 使用增益 25 | 审计项只有总数，缺少一页一份的合并证据；基线对照缺少内容交付率、渲染匹配和人工修改页代理 | 新增 `adaptation_evidence.json` 汇总每页占位符、表格、备注、图片绑定、PDF 字体、偏差与渲染；基线对照在同一输入、同一计划下真实产出并由 `render_diff` 复核 | `adaptation_audit.py`；`baseline_compare._enrich_state()`/`run(render=True)`；`run_pipeline.py` 的 `adaptation_evidence` 与每页新字段 | 示例三态对照（stock / 仅套模板 / 本包）：`layout_match_rate` 0.00 / 0.75 / 1.00；`render_match_rate` 0.875 / 0.875 / 1.00；`manual_fix_pages` 8 / 8 / 0；耗时以包根 `gain_report.json` 同机同次实测为准（机器相关，不是加速承诺） |
| 创新 15 | 继承链与占位符审计已有，但没有表格/备注原生对象和 PDF 字体替换观测 | 真实 `add_slide(layout)` 继承继续保留；原生 DrawingML 表格按 table/body/fallback 几何放置；原生 notes slide；只读 OOXML 表格/备注审计；PDF 字体与主题声明对比 | `fill_slots.py`；`ooxml_verify._placeholder_audit()`/`_table_audit()`/`_notes_audit()`；`adaptation_audit.py` 的 `placeholder_master`/`tables`/`notes`/`theme_fonts` | 示例：slide→layout 匹配 17/17、layout→master 匹配 17/17、geometry_from_layout=16；`theme_font_audit.warnings_count=0`；示例模板经 `build_example_template.py` 改写为主题精确安装字体；v0.11.22 主题字体/占位符审计 warning 为 advisory，字体替换写 `font_substitution` degradation |
| 可靠 10 | PDF 临时不可读已修复；边界模板/缺字体/长标题/预填页未在同一自测中覆盖 | 保留 PDF 存在/可打开/页数可读校验与 `compare_with_retry()`；新增环境与状态回归、8 类边界回归与正文回退几何回归；无转换器/缺 PyMuPDF 以 `verification_limited` 诚实标记且有效成稿仍 `pass`；真实缺陷仍 blocking | `render_diff.inspect_pdf()`/`wait_for_readable_pdf()`/`compare_with_retry()`；`run_pipeline.py` 状态语义；`contract_guard.py`；`fill_slots.fallback_body_box()`；`selftest/run_selftest.py` 的 `converter_unavailable`/`status_negative_regression`/`boundary_regression`/`pdf_fault_regression`/`fallback_geometry_regression` | 包内 selftest 仅作本机自测；6 主案例 + 环境/状态/负例断言 + 8 项边界回归（全重命名、重复占位符、空模板、预填页、缺字体、长标题、表格+备注、损坏 PDF）+ 正文回退几何 4/4（版心居中标题 5 页 pass、标题置顶 5 页 pass、人为重叠/越界负例仍 blocking、正常正文占位符几何不变）；损坏 pptx、母版链破坏、真实溢出、缺图均 `fail`/`failed`；真实损坏 PDF 仍 `status=fail`、`render_unmeasured` |
| 生态 10 | 新增脚本后需要保持纯文本、文件数与合规；证据分散不便复查 | `references/gap_audit.md` 与包根报告形成固定入口；`README.md`/`SUBMISSION.md`/`SKILL.md`/`USAGE.md`/`LIMITS.md` 更新到 v0.11.23，补充 PDF/DOCX/`--case` 输入分派、正文回退几何、状态语义分离、单因素消融与模板矩阵；包内仍无二进制 | `compliance_check.py`；`compliance_report.json`；`innovation.md`；`selftest/selftest_report.json`；`gain_report.json` | 纯文本文件数、总字节、最大文件、zip 哈希以冻结验收记录为准；`compliance_report.json.ok=true`；包内示例不新增 `.pptx`/`.png` |

## 2. 模板适配证据对应表

| 证据项 | 落盘文件/字段 | 是否参与状态判定 |
| --- | --- | --- |
| 模板尺寸、母版、版式数量 | `template_map.json`；`adaptation_evidence.json.summary.template` | 否 |
| 占位符 → 版式 → 母版继承链、几何是否来自版式、重复 idx 告警 | `ooxml_chain.json.placeholder_audit`；`adaptation_evidence.json.summary.placeholder_master` | 结构链破损 blocking；遍历 warning 为非阻断 advisory，记入 `degradations`/`warnings`；缺版式 blocking；缺占位符完整回退记 `placeholder_missing` degradation，有效成稿仍 `pass` |
| 主题三族字体声明、run 字体是否落在主题内、PDF 实际字体与替换观察 | `ooxml_chain.json.theme_font_audit`；`adaptation_evidence.json.summary.theme_fonts`；`font_audit.json`；`render_diff.json.pages[].pdf_fonts` | 主题字体 warning 与请求字体缺失/替换为非阻断 degradation；结构链破坏仍 blocking |
| 逐页偏差（字号、溢出压缩、几何、继承） | `page_deviations.json`；`result.json.pages[].deviation_path`；`adaptation_evidence.json.pages[].page_deviation` | 部分：实测渲染几何/丢词、实际溢出 blocking；`overflow_compression` 仍为辅助证据 |
| 表格计划匹配、单元格、位置、绑定 | `plan_pages` 的 `table`；`fill_log.json`；`ooxml_chain.json.table_audit`；`adaptation_evidence.json.summary.tables` | 否，仅诊断；表格内容缺失仍由 `content_map` 的原 blocking 规则负责 |
| 备注页文本与页数 | `ooxml_chain.json.notes_audit`；`adaptation_evidence.json.summary.notes` | 否，仅诊断 |
| 图片 sha256、盒子、页面内判定 | `fill_log.json`；`adaptation_evidence.json.summary.images`；`result.json.pages[].image_bindings` | 否，仅诊断；图片缺失/裁剪/比例失真仍由 `batch_check` blocking 负责 |
| 导出后 PPTX/PDF 页数与视觉核对、逐页文本框/图片 bbox | `render_diff.json`；`render/render_checklist.json`；`geometry_audit`；`adaptation_evidence.json.summary.render_visual` | 是：实测越界/重叠/丢词 blocking；无渲染器/无 PyMuPDF 记 `verification_limited` 且有效成稿仍 `pass`；不证明 PowerPoint 视觉一致 |
| 输出目录卫生 | `result.json.output_hygiene`（只留 `presentation.pptx`、`presentation.pdf`（生成时）、`result.json`） | 是；旧稿/旧 PDF 隔离，不干净即 blocking |

## 3. 基线对照定义与边界

`baseline_compare.py` 对同一模板、同一论文、同一 `page_plan.json` 生成三份真实 deck：`baseline_stock`（默认模板+纯文本框）、`baseline_template`（只套模板的简明实现）、`skill`（本包流水线）。三份都写实际文件到工作目录并保留各自渲染结果，指标来源如下：

- `content_delivery_rate`：`content_map.py` 对计划页的标题/要点/图内容核对结果。
- `layout_mismatch_pages`、`overflow_count`：同一 `batch_check.py` 口径。
- `render_match_rate` / `render_pages_checked`：对三份 deck 的真实导出与 `render_diff.compare()` 结果。
- `manual_fix_pages`：可量化代理值——计划页的六项检查任一失败、内容项缺失，或 PDF 渲染页未匹配，即计为“需要人工修一页”。它不是人工实测，不替代真实用户计时。
- `wall_clock_sec`：构造、审计、内容映射和渲染的墙钟耗时；仅比较同一台机器同一次运行的三组实测，跨机器不可直接横比，也不保证每次复跑数值相同。

## 4. 尚未闭合的差距

1. 只支持“一个模板 + 一篇论文（Markdown/纯文本/PDF/DOCX）”，不做多模板合并、母版级视觉重设计、动画和图表数据绑定；PDF/DOCX 标题与图题推断依赖启发式规则，复杂排版需人工复核，PDF 不强行提图。
2. 备注由论文原文自动生成，保证可讲解且可追溯，不做语义润色；表格只做原生表格与基础斑马纹/表头样式，不替代人工信息图设计。
3. 字体解析依赖本机 fontconfig/FreeType：有精确字体时用真实 advance/bbox，缺字体时回退 em 模型并显式记录 degradation；不能证明其他机器字形度量完全一致。
4. 视觉核对基于 LibreOffice/PyMuPDF 的文本行与图片可见 bbox、覆盖、图片数和标题断行，能检测越界/重叠/丢词，但不是像素级对齐评价，且明确 `powerpoint_visual_equivalence=not_proven`，不能替代真实 PowerPoint 目视验收。
5. 端到端双路径增益未在本轮本地复测范围内：`gain_report.json` 保持 `mode=non-agent`、`agent_gain_status=non-agent`/`unverified`、`usage_gain=0` 的非 Agent 脚本基线口径，不声称 Agent 增益。
6. 外部公开项目只作为通用结构观察（见 `references/public_research_notes.md`），不引用外部代码、链接、名称或评价，不以外部自述作为本包结论。