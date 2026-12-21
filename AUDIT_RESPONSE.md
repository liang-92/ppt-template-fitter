# 本轮改动与证据（v0.11.19，题 B：ppt-template-fitter）

本文件记录 v0.11.19 增量及此前版本实测证据；不写平台得分或预计分。v0.11.19 在 Windows 实机用真实 Microsoft PowerPoint COM 与 LibreOffice 复核时修复两类真实缺陷并补门禁：一是 `placeholder.insert_picture()` 自动写入的 `a:srcRect` 裁剪未清除导致配图被裁掉两侧并横向拉伸，现改为清除裁剪后 contain 等比居中并由 `batch_check` blocking `picture_crop` 拦截；二是 Windows 无 `fc-match` 时字体全被误判缺失、紧邻占位符文本行误归属标题框及无 PDF 文本 reader 时页数不可读，现分别以 Windows 字体注册表解析、outside 最小优先的几何归属、基础 PDF 结构页数回退修复。真实 PowerPoint COM 与 Windows LibreOffice 跑 8 页示例均 `status=pass/failures=[]`，跨引擎 150 dpi 逐页对比 mean SSIM≈0.9538、min≈0.9204，仅陈述实测、不声称逐像素等价。保持 `mode=non-agent`/`usage_gain=0` 与既有门禁不回退。

## v0.11.19 增量摘要

- **Windows 字体解析**：`pptlib.font_availability()` 新增 `HKLM/HKCU ...\Fonts` 注册表与字体目录解析（`engine=windows-font-registry`），精确命中 Arial、Liberation Sans、Microsoft YaHei 等；CJK 回退优先 Microsoft YaHei→DengXian→SimSun→SimHei→Microsoft JhengHei。
- **几何归属与 PDF 页数**：`render_diff.audit_geometry` 对紧邻占位符按 outside 最小优先于面积最小归属文本行，消除 PowerPoint 字体度量下题注首行误归标题框的假越界；新增 `pdf_basic_structure` 基础 PDF 结构页数读取（`structure_only=True`，仅页数），无文本 reader 时报告页数匹配并保持 unknown/partial 而不误判 fail。
- **图片自动裁剪修复**：`pptlib.picture_crop_info()`/`clear_picture_crop()`；`fill_slots` 与 `adapt_deck` 清除自动 `a:srcRect` 后 contain 等比居中；`batch_check.picture_crop` blocking；`adaptation_audit.images` 增 `crop`/`all_crop_free`；负控 7→8 项（含 `picture_crop` 反例）。
- **实机证据**：同一 8 页示例真实 PowerPoint COM 与 LibreOffice 均 `status=pass`、两路 PPTX 字节一致；修复版自检 `ok=true`（6/6 期望、6/6 幂等、8 项边界回归、负控 8/8、`pymupdf_fallback` 正常）；跨引擎 8/8 页页数一致、mean SSIM≈0.9538、min≈0.9204、最低 PSNR≈16.35 dB、图片 bbox IoU≈0.9994；不是逐像素等价，也未做独立第三方人工验收。
- **未验证项**：真实同模型同权限双 Agent A/B 臂仍缺，`mode=non-agent`、`agent_gain_status=non-agent`、`usage_gain=0`；跨引擎不是逐像素等价；未提交平台、未推 GitHub、未填表，旧冻结包/旧证据未改，未触碰 `challenge-aa714625`。

## v0.11.18 增量摘要

- **文档矛盾清零**：`LIMITS.md`、`README.md`、`USAGE.md`、`references/layout_rules.md` 统一改写为“优先 FreeType 真实 advance/bbox；缺精确字体回退 em 模型并在 limits/partial 明示”，删除与真实字体度量实现矛盾的旧陈述。
- **四类模板矩阵**：`template_matrix.py` 覆盖真正 16:9、真正 4:3（10×7.5 in）、缺正文占位符极简模板、缺字体模板；每类 3 次一致运行，逐页记录 slide_index、layout_name、layout_match、element_bbox、图片比例误差、溢出像素/文本、export_verify、页面计数与 PDF 页数；后两类保持 partial 且字段完整。
- **单因素消融与当前证据**：`innovation.md` 与 `gain_report.json.ablation` 列出改动因子、对照结果及包内证据文件 SHA256，不含任何旧外部证据目录路径。
- **未验证项**：真实同模型同权限双 Agent A/B 臂仍缺，`mode=non-agent`、`agent_gain_status=non-agent`、`usage_gain=0`；PowerPoint 逐页视觉等价仍为 not_proven。未提交平台、未推 GitHub、未填表，旧冻结包与旧证据未改，未触碰 `challenge-aa714625`。v0.11.17 在保持 v0.11.10–v0.11.16 既有能力不回退的前提下，完成六项改进：SKILL.md 压至 ≤7500 B（6647 B）并把诊断字段迁到 `references/diagnostics.md`；新增 8 类边界回归各 3 次；字体替换/占位符与主题字体审计升级为 blocking 或 partial；`fit_text` 改用真实系统字体 advance/bbox；`render_diff` 增加逐页文本行/图片可见 bbox 越界、重叠、丢词审计（无法测量记 unknown/partial，不声称 PowerPoint 视觉一致）；`gain_report.json` 标 `mode=non-agent`、`usage_gain=0`。未提交平台、未推 GitHub、未填表，旧冻结包与外部旧证据未改。

## v0.11.17 增量摘要

- **入口瘦身**：`SKILL.md` 6647 B；`references/diagnostics.md` 存放诊断字段、边界期望与排障表。
- **新门禁**：`font_availability`/FreeType 度量；`font_substitution` 强制 partial；`target_layout_missing` blocking 不生成 deck；`placeholder_missing` degraded→partial；无效/缺失图源 blocking；`placeholder_audit`/`theme_font_audit` warning 进入 `audit_failures` 并阻断 `all_pass`；`geometry_audit` 实测越界/丢词 blocking，无渲染器或无法测量 unknown/partial。
- **诚实增益**：`baseline_compare.py` 与根 `gain_report.json` 明确为 non-agent 脚本基线，Agent 使用增益 0；无真实双 Agent 臂原始输出可报。
v0.11.16 相对 v0.11.14 的 P1 修复：不写平台得分或预计分。v0.11.16 在保持 v0.11.10–v0.11.14 既有能力不回退的前提下，修复 `710-B1` 小数切句、`710-B2` 最终 PDF 交付、`710-A1` 空论文静默成功与 `710-CONTRACT-PAGES` 失败边界缺必填 `pages`。完整逐案例回归证据、`fix_report.md` 与冻结哈希由交付侧另行保存，包内只保留可复跑的文本证据；未提交平台、未推 GitHub、未填表，A 题 `challenge-aa714625` 与旧冻结包未动。

## 0.1 v0.11.16 增量（四项 P1；当时未升级诊断门禁，v0.11.17 已升级）

- **小数切句（B1）**：`plan_pages.py` 以 `split_sentences()` 替代原 `SENTENCE_SPLIT` 正则；仅在不位于两个数字之间的标点切句，`10.6/15.1/18.1/0.87/2.4/0.63` 作为完整 token 进入要点。固定页数压缩在常规合并仍超页时，将图片节后的 `关键结果` 文本页移至图片页之前再按 5 条上限合并，调整写入 `slide_count_adjustments`；B p3 实测 5/5 页且包含 `0.63`，p1 6/6、p2 8/8。
- **PDF 交付（B2）**：`run_pipeline.py` 在 `render_diff.run()` 后校验源 PDF 可读，复制到 `out_dir/presentation.pdf` 并用 `wait_for_readable_pdf()` 复验（最多 3 轮复制/复验）；`result.export_pdf` 与 `result.pdf_path` 指向 `out_dir/presentation.pdf`，`pdf_page_count` 报告实测页数，新增 `pdf_delivery` 记录字节、sha256、页数、尝试；输出卫生允许 `presentation.pptx`、`presentation.pdf`、`result.json`，旧 PDF 启动时移入 quarantine。
- **空论文失败（A1）**：`pptlib.empty_paper_reason()` 在 `parse_paper()` 后、`build_plan()` 前检测空文档/零 section/无正文；`run_pipeline.py` 直接写 `status=failed`、failures 含 `EMPTY_PAPER` 或 `NO_SECTION`、`pptx=""`、不生成 `untitled` 封面或 presentation 文件；有固定页数时同时记录 `slide_count_infeasible`。`plan_pages.build_plan()` 保留防御性空计划，不落封面。
- **失败契约（CONTRACT-PAGES）**：`contract_guard.py` 新增 `failure_defaults()`/`apply_failure_defaults()`；`_write_bad_input_result()`、异常出口与空论文出口补齐 `case_id/status/pptx/pages/failures/uncertainties/all_pass/export_pdf/pdf_path/pdf_page_count` 的类型字段并兼容 `status.enum`，默认 `pages=[]`、`pdf_path=""`、`pdf_page_count=0`；只有输入契约显式 `pages.minItems>0` 时用 `produced=false` 的单条失败诊断记录满足容器长度，不伪造任何幻灯片。
- **自测**：`selftest/run_selftest.py` 增加 `sentence_split`、`empty_paper`、`failure_contract` 回归与三交付物卫生断言；正常/压力/边界案例仍不因诊断项降档。

## 0.1 v0.11.14 历史增量（在 v0.11.13 基础上，不新增降档门禁）

- **表格与备注**：`pptlib.parse_paper()` 解析 Markdown pipe table；`plan_pages.py` 为每张表生成独立 `table` 页并为每页生成 `notes`；`probe_template.py` 新增 `table` 角色；`fill_slots.py` 写原生 DrawingML 表格（table/body/fallback 几何、表头与斑马纹、字号阶梯）与 notes slide，并移除未用空内容占位符。示例论文无表格仍保持 8 页；表格边界论文实测 6 页、`table_count=1`、`table_plan_matches=1`、`notes_pages=6`、`status=pass`。
- **适配证据**：新增 `adaptation_audit.py`，写 `work_dir/adaptation_evidence.json`（`schema=ppt-template-fitter/adaptation-evidence-v1`）并同步摘要到 `result.json.adaptation_evidence`；`result.json.pages[]` 新增 `table_count`、`table_cells`、`table_plan_matches`、`notes_present`、`notes_chars`、`pdf_fonts`、`pdf_fonts_not_matching_theme`、`table_binding`、`image_bindings`。示例 8 页实测：slide→layout 17/17、layout→master 17/17、geometry_from_layout=16、run 字体未声明 0、notes 页 8/8、images 绑定 1 页、诊断项均不改变 `status=pass`。
- **主题字体与替换观察**：`render_diff.py` 从 PyMuPDF 页面字体的 basefont 字段读实际字体（过滤 `F1` 类资源名），`ooxml_verify.py` 增加只读 `_table_audit()`/`_notes_audit()`；缺失主题字体边界模板主题被改写为未安装字体，流水线仍 `status=pass`、8 页、PDF 实际字体如实记录为替换/回退观察。
- **真实基线对照**：`baseline_compare.py` 增加三态 `content_map` 与真实 `render_diff` 对照，保留三态 deck/PDF/render_diff 输出路径与 deck sha256；新增内容交付率、版式失配页数、溢出数、渲染匹配率、人工修改页代理（代理定义写在报告与 `references/gap_audit.md`，非人工实测）与耗时。示例三态实测：六项判定 48/48、36/48、30/48；`content_delivery_rate` 1.00、0.9259、0.9259；`render_match_rate` 1.00、0.875、0.875；`manual_fix_pages` 0、8、8；`overflow_count` 均为 0；输出目录只留 `presentation.pptx` 与 `result.json`。
- **边界回归**：`selftest/run_selftest.py` 新增 `boundary_regression`（8 项）：全重命名、重复占位符、空模板、预填 2 页残留清零、缺主题字体、长标题、表格+备注、真实损坏 PDF；6 个正常边界流水线案例全部 `status=pass`、`page_count` 有效，不因诊断项降级。保留 `pdf_fault_regression`（临时不可读重试成功、真实损坏 PDF 如实失败）与 `pymupdf_fallback`、`bad_input`。
- **文档**：新增 `references/gap_audit.md` 五维差距矩阵（代码/字段/实测证据/未闭合差距，不写预计分）；`README.md`、`SUBMISSION.md`、`SKILL.md`、`USAGE.md`、`LIMITS.md`、`RUBRIC.md`、`examples/README.md` 更新到 v0.11.14。

## 1. 公开调研（只学结构，不复制代码/文案）

- 新增 `references/public_research_notes.md`：记录 5 个 GitHub 同题公开仓库/归档的链接、commit SHA 或文件 SHA 与可核验结构事实，以及 python-pptx 占位符继承说明、Microsoft MS-OI29500 占位符约束等 3 个规范来源。
- 平台 leaderboard 页面只返回前端空壳，未读到公开排名或官方分数；仓库自述分数不计入本包证据，也不用于推算分数。

## 2. 历史诊断证据（v0.11.17 起关键项已升级为门禁）

- `ooxml_verify.py` 新增 `placeholder_audit` 与 `theme_font_audit`，只读保存后的 OPC XML。正常示例 8 页实测：slide 占位符 17/17 匹配 layout、17/17 匹配 master，17 个中 16 个几何继承自 layout；主题 run 字体家族 1 个，未声明字体 0 个，warnings 0。两者都不参与 `all_pass`。
- `fill_slots.py` 记录每页标题/正文的请求字号、选用字号、阶梯档数、压缩比；`batch_check.py` 保留逐形状拟合记录；`deviation_report.py` 产出每页 `overflow_compression`；`run_pipeline.py` 写入 `work_dir/overflow_compression.json` 并在 `result.json.pages[].overflow_compression` 附同样记录。自 v0.11.17 起，真实字体的 bbox/advance 拟合与渲染几何越界、丢词检查可 blocking 或强制 partial/unknown；`overflow_compression` 历史记录保留为辅助证据。
- 正常 8 页示例实测：第 1 页标题从请求 36 pt 降到 32 pt（1 档），其余页无压缩；`overflow_estimated_pages=[]`，`fill_model_risk_pages=[5]`，`max_fill_ratio=0.984`。原 `batch_check` 的 blocking 溢出规则未改。

## 3. 输出卫生与坏输入

- `run_pipeline.py` 的 `_quarantine()` 扩展为搬走 `out_dir` 中除 `presentation.pptx` 与 `result.json` 外的所有普通文件到 `work_dir/quarantine/`，不删除并记入 `output_hygiene.quarantined`。自测中预先放入 `old_deck.pptx`、`notes.txt`、`render_diff.json`，运行后 `output_hygiene.files=["presentation.pptx","result.json"]`、`clean=true`、三个旧文件均在 `quarantined`。
- `run_pipeline.py`：缺输入或非法 contract JSON 时返回 2，并写 `status="failed"` 的 `result.json`，包含 `evidence`、`notes` 与 `bad_input` 失败行；不生成伪造成稿。
- 状态枚举复核后恢复 v0.11.10 的 `status="pass"` 语义：题面仅要求 `result.json` 含原 `output_contract` 字段与诚实 status，示例契约中 `status` 仅约束为 `string`，没有 `ok` 枚举要求；`partial`/`fail`/`failed` 判定与 `all_pass` 语义不变。

## 4. 依赖与自测

- `requirements.txt` 注明 `PyMuPDF` 为可选加速依赖，缺失时走 `pdftotext`/平台工具或 `unknown`，不得 `failed`。
- `selftest/run_selftest.py` 在原有 6 个主案例外新增两项附加断言：
  - `pymupdf_fallback`：临时令 `pymupdf_module()` 返回 None，主流程仍产出 8 页；实测 `status=pass`、`text_reader=pdftotext`、`page_count_source=pdf text blocks`、`failures=0`、`pymupdf_probe=null`。
  - `bad_input`：缺模板与非法 contract JSON 两个子例均 `rc=2`、`result_written=true`、`status=failed`、`has_evidence=true`、`has_notes=true`。
- 自测报告不写 `generated_at` 与 `elapsed_sec`，`workdir` 固定为相对路径 `selftest/_tmp/selftest_run`，重复生成字节一致，且不含绝对路径、用户名、令牌或墙钟时间字段。
- 新增 `diagnostic_audits` 与 `package_unchanged_after_selftest` 断言；干净副本自测实测 6 主案例、期望 6/6、幂等 6/6、负控 7/7、`ok=true`、`package_files=44`。

## 5. 回归命令与实测输出

干净副本（包外生成模板与运行目录）：

```
python examples/build_example_template.py --out-dir <outside-dir>
copy examples\paper_example.md <outside-dir>\paper_example.md
python run_pipeline.py <outside-dir>\template_example.pptx <outside-dir>\paper_example.md <outside-dir>\out --case-id demo
```

实测输出：

```
status=pass pages=8 failures=0 uncertainties=0 converter=libreoffice
```

`out_dir` 文件集合为 `presentation.pptx`、`result.json`；`page_count=8`、`page_count_source=pymupdf document.page_count`、`pptx_slide_count=8`、`page_count_match=true`、`all_pass=true`、`failures=[]`、`uncertainties=[]`。

A/B（同一模板与论文，v0.11.10 与 v0.11.13 各跑一次，均跳过基线）：

- 两版本页数均为 8，`content_delivery_rate=1.0`，`render.visual_check=true`，`render.png_pages=8`，失败与不确定均为 0。
- 两个版本的 `presentation.pptx` 字节 SHA256 相同（`d6c375f928e1f1cb49de9aef487f0bc64b6ef4b47ae15423bae1f184dfe9b0bc`），`deck_fingerprint` 相同（`464a49395b88c6c4fdef4298c1fa3c903580a5adc74508965dcace295341f5c4`）；本轮未减少主产物页数或内容。

自测：

```
python selftest/run_selftest.py --out <outside-dir>\selftest_report_recheck.json
```

实测摘要：`cases=6`、`expectations_met=6`、`idempotent_cases=6`、`negative_control.ok=true`（7/7）、`diagnostic_audits.ok=true`、`pymupdf_fallback.ok=true`、`bad_input.ok=true`、`package_unchanged_after_example=true`、`package_unchanged_after_selftest=true`、`ok=true`。

## 6. PDF 导出可读性校验与故障回归（v0.11.13）

- `render_diff.py` 的 `inspect_pdf()` 在测量前校验导出 PDF 存在、非空、可打开、页数可读；`wait_for_readable_pdf()` 对临时不可读按 8 次×0.5 秒轮询重试。LibreOffice、平台 renderer 与 PowerPoint COM 都先通过该校验才返回路径；LibreOffice 返回码 0 但重试后仍不可读时归为 `PDFExportFailure`，主流程标 `failed`。
- `compare_with_retry()` 在每次测量前再次校验 PDF，并把 `unmeasured` 与测量异常作为临时读取失败重试；全部失败返回 `status="failed"`、`ok=false`、`pdf_page_count=null`、`measurement_attempts` 与 `measurement_retries`。缺少 PyMuPDF/pdftotext 的纯环境限制仍为 `unknown`，不误判 `failed`。
- `run_pipeline.py` 遇到 `render.status=="failed"` 时追加 blocking 失败 `render_unmeasured`，使结果如实为 `status="fail"`、`all_pass=false`，而不是 `partial`；`result.render` 记录校验/测量重试次数。
- 自测新增 `pdf_fault_regression`：临时不可读校验在第 3 次探测恢复（`readable_sequence=[false,false,true]`、`page_count=8`）；首轮测量失败后第 2 次成功（`measurement_attempts=2`、`pdf_page_count=8`、`read_calls=2`）；真实损坏 PDF 3 次重试后 `status="failed"`、`pdf_page_count=null`；损坏 PDF 完整流水线得到 `status="fail"`、唯一失败项 `render_unmeasured`、`page_count=null`。