# 版本记录

## v0.11.19 — 2026-12-20 — Windows 实机 PowerPoint/字体修复与图片自动裁剪修复

- **图片裁剪（真实视觉缺陷）**：`placeholder.insert_picture()` 会为填满占位符写入 `a:srcRect` 自动裁剪；v0.11.18 把图片 contain 缩到 6×2.4 in 却未清裁剪，导致第 5 页示例图两侧被裁掉并横向拉伸。`pptlib.clear_picture_crop()`/`picture_crop_info()` 清除并记录裁剪；`fill_slots` 与 `adapt_deck` 改为先清裁剪、按 contain 等比并居中；`batch_check` 新增 blocking `picture_crop`，`adaptation_audit` 增 `crop`/`all_crop_free`，负控扩至 8 项。
- **Windows 字体**：`pptlib.font_availability()` 在无 `fc-match` 时解析 `HKLM/HKCU Microsoft\Windows NT\CurrentVersion\Fonts` 与字体目录，返回 `engine=windows-font-registry`，支持别名精确匹配；CJK 回退优先 Microsoft YaHei/DengXian/SimSun/SimHei/JhengHei。
- **渲染几何归属**：`render_diff.audit_geometry` 对紧邻占位符优先按 outside 最小、再按面积最小归属文本行，消除 PowerPoint 字体度量下题注首行误归标题框造成的假越界；无 PyMuPDF/`pdftotext` 时增加基础 PDF 结构页数读取（`reader=pdf-structure-basic`、`structure_only=True`，只报页数，不冒充文本几何测量），对应环境保持 `partial/unknown`。
- **实机验证**：Windows 真实 Microsoft PowerPoint COM 与 LibreOffice 各跑 8 页示例均 `status=pass/failures=[]`；两路生成的 PPTX 字节一致；修复版自检 `ok=true`（6/6 期望、6/6 幂等、8 项边界回归、负控 8/8、`pymupdf_fallback` 正常）。同机双引擎 150 dpi 对比：mean SSIM≈0.9538、min≈0.9204、最低 PSNR≈16.35 dB，证明高度相似而非逐像素等价。
- 未提交平台/未推 GitHub；未修改旧冻结包、旧报告、旧证据与评分器；`challenge-aa714625` 未触碰。

## v0.11.18 — 2026-12-19 — 消除字体度量文档矛盾、四类模板矩阵与单因素消融

- 文档：`LIMITS.md` 第二节改写为“优先 `fc-match` + FreeType 真实 advance/bbox；本机缺精确字体时回退 em 模型并在 limits/partial 明示”；同步清理 `README.md`、`USAGE.md`、`references/layout_rules.md` 中与现行真实字体度量/门禁实现不符的旧措辞，不改代码行为。
- 新增 `template_matrix.py` 与冻结结果 `template_matrix_results.json`：覆盖真正 16:9 正常模板、真正 4:3 目标模板、缺正文占位符极简模板、缺字体模板；每类 3 次一致运行，逐页记录 `slide_index`、`layout_name`、`layout_match`、`element_bbox`、图片比例误差、溢出像素/文本、`export_verify`、页面计数与 PDF 页数；缺字体/缺占位符维持 `partial` 且 limits 非空。
- `innovation.md` 与 `gain_report.json.ablation` 增加单因素消融表，证据 SHA256 绑定包内 `template_matrix_results.json` / `selftest/selftest_report.json` 等文件；新证据索引只指向当前包内/当前证据目录，不含旧外部证据路径；`gain_report` 保持 `mode=non-agent`、`agent_gain_status=non-agent`、`usage_gain=0`。
- 保持 FreeType 字体度量、母版/版式/占位符 inherit 17/17、主题字体门禁、`presentation.pdf` 实际交付与 `export_pdf` 指向、空论文 `failed/EMPTY_PAPER`、缺字体 `partial` 与 6/8/5 页主案例不回退；包内文件 47→49（≤50），SKILL.md ≤7500 B。
- 未提交平台、未推 GitHub、未填表，未修改旧冻结包/评分器/旧证据，未触碰 `challenge-aa714625`。

## v0.11.17 — 2026-12-19 — 门禁升级、真实字体与渲染几何审计、SKILL 瘦身

- `SKILL.md` 压至 ≤7500 B，主命令/输入输出契约/失败出口保留在入口；诊断字段、边界断言与排障表迁至 `references/diagnostics.md`。
- `pptlib.py`/`fit_text.py`/`fill_slots.py`/`adapt_deck.py`/`batch_check.py`：新增系统字体解析（`fc-match`）与 FreeType advance/bbox 度量；请求字体精确缺失时记 `font_substitution` 并强制 partial，不再以理想 em 模型静默通过。
- `ooxml_verify.py`/`adaptation_audit.py`/`run_pipeline.py`：占位符/母版/版式继承审计与主题字体越界 warning 升级为 blocking；缺失目标版式阻断生成，缺失目标占位符 degraded→partial，无效图源/缺图 blocking。
- `render_diff.py`/`run_pipeline.py`：逐页实际文本行与图片可见 bbox 对页面、形状/占位符边界检查，检测越界、重叠与丢词；无渲染器或无 PyMuPDF 记 unknown/partial，转换器失败记 failed/fail；明确 `powerpoint_visual_equivalence=not_proven`。
- `baseline_compare.py`/`gain_report.json`：`mode=non-agent`、`usage_gain=0`，脚本基线不当作真实 Agent 臂。
- 新增 `references/diagnostics.md` 与更新公开项目结构对照记录；不提交平台、不推 GitHub、不填表，旧冻结包未动。

## v0.11.16 — 2026-12-18 — 补齐真实 PDF 字段与失败枚举兼容

- `run_pipeline.py`：在结果骨架、成功交付、空论文失败、坏输入失败与异常出口统一写入真实 `pdf_path` 与 `pdf_page_count`；成功时 `pdf_path=/app/output/presentation.pdf`（即 `out_dir/presentation.pdf`），页数来自交付后可读 PDF 的实际测量，并与 `export_pdf`/`page_count`/`pdf_delivery` 保持一致；无 PDF 时为空字符串与 0。所有运行结束自动读取 `--contract` 或论文同目录 `contract.json` 并做契约校验。
- `contract_guard.py`：`failure_defaults()`/`apply_failure_defaults()` 增补 `pdf_path`、`pdf_page_count` 类型字段，并按契约 `status.enum` 选择合法失败标签；`validate()` 新增 enum 校验与 `enum_violations` 报告。
- `selftest/run_selftest.py`：主案例断言 `pdf_path` 指向最终交付 PDF 且 `pdf_page_count==page_count`；空论文与坏输入断言 `pdf_path=""`/`pdf_page_count=0`；失败契约探针覆盖新增字段和 enum 拒绝；切句断言加入 `12.4/18.7/6.3`。
- 保持四项最终复核 P1 修复（小数切句、PDF 交付、空论文失败、失败契约）与 v0.11.10/v0.11.13/v0.11.14 不回退；仅改 B 包，未提交平台、未推 GitHub、未填表，A 题与旧冻结包未动。

## v0.11.15 — 2026-12-18 — 修复四项最终复核 P1（小数切句、PDF 交付、空论文失败、失败契约）

- `plan_pages.py`：用 `split_sentences()` 逐字符切句，数字之间的 `.` 不切；`10.6/15.1/18.1/0.87/2.4/0.63` 保持完整数字 token。目标页数压缩时，如仍超页，将图片节后的 `关键结果` 要点页移到图片页前再按每页 5 条上限合并（调整记入 `slide_count_adjustments`），B p3 固定 5 页且不丢 `0.63`。
- `run_pipeline.py`：渲染并复验可读后，将最终 PDF 复制到 `out_dir/presentation.pdf`（3 次复制/复验重试），`result.export_pdf` 指向该路径，`pdf_delivery` 记录字节、sha256、页数与尝试。输出卫生允许且仅允许 `presentation.pptx`、`presentation.pdf`、`result.json`；旧 PDF 启动时隔离。
- `pptlib.py`/`plan_pages.py`/`run_pipeline.py`：在 `parse_paper()` 后、`build_plan()` 前检测无标题/零 section/无正文；空论文写 `status=failed`、`failures` 含 `EMPTY_PAPER`/`NO_SECTION`、不生成 `untitled` 封面或 deck。输入契约显式 `pages.minItems>0` 时仅填 `produced=false` 的诊断项满足数组长度，仍无幻灯片。
- `contract_guard.py`/`run_pipeline.py`：新增 `failure_defaults()`/`apply_failure_defaults()` 失败骨架；缺输入等失败出口补齐 `case_id`、`status`、`pptx`、`pages=[]`、`failures`、`uncertainties`、`all_pass`、`export_pdf` 类型字段，不伪造成稿。`selftest/run_selftest.py` 增设切句、空论文失败与失败契约回归，并同步三交付物卫生断言。
- 仅改 B 包；未提交平台、未推 GitHub、未填表；A 题 `challenge-aa714625` 与旧冻结包未动。

## v0.11.14 — 2026-12-17 — 五维差距审计、表格与备注、模板适配证据与真实基线对照

- 表格与备注：`pptlib.parse_paper()` 解析 Markdown pipe table（表题、表头、数据行、来源行）；`plan_pages.py` 为每张表生成独立 table 页并为每页生成讲解备注；`probe_template.py` 新增 `table` 角色规则；`fill_slots.py` 用原生 DrawingML 表格（按 table/body/fallback 几何、字号阶梯、表头与斑马纹）落位，写入 notes slide 并清理未用空内容占位符。
- 证据链：新增 `adaptation_audit.py`，把模板/母版/版式、占位符继承链、主题字体与 PDF 实际字体、表格计划匹配与单元格、备注、图片 sha256 绑定、逐页偏差、渲染视觉与输出卫生合并到 `work_dir/adaptation_evidence.json`，摘要同步到 `result.json.adaptation_evidence`；`content_map.py`、`render_diff.py`、`ooxml_verify.py`、`run_pipeline.py` 增加表格/备注/PDF 字体与每页证据字段。全部新增检查为 `diagnostic_only` 或 warnings，不参与 `all_pass`/`status` 判定，正常案例保持 `status=pass`。
- 真实基线对照：`baseline_compare.py` 对 stock/template/skill 三态真实产出 deck、PDF 与 render_diff，新增内容交付率、版式失配页数、溢出数、渲染匹配率、人工修改页代理（明确为可量化代理，非人工实测）与耗时；报告保留三态输出相对路径与 deck sha256，并支持 `--skip-render` 仅用于无转换器环境。
- 边界回归：`selftest/run_selftest.py` 新增 `boundary_regression`，覆盖全重命名、重复占位符、空模板、预填页、缺主题字体、长标题、表格+备注和真实损坏 PDF；6 个正常边界流水线案例均需 `status=pass` 且页数有效，诊断项不降档。
- 文档：新增 `references/gap_audit.md`（五维差距矩阵、代码/字段映射、实测证据与未闭合差距，不写预计分）；版本与说明同步到 v0.11.14；保留 v0.11.13 的 PDF 校验/重试与 v0.11.10 的 `pass` 语义。未提交平台、未推 GitHub、未填表；A 题 `challenge-aa714625` 未动未纳入，旧冻结包未动。

## v0.11.13 — 2026-12-17 — PDF 导出可读性校验、读取重试与故障回归

- `render_diff.py` 新增 `inspect_pdf()` 与 `wait_for_readable_pdf()`：导出后先校验 PDF 文件存在、非空、可打开且页数可读，任一不满足即按 `PDF_READ_ATTEMPTS=8`、`PDF_READ_DELAY=0.5` 秒轮询重试；LibreOffice / 平台 renderer / PowerPoint COM 均在接受返回前执行该校验。LibreOffice 返回码为 0 但重试后仍不可读时抛 `PDFExportFailure`，由主流程如实记为 `failed`。
- `render_diff.py` 新增 `compare_with_retry()`：每次测量前再次校验 PDF；`unmeasured` 或测量异常明确记为临时读取失败并重试（默认 8 次、间隔 0.5 秒），全部失败后返回 `status="failed"`、`ok=false`、`pdf_page_count=null` 并带 `measurement_attempts`/`measurement_retries`；无读取器依赖仍保留 `unknown`（环境限制，不误判 `failed`）。PDF 读取失败时跳过 PNG 清单并以失败结论落盘。
- `run_pipeline.py`：`render.status=="failed"` 时追加 blocking 失败 `render_unmeasured`，最终 `status="fail"`、`all_pass=false`；`result.render` 记录 `pdf_validation_attempts`、`measurement_attempts` 与 `measurement_retries` 供复核。一次临时 PDF 不可读不再让正常案例变成 `partial` + `page_count=null`。
- `selftest/run_selftest.py` 新增 `pdf_fault_regression` 故障回归：连续两次模拟校验不可读后第 3 次成功，验证 PDF 校验重试；模拟首轮测量读取失败后第 2 次成功，验证 `measurement_attempts=2` 且 `page_count=8`；真实损坏 PDF 经 3 次重试仍失败（`status="failed"`、`page_count=null`）；损坏 PDF 经完整流水线得到 `status="fail"`、唯一失败项 `render_unmeasured`。摘要纳入总 `ok`。
- 同步 `README.md`、`SUBMISSION.md`、`SKILL.md`、`examples/README.md`、`AUDIT_RESPONSE.md` 版本与行为说明；重新生成 `selftest/selftest_report.json` 与 `compliance_report.json` 后冻结 v0.11.13 zip。未提交平台、未推 GitHub、未填表；A 题 `challenge-aa714625` 未动未纳入。

## v0.11.12 — 2026-12-17 — 状态枚举复核与证据可复现修正

- 状态枚举复核：题面只要求 `result.json` 含原 `output_contract` 字段与诚实 status；`examples/contract_example.json` 与 `examples/example_case.json` 中 `status` 仅约束为 `string`，没有 `ok` 枚举要求。因此恢复 v0.11.10 的 `status="pass"` 语义，`partial`/`fail`/`failed` 判定不变，`all_pass` 语义不变；`main()` 返回码恢复为 `pass`/`partial` 为 0。v0.11.11 的 `ok` 标签尝试不在最终包中保留。
- 自测报告可复现：`selftest/run_selftest.py` 不再写 `generated_at` 与每次运行的 `elapsed_sec`，`workdir` 固定为相对路径 `selftest/_tmp/selftest_run`；同一环境下重复生成报告字节一致，且不含绝对路径、用户名、令牌或墙钟时间字段。旧 `pass` 期望同步恢复。
- 调研记录：`references/public_research_notes.md` 明确全篇为原创摘要，所有外部仓库分数/提交号统一标注“仓库自述、未核实”，不写成平台成绩，不复制外部代码或文案。
- 文档与报告同步：`README.md`、`SKILL.md`、`SUBMISSION.md`、`USAGE.md`、`RUBRIC.md`、`examples/README.md`、`innovation.md`、`references/layout_rules.md`、`AUDIT_RESPONSE.md` 恢复 `pass` 口径并更新为 v0.11.12；重新生成 `selftest/selftest_report.json` 与 `compliance_report.json`，重新冻结 zip。未提交平台、未推 GitHub、未填表；`challenge-aa714625` 未动未纳入。

## v0.11.11 — 2026-12-17 — 第三轮证据增强（不新增降档门禁）

- 调研：新增 `references/public_research_notes.md`，记录 5 个 GitHub 同题公开来源（含 commit SHA/文件 SHA、链接与可验证结构事实）、3 个 python-pptx/Microsoft 规范来源；平台 leaderboard 无公开可读数据，仓库自述分数不作为官方成绩，不复制外部代码或文案。
- `ooxml_verify.py`：新增只读 `placeholder_audit` 与 `theme_font_audit`。前者逐页记录占位符 idx/类型、slide→layout 按 idx 匹配、layout→master 按归一化类型匹配、是否使用 layout 几何；后者记录 run 字体与主题 major/minor × latin/ea/cs 声明集合的匹配/差异。只写 warnings，不参与 `all_pass`。
- `fill_slots.py`：记录标题/正文的请求字号、选用字号、阶梯下降档数、压缩比与拟合高度；`batch_check.py` 保留逐形状拟合记录；`deviation_report.py` 新增每页 `overflow_compression`；`run_pipeline.py` 落盘 `work_dir/overflow_compression.json` 并在 `result.json` 写摘要，标注 `effect=diagnostic_only`。
- `run_pipeline.py` 输出卫生：除 `presentation.pptx` 与 `result.json` 外的任意普通文件均移入 `work_dir/quarantine/` 并记录；`output_hygiene` 增加 `primary_deck`/`metadata_file`；成功标签曾在本中间版本改为 `ok`（判定条件不变），已在 v0.11.12 复核后恢复 `pass`。
- 坏输入：缺模板/论文/contract 或非法 contract JSON 时仍写出 `status="failed"` 的 `result.json`（含 `evidence`、`notes`、`bad_input` 失败行），CLI 返回 2。
- `requirements.txt`：注明 PyMuPDF 为可选加速依赖及缺失回退行为；`selftest/run_selftest.py` 在原有 6 主案例之外新增 `pymupdf_fallback`（缺 PyMuPDF 不 failed，同时验证旧文件隔离）与 `bad_input` 两项附加断言，并断言自测前后包内不变。
- `README.md`、`SKILL.md`、`SUBMISSION.md`、`USAGE.md`、`RUBRIC.md`、`LIMITS.md`、`examples/README.md`、`innovation.md`、`references/layout_rules.md` 同步 v0.11.11 口径；包内仍为文本文件，最终文件数/字节/哈希以 `compliance_report.json` 与最终冻结 zip 为准。未提交平台、未推 GitHub、未填表；`challenge-aa714625` 未纳入。

## v0.11.10 — 2026-12-16 — P1-B6 包内证据闭合

- 新增包根 `gain_report.json`：按 `baseline_compare.py` 对示例模板与 `examples/paper_example.md` 实际运行生成；保留 stock/template/skill 三状态、六项逐页判定 30/48、36/48、48/48，`five_dimensions.weighted_delta_total=0.5125`。
- `baseline_compare.py`：新增真实 `comparison` 指标表、`steps`（7 步，每步实测耗时）、`timing`（各步秒数）、`rounds`（3 份 deck、3 次审计）与 `reproduce`（生成命令和脚本来源）；不手填数字，原有指标字段与计算口径不变。
- 新增 `selftest/selftest_report.json`：从干净副本运行 `python selftest/run_selftest.py --out selftest/selftest_report.json` 生成；6 个案例、期望 6/6、幂等 6/6、负控 7/7、`summary.ok=true`。运行夹具与二进制产物全部在包外临时目录，不入包。
- 新增 `examples/example_case.json`：引用 `examples/paper_example.md`，内嵌 `output_contract`（7 个 required 字段与 `examples/contract_example.json`、`run_pipeline.py` 实际 `result.json` 一致）；`examples/README.md` 补 `--out-dir` 到包外、复制论文、按 case JSON 与 `--contract` 运行的步骤，原命令保留可用。
- `README.md`、`SUBMISSION.md`、`SKILL.md`、`USAGE.md`、`LIMITS.md`、`examples/README.md`：同步版本 v0.11.10、43 文件 / 474,307 字节、两份包内报告与示例 case 的生成/复算方式；明确 `run_pipeline.py` 运行时仍写 `work_dir/gain_report.json`，包根同名文件为发布冻结副本。
- `compliance_report.json` 按最终 43 个文件重新生成；最终 zip 为 `dist/ppt-template-fitter_v0.11.10.zip`。
- 注：v0.11.9 的“两份报告都写包外”口径由本版按主控复核修订，v0.11.9 历史条目保留其当时行为。

## v0.11.9 — 2026-12-15 — 测试报告移出包外

- 移除包内两份正式测试输出：自测报告与增益报告；两份都移到包外，不随包提交。
- `SKILL.md`、`LIMITS.md`、`CHANGELOG.md`：把两份报告的引用改为“自测报告与增益报告写包外，不随包提交”。
- 包内只保留 `selftest/run_selftest.py`、`selftest/probe_variants.py`、`selftest/template_variants.json` 这些可重跑脚本与夹具。
- `compliance_report.json` 按移除后的最终文件重新生成；文件数、字节和 zip 哈希以本版为准。

## v0.11.8 — 2026-12-15 — 依赖声明与契约核验

- 新增 `requirements.txt`，固定 `python-pptx==1.0.2`、`PyMuPDF==2.2`、`matplotlib==3.11.2`、`numpy==2.5.5`、`Pillow==13.0.0`、`lxml==6.2.1`。
- `README.md`、`SKILL.md`、`USAGE.md`：写清 Python 3.13 实测版本、`pymupdf` 懒加载位置 `render_diff.py:111` 和页数读取点 `render_diff.py:509`；说明 `PyMuPDF` 此前已使用，不是本轮新引入。
- `examples/contract_example.json` 保持原样；`contract_guard.py` 实测 required 7 项齐全、类型一致、`status=fail` 未被 enum 禁止、额外诊断字段未被拒绝。
- `selftest/run_selftest.py`：移除写死的 41 文件断言，保留示例构建前后文件数与总字节一致的断言，避免新增依赖文件后误报。
- 新增本版只为冻结依赖与契约证据，不改页数门禁和压缩策略。

## v0.11.7 — 2026-12-15 — 目标页数硬门禁

- `render_diff.py`：`pdf_page_count` 改为最终 PDF 的 `pymupdf document.page_count`，不再用文本块数或计划页数；`result.json` 顶层写 `page_count`、`page_count_source`、`pptx_slide_count`、`page_count_match`。
- `run_pipeline.py`：目标页数存在时，`page_count != slide_count_target` 写 `page_count_target_mismatch`，`status` 不得为 `pass`；`slide_count_infeasible` 同时写入 `limits`。
- `plan_pages.resize()`：压缩顺序固定为续页合并 → 删除目录页 → 相邻小节合并；相邻小节合并受每页 5 条要点上限约束，所有调整写入 `slide_count_adjustments`。
- `selftest/run_selftest.py`：新增 `case_05_target_6_compact`（6 页可压缩，`status=pass`）与 `case_06_target_6_infeasible`（目标 6 页、实际 7 页，`status=fail`，`failures`/`limits` 有记录）。
- 包外自测报告：6 个案例、期望 6/6、负控 7/7、`ok=true`；报告不随包提交。

## v0.11.6 — 2026-12-15 — 文档清理与冻结

- 清理历史记录里的非证据性叙述：`CHANGELOG.md` 只保留版本、日期、改动和证据位置。
- `defect_log.md` 的相关表述改为“验收方/验收记录”，不改变缺陷与复现内容。
- `AUDIT_RESPONSE.md` 保持“本轮改动与证据”日志，只写改动、命令、实测值和文件行号。
- 本轮不增删文件；最终文件数与字节以 zip 三件套和 `compliance_report.json` 为准。

## v0.11.5 — 2026-12-15 — 包体与文档收口

- `examples/build_example_template.py` 新增 `--out-dir`，默认写系统临时目录；`examples/README.md` 与 `README.md` 的示例命令改为包外路径。
- `selftest/run_selftest.py` 增加包快照断言：示例构建前后包内文件数与总字节相同，且文件数为 41；默认 `--out` 移到系统临时目录。
- `selftest/probe_variants.py` 默认 `--out` 移到系统临时目录。
- `AUDIT_RESPONSE.md` 改为“本轮改动与证据”日志，只记录改动、命令、实测值与文件行号。
- `SKILL.md`、`USAGE.md` 的自测命令全部改为包外路径，运行后不改变包内文件数与总字节。
- 示例二进制不再放在包内；重新冻结为 41 个文本文件，包内总字节以最终三件套为准。

## v0.11.4 — 2026-12-15 — 真实继承、逐页偏差与输出卫生

- 新增 `deviation_report.py`：每页独立记录 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`；`result.json.pages[]` 带 `deviation_path`。
- 新增 `ooxml_verify.py`：逐页校验 `slide→layout→master→theme`、原生 `a:fld type="slidenum"`、主题 major/minor × latin/ea/cs 六槽，CLI 打印 `passed/total`。
- `fill_slots.py`：主题字体按 `major_families`/`minor_families` 分写 latin/ea/cs；页码改为原生域；新增 `add_page_number` 供改编路径复用。
- `render_diff.py`：PDF 逐页渲染 PNG，输出 `render_checklist.json`；`libreoffice` 可用时实测 8/8 页。
- `run_pipeline.py`：`result.json` 骨架先行；`/app/output` 只留 `presentation.pptx` 与 `result.json`，其余落 `/app/work`；接入逐页偏差、OOXML、PNG 清单与基线对照。
- `baseline_compare.py`：新增 `five_dimensions` 五维量化增益；报告写盘前清除构建机绝对路径。
- 新增 `RUBRIC.md`；`README.md`、`SKILL.md`、`SUBMISSION.md` 同步 8 页实测数据。

## v0.11.1 — 2026-12-15 — 文档更正

- `AUDIT_RESPONSE.md`：生态贡献推广 1/3 的理由改为“仓库已公开且可匿名访问，但平台目录内是否能发现该仓库未验证，推广暂按 1/3 计”。
- 只改文档句子，不碰脚本、90 格矩阵、自测数字；对应公开仓库 tag `v0.11.1`。

## v0.11 — 2026-12-15

- `render_diff.py`：`manifest_candidates()` 枚举 `BOHRIUM_RESOURCES`、工作目录、`/app`、`/app/work`、`/skills`、`/` 下的清单；`environment.probe_log[]` 逐条记 `ok` / `no_such_file` 与绝对路径。
- `compliance_check.py`：12 KB 只写 `warnings[].scan="skill_md_suggestion"`，不影响 `ok`；平台硬限仍是 50 文件 / 500 KB / 2 MB。
- `AUDIT_RESPONSE.md`：补五个分量名、权重与判据（推广 1/3，生态 8）。

## v0.10 — 2026-12-15

- 渲染链平台优先：`auto` = 平台 `office-renderer` → 本机 soffice → PowerPoint COM；读端 = `pdf-text-tool` → pdftotext → PyMuPDF；全缺时 `converter=none`、`text_reader=none`、`status=partial`，仍写 `result.json`。
- 角色解析堵住名字兜底：结构分 ≤ 0 不再进候选（D-29）；三个模板变体（重复 BODY、无图片位、全空）实测 0/1/8 稳定，无图片位降为 partial。
- 新增 `selftest/probe_variants.py` 与 `selftest/template_variants.json`。

## v0.9 — 2026-12-15 — 标题与角色修正

- 标题显式断行：先试单行，放不下才按词边界拆（`fit_text.wrap_title`，保护双字词/英文/数字单位，5% 安全余量），写入 `<a:br/>`；`render_diff` 增 `title_wrap` 断言与 blocking `title_break`。修掉封面“定量表 / 征”的断词（D-27）。
- 版式角色改为结构优先：占位符类型 + 几何位置打分，名字只作 0.5 分 tie-breaker；`selftest` 增 `role_probe`，全部版式改名后角色索引不变（D-28）。
- 版式角色与标题断行的验收按 D-27、D-28 逐项复测，结果写包外自测报告，不随包提交。

## v0.8 — 2026-12-15 — 基线对齐

- 基线改为与技能同一份 `page_plan.json`：页数/标题/要点一致，仍不探模板、不拟合、不放图。stock 30/48、template 36/48、技能 48/48；stock 版式匹配率对齐页数后仍为 0.00。
- 渲染证据改为真实 LibreOffice 8/8 命中，不再按 mock 扣分；增益改用与公平基线的逐维差值记录。
- 文档澄清“mock 指自建案例素材，不指渲染”。

## v0.7 — 2026-12-15 — 改编主线与页数规划

- 新增 **改编主线** `adapt_deck.py` + `run_pipeline --adapt`：读入给定 deck，按角色换版式，保留页序/文字/图片；写完逐页比对内容签名（标题 + 段落 `(level, text)` + 图片 sha256），不一致即 blocking `adapt_content_changed`（D-21、D-22）。
- **页数由 case 固定**：`plan_pages.build_plan(..., slide_count)` 与 `resize()`，优先级 case > 模板容量 > 公式，精确拆/合并；`result.json` 增 `slide_count_target`/`slide_count_actual`/`slide_count_source`，不可行时报 `slide_count_infeasible`（D-24）。
- **版式匹配含内容落位**：`layout_match = 版式名 + 无 content_placement 违规`，单列 `layout_name_match`；标题进正文框、图片拖进图注带都会被判 blocking（D-25）。
- 修 `python-pptx` 不复制 PICTURE 占位符导致 `insert_picture()` 无对象（D-22）；修 `shapes.title` 代理对象用 `is` 比较失败、标题被当正文重复写入（D-23）。
- `negative_control` 从 5 处扩到 7 处，新增两例"版式名对、内容错位"；`baseline_compare` 的 `layout_match` 同步改为名字+落位。
- 自检扩到 4 案例（正常 / 极简模板 / 固定 12 页 / 改编 8 页 deck），三次运行字节一致。

## v0.6 — 2026-12-15 — 渲染链与内容核对

- 渲染链改为探测优先：LibreOffice headless 优先，PowerPoint COM 仅 win32 且能 import pywin32 时可选，`--converter auto|libreoffice|powerpoint-com|none`；`converter` / `converter_reason` / `text_reader` / `probes` 全部写进 `result.json.environment`（D-13）。
- 文字读取改为 Poppler `pdftotext` 优先、PyMuPDF 兜底；修尾部分页块与共享图片资源两处误判（D-16、D-17）。
- 新增 `content_map.py`：论文要点 → 页 → 元素逐条核对，缺项进 blocking `content_missing`；`slot_fill_rate` 与 `text_coverage` 分列（D-14）。
- `batch_check` 新增 `picture_missing`（D-20）；修图片占位符填充后仍被判空（D-19）。
- `baseline_compare` 增加 template 基线、逐页判定表、告警台账；六项检查 × 8 页 = 48 格统一分母（D-15）。
- 新增 `negative_control.py`：破坏 5 处，要求同一套检查逐条报警，用来证明"告警 15→0"不是把检查关掉。
- 新增 `pptlib.normalise_package()`：固定 zip 时间戳与 core properties，三次运行字节一致（D-21）。
- 自检汇总增加 `content_delivery_rate`、`slot_fill_rate`、`converters_used`、`negative_control`。

## v0.5 — 2026-12-15 — 导出比对与状态语义

- 新增 `render_diff.py`：真实导出 PDF（LibreOffice → PowerPoint COM），比对页数、页面盒子、逐页文字覆盖率、图片数量。
- 新增 `run_pipeline.py`：一条命令串联探测→规划→填充→体检→导出，产出 `result.json`。
- 新增 `contract_guard.py`、`compliance_check.py`：输出契约与六项合规扫描。
- 状态语义定稿：`pass` / `partial` / `fail` / `failed`，`partial` 永不计入 `all_pass`。
- 修复 D-08（替补框用绝对英寸，4:3 模板出界被裁）、D-09（COM 偶发失败无重试）、D-10（自检删版式把版式删光）、D-11（幂等按 zip 字节判）。
- 自检扩到两案例 × 三次：包外自测报告记录 `idempotent`、`expectation_met`；包外增益报告记录与基线的差距；两份都不随包提交。

## v0.4 — 2026-12-15 — 逐页体检

- 新增 `batch_check.py`：版式匹配、标题一致性、继承比例、最小字号、溢出重估、`inside_page`、图片比例、图号连续性、页码、空占位符、标题重叠。
- 修复 D-04（`_is_picture` 只判 `shape_type`，填好的图片占位符仍是 PLACEHOLDER）、D-05（重叠检测用对象标识，恒不相等导致每页 100 % 重叠）。

## v0.3 — 2026-12-15 — 填充

- `fill_slots.py`：`slides.add_slide(layout)` 建页、主题 major/minor 字体、显式 `a:ea`/`a:cs`、图片 contain、页脚与页码、`fill_log.json` 记 `fallbacks`。
- 修复 D-01（`insert_picture()` 返回值未使用，尺寸改到了别的 shape）、D-02（图注编号被解析吃掉）、D-03（图片页要点覆盖正文占位符）。

## v0.2 — 2026-12-15 — 分页规划

- `plan_pages.py`：封面、目录、章节页、图片页、结论页；要点优先取显式列表，否则按句切分并记录来源行号；每页记录所用版式与匹配规则。

## v0.1 — 2026-12-15 — 模板探测

- `probe_template.py`：页面尺寸、`theme1.xml` 的字体与配色、每版式占位符（idx/类型/几何）、角色匹配（名字 +3、类型子集 +2、索引兜底）。
- `pptlib.py`：论文解析、JSON 读写、英寸换算、主题字体读取。