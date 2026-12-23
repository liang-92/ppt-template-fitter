# 本轮改动与证据（v0.11.23）

## 本轮修复摘要（DEF-710-01）

- **版心居中标题回退正文几何**：`fill_slots.fallback_body_box()` 读取目标页标题占位符实际 bbox，缺 body/content 占位符时把正文文本框放到标题底边加 `max(0.15 in, 2.5% 画布高)` 安全间距之后；左右不越出标题安全边与页面边距，底部不超过页脚/页码带与画布安全区；旧比例框已满足约束时保持原框，因此标题置顶模板几何不变。
- **可读性兜底与门禁保留**：仅回退文本框路径使用 9 pt 起的扩展字号阶梯；极端剩余高度仍不足时按末尾收缩最长要点并记录 `fallback_text_trimmed`，不向上覆盖标题。`placeholder_missing` 保持 degradation/limit 非 blocking；`batch_check` 的重叠/越界/缺页/母版损坏 blocking 阈值未放宽。
- **同类入口同步**：`_table_box()` 的正文回退路径与 `adapt_deck.py` 的缺正文占位符路径复用同一 helper；`fill_log.body/table` 增加 `fallback_geometry`（标题框、正文框、间距、页脚上限）作为几何证据；含正常 body/content 占位符的模板不进入该分支，布局不变。
- **回归扩展**：`selftest/run_selftest.py` 新增 `fallback_geometry_regression` 4/4，覆盖版心居中最小模板 5 页 `rc=0/status=pass/blocking=0/overlap=0%`、标题置顶最小模板 5 页 pass、人为重叠与越界负例仍 blocking、正常正文占位符几何不变。
- **证据更新**：版本升至 v0.11.23；重跑自测、模板矩阵与合规报告，冻结证据与消融表 SHA256 重新绑定当前包内文件。

## v0.11.22 输入适配与保留行为摘要

- **论文读取分派**：`.md/.markdown/.txt/.tex` 保持原解析与测试；`.pdf` 按 PyMuPDF/fitz → `pdftotext -layout` → `environment/resources.yaml` 声明工具 → `pypdf` 抽取文本并推断标题，无文本层返回结构化 `NO_TEXT_LAYER`（`status=failed`，rc=2）；`.docx` 直接读取 `word/document.xml`，不依赖 `python-docx`。PDF Figure/Table 题注只记文本锚点与 `source_has_figures_unavailable` 页码锚点，不伪造图片、不触发 `missing_image_source`；DOCX 媒体仅在数量与 Figure 题注一一对应时抽取，映射不确定只记 limits。
- **`--case` 输入模式**：支持模板/论文/契约/页数字段别名与相对路径解析；未给路径时在 case 目录递归查找唯一候选并排除输出/适配源，候选歧义时结构化 `bad_input` 列出候选；未给输入时探测 `/input/input/case.json` 与 `/input/case.json`。
- **输出目录**：保留位置参数兼容，`--out-dir`、位置参数、case `out_dir`、`PPT_FITTER_OUT_DIR`/`OUT_DIR` 依次优先，默认 `/app/output`；`--slide-count` 缺省取 case 的 `deck.max_pages`/`target_pages`/`slide_count`。
- **抽取缓存**：`work/paper_source.json` 记录 `method`、`source_sha256`、`pages`、`warnings`、`limits`；抽取 warnings 不改变有效成稿交付状态。
- **状态语义保留**：有效 `presentation.pptx`（python-pptx 可打开、页数符合目标、slide→layout→master→theme 与占位符继承有效、无 blocking 内容缺失/实际溢出/越界/缺图/拉伸、落位与输出卫生通过）保持 `status=pass`、`all_pass=true`、`failures=[]`；字体替代、缺 PyMuPDF、无转换器、占位符回退完整填充、抽取 warnings 均记入 `warnings`/`degradations`/`uncertainties`/`limits`/`verification_limited`。损坏 pptx、母版结构链破坏、真实溢出、缺图、目标页数不符、空论文与缺目标版式仍按原门禁 `fail`/`failed`。
- **回归扩展**：`selftest/run_selftest.py` 新增 `paper_sources` 8/8 与 `status_semantics_regression` 6/6，覆盖最小 PDF/DOCX 抽取、`--case` 自动发现、环境变量默认输出、有效成稿 + 环境受限仍 `pass` 以及真实负例仍失败；原有 6 案例×3、8 项边界回归、负控 8/8 与契约门禁保留。
- **文档净化**：全包统一为中性产品说明与本机验证口径，清理与功能无关的评价元叙事；`innovation.md` 与 `gain_report.json.ablation` 的证据 SHA256 绑定当前冻结包内文件。

## 本机回归与证据

- `selftest/selftest_report.json`：6 主案例（normal/minimal/fixed_12/adapt/compact/infeasible）、`paper_sources` 8/8、`fallback_geometry_regression` 4/4、`status_semantics_regression` 6/6、`pymupdf_fallback`、`converter_unavailable`、`contract_guard_warning_policy`、`status_negative_regression`、`bad_input`、`pdf_fault_regression`、8 项 `boundary_regression`、负控 8/8、幂等与指纹检查，`summary.ok=true`。
- `template_matrix_results.json`：四类模板（真正 16:9、真正 4:3、缺正文占位符极简、缺字体）各 3 次运行，逐页记录版式、bbox、图片比例误差、溢出、导出校验与 PDF 页数；四类有效成稿均 `pass`/`all_pass=true`，缺占位符/缺字体记 `placeholder_missing`/`font_substitution` 降级与 warnings/limits。
- `gain_report.json`：三态基线对照、单因素消融、`mode=non-agent`、`agent_gain_status=non-agent`/`unverified`、`usage_gain=0`；证据索引仅指向包内文件。
- 只读副本复验、合规与 `SHA256SUMS.txt` 校验结果由交付目录 `fix_report_v0.11.23.md` 与 `evidence/` 记录。

## 仍未验证项

- 端到端双路径增益未在本轮本地复测范围内；`gain_report.json` 保持非 Agent 脚本基线口径，不声称 Agent 增益。
- Microsoft PowerPoint 逐页视觉等价为 `not_proven`；本机跨引擎/PDF 测量只报告实测结构、文本覆盖与几何结果，不声称逐像素等价。
- PDF/DOCX 结构推断依赖启发式规则，复杂排版可能需人工复核；无文本层 PDF 按要求失败，不伪造正文或图片。
- 本包仅包含本机验证材料与冻结证据；旧冻结包、旧报告、旧证据与其他任务目录未改动。
