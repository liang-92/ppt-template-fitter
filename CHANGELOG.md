# 变更日志

## v0.11.23（2026-12-22）

- **正文回退几何修复（DEF-710-01）**：缺 body/content 占位符时，`fill_slots.fallback_body_box()` 读取目标页标题占位符实际 bbox，将正文回退框放到标题底边加安全间距之后（`max(0.15 in, 2.5% 画布高)`），左右不越出标题安全边与页面边距，底部不超过页脚/页码带与画布安全区；旧固定框本身已安全时（如标题置顶模板）保持原几何。
- **回退正文可读性兜底**：仅在回退文本框场景，`fit_text` 使用扩展字号阶梯至 9 pt；极端剩余高度仍不足时按末尾收缩最长要点并记 `fallback_text_trimmed`，绝不向上覆盖标题；`placeholder_missing` 仍为 degradation/limit 非 blocking。
- **同类入口同步**：`_table_box()` 的正文回退路径与 `adapt_deck.py` 的缺正文占位符路径复用同一几何 helper；`fill_log` 新增 `fallback_geometry` 记录标题框、正文框、安全间距与页脚上限；正常 body/content 占位符模板几何与原逻辑不变。
- **回归扩展**：`selftest/run_selftest.py` 新增 `fallback_geometry_regression` 4/4，覆盖版心居中标题最小模板（5 页、rc0、`status=pass`、`blocking=0`、overlap=0%、`placeholder_missing` 在场）、标题置顶最小模板（5 页 pass）、人为重叠/越界负例仍 blocking、正常正文占位符几何不变；原有 6 案例×3、`paper_sources` 8/8、`status_semantics` 6/6、`status_negative` 4/4、边界 8/8、负控 8/8 保留。
- **文档与证据**：版本升至 v0.11.23，更新使用/限制/诊断说明、模板矩阵、自测与合规报告；`gain_report.json` 与 `innovation.md` 消融证据哈希重新绑定当前包内最终文件，保持非 Agent 脚本基线口径。

## v0.11.22（2026-12-21）

- **论文输入分派**：`.md/.markdown/.txt/.tex` 保持原行为；新增 `.pdf` 抽取（PyMuPDF/fitz → `pdftotext -layout` → 清单声明工具 → `pypdf`，标题推断，`NO_TEXT_LAYER` 结构化失败，Figure/Table 题注转文本锚点与页码标记）和 `.docx` 抽取（直接读 `word/document.xml`，Heading 样式映射，媒体一一对应才抽取）。
- **`--case` 与输出目录**：新增 `--case case.json` 字段别名、相对路径解析与目录自动发现；位置参数保持兼容且显式优先；`--out-dir`、环境变量与 `/app/output` 默认值；`--slide-count` 缺省取 case deck 页数；歧义/缺失输入结构化 `bad_input`。
- **抽取缓存与状态语义**：`work/paper_source.json` 记录 `method`、`source_sha256`、`pages`、`warnings`、`limits`；抽取 warnings 与既有环境限制继续非阻断，有效成稿保持 `pass`，真实损坏/溢出/缺图/母版破坏/无文本层仍 `fail`/`failed`。
- **回归扩展**：`selftest/run_selftest.py` 新增 `paper_sources` 8/8 与 `status_semantics_regression` 6/6；原有 6 案例×3、8 项边界回归、负控 8/8 与契约门禁保留并复跑。
- **文档与证据**：全包升级到 v0.11.22，统一中性产品说明与本机验证口径；重跑自测、模板矩阵、基线对照并更新合规报告与证据哈希。

## v0.11.21（2026-12-21）

- **状态语义分离**：交付物质量状态与环境验证完成度拆开。有效 `presentation.pptx`（可由 python-pptx 打开、页数符合目标、结构继承链与占位符继承有效、无 blocking 内容缺失/溢出/越界/缺图或拉伸、落位与输出卫生通过）顶层 `status=pass`、`all_pass=true`、`failures=[]`；字体替换、缺 PyMuPDF、无转换器、占位符回退完整填充、`fill_log.fallbacks` 非空写入 `warnings`/`degradations`/`uncertainties`/`limits`/`verification_limited`，不再因此降为 `partial`。
- **OOXML 与体检分工**：`ooxml_verify` 结构链 `slide→layout→master→theme` 破损仍 blocking，`placeholder_audit`/`theme_font_audit` warning 改为非阻断 advisory；`contract_guard` 接受 `pass` + warnings/degradations 并拒绝非 blocking 条目混入 `failures`；`batch_check` 明确 blocking/warning 清单；`adaptation_audit` 同步 effect 说明。
- **诚实 PDF 字段**：无转换器时 `pdf_path`/`export_pdf` 为空、`pdf_page_count=0`、`pdf_status=not_generated`、`export_verified=false`、`render=unknown`；目标页数改用 `pptx_slide_count` 校验，有效成稿仍 `pass`。缺 PyMuPDF 时保留已生成 PDF，但 `geometry_unmeasured` 记入 `verification_limited`。
- **回归扩展**：`selftest` 新增 `converter_unavailable`、`contract_guard_warning_policy`、`status_negative_regression`（损坏 pptx、母版链破坏、真实溢出、缺图仍 `fail`/`failed`）；`pymupdf_fallback`、缺字体、极简模板、adapt 案例与四类模板矩阵期望同步为新语义。
- **模板矩阵**：四类模板（16:9 正常、4:3 目标、缺正文占位符极简、缺字体）均运行 3 次并记录逐页版式、bbox、图片比例误差、溢出、导出校验与 PDF 页数；缺占位符/缺字体在 `degradations`/`warnings`/`limits` 明示，有效成稿均为 `pass`。
- **单因素消融与证据索引**：`innovation.md` 与 `gain_report.json.ablation` 增加单因素消融表，逐项列因子、对照结果和证据文件 SHA256，全部绑定当前冻结包内文件；删除旧证据路径引用。
- **文档同步**：统一为中性产品说明和本机验证口径，保留真实本机证据；更新版本号、合规报告、哈希与冻结证据。
- **未验证项**：端到端双路径增益未在本轮本地复测范围内，`mode=non-agent`、`agent_gain_status=unverified`/`non-agent`、`usage_gain=0`；Microsoft PowerPoint 逐页视觉等价为 `not_proven`。

## v0.11.20（2026-12-21）

- 封面版式缺副标题占位符时不再丢弃作者/副标题文本，而是在标题下方按比例创建回退文本框并写入 `fill_log.fallbacks`；保留完整页数与内容交付。
- 补齐封面副标题回退、输出目录卫生与模板矩阵复测；版本与合规哈希同步。

## v0.11.19（2026-12-21）

- 清除 `placeholder.insert_picture()` 自动写入的 `a:srcRect` 裁剪，再按 contain 等比居中放置图片；`batch_check` 新增 blocking `picture_crop`，`adaptation_evidence.images` 增加 `crop`/`all_crop_free`。
- Windows 无 fontconfig 时字体可用性解析系统字体注册表（`engine=windows-font-registry`）；支持 `--converter powerpoint-com` 导出并保留 LibreOffice 回退。

## v0.11.18（2026-12-20）

- 新增 `template_matrix.py` 与冻结矩阵结果，覆盖四类模板并逐页记录版式、bbox、图片比例误差、溢出、导出校验与 PDF 页数。
- 新增单因素消融记录，比较 em 模型与 FreeType 实测 advance/bbox 的差异，并绑定证据文件 SHA256。

## v0.11.17（2026-12-20）

- `fit_text` 改用 `fc-match` / Windows 字体注册表解析 + FreeType 真实 advance/bbox 度量，缺字体时回退 em 模型并保留 `font_audit.json` 明细。
- `render_diff` 增加逐页文本行/图片可见 bbox 越界、重叠与丢词审计；结构链、占位符、主题字体与渲染证据落盘。
- `SKILL.md` 压到 7500 B 以内，诊断字段迁到 `references/diagnostics.md`；`gain_report.json` 固定 `mode=non-agent`、`usage_gain=0`。

## v0.11.16（2026-12-20）

- 修复小数切句（`10.6`/`15.1`/`18.1`/`0.87`/`2.4`/`0.63` 等不被拆开）。
- 修复最终 PDF 交付路径：复验可读后复制到 `<out_dir>/presentation.pdf`，`export_pdf`/`pdf_path` 指向最终文件。
- 空论文在生成前以 `EMPTY_PAPER`/`NO_SECTION` 失败，不造未命名封面；失败出口按输入契约补齐 `pages=[]` 等字段。

## v0.11.15 及以前

- 建立模板探测 → 页规划 → 占位符继承填充 → 逐页体检 → 偏差报告 → OOXML 关系链 → PDF/PNG 渲染检查 → 基线对照的完整流水线。
- 支持原生表格与演讲者备注、图片 contain 等比放置、原生 `a:fld slidenum` 页码域、主题三族字体写入、多页模板清页重建、目标页数硬约束与 `--adapt` 改编模式。
- 输出卫生把额外普通文件移入 `work/quarantine/`；坏输入返回码 2 并写结构化 `failed` 结果；契约校验与合规扫描纳入自检。
- 近版本逐步把旧版近似表述统一为“优先 FreeType 真实 advance/bbox，本机无精确字体时回退 em 模型并显式记录”，避免文档与 `font_audit.json` 字段矛盾。