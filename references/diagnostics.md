# 诊断字段与排障表（从 SKILL.md 迁移）

## result.json 诊断字段（v0.11.23）

| 字段 | 含义 | 门禁/语义 |
| --- | --- | --- |
| `status` | `pass` / `partial` / `fail` / `failed` | 有效成稿路径为 `pass` 且 `all_pass=true`、`failures=[]`；`partial` 保留为兼容枚举，不用于环境限制或完整回退 |
| `failures[]` | 仅 blocking 项，含 `check`、`detail`、`level=blocking` | 任一 blocking 使 `status=fail`/`failed` |
| `warnings[]` | advisory 警告，含 `check`、`detail`、`level=warning` | 非阻断，可存在于 `status=pass` |
| `degradations[]` | 完整交付调整/环境限制，含 `check`、`detail`、`category`、`level=degraded` | 非阻断，可存在于 `status=pass` |
| `limits[]` / `uncertainties[]` | 边界与未测说明 | 非空不再自动降级状态 |
| `verification_limited` | `limited`、`reasons`、`render_measured`、`geometry_measured`、`pdf_generated`、`pdf_status`、`export_verified`、`powerpoint_visual_equivalence` | 说明当前环境哪些检查未执行 |
| `export_verified` / `pdf_status` | 最终 PDF 是否复验、状态（delivered/not_generated/failed） | 无转换器时 `false`/`not_generated` |
| `template_gaps` | `missing_layouts` 与 `placeholder_gaps` | 缺版式为 blocking；缺占位符完整回退记 degradation |
| `fill_log.body.fallback_geometry` / `fill_log.fallbacks` | 缺 body/content 占位符时的标题实际 bbox、回退正文框、安全间距、页脚上限；`fallback_text_trimmed` 仅极端缩小仍不足时出现 | 回退几何仍记 `placeholder_missing` degradation/limit 非阻断；真实重叠/越界由 `batch_check` blocking |
| `paper_source` / `work/paper_source.json` | 论文来源方法、`source_sha256`、`pages`、`warnings`、`limits`、抽取尝试 | 抽取 warnings/limits 非阻断；无文本层 `NO_TEXT_LAYER`/空正文 `EMPTY_PAPER` 为 blocking |
| `source_has_figures_unavailable` / `source_figure_anchors` / `source_table_anchors` | PDF 图/表题注仅作文本锚点，不强行提图；逐页与偏差记录页码锚点 | 非阻断，不触发 `missing_image_source` |
| `font_audit` | 主题 major/minor 字体请求名、解析名、文件、测量引擎、替换/缺失标记 | 替换/缺失/em 回退记 `font_substitution` degradation/warning |
| `geometry_audit` | PDF 逐页 bbox 审计状态、违规数、丢词页、`powerpoint_visual_equivalence=not_proven` | 实测违规 blocking；未测记 `geometry_unmeasured` degradation |
| `status_reasons` | `hard_ok`、blocking 检查名、degradation_checks、warning_count、verification_limited | 诊断用 |
| `contract` | `contract_guard.validate` 结果 `ok=true/false` 与错误列表 | `ok=true`；warnings/degradations 不是 blocking |
| `output_hygiene` | 输出目录允许文件与隔离旧文件状态 | 通过路径必须 clean |

## 边界案例断言口径

| 场景 | 期望 status | 关键 failures / degradations | 产物 |
| --- | --- | --- | --- |
| 空论文 / 零 section | failed | `EMPTY_PAPER` / `NO_SECTION` blocking + limits | 无 pptx/pdf，`pages=[]` 或契约占位 |
| PDF 无文本层 | failed（rc=2） | `bad_input` + `NO_TEXT_LAYER` blocking + limits | 无成稿，缓存记录失败方法 |
| `--case` 候选歧义/缺输入 | failed（rc=2） | `bad_input` + `AMBIGUOUS_INPUT`/缺输入候选列表 | 仍写 `result.json` |
| PDF/DOCX 有效输入（含抽取 warnings） | pass | 抽取 warnings/limits 非阻断；图注锚点标 `source_has_figures_unavailable` | 成稿有效，`work/paper_source.json` 缓存元数据 |
| 缺输入/坏 contract | failed（rc=2） | `bad_input` blocking + limits | 仍写 result.json |
| 模板缺目标版式 | failed | `target_layout_missing` blocking + missing layout limits | 拒绝造页，无成稿 |
| 模板缺目标占位符 | pass | `placeholder_missing` degradation + warnings + limits | pptx/pdf 存在（有 PDF 时），回退框完整填充 |
| 字体缺失/主题字体替换 | pass | `font_substitution` degradation + warnings + limits | 成稿存在，`font_audit.ok=false` |
| 长标题真实溢出 | fail | overflow blocking / `render_geometry_violation` | 成稿可保留供查看 |
| 图表源无效/缺图 | fail | `invalid_image_source`/`missing_image_source` + 体检 blocking | 成稿存在但失败显式 |
| 无转换器 | pass | `render_unmeasured` degradation + `verification_limited`；PDF 字段诚实为空/0/false | pptx 存在，PDF 未生成，`render=unknown` |
| 缺 PyMuPDF | pass | `geometry_unmeasured` degradation + `verification_limited`；PDF 可交付但几何未测 | 成稿有效，不伪报几何 |
| 转换器失败 | fail | `render_unmeasured` blocking | pptx 存在，PDF 未交付或失败 |
| 母版结构链破坏 | fail/failed | `ooxml_chain` 或 `pipeline_exception` blocking；直接校验 `layout_to_master` structural failure | 无有效成稿 |
| 损坏 pptx 输入 | failed | `pipeline_exception` blocking | 无成稿，`pages=[]` |
| 12 页以上多页模板 | pass | `failures=[]`；PDF 生成时页数一致且 `page_count_target_met=true` | pptx/pdf 页数一致 |

## 排障表

| 症状 | 先查 | 处理 |
| --- | --- | --- |
| `pass` + `font_substitution` degradation | `work/font_audit.json` 的 `resolved_family` / `font_file` | 如需精确字形可安装模板字体；当前成稿仍有效 |
| `pass` + `placeholder_missing` degradation | `work/page_plan.json.template_gaps.placeholder_gaps`、`fill_log.fallbacks` | 如需原生占位符可补版式；确认替补框已完整填充 |
| `fail` + `target_layout_missing` | `template_map.json.layouts` 与 `template_gaps` | 换含可用版式的模板；不修改模板结构骗过检查 |
| `fail` + `render_geometry_violation` | `work/render_diff.json.geometry_audit.pages` | 看 `violations[].type`（越界/重叠/丢词）与 bbox |
| `pass` + `geometry_unmeasured` degradation | `render_diff.converter`、PyMuPDF 是否可导入 | 安装 PyMuPDF 后可复跑取得几何证据；不要声称 PowerPoint 视觉一致 |
| `fail` + `page_count_target_mismatch` | `slide_count_target`、PDF/pptx 页数 | 调整内容或边界声明；不得伪造页数 |
| `fail` + `ooxml_chain` | `ooxml_chain.json.structural_failures` | 修 slide→layout→master→theme 的结构关系 |
| `pass` + `theme_font_audit` warning | `ooxml_chain.json.theme_font_audit.not_in_theme` | 可让 run 字体来自主题声明；该 warning 不阻断有效成稿 |
| 使用增益质疑 | `gain_report.json.mode` | 必须为 `non-agent`；`agent_gain_status=non-agent`/`unverified`，保持非 Agent 脚本基线口径，不声称 Agent 增益 |

## 字体与几何测量说明

- `fit_text.choose/choose_title` 以 fontconfig/Windows 字体注册表解析请求字体，用 Pillow/FreeType `getlength`/`getbbox` 实测 advance 与行高；只有无法解析或引擎不可用时才回退 em 模型并在 `measurement.engine` 标注，同时写入 `font_audit.json` 与 `degradations.font_substitution`。
- `render_diff.audit_geometry` 对导出 PDF 做逐页文本行 bbox 与图片可见 bbox（与 PDF clip 求交）检查：页面边界、所属形状/占位符边界、文本行重叠、词元丢失、图片是否超出形状/版式图片占位符。结果只证明导出 PDF 的测量，不证明 Microsoft PowerPoint 逐页视觉一致。
- `baseline_compare.py` 的 `baseline_stock`/`baseline_template` 是非 Agent 脚本基线；`gain_report.json` 顶层 `mode=non-agent`、`agent_gain_status=non-agent`/`unverified`、`usage_gain=0`，不声称 Agent 增益。