# 诊断字段与排障表（从 SKILL.md 迁移）

## result.json 诊断字段

| 字段 | 含义 | 门禁 |
| --- | --- | --- |
| `status` | `pass` / `partial` / `fail` / `failed` | 仅 `pass` 且 `all_pass=true` 可验收 |
| `failures[]` | 每次含 `check`、`detail`、`level` | `blocking` 使 `status=fail`；`degraded` 降级 `partial` |
| `limits[]` | 未满足/降级/回退边界 | 非空通常对应 `partial` 或 `fail` |
| `uncertainties[]` | 无法测量的环节（如无转换器、无字体） | 非空使 `all_pass=false` |
| `template_gaps` | `missing_layouts` 与 `placeholder_gaps` | 缺版式为 blocking，缺占位符为 degraded |
| `font_audit` | 主题 major/minor 字体请求名、解析名、文件、测量引擎、替换/缺失标记 | 替换/缺失/非真实 advance 为 `partial` |
| `geometry_audit` | PDF 逐页 bbox 审计状态、违规数、丢词页、`powerpoint_visual_equivalence=not_proven` | 实测违规 blocking；未测 degraded |
| `status_reasons` | `hard_ok`、`soft_reasons`、blocking/degraded 检查名 | 诊断用 |
| `contract` | `contract_guard.validate` 结果 `ok=true/false` 与错误列表 | 必须 `ok=true` |
| `output_hygiene` | 输出目录三件套与隔离旧文件状态 | 通过路径必须 clean |

## 边界案例断言口径

| 场景 | 期望 status | 关键 failures / limits | 产物 |
| --- | --- | --- | --- |
| 空论文 / 零 section | failed | `EMPTY_PAPER` / `NO_SECTION` + limits | 无 pptx/pdf，`pages=[]` 或契约占位 |
| 缺输入/坏 contract | failed（rc=2） | `bad_input` + limits | 仍写 result.json |
| 模板缺目标版式 | failed | `target_layout_missing` + missing layout limits | 拒绝造页，无成稿 |
| 模板缺目标占位符 | partial | `placeholder_missing` degraded + 回退 limits | pptx/pdf 存在，回退框有记录 |
| 字体缺失/主题字体替换 | partial | `font_substitution` degraded + limits | 成稿存在，`font_audit.ok=false` |
| 长标题真实溢出 | fail | overflow blocking / `render_geometry_violation` | 成稿可保留供查看 |
| 图表源无效 | fail | `invalid_image_source` 或 `missing_image_source` + 体检 blocking | 成稿存在但失败显式 |
| 无转换器 | partial | `render_unmeasured` degraded + geometry unknown limits | pptx 存在，PDF 未交付 |
| 转换器失败 | fail | `render_unmeasured` blocking | pptx 存在，PDF 未交付或失败 |
| 12 页以上多页模板 | pass | `failures=[]`、`limits=[]` | pptx/pdf 页数一致且 `page_count_target_met=true` |

## 排障表

| 症状 | 先查 | 处理 |
| --- | --- | --- |
| `partial` + `font_substitution` | `work/font_audit.json` 的 `resolved_family` / `font_file` | 安装请求字体或改用模板主题声明的已装字体 |
| `partial` + `placeholder_missing` | `work/page_plan.json.template_gaps.placeholder_gaps`、`fill_log.fallbacks` | 补版式占位符；确认替补框已记入 limits |
| `fail` + `target_layout_missing` | `template_map.json.layouts` 与 `template_gaps` | 换含可用版式的模板；不修改模板结构骗过检查 |
| `fail` + `render_geometry_violation` | `work/render_diff.json.geometry_audit.pages` | 看 `violations[].type`（越界/重叠/丢词）与 bbox |
| `partial` + `geometry_unmeasured` | `render_diff.converter`、PyMuPDF 是否可导入 | 安装 PyMuPDF/LibreOffice；不要声称 PowerPoint 视觉一致 |
| `fail` + `page_count_target_mismatch` | `slide_count_target`、PDF 页数 | 调整内容或边界声明；不得伪造页数 |
| `fail` + `ooxml_chain`/`placeholder_audit` | `ooxml_chain.json.placeholder_audit.warnings` | 修 slide→layout→master 的 idx/type 关系 |
| `fail` + `theme_font_audit` | `ooxml_chain.json.theme_font_audit.not_in_theme` | 让 run 字体来自主题声明 |
| 使用增益质疑 | `gain_report.json.mode` | 必须为 `non-agent`；脚本基线不当 Agent 臂 |

## 字体与几何测量说明

- `fit_text.choose/choose_title` 以 fontconfig 解析请求字体，用 Pillow/FreeType `getlength` 实测 advance，`getbbox` 估计行高；只有无法解析字体时才回退 em 模型并在 `measurement.engine` 标注。
- `render_diff.audit_geometry` 对导出 PDF 做逐页文本行 bbox 与图片可见 bbox（与 PDF clip 求交）检查：页面边界、所属形状/占位符边界、文本行重叠、词元丢失、图片是否超出形状/版式图片占位符。结果只证明导出 PDF 的测量，不证明 Microsoft PowerPoint 逐页视觉一致。
- `baseline_compare.py` 的 `baseline_stock`/`baseline_template` 是脚本基线，不是 Agent 臂；`gain_report.json` 顶层 `mode=non-agent`、`usage_gain=0`。
