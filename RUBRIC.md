# RUBRIC 五维本地测量映射

本文件把五个可复跑维度映射到测量项。权重只是本地规划与比较口径，仅用于本机复跑对照。

| 维度 | 权重 | 本技能测量项 | 基线对照 | 数据落在 |
| --- | ---: | --- | --- | --- |
| 实际效果 | 40 | 六项逐页判定通过率、内容交付率、表格/备注绑定、真实渲染匹配率、人工修改页代理 | 同一 `page_plan` 的 stock 与仅套模板基线 | `gain_report.json:checks`、`comparison`、`per_page`；`adaptation_evidence.json` |
| 使用增益 | 25 | 版式匹配率（名字+内容落位）、内容交付率、图片页落地数、页码覆盖率、人工修改页代理、实测耗时 | 仅套模板基线使用单一正文版式 | `gain_report.json:states`、`five_dimensions.rows[usage_gain]`、`outputs` |
| 创新 | 15 | OOXML `slide→layout→master→theme` + 原生 `a:fld slidenum` + 主题 latin/ea/cs 六槽 + 原生表格/备注与占位符/字体审计 | 基线为纯文本框/无关系链校验 | `ooxml_chain.json`、`adaptation_evidence.json`、`five_dimensions.rows[innovation]` |
| 可靠 | 10 | 无 blocking/警告页比例、页数一致、溢出显式 blocking、PNG 逐页清单 | 同一 `batch_check` 口径 | `deck_check.json`、`render_checklist.json`、`five_dimensions.rows[reliability]` |
| 生态 | 10 | 包根平铺、`GITHUB_URL.txt` 两行、无二进制依赖的核心路径、自测命令可跑 | 基线不具备 | `compliance_report.json`、`README.md`、本文件 |

## 判读规则

- `five_dimensions.rows[].skill` 是实测比例/布尔，`delta_vs_template` 是与"仅套模板"基线的差；`weighted_delta_total` 只是把差值按权重相加，便于比较版本，仅作本地量化。
- 基线对照必须同页数、同标题、同要点；缺页按失败计，避免把页数差当成版式差。
- 创新项只证明"真实继承"，不证明"视觉好看"；视觉部分由 PNG 逐页清单和 `batch_check` 的几何项负责。
- 交付状态与环境验证完成度分开：有效成稿在字体替代、缺占位符回退、缺 PyMuPDF 或无转换器时仍为 `pass`，限制记入 `warnings`/`degradations`/`verification_limited`；真实溢出、越界、缺图、母版结构链破坏、成稿损坏或页数不符仍为 `fail`/`failed`。输出只允许 `presentation.pptx`、`presentation.pdf`（生成并验证时）与 `result.json`，基线稿与渲染中间件放在同级 `work/`。
- 自 v0.11.21 起，`placeholder_audit` 与 `theme_font_audit` 的 warning 为非阻断 advisory，写入 `warnings`/`degradations` 并保留在 `ooxml_chain`，不使 `all_pass=false`；结构链与实测几何 blocking 保留。自 v0.11.22 起，PDF/DOCX 输入抽取 warnings/limits 同样非阻断，但无文本层 `NO_TEXT_LAYER`、空正文 `EMPTY_PAPER` 或候选歧义 `bad_input` 仍为结构化失败。自 v0.11.23 起，缺 body/content 占位符的正文回退框基于目标页标题实际 bbox 计算，位于标题底边安全间距之后并与页脚/画布安全区避让；`placeholder_missing` 仍为非阻断 degradation/limit，真实人为重叠、越界或母版破坏继续 blocking。`overflow_compression.json`、表格、备注、图片绑定等细分证据保留诊断标签但不替代上述门禁。本地逐项差距审计见 `references/gap_audit.md`。