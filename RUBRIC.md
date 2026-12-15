# RUBRIC 五维映射矩阵

本文件把评分维度映射到可复跑的测量项。权重是本地规划口径，不是官方分数；官方 rubric 未在本地出现，任何"平台得分"都不能由下表推算。

| 维度 | 权重 | 本技能测量项 | 基线对照 | 数据落在 |
| --- | ---: | --- | --- | --- |
| 实际效果 | 40 | 六项逐页判定通过率：页存在、版式+落位、标题、无 blocking、页码、计划图有图 | 同一 `page_plan` 的 stock 与仅套模板基线 | `gain_report.json:checks`、`per_page` |
| 使用增益 | 25 | 版式匹配率（名字+内容落位）、图片页落地数、页码覆盖率 | 仅套模板基线使用单一正文版式 | `gain_report.json:states`、`five_dimensions.rows[usage_gain]` |
| 创新 | 15 | OOXML `slide→layout→master→theme` + 原生 `a:fld slidenum` + 主题 latin/ea/cs 六槽通过比 | 基线为纯文本框/无关系链校验 | `ooxml_chain.json`、`five_dimensions.rows[innovation]` |
| 可靠 | 10 | 无 blocking/警告页比例、页数一致、溢出显式 blocking、PNG 逐页清单 | 同一 `batch_check` 口径 | `deck_check.json`、`render_checklist.json`、`five_dimensions.rows[reliability]` |
| 生态 | 10 | 包根平铺、`GITHUB_URL.txt` 两行、无二进制依赖的核心路径、自测命令可跑 | 基线不具备 | `compliance_report.json`、`README.md`、本文件 |

## 判读规则

- `five_dimensions.rows[].skill` 是实测比例/布尔，`delta_vs_template` 是与"仅套模板"基线的差；`weighted_delta_total` 只是把差值按权重相加，便于比较版本，不是官方得分。
- 基线对照必须同页数、同标题、同要点；缺页按失败计，避免把页数差当成版式差。
- 创新项只证明"真实继承"，不证明"视觉好看"；视觉部分由 PNG 逐页清单和 `batch_check` 的几何项负责。
- 任何 `unknown` 都不上调为 `pass`；`/app/output` 只允许 `presentation.pptx` 与 `result.json`，基线稿与渲染件放 `/app/work`。