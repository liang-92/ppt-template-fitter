# 好任务 / 好作品 / 好效果

## 好任务：题目本身就是可判定的

"按模板做 PPT"这句话没法判分。这道题把它拆成能测的事：

- **版式对不对**：每页 `slide.slide_layout.name` 是否等于计划里的版式名，且内容是否落在正确占位符里；名字对、内容错位仍算失败。
- **继承是不是真的**：保存后的包里逐页走 `slide→layout→master→theme`，并检查原生 `a:fld type="slidenum"` 页码域与主题 latin/ea/cs 六槽。
- **内容有没有丢**：每个章节是否都有页，要点是否都能追回源文本的行号。
- **导出后还是不是那个样子**：真实导出 PDF，逐页算文字覆盖率、图片数量，并把每页渲染成 PNG 逐页检查。

阈值先写下再执行：版式名完全相等；文字覆盖率 ≥ 0.9；图片数量逐页相等；页面盒子误差 ≤ 1 mm；图片比例误差 ≤ 1 %；溢出即 blocking。

## 好作品：每一步都能追回去

- `template_map.json` 里有角色匹配的规则原文：占位符类型 + 几何结构优先，名字只做 0.5 分 tie-breaker，索引只做同分兜底。
- `page_plan.json` 里每页都带 `evidence`：标题来自第 1 行、要点来自第 N 行、用的是哪条版式规则。
- `fill_log.json` 里记每页实际字号、盒子、图片比例、页码域来源，以及所有 `fallbacks`。
- `deck_check.json` 逐页给 blocking/warning，阈值写在同一文件的 `thresholds` 里。
- `page_deviations.json` 逐页给 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`；`result.json.pages[]` 用 `deviation_path` 指回页码。
- `ooxml_chain.json` 给出 `passed/total`，不通过项带具体页与部件。
- `render_diff.json` 给每页 `characters_expected` / `characters_matched` / `missing_characters`，缺哪几个字都能看到；`render/render_checklist.json` 给每页 PNG 的非空、文字覆盖、图片数、标题断行结果。

## 好效果：数字对得上

示例模板 + 示例论文，同一条流水线：

```
status=pass pages=8 failures=0 uncertainties=0
```

同页计划下与两个基线比：

| 指标 | stock 基线 | 仅套模板基线 | 本包 |
| --- | ---: | ---: | ---: |
| 页数 | 8 | 8 | 8 |
| 六项逐页判定 | 30/48 | 36/48 | 48/48 |
| 版式匹配率 | 0.00 | 0.75 | 1.00 |
| 含图页 | 0 | 0 | 1 |
| 告警数 | 18 | 12 | 0 |
| blocking | 1 | 1 | 0 |
| OOXML 关系链 | 未校验 | 未校验 | 38/38 |

压力案例（模板只剩 `Blank` / `Title Only`）：8 页照出，替补记录全在 `fill_log` 里，状态 `partial` 而不是假装 `pass`；负控 7 处破坏全部被同一套检查抓到。能力边界写在报告里，不写在注释里。

## 一句话

"测得出、说得清、对得上"——每一条结论都指向一个文件里的一行数字，且那条数字能被重跑复现。