---
name: ppt-template-fitter
description: 把论文填进指定 PPT 模板，或把现成 deck 改版式，交付可验证的成稿。探测模板（版式、占位符、主题字体）→ 规划分页（case 指定页数优先）→ 按占位符填充并自适应字号 → 逐页体检（版式名+内容落位、溢出、越界、图片比例、图号、页码）→ 核对要点是否落页 → 真实导出比对（LibreOffice 优先，COM 仅 Windows）。缺占位符用按页面比例算的替补框并记账，缺转换器写 unknown。
---

# 学术 PPT 模板与格式适配

输入是一份模板 `.pptx` 与一篇论文（Markdown 或纯文本），或一份需改版式的现成 deck；输出继承模板版式的成稿、逐页体检、导出比对与 `result.json`。做不到就写清楚，不靠改需求让检查变绿。

## 什么时候用

- 有指定模板（学校/课题组/会议），要求"按模板做"，版式名、占位符、主题字体不能被改坏。
- 有论文/报告文本要拆成封面、目录、背景、方法、结果、讨论、结论这类页面；或已有 deck 只需改版式。

不要用于：从零设计视觉风格；纯排版审校；没有文本来源、只要求"做个 PPT"。

## 输入

| 文件 | 必需 | 说明 |
| --- | --- | --- |
| `template.pptx` | 是 | 目标模板。版式名、占位符、主题字体、页面尺寸都从文件本身读 |
| `paper.md` | 是 | 论文正文。`#` 为题目，`##` 为章节，`-` 为要点，`![](path)` 为图，紧随的 `**图 N.**` 为图注 |
| `source.pptx` | 否 | 给定的起始 deck，走改编路径；页数与内容由它固定 |
| `out_dir` | 是 | 产物目录，中间件与 `result.json` 都落这里 |

## 步骤

1. **探测模板**：`python probe_template.py template.pptx --out out/template_map.json`。读页面尺寸、`theme1.xml` 的 major/minor 字体与配色、每个版式的占位符（idx、类型、位置、尺寸）。角色按占位符类型与几何打分，名字仅 0.5 分 tie-breaker，依据写 `roles`。
2. **规划分页**：`python plan_pages.py paper.md out/template_map.json --out out/page_plan.json [--slide-count N]`。封面取标题与作者行；目录一行一章节；含图章节单独成图片页（只放图与图注），要点另起一页；结论页 `role=conclusion`。要点优先用显式列表，否则按句号切句原样搬运并记来源行号。
3. **填充**：`python fill_slots.py template.pptx paper.md out/deck.pptx --map … --plan …`。`add_slide(layout)` 建页、占位符继承版式；标题 major、正文 minor，显式写 `a:ea`/`a:cs`；标题先试单行最大字号，须换行时只在词边界拆并写 `<a:br/>`；图片 contain 等比；每页页脚与页码。缺占位符按**页面比例**算替补框并记入 `fill_log.fallbacks`。
4. **逐页体检**：`python batch_check.py out/deck.pptx --plan … --map … --log … --out out/deck_check.json`。查版式名、**内容是否落对槽位**（名字对但错位即 blocking `content_placement`）、空标题、继承比例、最小字号（<9 pt 告警）、溢出（按字体度量重估行高）、越界（出页面即 blocking）、图片比例（1 %）、图号连续性、页码、空占位符、标题与正文重叠（>10 % blocking）。`layout_match` = 版式名 + 落位都过，仅名字相同另报 `layout_name_match`。
5. **导出比对**：`python render_diff.py out/deck.pptx out [--converter auto|platform|libreoffice|powerpoint-com|none] [--text-reader auto|platform|pdftotext|pymupdf|none]`。先读 `environment/resources.yaml` 里 office-renderer 与 pdf-text-tool 的描述（命令、参数形式）按其调用；没有描述再试子命令式、`--in/--out` 式、`soffice --headless --convert-to pdf` 式三种形状。探测平台 `office-renderer`、本机 soffice、PowerPoint COM、平台 `pdf-text-tool`、pdftotext、PyMuPDF；`auto` 平台优先，再本机，最后 COM。比对页数、页面盒子、字符覆盖率与图片数，链路写进 `environment.probes`；清单候选路径逐个探测，命中与缺失都写 `environment.probe_log[]`（`ok` / `no_such_file` + 绝对路径）。全缺时 converter=none、text_reader=none、status=partial，仍写 `result.json`。
6. **内容映射**：`python content_map.py out/deck.pptx out/page_plan.json --out out/content_map.json`。逐页核对标题、每条要点（前 10 字符）、图片页是否真有图、图注是否落页；缺一项即 blocking `content_missing`。
7. **一次跑完**：`python run_pipeline.py template.pptx paper.md out_dir --case-id <id> [--slide-count N] [--converter ...]` 串联 1–6 并写 `result.json`（状态、`pptx`、`pages[]`、`slide_count_target/actual`、failures、uncertainties、中间件路径、`environment`）；给 `--contract` 时再校验输出契约。

**页数优先级**：case 指定 > 模板单页容量 > 长度公式。`--slide-count N` 必须精确等于 N：`plan_pages.resize()` 拆页（标题加"（续）"）或合并续页，每步记进 `slide_count_adjustments`；做不到就 `fail` + `slide_count_infeasible`，不多一页也不少一页。

8. **改编已有 deck**：`python run_pipeline.py template.pptx out_dir --adapt source.pptx`（或 `python adapt_deck.py source.pptx template.pptx out_dir`）。逐页读原 deck，按角色换成目标版式，保留页序与文字；写完逐页比对内容签名（标题 + 段落层级与文字 + 图片 sha256），一致才 `content_preserved=true`，否则 blocking `adapt_content_changed`。这是"给定起始 deck"主线，不是从模板新建。

## 状态怎么定

| status | 含义 |
| --- | --- |
| `pass` | 无 blocking、`fill_log` 无替补、导出比对实测通过 |
| `partial` | 已产出且无 blocking，但有替补/丢弃记录，或导出比对 `unknown` |
| `fail` | 有 blocking（溢出、越界、比例失真、导出丢字、契约不满足、页数不符） |
| `failed` | 流程抛错，`result.json` 有 `error` 与 `traceback` |

`all_pass` 只在"无 failures 且导出比对不否"时为真；`partial` 永不算 all_pass。

## 输出

| 文件 | 内容 |
| --- | --- |
| `deck.pptx` | 成稿，版式与主题继承自模板 |
| `template_map.json` | 模板探测结果与角色匹配规则 |
| `page_plan.json` | 每页角色、版式、标题、要点、图与来源行号，含 `slide_count_target/actual` |
| `fill_log.json` | 每页实际字号/盒子/图片比例，以及全部 `fallbacks` |
| `deck_check.json` | 逐页体检与全稿统计（blocking/warnings/图号/最小字号/`layout_match_rate`） |
| `render_diff.json` | 导出 PDF、页数、页面盒子、逐页字符覆盖率与图片数、`converter`/`text_reader` |
| `content_map.json` | 计划要点 → 页 → 元素的逐条核对，含 `content_delivery_rate` |
| `result.json` | 上述路径 + 状态 + failures + uncertainties + `content_delivery` + `environment` |

三个比率各管一件事，不要混用：`slot_fill_rate`（占位符是否填了，1.0 只证明没漏槽）、`text_coverage`（导出后是否丢字）、`content_delivery_rate`（要点是否真进了对应页）；版式看 `layout_match_rate`（名字 + 落位），不是 `layout_name_match`。

## 失败与降级

- 模板没有任何可用版式：`plan_pages` 报错退出，不生成空稿。
- 模板缺图片/正文/副标题占位符：按比例算替补框，记 `fallbacks`，状态降 `partial`。
- 正文放不下：`fit_text.py` 阶梯降字号（正文 24→12 pt，标题 36→20 pt），仍溢出则 blocking。
- 图片缺失：保留标题与图注并记账，不伪造占位图。
- 无转换器：导出比对 `unknown`，其余照常，整题降 `partial`。
- 幂等：`normalise_package()` 固定 zip 时间戳与 core properties；跨机或跨库版本不保证，见 `LIMITS.md`。
- 给定起始 deck：走第 8 步改编路径，页数由源 deck 固定，不套公式。

## 自查方法

```
python selftest/run_selftest.py           # 四案例 × 三次：正常、极简模板、固定 12 页、改编 8 页 deck
python baseline_compare.py template.pptx paper.md out   # stock / template 两个基线 + 逐页判定 + 告警台账
python negative_control.py template.pptx paper.md _nc   # 破坏 7 处（含"名字对、内容错位"两例），逐条报警
python compliance_check.py .              # 文件数/体积/二进制/符号链接/凭据/frontmatter
```