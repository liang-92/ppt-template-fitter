# 版面规则与阈值

这份文件是包里所有"判定"的单一出处。代码里的常量应与本表一致，改动需同步。

## 分页规则

| 规则 | 值 |
| --- | --- |
| 每个 `##` 章节至少一页 | 是 |
| 含图章节的页数 | 2 页：图片页（图 + 图注）+ 要点页（该节要点） |
| 每页要点上限 | 5 条 |
| 每条要点字符上限 | 78 字符（超出截断并加 `…`） |
| 要点来源 | 显式 `-` 列表优先；否则按 `。！？；.!?` 切句，原样搬运 |
| 目录页 | 每章节一行 |
| 封面 | 标题 + 含"作者"的行作副标题 |
| 结论页判定 | 章节标题命中 `结论|小结|总结|conclusion|summary` |

## 字号阶梯

| 用途 | 阶梯（pt） | 下限 |
| --- | --- | --- |
| 正文 | 24 → 22 → 20 → 18 → 16 → 14 → 12 | 12 |
| 标题 | 36 → 32 → 30 → 28 → 26 → 24 → 22 | 20 |
| 图注 | 固定 12 | — |
| 页脚/页码 | 固定 10 | — |

阶梯从大到小试，取第一个能装进盒子的字号。全都装不下时取最后一级并标 `fits=false`，由 `batch_check` 判 blocking。

## 行高与行宽：真实字体优先，缺字体回退 em 模型

| 项 | 值 |
| --- | --- |
| 优先路径 | `fc-match` 解析字体 + FreeType 实测 advance、ascent/descent、ink bbox |
| 回退路径 | 请求字体缺失或无引擎时回退 em 模型，并在 `font_audit.json`、`limits`、`warnings` 与 `degradations.font_substitution` 明示；有效成稿仍保持 `pass` |
| 回退行高倍数 | 1.22 × 字号 |
| 回退项目符号额外间距 | 0.35 × 字号（`space_after`） |
| 回退内部内边距 | 0.2 in（左右各计一次） |
| 回退字符宽度：CJK | 1.00 em |
| 回退字符宽度：拉丁小写 | 0.52 em |
| 回退字符宽度：数字 | 0.55 em |
| 回退字符宽度：大写 | 0.62 em |
| 回退字符宽度：标点 | 0.28 em |

## 替补框（模板缺占位符时）

坐标一律按页面尺寸的比例算，因此 16:9（13.33 × 7.5 in）与 4:3（10 × 7.5 in）都落在页内：

| 槽位 | left | top | width | height |
| --- | --- | --- | --- | --- |
| 标题 | 4.5 % | 4.7 % | 91.0 % | 13.3 % |
| 正文 | 5.6 % | 20.7 % | 88.5 % | 69.3 % |
| 图片 | 6.7 % | 22.7 % | 86.0 % | 53.3 % |
| 图注 | 6.7 % | 78.0 % | 86.0 % | 9.3 % |
| 页脚 | 4.1 % | 92.7 % | 69.0 % | 4.7 % |
| 页码 | 89.0 % | 92.7 % | 7.5 % | 4.7 % |

用到替补框即写 `fill_log.fallbacks` 与 `degradations.placeholder_missing`；替补框完整填充且无 blocking 时有效成稿仍为 `pass`、`all_pass=true`。

## 体检阈值

| 检查 | 阈值 | 级别 |
| --- | --- | --- |
| 版式与计划不一致 | 名字不等即报 | warning |
| 标题为空 | 无标题文本 | blocking |
| 标题与计划不一致 | 字符串不等 | warning |
| 最小字号 | < 9 pt | warning |
| 溢出 | 实测或回退拟合高度 > 盒子 102 % | blocking |
| 越界 | 任一边超出页面 > 0.05 in | blocking |
| 图片比例 | 与源图偏差 > 1 % | blocking |
| 图号断档 | 非连续递增 | 全稿 `numbering_gaps` |
| 页码缺失 | 该页无页码文本 | warning |
| 空占位符 | 占位符存在但无文本且非图片 | warning |
| 标题与正文重叠 | 重叠面积 > 较小者 10 % | blocking |

## 导出比对阈值

| 项 | 阈值 |
| --- | --- |
| 页数 | PDF 页数 == 幻灯片页数 |
| 页面盒子 | 与 `slide_size × 25.4` 相差 ≤ 1.0 mm |
| 文字覆盖率 | 字符多重集匹配率 ≥ 0.90（按页） |
| 图片数量 | PDF 图片 xobject 数 == 幻灯片图片数（按页） |

覆盖率按**字符多重集**而非分词计算，因为中文换行会切断词。`missing_characters` 会给出前 12 个缺失字符，便于定位。

## 状态判定（v0.11.23）

```
artifact_ok 且 block_failures 为空 且 deck_check.ok 且 ooxml 结构链 all_pass 且目标页数满足 -> pass
上述任一硬条件不满足                      -> fail
流程抛错                                  -> failed
```

`all_pass` 仅在 `status=pass` 时为真。论文输入支持 Markdown/纯文本/PDF/DOCX 与 `--case` 自动发现，PDF/DOCX 抽取 warnings/limits 与图注锚点不降状态；无文本层/空论文/候选歧义按结构化 `bad_input` 失败。交付质量与环境验证完成度分离：字体替换、缺目标占位符完整回退（含正文回退框基于目标页标题实际 bbox 下移并避让页脚/画布边界）、`fill_log.fallbacks` 非空、缺 PyMuPDF（`geometry_unmeasured`）、无转换器（`render_unmeasured` / `pdf_status=not_generated`）写入 `warnings`/`degradations`/`uncertainties`/`limits`/`verification_limited`，不降为 `partial`。`ooxml_verify` 中 slide→layout→master→theme 结构链破损仍 blocking；`placeholder_audit`/`theme_font_audit` warning 为 advisory。`overflow_compression` 历史诊断保留为证据；`batch_check` 实测溢出/越界/缺图/重叠与 `render_diff` 实测几何越界/丢词 blocking；转换器存在但导出失败 blocking。
## 落位规则（v0.7）

版式名对不等于版式对。`batch_check.placement_report()` 在名字之外再查两件事：

| 内容 | 允许的槽位 | 判据 | 违规级别 |
| --- | --- | --- | --- |
| 标题 | 标题占位符 | 计划标题的整段文本出现在非标题占位符里 → `title text sits in '<shape>'` | blocking |
| 正文要点 | 正文占位符 | 计划第一条要点的整段文本出现在标题占位符或图片占位符里 | blocking |
| 图片 | 版式自带的图片占位符矩形 | 图片中心落在该矩形外（容差 5 % 矩形高）→ `figure sits outside its picture placeholder` | blocking |
| 页脚/页码带（top > 90 % 页高） | 装饰区 | 从标题/正文比对中排除，避免页脚重复题目造成误报 | — |

`layout_match = 版式名相同 AND 无 content_placement 违规`；仅名字相同记 `layout_name_match`。对外引用 `layout_match_rate`。

## 页数与改编（v0.7）

- 页数优先级：**case 指定 > 模板单页容量 > 长度公式**。指定 N 时 `plan_pages.resize()` 必须精确到 N，拆页标题加"（续）"，每步进 `slide_count_adjustments`；不可行报 `slide_count_infeasible`。
- 给定起始 deck 时走 `adapt_deck.py`：页序与文字由源文件固定，只换版式；内容签名逐页比对，页脚/页码不计入签名。
