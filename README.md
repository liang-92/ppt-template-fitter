# ppt-template-fitter

把论文文本填进指定 PPT 模板，并交付**能被检查**的成稿：不再是"看起来还行"，而是逐页给出证据。

## 它解决什么问题

模板已经定好（学校模板、课题组模板、会议要求），但模板的价值恰恰是最容易被破坏的东西：版式被顶替、主题字体被换掉、图片被拉变形、页码凭空消失、页脚压住正文。人工检查这些事很枯燥，也常常只看封面就交付。

这个包把"适配"拆成可验证的五步：探测 → 规划 → 填充 → 体检 → 导出比对。每一步都留下文件，任何一条结论都能回到具体某一页、某个形状、某个字号。

## 一分钟跑通

```
python examples/build_example_template.py            # 生成示例模板与示例配图
python run_pipeline.py examples/template_example.pptx examples/paper_example.md out --case-id demo
```

预期输出：

```
status=pass pages=8 failures=0 uncertainties=0
```

`out/` 下会有 `deck.pptx`、`template_map.json`、`page_plan.json`、`fill_log.json`、`deck_check.json`、`render_diff.json`、`deck.pdf`、`result.json`。

## 设计取舍

**版式继承不做样子。** 页面一律用 `slides.add_slide(layout)` 建，占位符继承自版式；标题与正文的字体来自 `theme1.xml` 的 major/minor，不写死字体名。这样在 PowerPoint 里改母版，成稿会跟着变。

**缺占位符就记账，不装作没事。** 模板没有图片占位符时，替补框的位置按页面尺寸的比例算（16:9 与 4:3 都落在页内），并把"用了替补框"写进 `fill_log.fallbacks`，`status` 降为 `partial`。

**图和要点分两页。** 含图的小节，图片页只放图与图注；该节要点另起一页。早期版本把要点塞进图片页，结果覆盖了正文占位符——那是内容丢失，不是排版瑕疵。

**导出比对按字符算。** 中文换行会把词切断，按 token 比会得到假 drift；改用字符多重集后，阈值 0.9 才有意义。

**没有转换器就说 unknown。** 机器上没有 LibreOffice、也没有 PowerPoint COM 时，`render_diff` 明确写 `unknown` 并给原因，绝不用"应该没问题"顶替证据。

## 目录

```
SKILL.md                 入口：适用/不适用、步骤、状态语义、自查
run_pipeline.py          一条命令跑完，产出 result.json
probe_template.py        模板探测：尺寸、主题、版式、占位符、角色匹配
plan_pages.py            论文 → 页计划（角色、版式、要点、图、来源行号）
fit_text.py              字号阶梯与行高估算
fill_slots.py            填充：继承占位符、主题字体、等比图片、页脚页码
batch_check.py           逐页体检：版式/溢出/越界/比例/图号/页码/重叠
render_diff.py           真实导出 PDF 并与 pptx 比对
baseline_compare.py      与"默认模板直倒"对照，量化收益
contract_guard.py        输出契约校验
compliance_check.py      六项合规扫描
pptlib.py                共用工具：解析论文、读写 JSON、度量与指纹
references/              模板准备与版面规则
selftest/                两案例 × 三次的自检与收益报告
examples/                示例模板生成脚本与示例论文
```

## 实测数据

| 指标 | 基线（默认模板直倒） | 本包 | 差异 |
| --- | --- | --- | --- |
| 页数 | 5 | 8 | +3（补齐目录、图片页、结论页） |
| 版式匹配率 | 0.00 | 1.00 | +1.00 |
| 含图页 | 0 | 1 | +1 |
| 告警数 | 15 | 0 | −15 |
| blocking | 0 | 0 | 0 |
| 自检 | — | 2 案例 × 3 次全部幂等 | 状态：pass / partial |

数字来自 `selftest/gain_report.json` 与 `selftest/test_report.json`，可重跑复现。

## 已知边界

见 `LIMITS.md`。最要紧的三条：无转换器时导出比对只能 `unknown`；字号是按度量估算的，不看真实字宽表；只处理"一个模板 + 一篇文本"，不做多模板合并与视觉设计。