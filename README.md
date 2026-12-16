# ppt-template-fitter

当前版本：v0.11.10（2026-12-16）。包体 43 个文本文件，共 474,307 字节（以最终 zip 与 `compliance_report.json` 为准）。

把论文文本填进指定 PPT 模板，并交付**能被检查**的成稿：不是"看起来还行"，而是逐页给出证据。

## 它解决什么问题

模板已经定好（学校模板、课题组模板、会议要求），但模板的价值恰恰是最容易被破坏的东西：版式被顶替、主题字体被换掉、图片被拉变形、页码变成死数字、页脚压住正文。人工检查这些事很枯燥，也常常只看封面就交付。

这个包把"适配"拆成可验证的链路：探测 → 规划 → 填充 → 逐页体检 → 逐页偏差 → OOXML 关系链 → 导出与 PNG 复核 → 基线对照。每一步都留下文件，任何一条结论都能回到具体某一页、某个形状、某个字号。

## 运行依赖

`requirements.txt` 固定了直接依赖。Python 3.13 实测版本：`python-pptx 1.0.2`、`PyMuPDF 2.2`、`matplotlib 3.11.2`、`numpy 2.5.5`、`Pillow 13.0.0`、`lxml 6.2.1`。`PyMuPDF` 不是本次页数改动新引入的，`render_diff.py` 的 PDF 几何读取和 D-16 的文本块修正已经依赖它；此前没有依赖声明，这次补上。

```text
python -m pip install -r requirements.txt
```

`PyMuPDF` 通过 `render_diff.py:111` 的 `pymupdf_module()` 懒加载；优先 `import pymupdf`，旧包名 `fitz` 只作兼容回退。最终 PDF 页数读取位置是 `render_diff.py:509` 的 `document.page_count`。

## 一分钟跑通

示例模板与配图是二进制，不能写进提交包；脚本默认写到系统临时目录或 `--out-dir` 指定的包外目录。Linux/macOS 示例：

```
python examples/build_example_template.py --out-dir <outside-dir>
cp examples/paper_example.md <outside-dir>/
python run_pipeline.py <outside-dir>/template_example.pptx \
  <outside-dir>/paper_example.md <outside-dir>/out --case-id demo
```

Windows 把复制命令换成 `copy examples\paper_example.md <outside-dir>\` 即可。等价的机器可读案例声明在 `examples/example_case.json`（引用 `paper_example.md` 并声明 `output_contract`）；要校验契约，在原命令后加 `--contract examples/contract_example.json`，再运行：

```
python contract_guard.py --result <outside-dir>/out/result.json --contract examples/example_case.json
```

跑完示例后包内文件数与总字节不变，`examples/` 下不会多出 `.pptx` 或 `.png`。

`out/` 只会有两个文件：

```
presentation.pptx
result.json
```

中间件、PDF/PNG 渲染、两个基线稿与 `gain_report.json` 全部在 `out_work/`（平台路径为 `/app/output` 时自动落到 `/app/work`）。`result.json` 在流程开始时先写骨架，失败也保留。`result.page_count` 只从最终 PDF 的 `pymupdf document.page_count` 读取；目标页数存在且不相等时写 `page_count_target_mismatch`，`status` 不得为 `pass`。

## 发布证据与复算方式

包根目录的 `gain_report.json` 和包内 `selftest/selftest_report.json` 是随包冻结的真实运行证据，均由干净工作副本实际运行得到，不手填数字：

```
python baseline_compare.py <outside-dir>/template_example.pptx \
  <outside-dir>/paper_example.md <outside-dir>/gain_work --out gain_report.json
```

- `gain_report.json`：三个状态（stock 基线、仅套模板基线、本技能）使用同一份 `page_plan.json`；含 `comparison` 指标表、`states`、`checks`、`per_page`、`five_dimensions`、`steps`（7 步）、`timing`（各步实测耗时，秒）、`rounds`（各状态 1 次、共 3 份 deck、3 次审计）和 `reproduce`（生成命令与脚本来源）。`run_pipeline.py` 仍把运行时报告写到 `out_work/gain_report.json`，不覆盖包内冻结副本。
- `selftest/selftest_report.json`：从干净副本运行 `python selftest/run_selftest.py --out selftest/selftest_report.json` 生成，记录 6 个案例、重复运行幂等性、负控 7/7、role probe、title wrap 与 `summary.ok=true`。复跑时把 `--out` 指到包外目录，不改动包内文件。
- `examples/example_case.json`：引用 `examples/paper_example.md`，内嵌 `output_contract`（7 个 required 字段与 `examples/contract_example.json`、实际 `result.json` 一致）。

## 设计取舍

**真实继承，不重画。** 页面一律用 `slides.add_slide(layout)` 建，占位符继承自版式；页码是原生 `<a:fld type="slidenum">` 域，不是写死的数字；标题与正文按主题 `major_families` / `minor_families` 分别写 `a:latin`、`a:ea`、`a:cs`。`ooxml_verify.py` 再打开保存后的包，逐页走 `slide→layout→master→theme` 并打印通过项数。

**逐页偏差独立成文件。** `page_deviations.json` 每页记录 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`；`result.json.pages[]` 带 `deviation_path` 与页码，能直接指回去。

**缺占位符就记账，不装作没事。** 模板没有图片/正文/副标题占位符时，替补框按页面尺寸比例计算，写进 `fill_log.fallbacks`，`status` 降为 `partial`。

**图和要点分两页。** 含图小节，图片页只放图与图注；该节要点另起一页。早期版本把要点塞进图片页，覆盖正文占位符，那是内容丢失，不是排版瑕疵。

**导出比对按字符算，溢出显式阻断。** 中文换行会把词切断，按 token 比会得到假 drift；改用字符多重集，阈值 0.9 才有意义。`fit_text` 的降字号阶梯与最终字号写进 `fill_log`；仍不 fit 时 `batch_check` 报 blocking overflow，不静默压缩。

**没有转换器就说 unknown。** 机器上没有 LibreOffice、也没有 PowerPoint COM 时，`render_diff` 明确写 `unknown` 并给原因；有 PDF 后逐页渲染 PNG，写 `render_checklist.json`，非空、文字覆盖、图片数、标题断行逐项检查。

## 目录

```
SKILL.md                 入口：适用/不适用、步骤、状态语义、自查
RUBRIC.md                五维评分映射矩阵（本地口径，不是官方分数）
run_pipeline.py          一条命令跑完，输出卫生 + result.json 骨架先行
probe_template.py        模板探测：尺寸、主题三族字体、版式、占位符、角色匹配
plan_pages.py            论文 → 页计划（角色、版式、要点、图、来源行号）
fit_text.py              字号阶梯与行高估算
fill_slots.py            填充：继承占位符、主题字体三族、原生页码域、等比图片
batch_check.py           逐页体检：版式/溢出/越界/比例/图号/页码/重叠
deviation_report.py      逐页偏差：format_fit / 继承链 / 有效字号 / 几何审计
ooxml_verify.py          slide→layout→master→theme 与主题六槽校验
render_diff.py           真实导出 PDF + 逐页 PNG 清单
baseline_compare.py      stock / template 两个基线 + 五维量化增益
contract_guard.py        输出契约校验
compliance_check.py      六项合规扫描
pptlib.py                共用工具：解析论文、读写 JSON、度量与指纹
references/              模板准备与版面规则
selftest/                六案例重复自检、负控与模板变体探针
examples/                示例模板生成脚本、示例论文与 example_case.json
gain_report.json         包根冻结证据：基线对照、步骤/耗时/轮次、复算来源
selftest/selftest_report.json  干净副本自测报告（6 案例、负控 7/7）
```

## 实测数据（示例论文，8 页，同页计划）

| 指标 | stock 基线 | 仅套模板基线 | 本包 |
| --- | ---: | ---: | ---: |
| 页数 | 8 | 8 | 8 |
| 六项逐页判定 | 30/48 | 36/48 | 48/48 |
| 版式匹配率 | 0.00 | 0.75 | 1.00 |
| 含图页 | 0 | 0 | 1 |
| 告警数 | 18 | 12 | 0 |
| blocking | 1 | 1 | 0 |
| 最小字号 | — | — | 10 pt |
| OOXML 关系链 | 未校验 | 未校验 | 38/38 |

五维加权差（对仅套模板基线）为 `0.5125`；这是本地映射值，不是平台得分。数字来自包根 `gain_report.json`，可用 `baseline_compare.py` 重跑复算；步骤数、各步耗时与轮次记录在同一文件的 `steps`、`timing`、`rounds` 中。

## 已知边界

见 `LIMITS.md`。最要紧的三条：无转换器时导出比对只能 `unknown`；字号是按度量估算的，不看真实字宽表；只处理"一个模板 + 一篇文本"，不做多模板合并与视觉设计。