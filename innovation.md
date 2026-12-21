# 创新点与单因素消融

## 一、把"继承"变成可测量的事实，而不是宣称

绝大多数"套模板"工具的做法是把模板当背景图：截一张母版图当底，再把文字框摆上去。这样成稿在 PowerPoint 里一改母版就散架，而且无法验证。

这里反过来：页面用 `slides.add_slide(layout)` 建，占位符来自版式；字体从 `theme1.xml` 的 major/minor 读；然后**度量子类继承比例**——每页的 `inheritance_ratio = 占位符数 / 形状总数`，示例稿均值 0.512，基线稿 1.000（因为它一张幻灯片的每个形状都来自占位符，但它用的是错的版式）。

配合 `layout_match_rate`（每页版式是否等于计划版式）一起看才有意义：基线继承比例更高，版式匹配率却是 0.00；本包继承比例低一些，版式匹配率 1.00。**只报一个数就会骗人，所以两个数一起报。**

## 二、用"导出后的字符多重集"抓肉眼看不见的裁切

`inside_page` 这个检查是这道题里最便宜也最值钱的一条：形状只要超出页面 0.05 in，导出的 PDF 就会裁掉超出部分。在 pptx 里看，文字一个不少；导出后看，每行末尾少几个字。人眼几乎抓不到——因为缺的是行尾。

所以检查分两层：几何层（`batch_check.inside_page`，看 `left/top/right/bottom` 是否越界）和像素层（`render_diff` 的字符多重集覆盖率）。这个缺陷 D-08 就是这样被抓到的：4:3 模板上替补框右缘到了 12.55 in，而页面只有 10 in，覆盖率为 0.897，刚好跌破 0.9，`text_drift` 报出来，追下去才发现替补框写死了英寸。

字符多重集而不是分词，也是被中文逼出来的：换行会把"聚集，两种机制"切成两段，按 token 比会得到一堆假差异；按字符比，缺一个字就是一个字。

## 三、把"降级"做成状态机，而不是 try/except

四种状态各有明确触发条件，写在 `run_pipeline.py` 里、由自检案例固定住：

- `pass`：无 blocking、`fill_log` 无 `fallbacks`、导出实测通过
- `partial`：有 `fallbacks` 或导出 `unknown`，但成稿完整、无 blocking
- `fail`：有 blocking（溢出、越界、比例失真、导出后文字丢失、契约不满足）
- `failed`：流程抛错，`result.json` 带 `error` 与 `traceback`

关键点是 `partial` **永远不算 `all_pass`**。这条看起来只是措辞，实际上决定了工具会不会自欺：模板缺占位符时，最省事的做法是"用替身形状顶上，然后报 pass"；这里必须报 `partial`，并把 9 条替补记录摆在 `uncertainties` 里。压力案例就是为了证明这条规则真的会在需要时触发。

配套的是 `unknown` 的纪律：本机没有 LibreOffice 也没有 PowerPoint 时，`render_diff` 只写 `unknown` 和原因，`ok=null`，绝不用"应该没问题"替代证据。宁可少说一句，也不多说一句。

## 四、单因素消融表（v0.11.19，绑定包内证据）

以下每行只改变一个因子，其余输入/配置保持一致；证据文件均位于本冻结包内，SHA256 按最终 v0.11.19 包内文件计算。真实同模型同权限双 Agent 臂仍缺，`gain_report.json` 保持 `mode=non-agent`、`agent_gain_status=non-agent`、`usage_gain=0`，本节不把脚本基线当作 Agent 臂。

| 改动因子 | 对照设置 | 对照结果 | 处理结果 | 证据文件 | 证据文件 SHA256 |
| --- | --- | --- | --- | --- | --- |
| `font_metrics_engine` | 同一文本与同一 6×2 in 盒子，仅将字体度量引擎从 em 回退模型切到 Windows 实时解析的 Arial 的 FreeType 实测 advance/bbox | em_estimate / model_only：24 pt，estimated_height_in=0.813，line_factor=1.22，ink_factor=1.22 | freetype_advance / measured：24 pt，estimated_height_in=0.807，line_factor=1.281，ink_factor=1.14，font_family=Arial，font_missing=false | `template_matrix_results.json` | `dd967993a03b114a805517c059388810bfdc8232351a43c8632ff727e37f3c35` |
| `theme_font_availability` | 同一 16:9 模板几何与论文，仅把 theme1.xml 字体族改为本机不存在的 MissingFontFamilyXYZ | normal_16x9：status=pass，all_pass=true，failures=[]，limits=0，font_audit.ok=true | missing_font：status=partial，all_pass=false，failure_checks=[font_substitution(level=degraded)]，limits=1（font substitution/metric fallback），font_audit.ok=false | `template_matrix_results.json` | `dd967993a03b114a805517c059388810bfdc8232351a43c8632ff727e37f3c35` |
| `placeholder_richness` | 同一 4:3 页面尺寸与论文，仅移除模板的正文/副标题/图片占位符，只保留 Blank 与 Title Only 版式 | target_4x3：status=pass，all_pass=true，failures=[]，limits=0，page_count=8，pdf_page_count=8 | minimal_no_body：status=partial，all_pass=false，failure_checks=[placeholder_missing(level=degraded)]，limits=14，page_count=8，pdf_page_count=8 | `template_matrix_results.json` | `dd967993a03b114a805517c059388810bfdc8232351a43c8632ff727e37f3c35` |
| `slide_aspect_ratio` | 同一示例论文与同一正常风格模板，仅把页面尺寸由 16:9（13.333×7.5 in）改为真正 4:3（10×7.5 in） | normal_16x9：status=pass，deck_ratio=1.7777，pdf_ratio=1.7777，page_count=pdf_page_count=8 | target_4x3：status=pass，deck_ratio=1.3333，pdf_ratio=1.3333，page_count=pdf_page_count=8 | `template_matrix_results.json` | `dd967993a03b114a805517c059388810bfdc8232351a43c8632ff727e37f3c35` |
| `empty_paper_failure_exit` | 同一失败契约与回归入口，仅将论文输入从有效示例切换为空论文/无有效内容 | 示例论文主案例：selftest 6/6 expectations_met，status=pass；四类矩阵正常模板 8/8 页 pass | empty_no_target：status=failed，failure_checks=[EMPTY_PAPER]，deck_written=false，pages=[]；empty_target_3：status=failed，failure_checks=[EMPTY_PAPER, slide_count_infeasible]，pages=[] | `selftest/selftest_report.json` | `4b5e8b07298a9b7d280cea75ab59bf52812e416db100f1a254448d4931753404` |

复跑命令（包根目录执行，输出写到包外目录；`selftest` 只作自测，不计为外部验收）：

```bash
python template_matrix.py --repeat 3 --out <outside-dir>/template_matrix_results.json
python selftest/run_selftest.py --repeat 1 --out <outside-dir>/selftest_report.json
python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out <outside-dir>/gain_report.json
```

证据索引只指向当前包内文件和当前证据目录，不含任何旧外部证据目录路径。
