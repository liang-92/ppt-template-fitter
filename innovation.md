# 创新点与单因素消融

## 一、把"继承"变成可测量的事实

模板不是背景图。页面用 `slides.add_slide(layout)` 建，占位符来自版式；字体从 `theme1.xml` 的 major/minor 读；`ooxml_verify` 再打开保存后的 OPC 包，逐页核对 `slide→layout→master→theme` 与原生 `a:fld type="slidenum"` 页码域。

同时度量两个互补指标：每页 `inheritance_ratio = 占位符数 / 形状总数` 与 `layout_match_rate`（每页版式名等于计划版式且内容落在正确槽位）。只报一个数会掩盖"继承自错误版式"或"版式名对但内容错位"的问题，因此两个数一起报告。

## 二、用几何与导出后字符多重集抓肉眼看不见的裁切

`batch_check.inside_page` 检查形状是否超出页面 0.05 in，`overflow` 检查文字是否超出盒子 102 %，`picture_crop` 检查是否残留自动 `a:srcRect` 裁剪，`picture_aspect` 检查图片比例偏差是否超过 1 %。导出后 `render_diff` 再以字符多重集核对文本覆盖率、逐页图片数与标题断行；中文换行会切断词，按字符比缺失字更直接。几何层与像素层互为兜底，不依赖肉眼。

## 三、交付质量与环境验证完成度分离

四种状态由 `run_pipeline.py` 与自检固定：

- `pass`：最终 `presentation.pptx` 已生成且可由 python-pptx 打开、页数与目标一致、结构继承链与占位符继承有效、无 blocking 内容缺失/实际溢出/越界/缺图或横向拉伸、落位与输出卫生通过；`all_pass=true`，`failures=[]`。
- `fail`：存在 blocking 缺陷（实际溢出/越界/重叠、缺图源、目标页数不符、输出卫生失败、转换器存在但导出失败等）。
- `failed`：流程抛错或输入为空/损坏，不伪造成稿。
- `partial`：保留为兼容枚举，不再用于字体替代、缺占位符回退、缺 PyMuPDF 或无转换器等环境/交付调整。

关键纪律：有效成稿 + 环境受限仍为 `pass`，但所有限制必须显式落盘到 `warnings`、`degradations`、`uncertainties`、`limits` 或 `verification_limited`。字体替换写 `font_substitution`，占位符完整回退写 `placeholder_missing`，无转换器写 `render_unmeasured` 且 `pdf_path`/`export_pdf` 为空、`pdf_page_count=0`、`pdf_status=not_generated`、`export_verified=false`、`render=unknown`；缺 PyMuPDF 写 `geometry_unmeasured`。反过来，真实缺陷绝不能被 warning 掩盖：损坏 pptx、母版结构链破坏、真实溢出、缺图仍判 `fail`/`failed`。

## 四、v0.11.23 增量

- 正文回退几何：`fill_slots.fallback_body_box()` 基于目标页标题占位符实际 bbox 计算可用正文区，正文框 top 在标题 bottom 加安全间距之后、左右不越出标题安全边、底部避开页脚/页码带与画布安全区；标题置顶模板旧框已安全时保持原几何，正常 body/content 占位符模板不进入该分支。
- 可读性与门禁：仅回退文本框路径使用 9 pt 起的扩展字号阶梯；极端剩余高度仍不足时按末尾收缩最长要点并记 `fallback_text_trimmed`，不向上覆盖标题；`placeholder_missing` 仍为非阻断 degradation/limit，真实人为重叠/越界/缺页/母版破坏继续由 `batch_check` 阻断。
- 回归与证据：`fallback_geometry_regression` 4/4 并入包内 selftest，覆盖版心居中最小模板 5 页 pass、标题置顶最小模板 5 页 pass、人为重叠/越界负例仍 blocking 以及正常正文占位符几何不变；`fill_log.body/table` 记录 `fallback_geometry` 供逐页回查。

## 五、v0.11.22 增量（保留）

- 输入分派与 `--case`：`input_sources.py` 统一 PDF/DOCX 抽取、标题推断、题注锚点、抽取缓存 `work/paper_source.json` 与 case 字段别名/目录自动发现；位置参数兼容，`--out-dir`/环境变量/默认 `/app/output` 与 `--slide-count` 继承 case 页数。
- PDF 文本抽取按 PyMuPDF/fitz → `pdftotext -layout` → 环境清单工具 → `pypdf` 顺序回退；无文本层返回结构化 `NO_TEXT_LAYER`，不伪造正文；PDF 图片不强行提取，Figure/Table 题注仅作 `source_has_figures_unavailable` 文本锚点；DOCX 直接读 `word/document.xml`，媒体仅在数量与图题一一对应时抽取。
- 状态语义保持：抽取 warnings/limits 与已有字体/占位符/转换器/几何限制均写入辅助字段，不改变有效成稿 `status=pass`；真实损坏、溢出、缺图、母版破坏、空论文、缺版式仍 `fail`/`failed`。
- 回归扩展：`paper_sources` 8/8 与 `status_semantics_regression` 6/6 并入 `selftest/run_selftest.py`，覆盖最小 PDF/DOCX、`--case` 自动发现、环境变量默认输出与状态语义正负例。

## 六、v0.11.21 增量（保留）

- 状态语义拆分：`run_pipeline.py`、`ooxml_verify.py`、`contract_guard.py`、`batch_check.py`、`adaptation_audit.py` 与 `SKILL.md` 同步；结构链破损保持 blocking，占位符/主题字体审计 warning 改为非阻断 advisory。
- 回归扩展：`selftest/run_selftest.py` 新增 `converter_unavailable`、`contract_guard_warning_policy`、`status_negative_regression`；`pymupdf_fallback`、缺字体边界、极简模板、adapt 案例与四类模板矩阵同步为新语义；真实溢出、缺图、母版链破坏、损坏 pptx 仍失败。
- 证据：`selftest/selftest_report.json` 与 `template_matrix_results.json` 由最终代码在干净工作目录重跑生成；`gain_report.json` 同步重新运行并注入单因素消融表；`mode=non-agent`、`agent_gain_status=non-agent`、`usage_gain=0`。

## 七、单因素消融表（v0.11.23，绑定当前冻结包内证据）

以下每行只改变一个因子，其余输入与配置保持一致；证据文件均位于本冻结包内，SHA256 按最终 v0.11.23 包内文件计算。端到端双路径增益未在本轮本地复测范围内；`gain_report.json` 保持 `mode=non-agent`、`agent_gain_status=non-agent`、`usage_gain=0` 的非 Agent 脚本基线口径，不声称 Agent 增益。

| 改动因子 | 对照设置 | 对照结果 | 处理结果 | 证据文件 | 证据文件 SHA256 |
| --- | --- | --- | --- | --- | --- |
| `font_metrics_engine` | 同一文本与同一 6×2 in 盒子，仅将字体度量引擎从 em 回退模型切到本机 fc-match 解析到的 Liberation Sans 的 FreeType 实测 advance/bbox | em_estimate / model_only：24 pt，estimated_height_in=0.813，line_factor=1.22，ink_factor=1.22 | freetype_advance / measured：24 pt，estimated_height_in=0.851，line_factor=1.405，ink_factor=1.149，font_family=Liberation Sans，font_missing=false | `template_matrix_results.json` | `08a1d463a8016635668360957568b859d45612636b740004831e626ba26d70ae` |
| `theme_font_availability` | 同一 16:9 模板几何与论文，仅把 theme1.xml 字体族改为本机不存在的 MissingFontFamilyXYZ | normal_16x9：status=pass，all_pass=true，failures=[]，degradation_checks=[]，limits=0，font_audit.ok=true，pdf_page_count=8 | missing_font：status=pass，all_pass=true，failure_checks=[]，degradation_checks=[font_substitution]，limits=1，warning_count=1，font_audit.ok=false，pdf_page_count=8 | `template_matrix_results.json` | `08a1d463a8016635668360957568b859d45612636b740004831e626ba26d70ae` |
| `placeholder_richness` | 同一 4:3 页面尺寸与论文，仅移除模板的正文/副标题/图片占位符，只保留 Blank 与 Title Only 版式 | target_4x3：status=pass，all_pass=true，failures=[]，degradation_checks=[]，limits=0，page_count=8，pdf_page_count=8 | minimal_no_body：status=pass，all_pass=true，failure_checks=[]，degradation_checks=[placeholder_missing]，limits=14，warning_count=10，page_count=8，pdf_page_count=8 | `template_matrix_results.json` | `08a1d463a8016635668360957568b859d45612636b740004831e626ba26d70ae` |
| `slide_aspect_ratio` | 同一示例论文与同一正常风格模板，仅把页面尺寸由 16:9（13.333×7.5 in）改为真正 4:3（10×7.5 in） | normal_16x9：status=pass，deck_ratio=1.7777，pdf_ratio=1.7777，page_count=pdf_page_count=8 | target_4x3：status=pass，deck_ratio=1.3333，pdf_ratio=1.3333，page_count=pdf_page_count=8 | `template_matrix_results.json` | `08a1d463a8016635668360957568b859d45612636b740004831e626ba26d70ae` |
| `empty_paper_failure_exit` | 同一失败契约与回归入口，仅将论文输入从有效示例切换为空论文/无有效内容 | 示例论文主案例：selftest 6/6 expectations_met，status=pass；四类矩阵正常模板 8/8 页 pass | empty_no_target：status=failed，failure_checks=[EMPTY_PAPER]，deck_written=false，pages=[]；empty_target_3：status=failed，failure_checks=[EMPTY_PAPER, slide_count_infeasible]，pages=[] | `selftest/selftest_report.json` | `c62adff91dbe1778aeb13790c3ac7536dfb42ea5e7dc5af350098ccfee3c04e2` |
| `converter_availability` | 同一 16:9 模板与示例论文，仅将转换器从 auto（LibreOffice）切到 none（无转换器） | normal_16x9：status=pass，all_pass=true，failures=[]，pdf_page_count=8，export_verified=true | converter_unavailable：status=pass，all_pass=true，failures=[]，degradation_checks=[render_unmeasured]，pdf_path=''，pdf_page_count=0，pdf_status=not_generated，export_verified=false，render=unknown，verification_limited.limited=true | `selftest/selftest_report.json` | `c62adff91dbe1778aeb13790c3ac7536dfb42ea5e7dc5af350098ccfee3c04e2` |

复跑命令（包根目录执行，输出写到包外目录）：

```bash
python template_matrix.py --repeat 3 --out <outside-dir>/template_matrix_results.json
python selftest/run_selftest.py --repeat 3 --out <outside-dir>/selftest_report.json
python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out <outside-dir>/gain_report.json
```

证据索引只指向当前冻结包内文件（`template_matrix_results.json`、`selftest/selftest_report.json`、`gain_report.json` 及源码/文档），不依赖旧证据目录或外部路径。