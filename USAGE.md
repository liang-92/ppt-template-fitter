# 使用说明（v0.11.23）

所有命令都在包根目录执行。Python 3.13 实测；直接依赖固定在 `requirements.txt`：`python-pptx==1.0.2`、`PyMuPDF==2.2`（可选：缺失时回退 `pdftotext` 或报告 `unknown`，几何未测记入 `verification_limited`，有效成稿仍为 `pass`）、`matplotlib==3.11.2`、`numpy==2.5.5`、`Pillow==13.0.0`、`lxml==6.2.1`。导出比对默认用 `PyMuPDF`；Windows 的 PowerPoint COM 还需要 `pywin32`，它不在必需依赖内，缺省走 LibreOffice。

```text
python -m pip install -r requirements.txt
```

## 场景一：一条命令做完

```
python run_pipeline.py [template.pptx] [paper.md|paper.pdf|paper.docx] [out_dir] \
  [--case case.json] [--out-dir DIR] [--case-id ID] [--contract contract.json] \
  [--slide-count N] [--adapt source.pptx] [--converter auto|libreoffice|powerpoint-com|none]
```

位置参数保持兼容；`--case <case.json>` 读取 `template/template_path/template_pptx`、`paper/paper_path/paper_pdf/paper_md/material`、`contract/output_contract`、`deck.max_pages/target_pages/slide_count` 与 `case_id`，相对路径按 case.json 目录解析。case 未给路径时在 case 目录递归找唯一 `.pptx` 与论文文件（排除 `starting_deck`、`adapt` 与输出/工作目录），多候选时按名称含 `template/paper/slide/deck` 优先，否则结构化 `bad_input` 列出候选。`out_dir` 依次取 `--out-dir`、位置参数、case `out_dir`、`PPT_FITTER_OUT_DIR`/`OUT_DIR`，默认 `/app/output`；未给输入时自动探测 `/input/input/case.json` 与 `/input/case.json`。

真实输出（示例模板 + 示例论文）：

```
status=pass pages=8 failures=0 uncertainties=0
```

论文为 `.pdf`/`.docx` 时抽取结果缓存到 `work/paper_source.json`（`method`、`source_sha256`、`pages`、`warnings`、`limits`），抽取 warning 写入 `result.json.warnings` 但不把有效成稿降为 `partial`。`out_dir` 下最终只留允许的文件（当前环境未生成 PDF 时不出现 `presentation.pdf`）：

```
presentation.pptx  presentation.pdf  result.json
```

中间件在 `out_dir` 同级的 `work`：`template_map.json`、`page_plan.json`、`fill_log.json`、`deck_check.json`、`page_deviations.json`、`overflow_compression.json`、`ooxml_chain.json`、`adaptation_evidence.json`、`render_diff.json`、`render/`、`gain_report.json`。`out_dir` 里若原有旧稿、旧 PDF、日志等普通文件，启动时会移入 `work/quarantine/` 并记入 `result.json.output_hygiene.quarantined`，最终保留允许的交付文件；最终 PDF 复验可读后由 `result.export_pdf` 指向。没有可靠转换器时 `pdf_path`/`export_pdf` 为空、`pdf_page_count=0`、`pdf_status=not_generated`、`export_verified=false`，有效 pptx 仍为 `status=pass`。运行时 `gain_report.json` 写在这里；包根目录的 `gain_report.json` 是发布冻结副本，可用 `python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out gain_report.json` 复算。`result.json` 先写骨架，异常也保留；缺输入或非法 contract JSON 返回 2，但仍写 `status=failed` 的 `result.json`（含 `evidence`/`notes` 与 `pages=[]` 等失败契约字段）；空论文写 `EMPTY_PAPER`/`NO_SECTION` 失败且不生成封面。

`result.json` 关键字段：`status`（有效成功路径为 `pass`，`all_pass=true`，`failures=[]`）、`warnings`、`degradations`、`limits`、`uncertainties`、`verification_limited`、`export_verified`、`pdf_status`、`font_audit`、`geometry_audit`、`template_gaps`、`status_reasons`、`page_count`、`pptx_slide_count`、`pages`、`output_hygiene`。字体替代、缺占位符回退、缺 PyMuPDF、无转换器均写入 warning/degradation/verification_limited，不把有效成稿降为 `partial`；真实溢出/越界/缺图/母版链破损/损坏 pptx/页数不符才为 `fail`/`failed`。`gain_report` 的 `mode` 固定为非 Agent 的 `non-agent`，`agent_gain_status=unverified`/`non-agent`、`usage_gain=0`；端到端双路径增益未在本轮本地复测范围内，保持非 Agent 脚本基线口径，不声称 Agent 增益。

骨架示例：

```json
{
  "case_id": "demo",
  "status": "running",
  "pptx": "/outside-dir/out/presentation.pptx",
  "page_count": null,
  "page_count_source": "unmeasured",
  "pages": [],
  "failures": [],
  "warnings": [],
  "degradations": [],
  "verification_limited": {"limited": false, "reasons": []},
  "uncertainties": [],
  "all_pass": false
}
```

## 场景二：分步跑，逐步看

```
python probe_template.py template.pptx --out work/template_map.json
python plan_pages.py paper.md work/template_map.json --out work/page_plan.json
python fill_slots.py template.pptx paper.md work/presentation.pptx --map work/template_map.json --plan work/page_plan.json
python batch_check.py work/presentation.pptx --plan work/page_plan.json --map work/template_map.json --log work/fill_log.json --out work/deck_check.json
python deviation_report.py work/presentation.pptx --plan work/page_plan.json --map work/template_map.json --log work/fill_log.json --out work/page_deviations.json
python ooxml_verify.py work/presentation.pptx --out work/ooxml_chain.json
python render_diff.py work/presentation.pptx work/render --out work/render_diff.json
```

分步跑的好处：`page_plan.json` 可以手改成想要的分页，再交给 `fill_slots.py`；`batch_check.py` 可以单独拿去审一份人工做的稿子（`--plan`/`--map`/`--log` 都可省）。

## 场景三：只想要体检报告

```
python batch_check.py presentation.pptx --out deck_check.json
```

没有计划文件时，版式一致性、标题一致性与图号断档这三项会写 `null` 或跳过，其余检查（溢出、越界、比例、页码、重叠、空占位符）照常给结论。

## 论文输入格式

- `.md` / `.markdown` / `.txt` / `.tex`：保持下方 Markdown/纯文本语法与原解析行为。
- `.pdf`：按 PyMuPDF/fitz → `pdftotext -layout` → `environment/resources.yaml` 中声明的 `pdf-text-tool`/`pdf-render-tool` → `pypdf` 顺序抽取文本；按字号/全大写/编号/短行推断 H1/H2 标题与首行题目。无文本层返回 `status=failed`、`bad_input.code=NO_TEXT_LAYER`、rc=2。PDF 图片不强行提取，Figure/Table 题注只生成文本锚点，页面与偏差记录标记 `source_has_figures_unavailable`，不触发 `missing_image_source`。
- `.docx`：不依赖 `python-docx`，直接读 zip 的 `word/document.xml`，按 `w:pStyle` Heading1/2/3 推层级并拼接 `w:t`，`w:numPr` 作要点；`word/media/*.png|jpg` 仅在图片数与 Figure 题注一一对应时抽取到 `work/assets` 并挂到对应小节，否则只记 limits，不生成错图。
- 有明确内容缺失或无法解析（如 PDF 无文本层、DOCX 空正文/坏包）才 `failed`；可用的 PDF/DOCX 成稿与抽取 warnings 保持 `status=pass`。

## 论文格式约定

```
# 汇报题目
作者：……

## 研究背景
正文段落。列表要点优先于段落取句。

- 一条要点
- 另一条要点

## 结果
![](fig1.png)

**图 1.** 图注文字。

## 结论
……
```

- `#` 第一行标题作为封面标题，紧随其后含"作者"的行作为副标题。
- `##` 每个标题一页（含图的小节例外：图片页 + 要点页）。
- `-` 列表是首选要点；没有列表时按 `。！？；.!?` 切句并原样搬运，保护小数与数字 token，同时记录来源行号。
- Markdown pipe table（`| 表头 | ... |` + `| --- | ... |` + 数据行）解析为独立 table 页，表头/单元格写入原生表格；紧随的 `**表 N.**` 或 `**Table N.**` 作为表题。每页自动生成演讲者备注写入 notes slide。
- `![](path)` 图片路径相对论文文件所在目录解析。
- `**图 N.**` 紧跟图片，作为图注；编号缺失时按出现顺序补 `图 N. `。

## 常用参数

| 参数 | 默认 | 说明 |
| --- | --- | --- |
| `--map` | 自动探测 | 复用已有 `template_map.json`，跳过探测 |
| `--plan` | 自动规划 | 复用已有 `page_plan.json`，按手改的分页填 |
| `--keep-template-slides` | 关 | 保留模板自带的示例页（默认清空） |
| `--contract` | 无 | 传入契约 JSON 时校验 `result.json` 字段完备性 |
| `--case-id` | 论文文件名 | 写进 `result.json.case_id` |
| `--case` | 无 | 读取 case.json 的模板/论文/契约/页数并自动发现输入 |
| `--out-dir` | `/app/output` | 输出目录；优先级高于位置参数与 case 的 `out_dir`；也支持 `PPT_FITTER_OUT_DIR`/`OUT_DIR` |
| `--slide-count` | case 的 `deck` 页数或规划公式 | 目标页数硬约束 |

## 常见结果怎么读

| 结果 | 通常原因 | 怎么办 |
| --- | --- | --- |
| `status=pass`，`degradations` 含 `placeholder_missing` | 模板缺副标题/正文/图片占位符，已用回退框完整填充 | 可换带对应占位符的模板；当前成稿仍有效 |
| `status=pass`，`degradations` 含 `font_substitution` | 本机缺精确字体，已按字体栈回退并记录 | 可安装模板字体；当前成稿仍有效 |
| `status=pass`，`verification_limited.limited=true` | 缺 PyMuPDF 或无转换器导致几何/PDF 未测 | 安装依赖或转换器后复跑以取得导出证据 |
| `status=fail`，`failures` 里有 `overflow` | 该页文字确实放不下 | 拆页（`page_plan.json` 里把要点分到两页）或缩写要点 |
| `status=fail`，`failures` 里有 `inside_page` | 形状超出页面，导出会被裁 | 检查模板占位符位置，或让替补框按比例重算 |
| `status=fail`，`failures` 里有 `render_text_drift` | 导出后该页文字覆盖 < 0.9 | 看 `render_diff.json` 的 `missing_characters`，通常是裁切或字体缺字 |
| `status=fail`/`failed`，`failures` 里有 `missing_image_source`/`pipeline_exception` | 缺图、损坏 pptx 或结构链破坏 | 修复输入或模板，不得忽略 blocking |

## 自检与合规

包内冻结了 `selftest/selftest_report.json`（6 主案例 + `paper_sources` 8/8 + `fallback_geometry_regression` 4/4 + `status_semantics_regression` 6/6 + 附加状态/环境/负例断言 + 8 项边界回归）、`template_matrix_results.json` 与包根 `gain_report.json`（三态真实渲染基线对照、单因素消融、步骤/耗时/轮次与三态输出路径）。复跑时把报告写到包外，运行前后包内文件数与总字节不变：

```
python selftest/run_selftest.py --out <outside-dir>/selftest_report_recheck.json
python template_matrix.py --repeat 3 --out <outside-dir>/template_matrix_results_recheck.json
python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out <outside-dir>/gain_report_recheck.json
python compliance_check.py . --report <outside-dir>/compliance_report_recheck.json
python contract_guard.py --result <outside-dir>/out/result.json --contract examples/example_case.json
```

`run_selftest.py` 的判定口径是**幂等**而非"字节相同"：pptx 是 zip，写入时间戳会让字节不同，所以比较 `deck_fingerprint`（版式名、每个形状的 id/位置/尺寸、全部文字）。上述复跑命令只写包外临时路径；包内 `selftest_report.json`、`template_matrix_results.json` 与 `gain_report.json` 是干净副本实际运行后冻结的发布证据，不是手填数字。