# 使用说明

所有命令都在包根目录执行。Python 3.13 实测；直接依赖固定在 `requirements.txt`：`python-pptx==1.0.2`、`PyMuPDF==2.2`（可选：缺失时回退 `pdftotext`/平台工具或 `unknown`，不会 `failed`）、`matplotlib==3.11.2`、`numpy==2.5.5`、`Pillow==13.0.0`、`lxml==6.2.1`。导出比对默认用 `PyMuPDF`；Windows 的 PowerPoint COM 还需要 `pywin32`，它不在必需依赖内，缺省走 LibreOffice。

```text
python -m pip install -r requirements.txt
```

## 场景一：一条命令做完

```
python run_pipeline.py <template.pptx> <paper.md> <out_dir> [--case-id ID] [--contract contract.json]
```

真实输出（示例模板 + 示例论文）：

```
status=pass pages=8 failures=0 uncertainties=0
```

`out_dir` 下最终只留三个文件：

```
presentation.pptx  presentation.pdf  result.json
```

中间件在 `out_dir` 同级的 `work`（平台 `/app/output` 时自动为 `/app/work`）：`template_map.json`、`page_plan.json`、`fill_log.json`、`deck_check.json`、`page_deviations.json`、`overflow_compression.json`、`ooxml_chain.json`、`adaptation_evidence.json`、`render_diff.json`、`render/`、`gain_report.json`。`out_dir` 里若原有旧稿、旧 PDF、日志等普通文件，启动时会移入 `work/quarantine/` 并记入 `result.json.output_hygiene.quarantined`，最终保留 `presentation.pptx`、`presentation.pdf` 与 `result.json`；最终 PDF 复验可读后由 `result.export_pdf` 指向。运行时 `gain_report.json` 写在这里；包根目录的 `gain_report.json` 是发布冻结副本，可用 `python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out gain_report.json` 复算。`result.json` 先写骨架，异常也保留；缺输入或非法 contract JSON 返回 2，但仍写 `status=failed` 的 `result.json`（含 `evidence`/`notes` 与 `pages=[]` 等失败契约字段）；空论文写 `EMPTY_PAPER`/`NO_SECTION` 失败且不生成封面。`result.json` 的骨架（v0.11.17 增加 `font_audit`、`geometry_audit`、`template_gaps`、`status_reasons`；v0.11.18 增补 `template_matrix.py` / `template_matrix_results.json` 与单因素消融表；v0.11.19 增加 `picture_crop` 阻断、图片 `crop`/`all_crop_free` 证据、Windows 字体注册表解析与 `powerpoint-com` 转换器；字体拟合优先使用系统字体解析（`fc-match` 或 Windows 字体注册表）+ FreeType 实测 advance/bbox，本机无精确字体时回退 em 模型并在 `limits`/`partial` 明示；`gain_report` 的 `mode` 固定为非 Agent 的 `non-agent`，无真实双 Agent 臂时使用增益为 0）：

```json
{
  "case_id": "demo",
  "status": "running",
  "pptx": "/app/output/presentation.pptx",
  "page_count": null,
  "page_count_source": "unmeasured",
  "pages": [],
  "failures": [],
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
- `-` 列表是首选要点；没有列表时按 `。！？；.!?` 切句并原样搬运，同时记录来源行号。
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

## 常见结果怎么读

| 结果 | 通常原因 | 怎么办 |
| --- | --- | --- |
| `status=partial`，`uncertainties` 里有 `subtitle ... dropped` | 封面版式没有副标题占位符 | 换一个带 subtitle 的封面版式，或接受丢副标题 |
| `status=partial`，`uncertainties` 里有 `no picture placeholder` | 模板没有图片版式 | 模板里加一个"图片与标题"版式；替补框仍会等比放图 |
| `status=fail`，`failures` 里有 `overflow` | 该页文字确实放不下 | 拆页（`page_plan.json` 里把要点分到两页）或缩写要点 |
| `status=fail`，`failures` 里有 `inside_page` | 形状超出页面，导出会被裁 | 检查模板占位符位置，或让替补框按比例重算 |
| `status=fail`，`failures` 里有 `render_text_drift` | 导出后该页文字覆盖 < 0.9 | 看 `render_diff.json` 的 `missing_characters`，通常是裁切或字体缺字 |
| `render_diff.status=unknown` | 本机没有 LibreOffice / PowerPoint | 装其一即可实测；在此之前不声称导出正确 |

## 自检与合规

包内冻结了 `selftest/selftest_report.json`（6 主案例 + 附加断言 + 8 项边界回归）与包根 `gain_report.json`（三态真实渲染基线对照、步骤/耗时/轮次与三态输出路径）。复跑时把报告写到包外，运行前后包内文件数与总字节不变：

```
python selftest/run_selftest.py --out <outside-dir>/selftest_report_recheck.json
python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out <outside-dir>/gain_report_recheck.json
python compliance_check.py . --report <outside-dir>/compliance_report_recheck.json
python contract_guard.py --result <outside-dir>/out/result.json --contract examples/example_case.json
```

`run_selftest.py` 的判定口径是**幂等**而非"字节相同"：pptx 是 zip，写入时间戳会让字节不同，所以比较 `deck_fingerprint`（版式名、每个形状的 id/位置/尺寸、全部文字）。上述复跑命令只写包外临时路径；包内 `selftest_report.json` 与 `gain_report.json` 是干净副本实际运行后冻结的发布证据，不是手填数字。