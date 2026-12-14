# 使用说明

所有命令都在包根目录执行。Python 3.10+，依赖 `python-pptx`、`Pillow`；导出比对另外需要 `PyMuPDF`，Windows 上还需要 `pywin32`（PowerPoint COM）。缺哪个，对应的能力就写 `unknown`，不会中断其余步骤。

## 场景一：一条命令做完

```
python run_pipeline.py <template.pptx> <paper.md> <out_dir> [--case-id ID] [--contract contract.json]
```

真实输出（示例模板 + 示例论文）：

```
status=pass pages=8 failures=0 uncertainties=0
```

`out_dir` 下会得到：

```
deck.pptx  template_map.json  page_plan.json  fill_log.json
deck_check.json  render_diff.json  deck.pdf  result.json
```

`result.json` 的骨架：

```json
{
  "case_id": "demo",
  "status": "pass",
  "pages": [{"page": 1, "role": "cover", "layout": "封面", "render": "matched", "render_text_coverage": 1.0}],
  "failures": [],
  "uncertainties": [],
  "all_pass": true,
  "elapsed_sec": 8.4,
  "environment": {"python": "3.13.16", "converter": "powerpoint-com"}
}
```

## 场景二：分步跑，逐步看

```
python probe_template.py template.pptx --out out/template_map.json
python plan_pages.py paper.md out/template_map.json --out out/page_plan.json
python fill_slots.py template.pptx paper.md out/deck.pptx --map out/template_map.json --plan out/page_plan.json
python batch_check.py out/deck.pptx --plan out/page_plan.json --map out/template_map.json --log out/fill_log.json --out out/deck_check.json
python render_diff.py out/deck.pptx out --out out/render_diff.json
```

分步跑的好处：`page_plan.json` 可以手改成想要的分页，再交给 `fill_slots.py`；`batch_check.py` 可以单独拿去审一份人工做的稿子（`--plan`/`--map`/`--log` 都可省）。

## 场景三：只想要体检报告

```
python batch_check.py deck.pptx --out deck_check.json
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

```
python selftest/run_selftest.py            # 两案例 × 三次；--keep 保留产物
python baseline_compare.py template.pptx paper.md out --out selftest/gain_report.json
python compliance_check.py . --report compliance_report.json
```

`run_selftest.py` 的判定口径是**幂等**而非"字节相同"：pptx 是 zip，写入时间戳会让字节不同，所以比较 `deck_fingerprint`（版式名、每个形状的 id/位置/尺寸、全部文字）。