# 示例

当前包版本 v0.11.23。`examples/example_case.json` 是示例案例声明：按 case.json 目录相对路径引用同目录 `paper_example.md` 与 `contract_example.json`，并内嵌与 `run_pipeline.py` 实际 `result.json` 一致的 `output_contract`。

## 为什么模板和配图不在包里

`template_example.pptx` 与 `figure_example.png` 是二进制文件，本包只包含 UTF-8 文本文件，所以它们不随包分发，而是由脚本在运行时生成。好处除了保持纯文本，还有一点：示例永远与代码同版本，不会出现"示例是三个月前生成的"。

## 生成

```
python examples/build_example_template.py --out-dir <outside-dir>
```

默认输出目录是系统临时目录下的新目录；不会写进包。产物：

| 文件 | 说明 |
| --- | --- |
| `<outside-dir>/template_example.pptx` | 16:9（13.333 × 7.5 in），python-pptx 自带模板，11 个版式；`Title Slide` 改名为 `封面`、`Title and Content` 改名为 `正文页`；主题字体 major/minor 改写为系统已精确安装的 Liberation Sans/Noto Sans CJK（`build_example_template.py` 自动探测，避免 Linux 下默认 Calibri 被替换而产生多余降级记录） |
| `<outside-dir>/figure_example.png` | matplotlib 生成的示例图（2.5 : 1），供图片页使用 |

## 跑示例（原命令）

```
copy examples\paper_example.md <outside-dir>\paper_example.md    # Linux/macOS: cp examples/paper_example.md <outside-dir>/
python run_pipeline.py <outside-dir>/template_example.pptx \
  <outside-dir>/paper_example.md <outside-dir>/out --case-id demo
```

真实输出：

```
status=pass pages=8 failures=0 uncertainties=0
```

## 按示例 case JSON 跑（声明 output_contract）

`examples/example_case.json` 引用同目录文本论文与契约；模板和配图仍先由脚本生成到包外：

1. `python examples/build_example_template.py --out-dir <outside-dir>`，得到 `template_example.pptx` 与 `figure_example.png`。
2. 把 `examples/example_case.json`、`examples/paper_example.md`、`examples/contract_example.json` 复制到 `<outside-dir>`，与生成的图放在同一目录（论文里的 `figure_example.png` 是相对路径）。
3. 按 case 声明自动发现模板/论文并输出到默认或指定目录，再校验：

```
python run_pipeline.py --case <outside-dir>/example_case.json --out-dir <outside-dir>/out
python contract_guard.py --result <outside-dir>/out/result.json --contract examples/example_case.json
```

也可保留原位置参数命令：

```
python run_pipeline.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md \
  <outside-dir>/out --case-id example-paper-8p --contract examples/contract_example.json
python contract_guard.py --result <outside-dir>/out/result.json --contract examples/example_case.json
```

`examples/example_case.json` 的 `output_contract.required` 为 `case_id`、`status`、`pptx`、`pages`、`failures`、`uncertainties`、`all_pass`，`properties` 与 `examples/contract_example.json` 相同；`contract_guard.py` 对该示例 `result.json` 返回 `rc=0`。运行时产物和临时文件全部在 `<outside-dir>`，不会写回包内。

8 页的构成：

| 页 | 角色 | 版式 | 内容 |
| --- | --- | --- | --- |
| 1 | cover | 封面 | 题目 + 作者 |
| 2 | outline | 正文页 | 5 个章节标题 |
| 3 | content | 正文页 | 研究背景要点 |
| 4 | content | 正文页 | 方法要点 |
| 5 | picture | Picture with Caption | 图 1 + 图注 |
| 6 | content | 正文页 | 结果：关键结果（要点，与图片页分开） |
| 7 | content | 正文页 | 讨论要点 |
| 8 | conclusion | 正文页 | 结论要点 |

## 论文写法

`paper_example.md` 展示了基础约定：`#` 题目、`作者：` 行、`##` 章节、`-` 列表要点、`![](figure_example.png)` 图片、`**图 1.**` 图注。图片路径相对论文文件解析；上面的命令先把论文复制到生成目录，所以示例图与论文在同一目录。`examples/example_case.json` 里的 `paper` 字段指向同目录的 `paper_example.md`。

另支持 Markdown pipe table（`| 列1 | 列2 |`、`| --- | --- |` 与数据行），每张表生成一个独立 `table` 页并写入原生表格；紧随的 `**表 N.**` 或 `**Table N.**` 为表题。每页会根据标题、章节和要点生成演讲者备注并写入 notes slide。示例论文不含表格，因此主示例仍为 8 页；表格与备注边界样例由自测在包外动态生成并核对（6 页、`table_count=1`、`notes_pages=6`）。

## 自己换一套

1. 把自己的模板放到任意位置，`python probe_template.py 你的模板.pptx --out out/template_map.json`，先看 `roles` 是否都命中。
2. 按 `paper_example.md` 的结构写自己的论文。
3. `python run_pipeline.py 你的模板.pptx 你的论文.md out --case-id 你的编号`。
4. 若 `degradations` 含 `placeholder_missing` 或 `font_substitution`，看 `fill_log.fallbacks`/`font_audit`/`result.json`：有效成稿仍为 `pass`，可参考 `references/template_prep.md` 补充占位符或安装模板字体；若 `failures` 非空，按 blocking 项修复模板或输入。