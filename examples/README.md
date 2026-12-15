# 示例

## 为什么模板和配图不在包里

`template_example.pptx` 与 `figure_example.png` 是二进制文件，平台的资源上限只允许 UTF-8 文本，所以它们不随包提交，而是由脚本在运行时生成。好处除了合规，还有一点：示例永远与代码同版本，不会出现"示例是三个月前生成的"。

## 生成

```
python examples/build_example_template.py --out-dir /tmp/ppt-template-fitter-examples
```

默认输出目录是系统临时目录下的新目录；不会写进包。产物：

| 文件 | 说明 |
| --- | --- |
| `/tmp/ppt-template-fitter-examples/template_example.pptx` | 16:9（13.333 × 7.5 in），python-pptx 自带模板，11 个版式；`Title Slide` 改名为 `封面`、`Title and Content` 改名为 `正文页`；主题字体 major/minor 均为 `Calibri` |
| `/tmp/ppt-template-fitter-examples/figure_example.png` | matplotlib 生成的示例图（2.5 : 1），供图片页使用 |

## 跑示例

```
cp examples/paper_example.md /tmp/ppt-template-fitter-examples/
python run_pipeline.py /tmp/ppt-template-fitter-examples/template_example.pptx \
  /tmp/ppt-template-fitter-examples/paper_example.md out --case-id demo
```

真实输出：

```
status=pass pages=8 failures=0 uncertainties=0
```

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

`paper_example.md` 展示了全部约定：`#` 题目、`作者：` 行、`##` 章节、`-` 列表要点、`![](figure_example.png)` 图片、`**图 1.**` 图注。图片路径相对论文文件解析；上面的命令先把论文复制到生成目录，所以示例图与论文在同一目录。

## 自己换一套

1. 把自己的模板放到任意位置，`python probe_template.py 你的模板.pptx --out out/template_map.json`，先看 `roles` 是否都命中。
2. 按 `paper_example.md` 的结构写自己的论文。
3. `python run_pipeline.py 你的模板.pptx 你的论文.md out --case-id 你的编号`。
4. 若状态是 `partial`，看 `result.json.uncertainties`：多半是模板缺某个占位符，`references/template_prep.md` 有对应说明。