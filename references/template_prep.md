# 模板准备与探测规则

## 模板需要满足什么

一份能用的模板至少要满足三条，缺了会记录降级或明确失败而不是静默忽略：

| 项 | 最低要求 | 缺了会怎样 |
| --- | --- | --- |
| 页面尺寸 | `prs.slide_width/height` 有值（所有 pptx 都有） | 不会缺 |
| 版式 | 至少一个带标题占位符的版式 | `plan_pages` 找不到版式即报错退出（不生成空稿） |
| 正文占位符 | 某个非标题占位符类型含 `BODY` 或 `OBJECT` | 回退正文框按目标页标题实际 bbox 下移安全间距、避让标题左右安全边与页脚/画布边界后完整填充，记 `fallbacks` 与 `degradations.placeholder_missing`，有效成稿仍 `pass` |
| 图片占位符 | 某个占位符类型含 `PICTURE` | 图片按 placeholder 之外的方式插入，记 `fallbacks`，有效成稿仍 `pass` |
| 副标题占位符 | 封面版式含 `SUBTITLE` | 封面作者/副标题写入标题下方回退文本框，记 `fallbacks` |
| 主题字体 | `theme1.xml` 有 major/minor latin | 用 `Microsoft YaHei` 兜底并注明；本机缺字体记 `font_substitution` degradation |

## 建议的版式命名

角色匹配按占位符类型与几何位置打分，名字只作 tie-breaker，所以命名直白更便于复核：

| 角色 | 建议版式名 | 需要的占位符 |
| --- | --- | --- |
| `cover` | `封面` / `Cover` / `Title Slide` | `CENTER_TITLE` + `SUBTITLE` |
| `section` | `章节` / `Section` | `TITLE` |
| `content` | `正文页` / `Content` / `Title and Content` | `TITLE` + `OBJECT`/`BODY` |
| `picture` | `图片` / `Picture with Caption` | `TITLE` + `PICTURE` |

名字不命中也行：只要占位符类型与几何位置凑齐即可命中；索引只在同分时兜底。这样改过名的中文模板也能用——示例模板就是把英文版式改名成 `封面`/`正文页` 后仍能正确解析。

## 探测都读什么

```
页面尺寸     prs.slide_width / slide_height（EMU → 英寸）
主题字体     ppt/theme/theme1.xml 的 majorFont/minorFont latin typeface
主题配色     clrScheme 全部 key（accent1…dk2, lt2, hlink, folHlink）
每个版式     name、所属 master、占位符 idx/类型/名称、left/top/width/height（英寸）
角色结果     layout_index、layout_name、命中规则原文、fallback 标记、备选版式
```

探测结果里还有模板的 `sha256` 与 `slide_count`，便于判断"这次跑的模板还是不是上次那个"。

## 常见模板问题

- **母版里塞了图**（校徽、底纹）：保留，不重排。它们不是占位符，`inheritance_ratio` 会因此略低，属正常。
- **占位符重叠**：模板自身把标题与正文摆得靠很近时，`batch_check` 的 `overlap` 会报 blocking。先修模板，别在填充阶段改版式。
- **版式里有空占位符**：成稿里若没填，`empty_placeholder` 报 warning。要么填，要么在模板里删掉。
- **字体是未知字体**：写进成稿的是字体名，PowerPoint 会替换；导出 PDF 用的是本机替换字体，换机器可能不同（见 `LIMITS.md`）。

## 用示例模板起步

```
python examples/build_example_template.py --out-dir <outside-dir>
```

生成两个文件：`<outside-dir>/template_example.pptx`（16:9，11 个版式，`封面`/`正文页` 已改名）与同目录的 `figure_example.png`（matplotlib 生成的示例图）。默认写到系统临时目录，不写包内；这两个文件不入包（二进制不合规），需要时重新生成即可。