# 评审整改回复（题 B：ppt-template-fitter）

对应意见：6 条必修 + 5 条一并交代。核心问题两条：渲染证据依赖 PowerPoint COM（Linux 平台不可复现），基线版式匹配率 0.00 太整齐。逐条给改法与实测。

## 一页结论

| 条目 | 结论 | 关键证据 |
| --- | --- | --- |
| 必修 1 COM 不可复现 | 已改：LibreOffice headless 优先，COM 仅 win32 显式探测分支；走的哪条写进 `environment.converter` | 8 页 8/8 `matched`，`converter=libreoffice`，`text_reader=pdftotext` |
| 必修 2 result.json 契约 | 属题 A，已改（见 A 包 `AUDIT_RESPONSE.md`）；本包 `status=failed` 时同样写 `result.json` | `run_pipeline.run` 的异常分支 |
| 必修 3 降字号换违规 | 属题 A，已改为全量复测 + 字号地板 | A 包 case_02 `fail` |
| 必修 4 尺寸解释 | 属题 A | — |
| 必修 5 baseline 像稻草人 | 已改：两个基线（stock / template）都写在 `baseline_compare.py`，逐页判定表 + 告警台账 + 内容映射表 | 见第三、四节 |
| 必修 6 分母不一致 | 已改：六项检查 × 8 个计划页 = 48 格，三方同分母 | stock 17/48、template 20/48、skill 48/48 |
| 一并 1 未通过项是否硬性 | 本包通过案例 0 项未过；`partial` 案例的 9 条不确定性逐条列明 | 见第五节 |
| 一并 2 渲染两端 | LibreOffice 写 PDF、Poppler `pdftotext` 读文本、PyMuPDF 数图；写读不同引擎 | `render_diff.text_reader` |
| 一并 3 环境探测 | `probes` 运行时给出 libreoffice / com / pdftotext / pymupdf / python-pptx | `result.json.environment.probes` |
| 一并 4 幂等字节级 | 已改：`normalise_package()` 固定 zip 时间戳与 core properties；三次 sha256 全等 | `A1ADF64F…58BF9` ×3 |
| 一并 5 自评 + 耗时 | 已重算 93 → 91.5；真实案例不可得，如实说明 | 见第六节 |

## 必修 1：渲染链改成 Linux 可复现，COM 只作可选分支

`render_diff.py` 现在的顺序是**先探测、再选择**：

1. `probe_converters()` 探测 `platform`、`libreoffice`（PATH + 6 个常见绝对路径）、`powerpoint_com`（`sys.platform == "win32"` 且能 import `win32com`，其他平台直接 False，连 import 都不尝试）、`pdftotext`、`pymupdf`。
2. `choose_converter(preferred)`：显式 `--converter` → 环境变量 `PPT_RENDERER` → `auto`（LibreOffice 优先，其次 COM，都没有则 None）。
3. 结果写进 `result.json.environment`：`converter`、`converter_reason`、`text_reader`、`probes`。

三条分支都实测过（同一份示例模板 + 示例论文）：

| 分支 | 命令 | 结果 |
| --- | --- | --- |
| 默认 auto | `python run_pipeline.py … out6` | `status=pass`，`converter=libreoffice`，`converter_reason=auto: libreoffice found`，8 页 8/8 `matched`，`page_box_match=true`，`text_drift_pages=[]` |
| 强制 COM（仅 Windows 本地） | `--converter powerpoint-com` | `status=pass`，`converter=powerpoint-com`，`text_reader=pdftotext` |
| 全部禁用 | `--converter none` | `status=partial`，`uncertainties=[export comparison unknown: no PDF converter available (disabled by request)…]`，**不崩、不假称 matched** |

本机实测环境：LibreOffice 26.8.3.1（`C:\Program Files\LibreOffice\program\soffice.exe`）、`pdftotext`（MiKTeX 自带）。Linux 容器上 `powerpoint_com` 恒为 false，`choose_converter` 直接走 LibreOffice；若容器连 LibreOffice 也没有，则 `converter=None` → 导出比对 `unknown` → 整题 `partial`，而不是引擎崩溃。

## 必修 5：基线定义、逐页判定、覆盖率语义

**基线是谁写的**：两个基线都由本包 `baseline_compare.py` 生成，源码在同一文件里可读可复跑。

- `baseline_stock`：python-pptx 自带 4:3 模板 + "Title and Content" 版式，每节一页、段落直灌、不换模板、不排图、不编页码、不拟合字号。
- `baseline_template`：**用给定模板**，选"正文页"（标题 + 单一正文占位符）版式，每节一页、标题写小节名、正文直灌、继承字号，同样不排图、不编页码、不拟合。

两个都给，是因为 stock 基线"不用模板"，版式匹配率天然是 0——这正是"0.00 太整齐"的怀疑来源；template 基线回答"一个正常作者拿了模板会怎样"。

逐页判定（六项检查，计划页 8 页；每格 1 分，满分 6）：

| 页 | 角色 | 计划版式 | stock 版式/得分 | template 版式/得分 | skill 版式/得分 |
| --- | --- | --- | --- | --- | --- |
| 1 | cover | 封面 | Title and Content 3/6 | 正文页 3/6 | 封面 6/6 |
| 2 | outline | 正文页 | Title and Content 3/6 | 正文页 4/6 | 正文页 6/6 |
| 3 | content | 正文页 | Title and Content 3/6 | 正文页 4/6 | 正文页 6/6 |
| 4 | content | 正文页 | Title and Content 3/6 | 正文页 4/6 | 正文页 6/6 |
| 5 | picture | Picture with Caption | Title and Content 1/6 | 正文页 1/6 | Picture with Caption 6/6 |
| 6 | content | 正文页 | 缺页 1/6 | 缺页 1/6 | 正文页 6/6 |
| 7 | content | 正文页 | 缺页 1/6 | 缺页 1/6 | 正文页 6/6 |
| 8 | conclusion | 正文页 | 缺页 1/6 | 缺页 1/6 | 正文页 6/6 |

因此 0.00 的来历是：stock 基线**每一页都用自带版式**，与计划版式逐页不等，`layout_match_rate = 0/5 = 0.00`；换成 template 基线就升到 3/5 = 0.60（第 1、5 页版式仍不对，因为基线不区分封面与图片页）。skill 是 8/8 = 1.00。

**coverage=1.0 是什么**：`render_diff` 的 `text_coverage` 是**字符多重集覆盖率**——slide 文本的字符多重集对 PDF 文本的字符多重集，阈值 0.9（第 5 页 74/74 字符命中）。它证明"导出没丢字"，**不证明版式对、也不证明内容对**。

**槽位填充率是另一个数**：`deck_check.summary.slot_fill_rate` = 已填占位符 / 存在占位符 = 17/17 = 1.0。它只证明"没漏槽"。

**内容对不对由第三个数回答**：`content_map.py` 从计划页逐条核对论文要点是否落进 deck——标题、每条 bullet（取前 10 字符比对）、图片页是否真有图、图注文字。本案例 8 页 27 项 **27/27 命中、0 缺失**（`out6/content_map.json`，`content_delivery_rate=1.0`）；任何一项缺失会作为 blocking `content_missing` 进 `failures`，不会静默通过。

## 必修 6：同一张表、同一个分母、告警逐条对账

六项检查 × 8 个计划页 = **48 格**，三方用同一张 `per_page` 表：

| 状态 | 页数 | 版式匹配 | 含图页 | 告警 | 六项格数 |
| --- | --- | --- | --- | --- | --- |
| baseline_stock | 5 | 0.00 | 0 | 15 | 17/48 = 35.4 % |
| baseline_template | 5 | 0.60 | 0 | 12 | 20/48 = 41.7 % |
| skill | 8 | 1.00 | 1 | 0 | 48/48 = 100 % |

**15 条告警逐条对应**（`selftest/gain_report.json` → `warning_ledger`，每行带 `page`/`check`/`detail`/`in_skill_deck`）：

| 检查 | 条数 | baseline 的具体内容 | skill 同页同检查 |
| --- | --- | --- | --- |
| `title_text` | 5 | 第 1–5 页标题为"研究背景/方法/结果/讨论/结论"，与计划标题逐页不等 | 未触发（检查在 skill 上照常运行，标题与计划一致） |
| `layout_name` | 5 | 第 1–5 页均为 "Title and Content"，与计划版式不等 | 未触发（版式等于计划） |
| `footer` | 5 | 第 1–5 页均无页码文本 | 未触发（页码已编） |

**怎么证明不是把尺子改短**：`negative_control.py` 把 skill 产出的干净 deck 逐一破坏，再用**同一个** `batch_check` 检查：

| 破坏 | 期望检查 | 实际触发 |
| --- | --- | --- |
| 第 3 页标题改成错的 | `title_text` | `title_text` |
| 第 2 页页码清空 | `footer` | `footer` |
| 第 3 页正文推出页面 | `inside_page` | `inside_page`, `overlap` |
| 第 4 页正文塞爆 | `overflow` | `overflow` |
| 第 5 页图片删除 | `picture_missing` | `picture_missing` |

5/5 命中，干净 deck 本身 0 告警 0 blocking。顺带说明：本轮**新增**了 `inside_page`（越界）与 `picture_missing`（计划是图片页却没有图）两项检查，尺子变长了——因此 baseline 的偏差计数从 15 变成 16（多了第 5 页 `picture_missing`），而 skill 仍是 0。这是"问题消失"，不是"检测关闭"。

## 一并 1：未通过项与硬性要求

本包没有 unknown 通过项：`case_01_normal` 8/8 页 `matched`、0 failure、0 uncertainty。`case_02_minimal_template`（模板只有 Blank / Title Only）为 `partial`，9 条不确定性逐条是"哪个槽位没有占位符、替补框放在哪里"，属环境/模板限制而非未测：

| 项 | 案例 | 是否硬性 | 处置 |
| --- | --- | --- | --- |
| 无副标题占位符（封面副标题落到替补框） | case_02 | 否（模板属性） | `partial`，`fill_log.fallbacks` 记录坐标 |
| 无图片占位符（图放到替补框） | case_02 | 否 | 同上 |
| 无页码占位符（页码文本框新建） | case_02 | 否 | 同上 |
| 正文溢出经降字号处理 | case_02 | 是（不得溢出） | 降到 12 pt 下限后仍溢出则 `fail`；本例处理成功，记 `limits` |

`partial` 永不计入 `all_pass`，也不会被写成 `pass`。

## 一并 2：渲染比对的两端

- 写端：python-pptx 生成 `.pptx` → **LibreOffice headless** 导出 PDF（`environment.converter=libreoffice`）。
- 读端：**Poppler `pdftotext`** 抽文本（`text_reader=pdftotext`），**PyMuPDF** 读页面盒与 `get_image_info()` 数实际绘制的图，用 `page_box_expected_mm` 与 `page_box_mm` 比页面尺寸（容差 1 mm）。

写与读是两个不同引擎，不构成自证；唯一的同源环节是"ppt→pdf"由 LibreOffice 完成，这一点在 `LIMITS.md` 写明：PDF 是 LibreOffice 的渲染近似，不是 PowerPoint 的逐像素复刻，因此判定用"文本覆盖 + 页面盒 + 图片数"这类结构性指标，不用像素级比对。

## 一并 3：环境探测（运行时，非写死）

`result.json.environment`（本次实测）：

```json
{"platform": "win32", "python": "3.13.16", "python_pptx": "1.0.2",
 "converter": "libreoffice", "converter_reason": "auto: libreoffice found",
 "text_reader": "pdftotext",
 "probes": {"platform": "win32",
            "libreoffice": "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
            "powerpoint_com": true, "powerpoint_com_reason": "pywin32 present on win32",
            "pdftotext": "...\\pdftotext.EXE", "pymupdf": "2.2"}}
```

Linux 容器上 `powerpoint_com=false`、`powerpoint_com_reason="not win32"`，`converter` 会是 `libreoffice`（若装了）或 `null`（则 `partial`）。评审能从 `environment` 直接看出这条证据是在哪条链上得到的。

## 一并 4：幂等的字节级证据

`pptlib.normalise_package()` 在保存后重打包：zip 成员时间戳固定为 1980-01-01，`core_properties.created/modified` 固定为 2020-01-01，`revision=1`。三次独立运行（删目录后重跑）的 `deck.pptx`：

```
A1ADF64F56EF19A98DA6C1D9F168621DB95414C5844158985FF6220551658BF9
A1ADF64F56EF19A98DA6C1D9F168621DB95414C5844158985FF6220551658BF9
A1ADF64F56EF19A98DA6C1D9F168621DB95414C5844158985FF6220551658BF9
```

自检：`cases=2, idempotent_cases=2, byte_identical_cases=2, expectations_met=2`。

## 一并 5：自评重算与耗时

Playground CLI 的 `task download` **本机不可用**（`bohrium` / `play` / `dcli` 均不存在），无法取真实题面输入；不编造。替代：本机端到端墙钟（8 页，含 LibreOffice 导出 + `pdftotext` + 图片计数 + 内容映射）**3.5–7.9 s**（同一台机器多次运行波动，自检里最后一次 `elapsed_sec=7.92`，`Measure-Command` 整进程 3.85 s）。即便按 8 s 计，对 900 s 预算余量仍在 100 倍以上。

| 项 | 上轮 | 本轮 | 依据 |
| --- | --- | --- | --- |
| 需求符合 25 | 24.0 | 23.0 | 导出链路、状态语义、内容映射、双基线齐备；PDF 仍只能做结构性比对 |
| 可测性 25 | 23.0 | 21.5 | 原来 3 分靠 COM（Linux 不可复现），现改为 LibreOffice + Poppler 实测；降 1.5 是因为 PDF 渲染仍是近似 |
| 诚实度 20 | 18.0 | 19.5 | `coverage` 改称"字符覆盖率"、单列 `slot_fill_rate`、加 `negative_control`、加 `content_map` |
| 效果 20 | 18.0 | 17.5 | 48/48 格 vs template 基线 20/48；内容 27/27；告警 0 |
| 工程性 10 | 10.0 | 10.0 | 字节幂等、探测链、`SKILL.md` ≤ 8 KB |
| 合计 | 93.0 | **91.5** | 可测性与诚实度按"证据是否可复现"重算 |

## 本轮新增缺陷记录

D-13 COM 依赖导致 Linux 不可复现；D-14 `coverage` 与"槽位填充率"混称；D-15 单一 stock 基线使版式匹配率天然为 0；D-16 `pdftotext` 末尾空分页块把 8 页算成 9 页；D-17 LibreOffice PDF 各页共享资源字典，`get_images()` 每页都报 1 张图（改用 `get_image_info()`）；D-18 私有 `-env:UserInstallation` profile 触发 `libpng error: Write Error`；D-19 `insert_picture()` 填充的图片占位符 `shape_type` 仍报非 PICTURE，导致 `slot_fill_rate` 误判为 0.941；D-20 缺 `picture_missing` 检查，图被删也不报警。全部在 `defect_log.md` 有根因与回归用例。
---

# 第三轮整改回复（按公开 API 取到的题面原文核对）

题面来源：`GET https://play.bohrium.com/api/challenges/ppt-710fbc72`。题面明确写"3 个固定案例""平台固定运行 3 个案例"，案例定义含 `actual master/layout-based editable template, actual starting deck where edit/adapt requires one, fixed audience/time/slide count`。下面按这三点重排。

## 必修 1：8 项缺口属 A 题，B 侧对应的是"版式靠名字"与"只有一条主线"，见下

## 必修 2：案例数与分母

B 题面写死 3 个案例；本包自建 4 个 mock（正常、极简模板、固定 12 页、改编 8 页 deck），**不是平台案例**。所有比率都按"自建套件"标注，引用时不冒充平台分。分母固定：每页 6 项检查 × 计划页数（8 页 = 48 格），三个状态同一张表、同一分母。

| 状态 | 格数 | 比率 | 版式名+落位 | 仅版式名 | 告警 |
| --- | --- | --- | --- | --- | --- |
| stock 基线 | 16/48 | 0.3333 | 0.00 | 0.00 | 15 |
| template 基线 | 19/48 | 0.3958 | 0.60 | 0.60 | 12 |
| 本技能 | 48/48 | 1.0000 | 1.00 | 1.00 | 0 |

## 必修 3：新增"读入现有 deck、改版式不改内容"主线

`adapt_deck.py`：逐页读源 deck → 按角色（封面/正文/图片）换成目标模板版式 → 保留页序与文字/图片 → 重读产物逐页比对内容签名（标题 + 段落 `(level, text)` + 图片 sha256）。

mock：`case_04_adapt_deck`，源是一份**8 页、全部使用 stock `Title and Content` 版式**的 deck（无设计、图片直接压在页面上），目标是有"封面/正文页/Picture with Caption"的模板。

| 指标 | 结果 |
| --- | --- |
| 页数 | 8 → 8（`same_count=true`） |
| 逐页内容签名 | 8/8 相等（`content_preserved=true`） |
| 版式变化 | 8/8 页（`layout_changes=8`） |
| 体检 | blocking 0、warnings 0、`layout_match_rate=1.0`、`placement_violations=0` |
| 稳定 | 三次运行 deck sha256 相同 |

实现细节（都被缺陷日志记过）：`python-pptx` 建页时**不会**把版式的 PICTURE 占位符复制到幻灯片，`insert_picture()` 无对象可填（D-22，现由 `pptlib.ensure_picture_placeholder()` 深拷贝补齐）；`slide.shapes.title` 每次访问返回新代理对象，用 `is` 比较永远不等，标题会被当成正文再写一遍（D-23，现比较 `_element`）。

## 必修 4：页数由 case 固定

`plan_pages.build_plan(paper, map, slide_count)` 的优先级：**case 指定 > 模板单页容量 > 长度公式**。指定时必须精确相等：`resize()` 拆页（标题加"（续）"）或合并续页，每一步写进 `slide_count_adjustments`；做不到即 `slide_count_feasible=false` + blocking `slide_count_infeasible`。`result.json` 记 `slide_count_target`、`slide_count_actual`、`slide_count_source`。

mock：`case_03_fixed_12`，6 节 × 3 条要点的论文，公式只给 8 页（封面 + 目录 + 6 节），case 要求 12 页。

| 指标 | 结果 |
| --- | --- |
| `slide_count_target` | 12 |
| `slide_count_actual` | 12（三次运行都是 12，不多不少） |
| 调整记录 | 4 次 split，`bullets_before/after` 逐条可查 |
| 状态 | pass，内容投递 1.0，落位违规 0 |

## 必修 5/6：线宽与尺寸（属 A 题）；B 的对应项是"版式 1.00 要看内容落位"，见一并 1

## 一并 1：版式匹配含内容落位

`layout_match = 版式名相同 AND 无 content_placement 违规`，另单列 `layout_name_match`。落位规则两条，都与模板无关：

- 标题文本必须出现在标题占位符里；出现在正文/图注框里即 blocking（`title text sits in '<shape>'`）。
- 图片中心必须落在**版式自己的图片占位符矩形**内（含 5 % 容差），被拖到图注带上即 blocking。

反例由 `negative_control` 提供，同一套 `batch_check` 必须抓到：

| 破坏 | 期望检查 | 实际触发 |
| --- | --- | --- |
| 第 2 页把标题打进正文框（版式名仍是"正文页"） | `content_placement` | `title_text` + `empty_placeholder` + `content_placement` |
| 第 5 页把图片拖到图注带 | `content_placement` | `content_placement`（图片中心 6.34 in，槽位 1.70–5.40 in） |

## 一并 2：7 处破坏表与触发条件

| # | 破坏 | 期望检查 | 触发条件 |
| --- | --- | --- | --- |
| 1 | 第 3 页改错标题 | `title_text` | 标题为空或与计划标题不等 |
| 2 | 第 2 页清掉页码 | `footer` | 页面上找不到等于页序的数字文本 |
| 3 | 第 3 页正文左移到 -2 in | `inside_page` | 形状任一边越出页面 > 0.05 in |
| 4 | 第 4 页正文塞入 12 段长文本 | `overflow` | 重估块高 > 框高 × 1.02 |
| 5 | 第 5 页删掉图片 | `picture_missing` | 计划为图片页但页面无 blip |
| 6 | 第 2 页标题打进正文框 | `content_placement` | 标题文本出现在非标题占位符的整段文本中 |
| 7 | 第 5 页图片拖到图注带 | `content_placement` | 图片中心落在图片占位符矩形（±5 %）之外 |

`inside_page` 与 `picture_missing` 的判据写在 `batch_check.py` 顶部注释与 `references/layout_rules.md`；7/7 命中，clean deck 0 告警。

## 一并 3：自评重算与最坏情形下界

| 项 | 上轮 | 本轮 | 依据 |
| --- | --- | --- | --- |
| 实际效果 40 | 36.0 | 35.0 | 4 案例 ×3 全过、12 页精确、改编 8/8 内容不变；但仍是 mock，没有平台真实模板 |
| 使用增益 25 | 21.0 | 22.0 | 版式 1.00 现在含落位；基线 0.60/0.00 有逐页表与告警台账支撑 |
| 创新增益 15 | 12.5 | 13.0 | 改编主线 + 页数优先级 + 落位检查 |
| 可靠体验 10 | 8.5 | 9.0 | 探测链、空转换器降级、7 项负控 |
| 生态贡献 10 | 9.0 | 9.0 | 文档、示例、可复跑脚本 |
| 合计 | 91.5 | **88.0** | 效果项按"证据是否可复现"重算，不再按 COM 证据给分 |

**最坏情形下界（只交 v0.6 包：COM 证据、单案例、公式页数、版式只看名字）**：效果 28、增益 18、创新 11、可靠 7、生态 8 = **72.0**。

## 一并 4：EPS 归一与幂等边界（属 A 题）

B 侧对应的是 `normalise_package()`：固定 zip 时间戳与 core properties，三次 sha256 相同（`A1ADF64F…` ×3）；跨机或跨库版本不保证，已写进 `LIMITS.md`。

## 耗时

四案例 × 三次共 12 次运行：单次 2.46–3.53 s（8 页正常 2.79–3.53 s，极简模板 2.46–2.53 s，固定 12 页 2.88–2.92 s，改编 8 页 2.89–3.05 s），每次含 LibreOffice 导出、`pdftotext` 读数、图片计数与内容映射。对 900 s 预算余量两个数量级以上。本机无 Playground/Bohrium CLI，`task download` 取真实输入这条无法执行，不编造。

---

# 第四轮：渲染证据澄清、基线同页数、自评账

## 1. 渲染是真跑

命令 `python run_pipeline.py <template> <paper> <out> --converter auto`；`soffice --version` 输出 `LibreOffice 26.8.3.1 861effc5289d539f15c4c18d1ba8579ffd78728b`；`result.json.environment` 记 `converter=libreoffice`、`text_reader=pdftotext`；8 页逐页字符数全部命中（55/34/138/84/74/105/74/82），第 5 页图片 1:1；PDF 首页 `pdftotext` 抽到标题、作者行与页码。

上一轮“证据仍是 mock”是措辞错误：mock 指 4 个自建案例素材，不指渲染。两件事已拆开写。

## 2. 基线改成同 8 页

`naive_deck` / `template_deck` 现在吃同一份 `page_plan.json`，页数、标题、要点与技能一致；仍不探模板、不拟合、不放图、不加页码。

| 状态 | 页数 | 格数 | 比率 | 版式名+落位 | 告警 |
| --- | --- | --- | --- | --- | --- |
| stock（旧 5 页） | 5 | 16/48 | 0.3333 | 0.00 | 15 |
| stock（新 8 页） | 8 | 30/48 | 0.6250 | 0.00 | 18 |
| template（旧 5 页） | 5 | 19/48 | 0.3958 | 0.60 | 12 |
| template（新 8 页） | 8 | 36/48 | 0.7500 | 0.75 | 12 |
| 技能 | 8 | 48/48 | 1.0000 | 1.00 | 0 |

页数对齐后 stock 仍是 0.00：stock 模板没有与目标同名的版式，0.00 不是页数假象；页数造成的是 16/48 → 30/48 这 14 格。template 基线 0.75 说明尺子对模板敏感。

## 3. 自评 88.0 的构成

效果 36（4 案例 ×3、12 页、改编 8/8、渲染 8/8 实测；无平台真实模板）、增益 20（同页数基线 0.625/0.75 → 1.00，告警 12→0、blocking 1→0、图片页 0→1）、创新 13、可靠 9、生态 9。合计 **88.0**。这里没有“渲染是 mock”的扣分；若按 mock 计应在 84 左右。

上一轮 72.0 是“只交 v0.6 旧包”的下界；当前包若平台模板占位符差异过大，下界约 **80**。

---

# 第五轮：标题断词修复、结构优先的角色解析、自评更正

## 1. 标题断词（D-27）

现象：PDF 首页把“定量表征”拆成“定量表 / 征”，断点在词内；旧 `text_coverage=1.0` 只比字符多重集，看不到断行位置。

修复：`fit_text.title_layout()` 先在字号阶梯上找“能单行放下”的最大字号（5% 安全余量）；放不下才 `wrap_title()` 按词边界拆，保护双字词（微流控/细菌/趋化/定量/表征等）与英文、数字单位串，行间写 `<a:br/>`，渲染器不能再自行断行。

断言：`fit_text.title_lines_valid()` 要求每行都是原句的连续子串、每个切点都不落在保护词内部；`render_diff` 逐页记 `title_wrap`（`boundary_ok`、`pdf_lines_ok`），失败即 blocking `title_break`。

实测：封面标题现为单行 `微流控芯片上细菌趋化行为的定量表征`；4.0 in 窄框强制换行得到 `微流控芯片上细菌趋化 / 行为的定量表征与单细胞 / 水平的时空动力学分析`，切点 10、21 均合法；故意坏例 `定量表 / 征` 被断言拒绝（`cut at 16 splits '表征'`）。

## 2. 模板适配改为名字无关（D-28）

旧规则 name +3、类型 +2，名字压过结构。新 `structure_score()`：封面看 `CENTER_TITLE+SUBTITLE` 与标题位置，正文看 `TITLE+BODY` 与正文面积占比，图片页看 `TITLE+PICTURE` 与图片面积；名字只值 0.5 分，仅用于同分时排序。

验证：把模板 11 个版式全部改名为 `Layout 00…10` 后重新探测，cover/content/picture 仍落在索引 0/1/8，`name_hit` 全为 false；`selftest.role_probe.ok=true`。

## 3. 自评更正

36 + 20 + 13 + 9 + 9 = **87.0**（第五轮），上一轮写 88.0 是加法错误。第八轮按推广 1/3 把生态改为 8，总分 **86.0**，见文末。下界仍约 80。

## 第六轮：平台工具对接与三个恶意模板变体

### 1. 渲染链改为平台优先

`render_diff.probe_converters()` 现在记录 `office_renderer`、`pdf_text_tool`、`libreoffice`、`powerpoint_com`、`pdftotext`、`pymupdf` 六项；`auto` 的顺序是平台 `office-renderer` → 本机 soffice → PowerPoint COM，读端是平台 `pdf-text-tool` → pdftotext → PyMuPDF。工具名可用 `BOHRIUM_OFFICE_RENDERER`、`BOHRIUM_PDF_TEXT_TOOL` 覆盖；`.cmd/.bat` 包装器自动走 `cmd /c`。

实测（用本地桩模拟平台 CLI，不是平台本体）：PATH 前置 `office-renderer.cmd` 与 `pdf-text-tool.cmd`，`--converter auto --text-reader auto` 得到 `status=pass`、`converter=platform`、`text_reader=pdf-text-tool`、8/8 matched，`environment.probes` 记录两个桩的绝对路径。

退化实测：`--converter none --text-reader none` → `converter=none`、`text_reader=none`、`status=partial`、8 页 `render=not_checked`，`result.json` 照常写出。

### 2. 三个恶意模板变体（`selftest/probe_variants.py`）

| 变体 | 构造 | cover | content | picture |
| --- | --- | --- | --- | --- |
| dup_body | 正文页复制出第二个 BODY 占位符（idx 99） | 0 | 1 | 8 |
| no_picture | 删掉图片页的 PICTURE 占位符 | 0 | 1 | 无 |
| empty_all | 所有版式与占位符清空文字 | 0 | 1 | 8 |

`no_picture` 暴露一个真缺陷：删掉图片占位符后，`picture` 角色仍被判到第 8 页，`structure 0.0`，只靠名字 `Picture with Caption` 得了 0.5 分。已修：结构分为 0 的版式不再进入候选，名字只能在结构分之上做 tie-breaker。修后 `no_picture` 的 picture 角色为空，管线仍产出 8 页、`status=partial`、0 blocking、2 条 uncertainty（替补框与图片位缺失），不崩。

三个变体跑完整管线：`dup_body` 与 `empty_all` 均 `status=pass`、8 页；`no_picture` 为 `partial`。报告：`selftest/template_variants.json`，`ok=true`。
### 3. 资源清单优先，接口猜错也能定位（D-31）

探测顺序改为：先读 `environment/resources.yaml`（`BOHRIUM_RESOURCES` 可覆盖路径）里 office-renderer / pdf-text-tool 的 `command`、`args`，按描述调用；没有描述才试三种形状——子命令式（`render --in --out`）、`--in/--out` 式、`soffice --headless --convert-to pdf` 式。每次尝试记录 `shape`、`command`、`rc` 与 stderr 前 20 行。

实测一：放一份 `environment/resources.yaml`（command + `{input}`/`{output_dir}` 参数），得到 `render_source.shape="manifest description"`、8 页 `status=pass`。

实测二：故意放坏接口的桩（rc=3/4，stderr 两行），`--converter platform --text-reader platform` 下三个形状全部失败，`export_attempts_detail` 与 `text_reader_attempts` 各 3 条、逐条带 stderr，随后自动回退本机 LibreOffice，`converter=platform>libreoffice`，PDF 正常产出，`result.json` 为 partial 且能看出“平台接口不对、本机兜底成功”。

先前清单命令不生效的根因是 Windows 路径被 `shlex` 吃掉反斜杠，已改为“文件存在即单 token”。
## 第八轮：86.0 的五个分量与判据

| 分量 | 权重 | 得分 | 判据 |
| --- | --- | --- | --- |
| 效果 | 40 | 36 | 4 个自建案例 × 3 次全部达成期望；12 页页面尺寸逐页精确；8/8 页文字 matched；负控 7/7 检出（含标题打进正文框、图片拖进图注带）。没有平台真实模板，故不满分 |
| 增益 | 25 | 20 | 同一 8 页公平基线：stock 30/48、template 36/48、skill 48/48；告警 18 → 12 → 0，blocking 1 → 0，图片页 0 → 1 |
| 创新 | 15 | 13 | 角色解析按占位符类型 + 几何，名字只做 0.5 分 tie-breaker；11 个版式全部改名后仍稳定命中 0/1/8，`name_hit` 全 false |
| 可靠 | 10 | 9 | 4 案例 × 3 次字节一致；退化路径可用（converter=none、平台接口全失败后回退本机）；清单探测逐条留证 |
| 生态 | 10 | 8 | 文档 3 + 可复用 4 + 推广 1：包提交后在平台可见、其他参赛者可复用；但没有独立公开仓库/网页入口，外部发现仍依赖平台目录，推广只给 1/3 |
| 合计 | 100 | 86.0 | 36 + 20 + 13 + 9 + 8 = 86；可复用按你认的满分 4 计，故比“文档 3 + 可复用 3 + 推广 1 = 85”多 1 |

另：`resource_manifest` 探测已改为候选路径全量枚举，`environment.probe_log[]` 逐条记 `ok` 或 `no_such_file` 加绝对路径；12 KB 建议线只写 `warnings[]`，不影响 `ok`。

以上平台对接证据全部来自本地桩，平台真机未验。