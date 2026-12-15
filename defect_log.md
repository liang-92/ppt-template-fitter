# 缺陷记录

编号规则：D-xx 为包内缺陷编号；`P0` 阻塞交付、`P1` 影响结论正确性、`P2` 影响可读性。当前 P0/P1 全部清零，剩余无 P2。

| 编号 | 级别 | 现象 | 根因 | 修复 | 验证 |
| --- | --- | --- | --- | --- | --- |
| D-01 | P0 | 图片放上去后尺寸没生效，成稿里比例 1.333 而源图 2.5 | `placeholder.insert_picture()` 返回的才是图片；`slide.shapes[-1]` 是另一个 shape | 用返回值赋给 `picture`，再改它的 left/top/width/height | `deck_check.json` 的 `picture.placed_ratio == source_ratio`；`render_diff` 每页图片数一致 |
| D-02 | P1 | 图注显示成"图 1. 图 1. 活性曲线" | 解析阶段 `CAPTION_PATTERN` 已消费编号，填充阶段又拼一次 | 解析时只留图注正文，填充时统一拼 `图 N. ` 前缀 | 示例稿图注文本逐字比对 |
| D-03 | P0 | 图片页的 3 条要点把正文占位符覆盖掉，内容丢失 | 图片页与要点页共用同一个 BODY 占位符 | 含图小节拆成两页：图片页只放图与图注，要点另起一页 | `page_plan.json` 8 页且每页 `bullets` 与源行号对得上 |
| D-04 | P1 | `batch_check` 认不出图片，图片比例检查恒跳过 | 填好的图片占位符 `shape_type` 仍是 `PLACEHOLDER` | `_is_picture()` 改判 `p:pic` 标签或 `.//a:blip` | `deck_check.json` 第 5 页出现 `picture` 字段 |
| D-05 | P1 | 每页都报"标题与正文重叠 100 %" | 用 `shape is title_shape` 比对象，python-pptx 每次代理都新建对象，恒为 False，于是标题与自己比 | 改按 `shape_id` 比较 | 示例稿 `blocking=0, warnings=0` |
| D-06 | P1 | 正常稿被判 `text_drift`（覆盖率 0.86） | 按 token 比文字，中文换行把词切断，PDF 里"词"少了 | 改字符多重集，阈值 0.9 | 8 页全部 `matched`，`coverage=1.0` |
| D-07 | P0 | 最小模板案例整条流水线崩在 `set_body` | `shape.placeholder_format` 在文本框上抛 `ValueError` 而非 `AttributeError`，`hasattr` 兜不住 | 建替补框时显式记 `origin`，事后不再猜 | `selftest` case_02 从 `failed`→`partial`，8 页全出 |
| D-08 | P0 | 4:3 模板导出后每行末尾少 6 个字，覆盖率 0.897 | 替补框用绝对英寸（0.75/1.55/11.8/5.2），10 in 宽的页面上右缘到 12.55 in，超出被裁 | 替补框改为按页面尺寸比例算（`BOX_FRACTIONS`）；`batch_check` 增加 `inside_page` blocking 检查 | case_02 截图核对：PDF 文字行尾完整，8 页 `coverage=1.0` |
| D-09 | P1 | 连跑三次，第三次导出 `unknown`（`PowerPoint.Application.Quit` 失败） | 上一次 COM 实例未完全退出，`Open/Quit` 撞上忙状态 | 导出最多 3 次重试，退避 3 s/6 s，次数记 `export_attempts` | 三轮自检 6 次导出全部 `measured` |
| D-10 | P2 | 自检生成的最小模板一个版式都不剩，探测直接报"没有可用版式" | 用 `master.part.rels` 读版式 blob 取名失败，`name` 为空字符串，全部被判为"不在保留名单" | 改用 `sldLayoutIdLst` 与 `layout.name` 对齐后删除，同时 `drop_rel` | 最小模板只剩 `Blank` / `Title Only`，`template_map.layouts` 2 项 |
| D-11 | P2 | 自检报"不幂等"，但两次产物内容一致 | 用 zip 字节判幂等，pptx 内时间戳不同 | 新增 `pptlib.deck_fingerprint`（版式 + 形状几何 + 文字），`byte_identical` 与 `idempotent` 分开记 | 包外自测报告：`idempotent_cases=2`，`byte_identical=false` 属预期 |
| D-12 | P1 | 传入契约时恒判失败，`missing: ["output_contract"]` | 案件文件把字段表包在 `{"output_contract": {...}}` 里，校验器把包装键当字段名 | `contract_guard.normalise_contract` 先解包 `output_contract` 再取 `required`/`properties` | `--contract examples/contract_example.json` 跑出 `contract.ok=true`、`missing=[]` |
| D-13 | P0 | 导出比对依赖 PowerPoint COM，Linux 平台无 COM、无 PowerPoint，`render=matched` 在提交环境不可复现；若运行时代码 import win32com 还会直接崩 | 旧 `render_diff.py` 只有 COM 一条路 | 改为探测链：`probe_converters()` → `choose_converter()`（LibreOffice 优先，COM 仅 win32 且能 import pywin32，否则 None）；`--converter auto\|libreoffice\|powerpoint-com\|none`；三条分支实测 | `out6`：`converter=libreoffice`、8 页 8/8 matched；`--converter none` → `partial` 不崩；`--converter powerpoint-com` → pass |
| D-14 | P1 | `coverage` 被当作"内容对"的证据，实际只是字符覆盖率；`slot_fill_rate` 与它混称 | 旧文档同时用 "coverage" 指两个比率 | `text_coverage` 定名"字符覆盖率"；单列 `slot_fill_rate`；新增 `content_map.json` 回答"论文要点是否落页" | `out6`：coverage 1.0、slot_fill 1.0、content_delivery 27/27 |
| D-15 | P1 | 只有 stock 基线，版式匹配率天然 0.00，像稻草人 | 旧 `baseline_compare.py` 只造默认模板稿 | 增加 `template_deck()` 第二基线（用给定模板、按正文页版式直灌）；逐页判定表 + 告警台账 | stock 0.00 / template 0.60 / skill 1.00；告警台账 16 行逐条对账 |
| D-16 | P1 | 8 页 PDF 被 `pdftotext` 的尾部分页符算成 9 页，`page_count_match=false` | Poppler 在文末多输出一个空块 | 丢弃尾部空块，并用 PyMuPDF 页数截断文本数组 | 8 页，`page_count_match=true` |
| D-17 | P1 | 每页都报"有 1 张图"，图片数检查失效 | LibreOffice 导出的 PDF 各页共享资源字典，`page.get_images()` 每页都返回同一张 | 改用 `page.get_image_info()`（实际绘制数） | 仅第 5 页 1/1，其余页 0/0 |
| D-18 | P2 | 用私有 `-env:UserInstallation` profile 调 soffice，转换失败 `libpng error: Write Error` | 私有 profile 首次初始化时写 PNG 失败 | 先跑朴素 `--headless --norestore --convert-to pdf`，失败再用私有 profile 兜底 | 朴素方式成功，8 页导出 |
| D-19 | P1 | `slot_fill_rate` 报 0.941：图片占位符明明填了却被判空 | `insert_picture()` 填的是占位符本身，`shape.shape_type` 仍是 PLACEHOLDER | `_placeholders()` 增加 `a:blip` 判定 | `slot_fill_rate=1.0`（17/17） |
| D-20 | P0 | 计划中的图片页被删图也不报警 | `batch_check` 没有"计划有图但页面无图"的检查 | 新增 `picture_missing` blocking（对比 `page_plan` 的 `figure`） | `negative_control` 第 5 页删图 → `picture_missing` 命中 |
| D-21 | P2 | 同一输入三次运行 `deck.pptx` 字节不同，幂等只能按指纹声明 | python-pptx 用当前时间写 zip 成员与 core properties | 新增 `pptlib.normalise_package()`：固定 zip 时间戳与 created/modified | 三次 sha256 全等 `A1ADF64F…58BF9`；`byte_identical_cases=2` |

## 复审关注点

- **不许改需求让检查变绿**：唯一一次想动的是 D-03，早期想法是"把要点缩短到能塞进图片页"。做法错在把内容让给排版；正确做法是拆页并保留全部要点。
- **`partial` 的边界**：只要 `fill_log` 里有 `fallbacks`（替补框、丢副标题、图片缺失），状态就不得是 `pass`。这条由 `run_pipeline.py` 直接判定，测试见 `selftest` case_02。
- **`unknown` 的边界**：`render_diff` 只有 `measured` 与 `unknown` 两种；`unknown` 时 `ok=null`，不参与 `all_pass` 的通过判定，但会把状态压到 `partial`。
- **证据链的边界**：`render_diff` 的 `converter` 与 `text_reader` 必须写进 `result.json.environment`。验收方看到 `converter=null` 时，应理解为"这台机器没有 PDF 转换器"，而不是"成稿有问题"。
- **检查器的边界**：`negative_control.py` 是本包的自证工具，5 项破坏 5 项命中；若某项没命中，说明尺子短了，此时任何"0 告警"都不成立。
## v0.7 补充记录（2026-12-15）

| ID | 级别 | 现象 | 触发 | 修复 | 回归 |
| --- | --- | --- | --- | --- | --- |
| D-21 | P0 | 缺少"给定起始 deck 改版式"这条主线：只有"模板 + 论文 → 新建"一条路，遇到 `actual starting deck where edit/adapt requires one` 的案例直接走错 | 题面案例定义原文 | 新增 `adapt_deck.py`（逐页读源 deck、按角色换版式、保页序与文字）+ `run_pipeline --adapt`；写完逐页比对内容签名 | `case_04_adapt_deck`：8→8 页、`content_preserved=true`、`layout_changes=8`、blocking 0 |
| D-22 | P1 | `python-pptx` 建页时只复制 title/body 类占位符，版式里的 PICTURE 占位符不会到幻灯片，`insert_picture()` 无对象可填，图片只能退化成浮动框 | 改编图片页首次运行：`fallbacks: "target layout has no picture placeholder"` | `pptlib.ensure_picture_placeholder()` 深拷贝版式占位符元素，保留 idx | 改编第 5 页改用真实占位符，`fallbacks=[]` |
| D-23 | P1 | `slide.shapes.title` 每次访问返回新代理对象，`shape is title_shape` 永假：标题被当成正文再写一遍，`content_placement` 全线误报 | 改编第 1 页内容签名不等，正文里多出标题 | 一律比较 `shape._element is title_element`（`adapt_deck.slide_signature`、`run_pipeline._plan_from_deck`、`batch_check.placement_report`） | 8/8 页签名相等；`placement_violations=0` |
| D-24 | P0 | 页数由公式算，case 指定 12 页时只会产出 8 页 | 题面 `fixed audience/time/slide count` | `plan_pages.resize()` + `--slide-count`，case 优先、精确相等、逐步记录；不可行报 `slide_count_infeasible` | `case_03_fixed_12`：target/actual 均 12，4 次 split 可查 |
| D-25 | P1 | 版式匹配只看版式名：标题打进正文框、图片拖进图注带仍然 1.00 | 用户反例 | `placement_report()`：标题须在标题占位符、图片中心须在版式图片占位符矩形（±5 %）；`layout_match` = 名字 + 落位 | 负控 7/7 命中（其中 2 项目标即 `content_placement`）；clean deck 0 误报 |
| D-26 | P2 | 改编后空占位符留着，导出是虚线"单击添加文本"框 | 改编首版 `empty_placeholder` ×2 | `_drop_empty_placeholders()` 删除空占位符；页码单独画在 `page_number` 位置并从内容签名中排除 | 改编 8 页 warnings 0 |

## 复审关注点（补充）

- **版式名的边界**：`layout_name_match` 与 `layout_match` 是两个数。前者只证明选对了版式，后者才证明内容落在了该落的位置；对外只引用后者。
- **页数的边界**：`slide_count_target` 为 null 表示 case 没指定，此时 `slide_count_source` 是公式；两者都不允许在报告里含糊成"约 N 页"。

## v0.9 补充记录（2026-12-15）

| ID | 级别 | 现象 | 触发 | 修复 | 回归 |
| --- | --- | --- | --- | --- | --- |
| D-27 | P0 | 封面标题在 PDF 里断成“定量表 / 征”，断点在词内；`text_coverage=1.0` 只比字符数，看不见断行位置 | 验收记录，PDF 首页文本 | 标题改为显式断行：先试单行，放不下才按词边界拆（`fit_text.wrap_title`，保护双字词与英文/数字串，5% 安全余量），写入 `<a:br/>`；`render_diff` 增 `title_wrap` 断言（每行是原句连续子串、切点在词边界、PDF 行序一致），不通过即 blocking `title_break` | 封面标题单行通过；窄框 4.0 in 强制换行 3 行且切点合法；故意坏例“定量表/征”被断言拒绝 |
| D-28 | P0 | 版式角色按名字匹配（name +3 高于类型 +2），平台模板若叫 `Slide 1` 就全错 | 验收记录第 3 条 | `probe_template.structure_score()`：按占位符类型与几何位置打分（封面 CENTER_TITLE+SUBTITLE、正文 TITLE+BODY、图片 TITLE+PICTURE），名字只作 0.5 分 tie-breaker；`selftest` 增 `role_probe`：全部版式改名 `Layout NN` 后角色索引必须不变 | 改名后 cover/content/picture 索引 0/1/8 不变，`name_hit=false` |
| D-29 | P0 | 目标页数没达到时，`result.json` 仍可能给出 `status=pass`、`all_pass=true`、`failures=[]`；报告里的页数没有独立指向最终 PDF | 目标 6 页、论文可支持 7 页的输入 | `render_diff` 用 `pymupdf document.page_count` 写 `pdf_page_count`；`run_pipeline` 顶层写 `page_count`，目标页数不等即 `page_count_target_mismatch`，`status` 不得为 pass；`plan_pages.resize()` 增加“删目录页 + 相邻小节合并”的显式压缩并记录每一步 | `case_05_target_6_compact`：6/6 页、`page_count=6`、pass；`case_06_target_6_infeasible`：目标 6、实际 7，`status=fail`、`slide_count_infeasible` + `page_count_target_mismatch`、`limits` 1 条 |
