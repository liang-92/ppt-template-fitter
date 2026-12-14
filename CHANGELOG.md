# 版本记录

## v0.11.1 — 文档更正（当前）

- `AUDIT_RESPONSE.md`：生态贡献推广 1/3 的理由改为“仓库已公开且可匿名访问，但平台目录内是否能发现该仓库未验证，推广暂按 1/3 计”；总分仍 86.0。
- 只改文档句子，不碰脚本、90 格矩阵、自测数字；对应公开仓库 tag `v0.11.1`。

## v0.11 — 第八轮

- `render_diff.py`：`manifest_candidates()` 枚举 `BOHRIUM_RESOURCES`、工作目录、`/app`、`/app/work`、`/skills`、`/` 下的清单；`environment.probe_log[]` 逐条记 `ok` / `no_such_file` 与绝对路径。
- `compliance_check.py`：12 KB 只写 `warnings[].scan="skill_md_suggestion"`，不影响 `ok`；平台硬限仍是 50 文件 / 500 KB / 2 MB。
- `AUDIT_RESPONSE.md`：补 86.0 的五个分量名、权重与判据（推广 1/3，生态 8）。

## v0.10 — 第六轮

- 渲染链平台优先：`auto` = 平台 `office-renderer` → 本机 soffice → PowerPoint COM；读端 = `pdf-text-tool` → pdftotext → PyMuPDF；全缺时 `converter=none`、`text_reader=none`、`status=partial`，仍写 `result.json`。
- 角色解析堵住名字兜底：结构分 ≤ 0 不再进候选（D-29）；三个模板变体（重复 BODY、无图片位、全空）实测 0/1/8 稳定，无图片位降为 partial。
- 新增 `selftest/probe_variants.py` 与 `selftest/template_variants.json`。

## v0.9 — 第五轮

- 标题显式断行：先试单行，放不下才按词边界拆（`fit_text.wrap_title`，保护双字词/英文/数字单位，5% 安全余量），写入 `<a:br/>`；`render_diff` 增 `title_wrap` 断言与 blocking `title_break`。修掉封面“定量表 / 征”的断词（D-27）。
- 版式角色改为结构优先：占位符类型 + 几何位置打分，名字只作 0.5 分 tie-breaker；`selftest` 增 `role_probe`，全部版式改名后角色索引不变（D-28）。
- 自评更正：36+20+13+9+9 = **87.0**（上一轮写 88.0 是加法错误）。

## v0.8 — 第四轮

- 基线改为与技能同一份 `page_plan.json`：页数/标题/要点一致，仍不探模板、不拟合、不放图。stock 30/48、template 36/48、技能 48/48；stock 版式匹配率对齐页数后仍为 0.00。
- 自评维持 88.0，但构成改写：渲染是真实 LibreOffice 8/8 命中，不再按 mock 扣分；增益因公平基线收窄到 +0.375/+0.25。
- 文档澄清“mock 指自建案例素材，不指渲染”。

## v0.7 — 第三轮评审整改

- 新增 **改编主线** `adapt_deck.py` + `run_pipeline --adapt`：读入给定 deck，按角色换版式，保留页序/文字/图片；写完逐页比对内容签名（标题 + 段落 `(level, text)` + 图片 sha256），不一致即 blocking `adapt_content_changed`（D-21、D-22）。
- **页数由 case 固定**：`plan_pages.build_plan(..., slide_count)` 与 `resize()`，优先级 case > 模板容量 > 公式，精确拆/合并；`result.json` 增 `slide_count_target`/`slide_count_actual`/`slide_count_source`，不可行时报 `slide_count_infeasible`（D-24）。
- **版式匹配含内容落位**：`layout_match = 版式名 + 无 content_placement 违规`，单列 `layout_name_match`；标题进正文框、图片拖进图注带都会被判 blocking（D-25）。
- 修 `python-pptx` 不复制 PICTURE 占位符导致 `insert_picture()` 无对象（D-22）；修 `shapes.title` 代理对象用 `is` 比较失败、标题被当正文重复写入（D-23）。
- `negative_control` 从 5 处扩到 7 处，新增两例"版式名对、内容错位"；`baseline_compare` 的 `layout_match` 同步改为名字+落位。
- 自检扩到 4 案例（正常 / 极简模板 / 固定 12 页 / 改编 8 页 deck），三次运行字节一致。

## v0.6 — 评审整改

- 渲染链改为探测优先：LibreOffice headless 优先，PowerPoint COM 仅 win32 且能 import pywin32 时可选，`--converter auto|libreoffice|powerpoint-com|none`；`converter` / `converter_reason` / `text_reader` / `probes` 全部写进 `result.json.environment`（D-13）。
- 文字读取改为 Poppler `pdftotext` 优先、PyMuPDF 兜底；修尾部分页块与共享图片资源两处误判（D-16、D-17）。
- 新增 `content_map.py`：论文要点 → 页 → 元素逐条核对，缺项进 blocking `content_missing`；`slot_fill_rate` 与 `text_coverage` 分列（D-14）。
- `batch_check` 新增 `picture_missing`（D-20）；修图片占位符填充后仍被判空（D-19）。
- `baseline_compare` 增加 template 基线、逐页判定表、告警台账；六项检查 × 8 页 = 48 格统一分母（D-15）。
- 新增 `negative_control.py`：破坏 5 处，要求同一套检查逐条报警，用来证明"告警 15→0"不是把检查关掉。
- 新增 `pptlib.normalise_package()`：固定 zip 时间戳与 core properties，三次运行字节一致（D-21）。
- 自检汇总增加 `content_delivery_rate`、`slot_fill_rate`、`converters_used`、`negative_control`。

## v0.5 — 导出比对与状态语义

- 新增 `render_diff.py`：真实导出 PDF（LibreOffice → PowerPoint COM），比对页数、页面盒子、逐页文字覆盖率、图片数量。
- 新增 `run_pipeline.py`：一条命令串联探测→规划→填充→体检→导出，产出 `result.json`。
- 新增 `contract_guard.py`、`compliance_check.py`：输出契约与六项合规扫描。
- 状态语义定稿：`pass` / `partial` / `fail` / `failed`，`partial` 永不计入 `all_pass`。
- 修复 D-08（替补框用绝对英寸，4:3 模板出界被裁）、D-09（COM 偶发失败无重试）、D-10（自检删版式把版式删光）、D-11（幂等按 zip 字节判）。
- 自检扩到两案例 × 三次：`selftest/test_report.json` 记录 `idempotent`、`expectation_met`；`selftest/gain_report.json` 记录与基线的差距。

## v0.4 — 逐页体检

- 新增 `batch_check.py`：版式匹配、标题一致性、继承比例、最小字号、溢出重估、`inside_page`、图片比例、图号连续性、页码、空占位符、标题重叠。
- 修复 D-04（`_is_picture` 只判 `shape_type`，填好的图片占位符仍是 PLACEHOLDER）、D-05（重叠检测用对象标识，恒不相等导致每页 100 % 重叠）。

## v0.3 — 填充

- `fill_slots.py`：`slides.add_slide(layout)` 建页、主题 major/minor 字体、显式 `a:ea`/`a:cs`、图片 contain、页脚与页码、`fill_log.json` 记 `fallbacks`。
- 修复 D-01（`insert_picture()` 返回值未使用，尺寸改到了别的 shape）、D-02（图注编号被解析吃掉）、D-03（图片页要点覆盖正文占位符）。

## v0.2 — 分页规划

- `plan_pages.py`：封面、目录、章节页、图片页、结论页；要点优先取显式列表，否则按句切分并记录来源行号；每页记录所用版式与匹配规则。

## v0.1 — 模板探测

- `probe_template.py`：页面尺寸、`theme1.xml` 的字体与配色、每版式占位符（idx/类型/几何）、角色匹配（名字 +3、类型子集 +2、索引兜底）。
- `pptlib.py`：论文解析、JSON 读写、英寸换算、主题字体读取。