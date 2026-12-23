# 边界与降级

这份包能证明的比"看起来对"多，但仍然有明确的做不到。以下都是本机实测得到的边界，不是免责声明。交付状态与环境验证完成度分开报告：有效成稿保持 `pass`，环境限制写进 `warnings`/`degradations`/`verification_limited`，真实内容或结构缺陷才判 `fail`/`failed`。

## 一、没有转换器就没有导出证据

`render_diff.py` 的比对依赖真实导出：LibreOffice（`soffice --headless --convert-to pdf`）或 Windows 上的 PowerPoint COM。转换器在运行时探测（`probe_converters()`），顺序是 LibreOffice 优先、COM 兜底；两者都缺时 `status=unknown`、`ok=null`，`pdf_path`/`export_pdf` 为空、`pdf_page_count=0`、`pdf_status=not_generated`、`export_verified=false`，`render_unmeasured` 记入 `warnings`/`degradations`/`verification_limited`。此时不声称"导出后一致"，但已生成且可打开的有效 `presentation.pptx` 仍保持 `status=pass`、`all_pass=true`、`failures=[]`，页数目标以 `pptx_slide_count` 校验。

本机实测安装了 LibreOffice；`auto` 走 LibreOffice，`--converter powerpoint-com` 与 `--converter none` 也各验证过分支不会崩、不会假装成功。Linux 上 `powerpoint_com` 恒为 false（`sys.platform` 判断在 import 之前），COM 代码不会被加载。转换器存在但导出失败或 PDF 损坏时，仍按 blocking `render_unmeasured` 失败。

导出比对的两端不同源：LibreOffice 写 PDF，Poppler `pdftotext` 读文本、PyMuPDF 读页面盒与图片数。因此它能证明"页数、页面尺寸、文字没丢、图片没丢"，**不能**证明"每一页的视觉位置与 PowerPoint 一致"。

## 二、字号优先用真实字体度量，缺字体时回退 em 模型

`fit_text.py` 先经 `fc-match` 解析请求字体，再用 FreeType 读取真实 advance、ascent/descent 与 ink bbox 计算行宽行高；`font_audit.json` 与逐形状 `measurement` 记录 `freetype_advance`（或回退同族时的 `freetype_advance_fallback_font`）及实测置信度。只有在请求字体缺失、无法解析或字体引擎不可用时，才回退到 em 宽度模型：

| 字符类 | 回退模型宽度（em） |
| --- | --- |
| 中日韩 | 1.00 |
| 拉丁小写 | 0.52 |
| 数字 | 0.55 |
| 大写 | 0.62 |
| 标点 | 0.28 |

回退时行高按 1.22 倍字号、项目符号额外 0.35 倍间距、内边距 0.2 in 计算，并在 `font_audit.json`、`limits`、`warnings` 与 `degradations.font_substitution` 明示，不会静默当作实测通过；有效成稿仍保持 `pass`。真实字体度量仍取决于本机 fontconfig 解析到的字体文件，换机器字形可能不同；`render_diff` 的 PDF 逐页 bbox、文本覆盖率与丢词审计是最后的实测兜底，但不等于 PowerPoint 像素级视觉一致。

## 三、越界与裁切靠几何判断，不靠肉眼

`batch_check` 的 `inside_page` 把"形状超出页面"直接判 blocking，因为导出的 PDF 会裁掉超出部分——这个缺陷在 pptx 里看不出来，只在导出后表现为"文字少了几个字"。阈值 0.05 in，比任何模板的正常误差都小。真实溢出、越界、重叠、缺图仍阻断交付。

## 四、只处理"一个模板 + 一篇论文（Markdown/纯文本/PDF/DOCX）"

输入分派：`.md/.markdown/.txt/.tex` 保持原解析；`.pdf` 优先抽取文本并推断标题，无文本层返回结构化 `NO_TEXT_LAYER`（`bad_input`，rc=2）；PDF 中图片不强行提取，Figure/Table 题注仅作文本锚点并标 `source_has_figures_unavailable` 与页码锚点，不触发 `missing_image_source`。`.docx` 直接读取 `word/document.xml`（Heading1/2/3 与 `w:t`）；`word/media` 仅在数量与图题一一对应时抽到 `work/assets`，无法确定映射只记 `DOCX_MEDIA_UNMAPPED`/limits，不生成错图。抽取元数据写入 `work/paper_source.json`，抽取 warnings/limits 不改有效成稿的 `pass` 状态。`--case` 自动发现仅在目录中候选唯一或名称可明确优先时生效，歧义时结构化 `bad_input` 列出候选。

不支持：多模板合并、母版级重设计、动画与切换、图表数据绑定。模板里已有的静态装饰形状会保留，但不会重排；模板自带的示例页默认清空（`--keep-template-slides` 可保留）。

论文里的 Markdown pipe table 会生成原生表格页，备注由论文原文自动生成并写入 notes slide；表格只做基础表头/斑马纹/字号阶梯，不做复杂信息图设计，备注不做语义润色。没有表格的论文（如示例论文）不增加空白表格页，页数保持不变。

## 五、图片只做 contain 等比缩放

不裁切、不旋转、不加边框、不做色彩处理。源图比例与占位符比例不一致时，取能装下的那一维，余下留白；比例误差按 1 % 判 blocking。`insert_picture()` 自动写入的 `a:srcRect` 裁剪会立即清除并记录；图片缺失时不伪造占位图，记 `missing_image_source`/`picture_missing` blocking 并保留标题与图注。

## 六、中文字体依赖机器

主题字体读自 `theme1.xml`。若模板用的是本机没有的字体，成稿里写的是字体名（PowerPoint 会做字体替换），PDF 导出后的字形与排版会与本机字体一致——也就是，**换机器看可能不一样**。包里不会偷偷把字体改成"微软雅黑"，除非模板主题缺 major/minor，此时用 `Microsoft YaHei` 兜底并在文件里注明。`adaptation_evidence.json.summary.theme_fonts` 会把 PDF 实际字体与主题声明比较并标出替换/回退观察；请求字体在本机无精确匹配时写 `font_substitution` 降级/警告并保留 `font_audit` 明细（经 `fc-match` + FreeType 实测 advance/bbox；无精确字体时回退 em 模型并在 limits 明示），但不因此把有效成稿降为 `partial`，也不保证各机器字形度量完全一致。

## 七、幂等是字节级

同一输入跑两次，`presentation.pptx` 的 sha256 相同：保存后由 `pptlib.normalise_package()` 重打包，zip 成员时间戳固定 1980-01-01、core properties 固定 2020-01-01。包根 `gain_report.json`、`template_matrix_results.json` 与 `selftest/selftest_report.json` 是随包冻结的本机运行证据；复跑时把报告写到包外，不覆盖包内副本，报告里的 `byte_identical` 与 `idempotent` 在本案例均为 true。若某天不同，先查 LibreOffice 版本是否变了——PDF 是它的产物，PDF 不进对比，但 `render_diff` 的页数会受影响。

## 八、规模与打包约束

本包为纯 UTF-8 文本包：不超过 50 个文件、单文件不超过 500 KB、解压总计不超过 2 MB，无二进制、无符号链接、无缓存、无凭证。`SKILL.md` 自设不超过 7500 B 的可读性目标；超过只写 `compliance_report.warnings[].scan="skill_md_suggestion"`，不进入 `violations[]`。示例模板与配图不入包，由 `examples/build_example_template.py` 在运行时生成，保证示例与代码同步。

## 九、改编模式能保证什么、不能保证什么

`--adapt` 能保证：页数与页序不变、每页标题与段落文本逐字不变、图片二进制不变（按 sha256 比对）、版式换成目标模板的对应版式。不能保证：源 deck 里手工拖出来的浮动文本框会保留原来的位置——它的文字会进入正文占位符（内容不丢，签名可比对），但版式重排后位置由模板决定。改编报告用 `floating_text_shapes.before/after` 记录这类形状的数量，`0/0` 表示整份 deck 全部由占位符承载，此时位置也一并重排。

## 十、页数由输入决定，不由包决定

`--slide-count N` 时 N 是硬约束：拆页/合并都要精确到 N，做不到就 `slide_count_infeasible` 并判 fail。没有 `--slide-count` 时才退回公式建议值，此时产出的页数只是建议值，报告里 `slide_count_source=formula` 明确标注，不当作满足"固定页数"的证据。PDF 未生成时目标页数以 `pptx_slide_count` 核对。

## 十一、幂等与跨环境

`normalise_package()` 让同一台机器、同一 python-pptx 版本下的 zip sha256 稳定。换机器、换 python-pptx 或 LibreOffice 版本后 zip 与 PDF 字节都可能变，这不算缺陷；跨环境只承诺"内容签名与检查结论相同"，不承诺字节相同。

## 十二、标题断行与角色解析的边界

标题换行的策略是"先整体适配，再按词边界拆"。词表只覆盖科研中文常见双字词与英文、数字单位串；遇到表外的专有名词（新造术语、罕见缩写），切点可能落在它中间，此时 `title_lines_valid` 只能保证"每行是原句连续子串"，不能保证语义完整。缓解办法是把该词加进 `TITLE_WORD_GUARD`，这是显式的维护动作，不做自动分词。

角色解析按占位符类型与几何位置打分，名字只作 tie-breaker。若模板出现"图片占位符放在页面下半、正文占位符做成通栏"这类非常规布局，结构分可能与实际意图不符；此时 `roles` 里的 `structure` 分与 `name_hit` 会同时留档，便于人工复核。技能不承诺对任意未知模板零配置命中。

## 十三、环境探测与清单回退

运行时会探测环境清单与渲染器候选路径；没有清单时按常见形状试，全部失败才回退本机，报告保留每次 rc 与 stderr 前 20 行，因此"接口不符"和"渲染器不存在"可区分。清单命令支持 `{input}`、`{output}`、`{output_dir}` 占位符；参数含空格时按 shell 引号切分，纯路径按单 token 处理。候选探测日志写入 `render_diff.json.environment`，不伪报转换器存在。

## 十四、交付质量与环境验证的边界

`ooxml_verify` 中 slide→layout→master→theme 结构链破损是 blocking，`ooxml_verify.failures` 非空并使 `all_pass=false`；`placeholder_audit`（slide→layout 按 idx、layout→master 按归一化类型、几何是否继承自 layout）与 `theme_font_audit`（run 字体是否都在主题三族声明内）只读保存后的 OPC XML，其 warning 为 advisory，写入 `warnings`/`degradations` 而不使 `all_pass=false`。字体缺失或主题字体替换记 `font_substitution` degradation/warning；缺失目标版式阻断生成；缺失目标占位符时回退框完整填充则记 `placeholder_missing` degradation 并保持 `pass`；无渲染器或缺少 PyMuPDF 分别以 `render_unmeasured`/`geometry_unmeasured` 记入 `verification_limited` 并保持有效成稿 `pass`。`overflow_compression.json`、表格、备注、图片绑定等历史细分字段仍作为证据，不替代 `batch_check` 的 blocking overflow 阈值。真实损坏 PDF 或转换器失败按 blocking `render_unmeasured` 如实失败，临时不可读仍重试恢复。

输出目录卫生会搬走除 `presentation.pptx`、最终 `presentation.pdf` 与 `result.json` 外的所有普通文件到 `work_dir/quarantine/`，不会删除；目录内若残留子目录或额外文件仍会被 `output_hygiene` 记为不干净。坏输入只保证写 `status=failed` 的 `result.json` 并返回 2，不伪造 `presentation.pptx`；空论文在 `build_plan` 前以 `EMPTY_PAPER`/`NO_SECTION` 失败，`pptx` 为空且不生成 `untitled` 封面；若输入契约显式声明 `pages.minItems>0`，失败结果只填 `produced=false` 的失败诊断项以满足容器类型，不代表生成了幻灯片。基线对照里的 `manual_fix_pages` 是可量化代理（六项检查失败、内容缺失或渲染未匹配的计划页数），不是人工实测；`wall_clock_sec` 仅同机同次可比，跨机器/复跑可能变化。

## 十五、缺少正文占位符时的回退几何边界

缺 body/content 占位符时，正文回退框读取目标页标题占位符的实际 bbox，从标题底边加 `max(0.15 in, 2.5% 画布高度)` 安全间距开始，左右不越出标题安全边与页面边距，底部不超过页脚/页码带与画布安全区；若沿用原固定比例框已经满足这些约束（例如标题置顶模板），则保持原框。剩余高度仍不足时，仅在回退文本框路径把字号阶梯扩展到 9 pt，极端情况按末尾收缩最长要点并在 `fill_log.body` 记 `fallback_text_trimmed`，不把正文框上移覆盖标题。`placeholder_missing` 保持 degradation/limit 非 blocking；真实人为重叠、越界、缺页或母版破坏仍由原 `batch_check` 门禁阻断。标题占位符本身异常巨大或位于页面底部时，回退正文可能被压缩到很小字号或需要人工换模板；本包不重新设计模板版式，也不放宽 blocking 检测。