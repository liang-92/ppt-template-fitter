# 同题公开材料调研记录（2026-12-17）

本文件全部为原创摘要，只记录检索到的公开来源、可核验事实与本包据此采用的结构性做法；不复制任何外部仓库的代码、提示词或文案。凡涉及外部仓库的分数或提交号，一律属于“仓库自述、未核实”，不得当作平台官方成绩。

## 检索范围与限制

- GitHub 仓库检索 `ppt-710fbc72` 返回 `total_count=30`；精确短语搜索命中多个公开仓库与文件。
- 平台页面 `https://play.bohrium.com/challenge/ppt-710fbc72` 可打开，但本题 leaderboard 页面只返回前端占位内容，未读到公开排名或官方分数；`https://play.bohrium.com/station/buct/p2` 可打开。
- 因此本记录只把下列仓库内容当作结构参考。仓库自述的分数/提交编号不是平台官方结果，本包不引用、不推算、不写入任何预计分。

## 可核验公开来源

| 来源 | 链接 | 本次核验的版本/文件 | 可验证事实（仅结构观察） |
| --- | --- | --- | --- |
| academic-slideproof-ppt-710fbc72 | https://github.com/xiaobaianning/academic-slideproof-ppt-710fbc72 | commit `9b0f20b6a986eb4f059e67f06665d1c2763bc719`，README | 将输入、工作区、交付目录分开；交付 `result.json` 与演示文件，并附计划、讲稿、事实账本、证据映射、改动记录、模板审计、结构审计、渲染结果、质量报告和运行清单；另有校验入口重新打开成品核对指纹、页数、关系与引用。 |
| ppt-710fbc72-template-format-adapter | https://github.com/gelandema/ppt-710fbc72-template-format-adapter | commit `a2bda3d20dffbae65024f5a3863fdb8f7e11a9f4`，README | 强调保护模板字节/占位符/备注，按“检查→计划→带哈希约束的修订说明”推进；旧稿到目标模板逐页映射或显式排除并记录源/目标/页哈希；几何调整做碰撞检查与图像比例保持；字体证据区分真实 OOXML、系统与 PDF 证据，缺失时明确说明；以不可变版本、可恢复修订和诚实 partial 约束交付。 |
| academic-template-adapter-ppt-710fbc72 | https://github.com/zgongzhang674-dotcom/academic-template-adapter-ppt-710fbc72 | commit `7db06c39c0233618f34e7edb1a286c3ddd61f983`，README | 强调真实母版/版式/占位符继承、可编辑对象、数字与来源绑定、全册渲染复核；示例状态区分“已构建未复核”和“已渲染未目视复核”，需实际读页后解除；有结果契约检查入口。 |
| academic-deck-builder | https://github.com/8731030lu/academic-deck-builder | commit `8e110af79447e434468b1de79d6449d03ab0a99`，README | 记录字体度量探测、规则化字号阶梯与多图网格、真实母版/版式/占位符继承；构建日志含 schema 版本；导出 PDF/PNG 后做越界/版心溢出、逐页字符覆盖、图片盒与备注回读检查；最多两轮修复循环并保留违规列表。 |
| zzu-campus-challenge（题面/迭代/调研归档） | https://github.com/hcl274/zzu-campus-challenge | `ppt-710fbc72/problem.md` SHA `77f27a8353b3a90634a0175d86048661e72dc6b8`；`ITERATIONS.md` SHA `d73fba8d30779ad087d40398b00b74b693737d0f`；`RESEARCH.md` SHA `c87e0c10ba08c54811dcacf1abcebeb6d9e46164` | 公开保存完整题面与 Harbor 提交约定，并汇总同题常见技术环节：真实继承、原生页码域、三族主题字体、主题指纹、溢出移备注、contain-fit、shape id 重分配、确定性 zip、输出目录只留一个 pptx、输出契约自适应。仓库内的分数与提交号均为仓库自述、未核实；本记录不据此推算分数，也不把它们写成平台成绩。 |

## 规范依据

- python-pptx 占位符继承说明：https://python-pptx.readthedocs.io/en/latest/dev/analysis/placeholders/index.html 与 https://python-pptx.readthedocs.io/en/stable/dev/analysis/placeholders/slide-placeholders/index.html 。可核验要点：slide 占位符指向 layout 占位符（按 idx），位置/尺寸等从 layout 继承。
- Microsoft MS-OI29500 占位符条目：https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/3ec954b2-37a6-41da-8973-04a592c91fb2 。可核验要点：同一页/母版/版式内 placeholder idx 不重复；slide 上非特殊值的 idx 须在 layout 中找到同值占位符；继承关系按 idx 对应。
- 继承顺序说明：https://learn.microsoft.com/en-gb/answers/questions/5444307/building-a-slide-master-in-powerpoint-after-alread 。可核验要点：Theme → Master → Layouts → Slides。

## 本包第三轮据此新增的结构性能力

1. `ooxml_verify.py` 增加只读诊断：逐页记录占位符 idx/类型、slide→layout 按 idx 匹配、layout→master 按归一化类型匹配、是否由 layout 继承几何；同时核对实际 run 字体是否都在主题 major/minor × latin/ea/cs 声明集合内。两者写入 `ooxml_chain.json` 的 `placeholder_audit` 与 `theme_font_audit`。（第三轮当时只报 warning；自 v0.11.17 起这些 warning 已升级为 blocking failure，见下方“v0.11.17 对照与不足”。）
2. `fill_slots.py` 记录每页标题/正文字号阶梯的请求字号、实际选用字号、下降档数与压缩比；`batch_check.py` 在原有阻塞判定之外保留逐形状拟合记录；`deviation_report.py` 与 `run_pipeline.py` 汇总为 `overflow_compression.json` 和 `result.json.pages[].overflow_compression`，纯证据，不新增降级门禁。
3. `run_pipeline.py` 输出目录卫生扩展为：除 `presentation.pptx` 与契约元数据 `result.json` 外的任意普通文件都移入 `work_dir/quarantine/` 并记录，避免评分方误取旧稿或中间件；同时保持原子文件集合校验。
4. 坏输入（缺路径、非法 contract JSON）也写 `status="failed"` 的 `result.json`（含 `evidence`、`notes` 与 `bad_input` 失败行），CLI 仍返回 2。

## v0.11.17 补充对照（2026-12-19，仅结构观察）

本轮通过 GitHub 仓库检索补充查看通用模板填装/论文转演示项目的目录结构与验证入口；以下均为公开 README/目录信息，只学结构与验证思路，不复制代码、提示词或文案，不引用任何仓库自述分数。

| 公开项目 | 链接 | 结构与验证入口（公开观察） | 本包不足与可借鉴处（不复制） |
| --- | --- | --- | --- |
| GordenSun/GordenPPTSkill | https://github.com/GordenSun/GordenPPTSkill | 模板目录 + `edits.json` 编辑清单 + `build_pptx.py` 非破坏式写文本，另提供 `render_slides.py` 预览和 manifest/版本清单；字体用 fontconfig alias 说明处理。 | 它把“模板内容编辑”与“渲染预览”分成清晰两段，并有逐文件 manifest；本包缺少逐模板的编辑模式与单独的纯预览入口，只适合整篇论文自动生成流程，且模板覆盖面窄。 |
| zouchenzhen/thesis-defense-pptx-skill | https://github.com/zouchenzhen/thesis-defense-pptx-skill | 从论文 PDF/LaTeX 与指定模板生成可编辑答辩 PPTX；示例脚本会 dump 结构、扫描旧模板残留词；验证依赖 PowerPoint COM 导出逐页 PNG、总览图和文字溢出检查。 | 该项目的验证入口更接近真实 PowerPoint 视图；本包仅在 Linux 用 LibreOffice/PyMuPDF 做几何与文本审计，明确不能证明 PowerPoint 逐页视觉一致，也没有旧模板残留词扫描。 |
| ferdinandobons/brand-docs | https://github.com/ferdinandobons/brand-docs | 先把现有 Office 模板抽取为 Brand Profile，生成时只允许使用 profile 中真实存在的样式/字体/版式，`verify` 拒绝引用模板中不存在对象的 profile，并做视觉 QA。 | 本包已有模板映射与 OOXML 审计，但缺少独立的“profile 自校验入口”和对未声明品牌元素的结构化拒绝；后续可借鉴其先验证配置再生成的分层，而非复制实现。 |
| jeonghun-app/pptx-deck-skill | https://github.com/jeonghun-app/pptx-deck-skill | 品牌 profile + PLAN→BUILD→QA；文本按实际渲染字体度量，渲染成 contact sheet 做检查，另有 deck-wide layout audit 看对齐、间距、对比度与可编辑性。 | 本包 v0.11.17 已改为真实系统字体 advance/bbox 度量，但仍缺独立 contact sheet 与全册对齐/间距/对比度审计；在无渲染器时只能标 unknown/partial。 |
| INK-Q/paper-seminar-deck | https://github.com/INK-Q/paper-seminar-deck | 提供 `deck_engine.py`（builtin/custom_pptx，含 `--inspect-template`）、`lint_deck.py`、`render.sh`；质检含版面越界、行尾孤字、缩写首次定义、标点等文字项，并输出 PPTX/PDF/逐页预览。 | 本包的几何/丢词检查较细，但没有“行尾孤字、缩写首次定义”等语言排版 lint，也缺少用户可单独运行的渲染脚本；这是本包的体验短板。 |
| kwlo/python-pptx-templater | https://github.com/kwlo/python-pptx-templater | 通过 Jinja2 数据和预定义 layout 生成 PPTX，结构简单、面向版式模板渲染。 | 其模板-数据分层清楚，但公开说明中没有失败契约或逐页渲染门禁；本包保留更严格的失败与几何门禁，同时应避免把可复用的模板数据层与流水线耦合过深。 |

补充结论（v0.11.18 复核：上述公开链接与结构入口仍作为对照，不复制代码/文字/分数）：同题公开项目普遍把“模板读取/配置校验”“生成”“渲染后检查”拆成独立入口；本包目前以一个主流水线覆盖全流程，在集成度上更强，但独立预览、独立版式审计、真实 PowerPoint 渲染验证与文本排版 lint 仍是明确缺口。上述缺口须在报告中如实列为外部未验证或后续改进项，不能以本包脚本通过替代真实 PowerPoint 目视验收。

## v0.11.18 复核（2026-12-19，仅结构观察）

- 通过 GitHub 公开仓库检索 `ppt-710fbc72` 复核，查询时点返回 `total_count=32`；上表已列公开项目仍作为结构与验证入口对照，不复制代码、提示词或文字，不引用任何仓库自述分数或推测平台得分。
- 对照后本包仍明确的不足：没有独立预览/contact sheet 入口；没有真实 PowerPoint COM/桌面目视验收，只做 LibreOffice/PyMuPDF PDF 几何与字符审计并标注 `powerpoint_visual_equivalence=not_proven`；没有行尾孤字、缩写首次定义等语言排版 lint；模板只支持“一个模板 + 一篇论文”，无多模板合并或品牌 profile 独立 verify 入口。v0.11.18 新增四类模板矩阵与单因素消融，但不把上述未验证项写成已通过。

## v0.11.19 复核（2026-12-20，Windows 实机）

- 在 Windows 本机用真实 Microsoft PowerPoint COM（`--converter powerpoint-com`）与 Windows LibreOffice 分别跑同一示例模板/论文（8 页），两路 `result.json` 均 `status=pass`、`failures=[]`；Windows 字体注册表解析使 Arial/Liberation Sans 精确命中，修复原先无 `fc-match` 导致全部字体被误判缺失的问题。
- 逐页渲染目视发现并修复真实缺陷：`insert_picture()` 对 6×4.5 in 图片占位符自动写入 `a:srcRect l=r=23333`，后续 contain 缩放到 6×2.4 in 时未清裁剪，导致科学配图两侧被裁掉并横向拉伸；v0.11.19 清除自动裁剪后等比居中，`batch_check` 新增 blocking `picture_crop`，负控加入对应反例。
- 跨引擎同名 PDF 在 150 dpi 下逐页比较：8/8 页页数一致，mean SSIM≈0.9538、min SSIM≈0.9204、最低 PSNR≈16.35 dB，图片 bbox IoU≈0.9994；报告只陈述实测度量，仍明确“不是逐像素等价”，也无独立第三方人工验收。独立预览/contact sheet、语言排版 lint、多模板 profile 仍为后续项。
