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

1. `ooxml_verify.py` 增加只读诊断：逐页记录占位符 idx/类型、slide→layout 按 idx 匹配、layout→master 按归一化类型匹配、是否由 layout 继承几何；同时核对实际 run 字体是否都在主题 major/minor × latin/ea/cs 声明集合内。两者写入 `ooxml_chain.json` 的 `placeholder_audit` 与 `theme_font_audit`，只报 warning，不参与 `all_pass` 或状态判定。
2. `fill_slots.py` 记录每页标题/正文字号阶梯的请求字号、实际选用字号、下降档数与压缩比；`batch_check.py` 在原有阻塞判定之外保留逐形状溢出估算；`deviation_report.py` 与 `run_pipeline.py` 汇总为 `overflow_compression.json` 和 `result.json.pages[].overflow_compression`，纯证据，不新增降级门禁。
3. `run_pipeline.py` 输出目录卫生扩展为：除 `presentation.pptx` 与契约元数据 `result.json` 外的任意普通文件都移入 `work_dir/quarantine/` 并记录，避免评分方误取旧稿或中间件；同时保持原子文件集合校验。
4. 坏输入（缺路径、非法 contract JSON）也写 `status="failed"` 的 `result.json`（含 `evidence`、`notes` 与 `bad_input` 失败行），CLI 仍返回 2。