# 缺陷记录

编号规则：D-xx 为包内缺陷编号；P0 阻塞交付、P1 影响结论正确性、P2 影响可读性。以下为本机发现并修复的真实问题与验证方式。

| 编号 | 级别 | 现象 | 根因 | 修复 | 验证 |
| --- | --- | --- | --- | --- | --- |
| D-01 | P0 | 图片放上去后尺寸没生效，成稿里比例 1.333 而源图 2.5 | `placeholder.insert_picture()` 返回的才是图片；`slide.shapes[-1]` 是另一个 shape | 用返回值赋给 `picture`，再改它的 left/top/width/height | `deck_check.json` 的 `picture.placed_ratio == source_ratio`；`render_diff` 每页图片数一致 |
| D-02 | P1 | 图注显示成"图 1. 图 1. 活性曲线" | 解析阶段 `CAPTION_PATTERN` 已消费编号，填充阶段又拼一次 | 解析时只留图注正文，填充时统一拼 `图 N. ` 前缀 | 示例稿图注文本逐字比对 |
| D-03 | P0 | 图片页的 3 条要点把正文占位符覆盖掉，内容丢失 | 图片页与要点页共用同一个 BODY 占位符 | 含图小节拆成两页：图片页只放图与图注，要点另起一页 | `page_plan.json` 8 页且每页 `bullets` 与源行号对得上 |
| D-04 | P1 | `batch_check` 认不出图片，图片比例检查恒跳过 | 填好的图片占位符 `shape_type` 仍是 `PLACEHOLDER` | `_is_picture()` 改判 `p:pic` 标签或 `.//a:blip` | `deck_check.json` 第 5 页出现 `picture` 字段 |
| D-05 | P1 | 每页都报"标题与正文重叠 100 %" | 用 `shape is title_shape` 比对象，python-pptx 每次代理都新建对象，恒为 False，于是标题与自己比 | 改按 `shape_id` 比较 | 示例稿 `blocking=0, warnings=0` |
| D-06 | P1 | 正常稿被判 `text_drift`（覆盖率 0.86） | 按 token 比文字，中文换行把词切断，PDF 里"词"少了 | 改字符多重集，阈值 0.9 | 8 页全部 `matched`，`coverage=1.0` |
| D-07 | P0 | 最小模板案例整条流水线崩在 `set_body` | `shape.placeholder_format` 在文本框上抛 `ValueError` 而非 `AttributeError`，`hasattr` 兜不住 | 建替补框时显式记 `origin`，事后不再猜 | `selftest` case_02 输出 8 页，回退记录进入 `fill_log` |
| D-08 | P0 | 4:3 模板导出后每行末尾少 6 个字，覆盖率 0.897 | 替补框用绝对英寸（0.75/1.55/11.8/5.2），10 in 宽的页面上右缘到 12.55 in，超出被裁 | 替补框改为按页面尺寸比例算（`BOX_FRACTIONS`）；`batch_check` 增加 `inside_page` blocking 检查 | case_02 核对：PDF 文字行尾完整，8 页 `coverage=1.0` |
| D-09 | P1 | 连续导出偶发 `unknown`（PowerPoint 实例退出失败） | 上一次 COM 实例未完全退出，`Open/Quit` 撞上忙状态 | 导出最多 3 次重试，退避 3 s/6 s，次数记 `export_attempts` | 三轮自检导出全部 `measured` |
| D-10 | P1 | 导出环境没有 PowerPoint COM 时无法验证 | 旧 `render_diff.py` 只有 COM 一条路 | 探测链 `probe_converters()` → `choose_converter()`（LibreOffice 优先、COM 仅 win32 且可 import，否则 None）；支持 `--converter auto|libreoffice|powerpoint-com|none` | 三分支均实测，`none` 返回 `unknown` 不崩且有效成稿保持 `pass` |
| D-11 | P1 | 版式角色按名字匹配，模板改名后全部错位 | 名字权重高于结构 | `probe_template.structure_score()` 按占位符类型与几何位置打分，名字只作 tie-breaker | `selftest` 全版式改名后角色索引不变 |
| D-12 | P0 | 缺字体时 em 模型静默当作实测，导出字形与排版可能不同 | 无真实字体解析与度量 | `fc-match`/Windows 字体注册表 + FreeType 真实 advance/bbox；缺字体回退 em 并记 `font_substitution` degradation/warning 与 `font_audit` | 缺字体模板有效成稿 `pass`、`all_pass=true`、warnings/limits 完整 |
| D-13 | P0 | 图片自动裁剪导致两侧被裁并拉伸 | `placeholder.insert_picture()` 写入 `a:srcRect` 裁剪 | `pptlib.clear_picture_crop()` 清除裁剪后 contain 等比居中；`batch_check` 增加 blocking `picture_crop` | 负控 8/8 含 `picture_crop` 反例；`adaptation_evidence.images` 含 `crop`/`all_crop_free` |
| D-14 | P1 | 封面缺副标题占位符时作者/副标题文本丢失 | 原逻辑只写 `subtitle text dropped` | 按比例在标题下方建回退文本框并写 `fill_log.fallbacks` | `case_02_minimal_template` 检查封面含示例作者文本 |
| D-15 | P0 | 有效成稿因字体/缺渲染器/占位符回退被整批判 `partial` 或 blocking | 环境验证完成度与交付质量混在同一状态字段 | 状态语义拆分：blocking failures 仅保留真实缺陷；警告/降级/验证受限写入独立字段，guard 对齐 | `selftest` 新增 converter_unavailable、contract_guard_warning_policy、status_negative_regression；真实损坏/溢出/缺图/母版破坏仍失败 |

## 当前守则

- **blocking 边界**：损坏 pptx、实际溢出/越界/重叠、缺图/图片拉伸或裁剪、母版结构链破坏、目标页数不符、输出卫生不干净均使 `status=fail`/`failed`。
- **warning/degradation 边界**：字体替代、占位符完整回退、缺 PyMuPDF 的 `geometry_unmeasured`、无转换器的 `render_unmeasured` 均记录可见字段，不阻断有效成稿，`status=pass` 与 `all_pass=true` 保持成立。
- **unknown 边界**：无法测量时写 `unknown` 与 `verification_limited`，不伪造 PDF 页数、bbox 或视觉结论；无转换器时 `pdf_path`/`export_pdf` 为空、`pdf_page_count=0`、`pdf_status=not_generated`、`export_verified=false`。
- **真实修复不回退**：小数切句、最终 PDF 交付、图片裁剪清除、Windows 字体注册表、封面副标题回退、空论文失败、缺版式拒绝造页均由自检与回归锁定。