# Provenance

本仓库是提交用冻结包的公开镜像，内容可直接对照验收。

| 项 | 值 |
| :-- | :-- |
| 冻结包文件名 | `B_ppt-template-fitter_v0.11_submission.zip` |
| 冻结包字节 | 131421 |
| 冻结包 SHA256 | `868328C6E1ED652BB3807275179844DA26741DB5E468077BD0E288C0C367C9A3` |
| 包内文件数 | 37 |
| 包内合计字节 | 386365 |
| 对应 tag | `v0.11` |

除本文件外，仓库内容与冻结包一致。入库前已做远端与本地的逐字节比对：`SKILL.md` 8474 B、`run_pipeline.py` 14620 B，SHA256 均相等，未发生换行符转换或编码改写。

## 版本规则

提交后到分数回来前，冻结包不改名、不覆盖、不重打包。后续版本另开 tag，不在 `v0.11` 上修改。

## 自检入口

    python selftest/run_selftest.py

    python compliance_check.py --root .

## 边界

平台对接部分（office-renderer）的证据来自本地桩，真机未验；模板侧的真实 case 输入未取得。本仓库不改变这一结论。