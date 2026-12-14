# Provenance

本仓库是 B 题提交候选包的公开镜像，内容可直接对照验收。

| 项 | 值 |
| :-- | :-- |
| 包文件名 | `B_ppt-template-fitter_v0.11.1.zip` |
| 包字节 | 129064 |
| SHA256 | `FB60CF6B0C31DE3BA7D37463E850EE0CF46596A28446792DBC43AF6DF5CD4E1E` |
| 包内文件数 | 37 |
| 包内合计字节 | 386655 |
| 对应 tag | `v0.11.1` |
| 前序 tag | `v0.11`（保留，不删除） |

除本文件外，仓库内容与提交包一致。入库前已做远端与本地的逐字节比对：`SKILL.md` 8474 B、`run_pipeline.py` 14620 B，SHA256 均相等，未发生换行符转换或编码改写。

v0.11.1 只改三份文档：`AUDIT_RESPONSE.md` 的生态推广理由、`CHANGELOG.md` 的版本条目、`compliance_report.json` 的总大小；脚本、90 格矩阵、自测数字未动，总分仍 86.0。

## 版本规则

提交后到分数回来前，提交包不改名、不覆盖、不重打包。后续版本另开 tag，不在 `v0.11.1` 上修改；旧 tag `v0.11` 保留，不删除。

## 自检入口

    python selftest/run_selftest.py

    python compliance_check.py .

## 边界

平台对接部分（office-renderer）的证据来自本地桩，真机未验；模板侧的真实 case 输入未取得。本仓库不改变这一结论。