# 本地优先工作区 · 备份与恢复清单（通用模板）

本清单用于规范「本地优先（Local-First）」运营工作区的分层备份策略：小体积文本、脚本与配置由 Git 实时留痕，大体积二进制资产由独立冷存包定期归档。

## 1. 备份分层边界

| 分层 | 涵盖资产 | 留痕/存放方式 | 恢复方式 |
|---|---|---|---|
| **Git 实时追踪** | 业务脚本、校验规则 `rules.yaml`、前端单页工作台、结构化 JSON 真源、SOP 索引与文档 | 本地 Git 历史 + 私有远端仓库 | `git checkout <hash> -- <文件路径>` 或 `git revert <hash>` |
| **可重算衍生缓存**（`.gitignore` 忽略） | 断言运行日志报告、`__pycache__`、临时构建产物 | 无需备份 | 重新执行同步/构建脚本即可再生 |
| **大体积二进制资产**（`.gitignore` 忽略） | 批量导出的高分辨率 PNG 交付卡片、历史复盘 PPT 与视频素材 | 定期打包至独立冷存盘 / 加密网盘 | 从最近一期 `.tar.gz` 冷存包解压恢复 |

## 2. 轻量恢复演练命令（建议每月演练一次）

```bash
# 1. 从 Git 历史无损恢复指定 JSON 真源至临时目录演练
mkdir -p /tmp/ops_restore_drill
git show HEAD:_assets/_core/members_db.json > /tmp/ops_restore_drill/members_db.json

# 2. 校验恢复文件与现行真源的 SHA-256 一致性
shasum -a 256 /tmp/ops_restore_drill/members_db.json _assets/_core/members_db.json

# 3. 演练完毕清理临时目录
rm -rf /tmp/ops_restore_drill
```

## 3. 大文件增量冷存参考命令

```bash
# 按日期打包二进制输出目录至外部备份盘
tar -czf "/path/to/external_backup/assets_$(date +%Y%m%d).tar.gz" samples/ docs/screenshots/
```
