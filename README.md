# local-first-ops-workbench

[![GitHub Pages](https://img.shields.io/badge/GitHub%20Pages-Live%20Demo-2ea44f?logo=github)](https://m1124759541-netizen.github.io/local-first-ops-workbench/)
[![Zero Backend](https://img.shields.io/badge/Architecture-Zero%20Backend%20HTML5-blue)](#架构设计)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

面向 **AI-Ops Camp（AI 工作流实战训练营）** 的 **零服务器离线运营工作台 + 多 AI 客户端通用治理框架**。直接双击 `index.html` 或启用 GitHub Pages 即可体验完整交互。

> 本仓库 `_assets/_core/` 中内置的 `members_db.js`、`dashboard_data.js`、`sop_index.js` 均为 **100% 虚构演示数据**，可直接本地预览或部署线上 Demo。

## 架构设计

```mermaid
flowchart LR
  A["本地台账 / 真源 JSON"] --> B["scripts/sync_dashboard.py<br/>scripts/build_member_archive_html.py<br/>scripts/build_sop_index.py"]
  B --> C["_assets/_core/*.js & *.json<br/>(离线数据桥)"]
  C --> D["index.html<br/>(零后端单页工作台)"]
  E["governance/selfcheck.py<br/>scripts/workbench_healthcheck.py"] --> C
  F["governance/hooks/pre-commit"] --> E
```

## 界面预览（1440px 实机截图）

| 经营大盘（Tab 1 · 多分部切换） | 画像与回访雷达（Tab 2 · 阶梯追踪） |
| :---: | :---: |
| ![经营大盘](./docs/screenshots/dashboard_overview.png) | ![画像与回访雷达](./docs/screenshots/member_archive_center.png) |

**SOP 离线全文检索（Tab 4 · 毫秒级关键词高亮）**

![SOP 全文检索](./docs/screenshots/sop_global_search.png)

## 四大核心模块

- **1. 离线经营大盘（Tab 1）**：支持 `全局汇总 / 华东分部 / 华南分部` 实时切换，呈现核心转化 KPI、4 项自建过程健康度指标（决策人到场率、阶梯回访完成率、定金转开营率、满任务待结营积压）、月度转化趋势、未成单卡点归因与在训交付进度。
- **2. 成员画像与 T+0/1/3/7 回访雷达（Tab 2）**：直连本地唯一硬盘真源 `members_db.json`（废除易丢失的浏览器 `localStorage`），支持按姓名/编号/目标岗位实时检索，查看前置实操耗时、匹配模块、核心诉求与 T+0/1/3/7 阶梯回访轨迹。
- **3. AI 提效账单测算器 & Prompt 模式库（Tab 3）**：交互式量化对比「纯手工处理」与「AI 自动化流水线」的单次提速倍率、周/年节省工时与折算人力价值；内置 6 大可复用 AI-Ops 工程与 Prompt 模式卡片。
- **4. SOP 离线全文检索（Tab 4）**：直连 `sop_index.js`，本地零延迟关键词高亮检索运营与交付规范。

## 多 AI 协作工程治理（`governance/` & `scripts/`）

- `governance/selfcheck.py`：脚本注册表、依赖环境与目录规范静态自检；
- `governance/gen_skill_index.py`：自动扫描生成 Skill 清单索引；
- `scripts/workbench_healthcheck.py`：工作台 4 项硬门禁体检脚本；
- `scripts/sync_dashboard.py`、`scripts/build_member_archive_html.py`、`scripts/build_sop_index.py`：离线数据桥生成与同步脚本；
- `governance/hooks/pre-commit`：Git 提交前自动拦截未登记脚本、敏感路径与规范违例（已处理中文路径 `core.quotepath=false`）；
- `governance/backup_recovery_checklist.md`：Git 留痕边界、大文件冷存策略与轻量恢复演练 SOP。

## 本地预览与 GitHub Pages 部署

1. **本地预览**：直接用浏览器打开根目录的 `index.html` 即可（无需启动任何 HTTP 服务）。
2. **GitHub Pages**：将本目录推送至 GitHub 仓库后，在 `Settings -> Pages` 选择 `main` 分支根目录，即可获得可交互的在线简历作品集链接。
3. **运行治理自检**：
   ```bash
   python3 governance/selfcheck.py
   ```
