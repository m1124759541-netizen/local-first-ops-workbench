# Git Hooks 安装与使用说明

`.git/hooks/` 不受 Git 版本控制，本目录保存受 Git 追踪的钩子本体，换机器或重新 clone 后按下方步骤建立软链即可启用。

## 安装步骤（3 步）

在仓库根目录（`${WORKSPACE_ROOT}`）执行：

```bash
chmod +x "governance/hooks/pre-commit"
ln -sf "../../governance/hooks/pre-commit" ".git/hooks/pre-commit"
ls -la ".git/hooks/pre-commit"
```

## 设计边界

- **触发范围**：仅当 `git diff --cached` 涉及 `prod/` 路径时触发；纯 `exchange/` 或 `sandbox/` 变动零耗时放行。
- **执行内容**：只跑秒级只读 `governance/selfcheck.py`（检查 `registry.json` 完整性、Python 语法、依赖导入、核心表格 Sheet 契约、SSOT 漂移与索引时效）。
- **为何不放完整断言**：`run_checks.py --logic --cross --deliverables` 含 LibreOffice 公式重算（30–60 秒）且默认落盘报告，放在 `pre-commit` 会拖慢每次提交并污染工作区；完整断言保留在 `_断言/出周度报告前检查.command`（含 `--deep` Swift 语法检查）与每日定时巡检中。
- **解释器解析**：依次查找 `$AIOPS_PYTHON` → `$HOME/.ai-assistant/binaries/python/envs/default/bin/python` → 系统 `python3`。

## 紧急绕过

如确需在修复中途强制提交，可使用：

```bash
git commit --no-verify -m "..."
```

绕过后务必手动补跑一次自检：

```bash
"$HOME/.ai-assistant/binaries/python/envs/default/bin/python" "governance/selfcheck.py"
```
