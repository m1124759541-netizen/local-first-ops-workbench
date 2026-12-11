#!/bin/bash
set -e
export PYTHONDONTWRITEBYTECODE=1

BASE="${WORKSPACE_ROOT}"
CORE="$BASE/scripts/看板"
cd "$BASE"

# 优先使用环境变量或 AI Assistant 默认 Python，回退系统 python3
if [ -n "$AIOPS_PYTHON" ] && [ -x "$AIOPS_PYTHON" ]; then
  PY="$AIOPS_PYTHON"
elif [ -x "$HOME/.ai-assistant/binaries/python/envs/default/bin/python" ]; then
  PY="$HOME/.ai-assistant/binaries/python/envs/default/bin/python"
else
  PY="python3"
fi

echo "=================================================="
echo "  AI-Ops Camp · 工作台数据体检更新（只刷数据 + 硬门禁体检）"
echo "=================================================="
echo ""

echo "▶ [1/4] 同步核心表 → 经营大盘 _assets/_core/dashboard_data.json / .js..."
"$PY" "$CORE/sync_dashboard.py"

echo ""
echo "▶ [2/4] 同步核心表 → 成员档案 _assets/_core/members_db.json / .js..."
"$PY" "$CORE/build_member_archive_html.py"

echo ""
echo "▶ [3/4] 同步 SOP 总手册 → 全文搜索索引 _assets/_core/sop_index.js..."
"$PY" "$CORE/build_sop_index.py"

echo ""
echo "▶ [4/4] 执行工作台数据硬门禁体检..."
"$PY" "$CORE/workbench_healthcheck.py"

echo ""
echo "=================================================="
if [ -d "$BASE/.git" ] && [ -n "$(git -C "$BASE" status --porcelain prod/)" ]; then
  git -C "$BASE" add prod/
  git -C "$BASE" commit -m "auto: 工作台体检同步 $(date +%Y-%m-%d_%H:%M)" --quiet
  echo "  📦 已自动提交 Git 绿灯快照（仅含 prod/）"
fi
echo "  ✅ 同步与体检全部通过！刷新浏览器中的《实战工作台_v3.0.html》即可"
echo "=================================================="
if [ -t 0 ]; then
  echo ""
  read -r -p "按回车键关闭窗口..."
fi
