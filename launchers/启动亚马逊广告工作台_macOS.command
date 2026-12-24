#!/bin/bash
set -e

echo "=================================================="
echo "  亚马逊广告分析器工作台 (Amazon Ads Analyzer)"
echo "=================================================="
echo ""

APP_DIR="$HOME/amazon_ads_workbench"

if ! command -v python3 >/dev/null 2>&1; then
  echo "[错误] 未检测到 python3，请先安装 Python 3.10+"
  read -p "按回车键退出..."
  exit 1
fi

if ! command -v git >/dev/null 2>&1; then
  echo "[错误] 未检测到 git，请先安装 Git"
  read -p "按回车键退出..."
  exit 1
fi

if [ ! -d "$APP_DIR" ]; then
  echo "[1/3] 首次运行，正在从 GitHub 下载工作台代码到 $APP_DIR ..."
  git clone https://github.com/aurorahuang0113-source/muse_skill.git "$APP_DIR"
else
  echo "[1/3] 正在检查工作台更新..."
  cd "$APP_DIR" && git pull --ff-only || true
fi

cd "$APP_DIR"

if [ ! -d ".venv" ]; then
  echo "[2/3] 正在创建独立 Python 环境并安装依赖..."
  python3 -m venv .venv
fi

source .venv/bin/activate
pip install -q -r requirements.txt

echo "[3/3] 正在启动本地工作台并打开浏览器..."
(sleep 2 && open "http://127.0.0.1:8000") &
python3 -m uvicorn workbench_app:app --host 127.0.0.1 --port 8000
