#!/bin/bash
set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROGRAM_DIR="$SCRIPT_DIR/程序文件"
cd "$SCRIPT_DIR"

echo "正在准备本地运行环境..."

if command -v python3 >/dev/null 2>&1; then
  PYTHON_BIN="python3"
elif command -v python >/dev/null 2>&1; then
  PYTHON_BIN="python"
else
  echo "未找到 Python。请先安装 Python 3。"
  read -n 1 -s -r -p "按任意键退出..."
  exit 1
fi

if [ ! -d "$PROGRAM_DIR/.运行环境" ]; then
  echo "首次运行：正在创建 程序文件/.运行环境 ..."
  "$PYTHON_BIN" -m venv "$PROGRAM_DIR/.运行环境"
fi

source "$PROGRAM_DIR/.运行环境/bin/activate"
export PYTHONPATH="$PROGRAM_DIR/离线依赖:${PYTHONPATH:-}"

echo "正在生成风电/光伏功率预测准确率统计..."
"$PROGRAM_DIR/.运行环境/bin/python" "$PROGRAM_DIR/生成风电光伏功率预测准确率统计.py"

echo
echo "完成。结果已生成到：生成文件"
read -n 1 -s -r -p "按任意键退出..."
