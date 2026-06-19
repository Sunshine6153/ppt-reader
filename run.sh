#!/usr/bin/env bash
# ============================================================
# PPT Map-Reduce 翻译工具 - 一键启动脚本
# 自动激活虚拟环境并运行，无需手动 source .venv/bin/activate
#
# 用法:
#   ./run.sh                          # 使用 .env 中的 INPUT_PPTX
#   ./run.sh my_course.pptx           # 指定单个文件
#   ./run.sh a.pptx b.pptx            # 多个文件批量处理
#   ./run.sh input/*.pptx             # 通配符批量处理
# ============================================================
set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# 检查虚拟环境
if [ ! -f ".venv/bin/activate" ]; then
    echo "❌ 虚拟环境不存在，正在创建..."
    python3 -m venv .venv
    source .venv/bin/activate
    pip install -r requirements.txt
    echo "✅ 依赖安装完成"
else
    source .venv/bin/activate
fi

echo "🚀 启动 PPT 翻译工具..."
echo ""

python ppt_translator.py "$@"
