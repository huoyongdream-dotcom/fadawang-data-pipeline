#!/bin/bash
# macOS 双击启动器：使用独立虚拟环境自动安装依赖并运行法答网精选答问下载脚本

cd "$(dirname "$0")" || exit 1

echo "=========================================="
echo "   最高法「法答网精选答问」自动整理工具"
echo "=========================================="
echo ""

# 1. 检查 Python3
if ! command -v python3 >/dev/null 2>&1; then
    echo "[错误] 未检测到 python3，请先安装 Python 3。"
    read -n 1 -s -r -p "按任意键退出..."
    exit 1
fi

# 2. 创建独立虚拟环境（避开 Homebrew Python PEP 668 限制，且不污染知识库目录）
VENV_DIR="$HOME/.fadawang_venv"
if [ ! -d "$VENV_DIR" ]; then
    echo "正在初始化独立运行环境 ($VENV_DIR)..."
    python3 -m venv "$VENV_DIR"
fi

VENV_PY="$VENV_DIR/bin/python"

# 3. 检查并自动安装依赖库
"$VENV_PY" - << 'EOF'
import importlib.util, subprocess, sys
missing = [pkg for mod, pkg in [("requests", "requests"), ("bs4", "beautifulsoup4"), ("docx", "python-docx")] if importlib.util.find_spec(mod) is None]
if missing:
    print(f"正在安装所需依赖库: {', '.join(missing)} ...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])
EOF

if [ $? -ne 0 ]; then
    echo ""
    echo "[错误] 依赖库安装失败，请检查网络连接。"
    read -n 1 -s -r -p "按任意键退出..."
    exit 1
fi

# 4. 运行抓取脚本
"$VENV_PY" fetch_fadawang.py

# 5. 打开输出文件夹
TARGET_DIR="/Users/donhuo/兰迪/个人知识库/法答网精选问答"
if [ -d "$TARGET_DIR" ]; then
    open "$TARGET_DIR"
fi

echo ""
read -n 1 -s -r -p "运行结束，按任意键关闭窗口..."
echo ""
