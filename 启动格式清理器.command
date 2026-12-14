#!/bin/bash
# macOS 双击启动器：在 docx 阶段消除姓名中的字间空格（脱敏前置步骤）
# 复用「启动法答网下载器」建立的虚拟环境，不重复安装依赖

cd "$(dirname "$0")" || exit 1

echo "=========================================="
echo "   法答网精选答问 · 姓名空格格式清理器"
echo "   （脱敏前置步骤 / 老师三层清洗框架）"
echo "=========================================="
echo ""

# 1. 检查 Python3
if ! command -v python3 >/dev/null 2>&1; then
    echo "[错误] 未检测到 python3，请先安装 Python 3。"
    read -n 1 -s -r -p "按任意键退出..."
    exit 1
fi

# 2. 复用下载器的虚拟环境；若不存在则创建
VENV_DIR="$HOME/.fadawang_venv"
if [ ! -d "$VENV_DIR" ]; then
    echo "未发现已有虚拟环境，正在初始化 ($VENV_DIR)..."
    python3 -m venv "$VENV_DIR"
fi

VENV_PY="$VENV_DIR/bin/python"

# 3. 确保 python-docx 可用
"$VENV_PY" - << 'EOF'
import importlib.util, subprocess, sys
if importlib.util.find_spec("docx") is None:
    print("正在安装 python-docx ...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
EOF

if [ $? -ne 0 ]; then
    echo ""
    echo "[错误] 依赖库安装失败，请检查网络连接。"
    read -n 1 -s -r -p "按任意键退出..."
    exit 1
fi

echo ""
echo "说明：默认原地覆盖，文件名不变，目录内只保留清理后版本。"
echo "      仅清理四类标签行中「单字姓名内部空格」（如 陈 汉 → 陈汉），"
echo "      单位与姓名之间的分隔空格不动。"
echo "      清理为幂等操作，重复运行不会二次改动。"
echo ""
echo "------------------------------------------"

# 4. 运行清理脚本
"$VENV_PY" clean_format.py

echo "------------------------------------------"

# 5. 打开输出目录
TARGET_DIR="$(pwd)"
if [ -d "$TARGET_DIR" ]; then
    open "$TARGET_DIR"
fi

echo ""
read -n 1 -s -r -p "运行结束，按任意键关闭窗口..."
echo ""
