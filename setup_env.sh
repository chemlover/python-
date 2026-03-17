#!/bin/bash
# 使用 /home/ps/anaconda3 中的conda创建 literature 环境

CONDA_BIN="/home/ps/anaconda3/bin"
CONDA="$CONDA_BIN/conda"

if [ ! -f "$CONDA" ]; then
    echo "[错误] 未找到conda: $CONDA"
    echo "请确认anaconda安装路径正确"
    exit 1
fi

echo "[1/3] 创建conda环境 'literature'..."
$CONDA env create -f environment.yml

echo "[2/3] 激活环境并验证..."
source "$CONDA_BIN/../etc/profile.d/conda.sh"
conda activate literature

echo "[3/3] 安装完成！使用方法："
echo ""
echo "  conda activate literature"
echo "  python paper_scraper.py --keywords \"CRISPR\" --days 7"
echo ""
