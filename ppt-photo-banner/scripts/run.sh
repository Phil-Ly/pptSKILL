#!/usr/bin/env bash
# 统一入口：自动解决 python-pptx / pillow 依赖，然后把参数透传给 make_banner_ppt.py
set -euo pipefail

HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SCRIPT="$HERE/make_banner_ppt.py"

if command -v uv >/dev/null 2>&1; then
  exec uv run --quiet --with python-pptx --with pillow python3 "$SCRIPT" "$@"
fi

if ! python3 -c "import pptx, PIL" >/dev/null 2>&1; then
  echo "正在安装依赖 python-pptx / pillow ..." >&2
  python3 -m pip install --quiet --user python-pptx pillow
fi

exec python3 "$SCRIPT" "$@"
