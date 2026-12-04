#!/bin/bash
# Bấm đúp file này để chạy BOT tạo file Công tác phí.
D="$(cd "$(dirname "$0")" && pwd)"
cd "$D" || exit 1

# tìm file mã BOT (có thể nằm trong data/ hoặc cùng thư mục)
SCRIPT=""
for p in "$D/data/tao_cong_tac_phi.py" "$D/tao_cong_tac_phi.py" "$D/_bot/tao_cong_tac_phi.py"; do
  [ -f "$p" ] && SCRIPT="$p" && break
done
if [ -z "$SCRIPT" ]; then
  echo "Không tìm thấy 'tao_cong_tac_phi.py' (trong data/ hoặc cùng thư mục)."
  read -r -p "Nhấn Enter để đóng..." _
  exit 1
fi

PY="$(command -v python3 || true)"
if [ -z "$PY" ]; then
  echo "Không tìm thấy python3. Cài Python 3 (https://www.python.org/downloads/) rồi thử lại."
  read -r -p "Nhấn Enter để đóng..." _
  exit 1
fi

# cài thư viện lần đầu nếu thiếu
"$PY" - <<'CHK' 2>/dev/null || "$PY" -m pip install --user --quiet numbers-parser openpyxl pypdf
import numbers_parser, openpyxl, pypdf
CHK

echo
echo "  ============================================================"
echo "        BOT CÔNG TÁC PHÍ  -  được thiết kế bởi lcblongg"
echo "  ============================================================"

"$PY" "$SCRIPT" "$D/config_cong_tac_phi.xlsx"
