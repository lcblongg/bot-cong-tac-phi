#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT TẠO FILE EXCEL CÔNG TÁC PHÍ — bản chạy tại máy (lớp mỏng gọi core.py).

Chạy:
    python3 tao_cong_tac_phi.py "config_cong_tac_phi.xlsx" [thư_mục_kỳ]
hoặc bấm đúp "Tao cong tac phi.command".

File này CHỈ lo phần máy: đọc file config Excel, đọc file trong thư mục kỳ, ghi file
kết quả, đổi tên hóa đơn tại chỗ. Toàn bộ logic (đọc PDF, KM, chỉnh hóa đơn cuối, điền
Excel) nằm trong core.py — dùng chung với bản web nên luôn cùng kết quả.
core.py được tìm ở: cùng thư mục, thư mục cha, hoặc thư mục data/.
KHÔNG chạm vào file Numbers và file Excel mẫu.
"""
import sys
import re
import datetime as dt
from pathlib import Path

import openpyxl

_here = Path(__file__).resolve().parent
for _p in (_here, _here.parent, _here / "data"):
    if (_p / "core.py").exists():
        sys.path.insert(0, str(_p))
        break
import core  # noqa: E402


def die(msg):
    print("\n[LỖI] " + msg)
    _pause()
    sys.exit(1)


def _pause():
    if sys.stdout.isatty():
        try:
            input("\nNhấn Enter để đóng...")
        except EOFError:
            pass


def parse_date(v):
    d = core.parse_date(v)
    if d is None:
        die(f"Không đọc được ngày: {v!r}")
    return d


def to_number(v):
    n = core.to_number(v)
    if n is None and v not in (None, ""):
        die(f"Không đọc được số: {v!r}")
    return n


parse_money = core.parse_money


# --------------------------- ĐỌC CONFIG ---------------------------------
def read_config(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    for need_sheet in ("Thông tin kỳ", "Hóa đơn"):
        if need_sheet not in wb.sheetnames:
            die(f"File config thiếu sheet '{need_sheet}'.")

    kv = {}
    for row in wb["Thông tin kỳ"].iter_rows(min_col=1, max_col=2, values_only=True):
        label = row[0]
        if label:
            kv[str(label).strip()] = row[1] if len(row) > 1 else None

    def get(prefix, required=True, default=None):
        for k in kv:
            if k.lower().startswith(prefix.lower()):
                return kv[k]
        if required:
            die(f"Thiếu trường '{prefix}' trong sheet 'Thông tin kỳ'.")
        return default

    thang_val = get("Tháng công tác phí")
    month = year = None
    if isinstance(thang_val, (dt.datetime, dt.date)):
        month, year = thang_val.month, thang_val.year   # Excel đã đổi "8/2026" thành ngày
    else:
        s = str(thang_val).strip()
        mo = re.search(r"\b(\d{1,2})\s*[/\-]\s*(\d{4})\b", s)          # 8/2026
        if mo:
            month, year = int(mo.group(1)), int(mo.group(2))
        else:
            mo = re.search(r"\b(\d{4})\s*[/\-]\s*(\d{1,2})\b", s)      # 2026-08 / 2026/8
            if mo:
                year, month = int(mo.group(1)), int(mo.group(2))
            else:
                mo = re.match(r"\s*(\d{1,2})\s*$", s)                  # chỉ 1 con số -> tháng, năm hiện tại
                if mo:
                    month, year = int(mo.group(1)), dt.date.today().year
    if not month or not (1 <= month <= 12):
        die("Ô 'Tháng công tác phí' phải là tháng/năm, ví dụ  8/2026 .\n"
            f"   Nhận được: {thang_val!r}\n"
            "   (Excel hay tự đổi '8/2026' thành ngày — BOT vẫn đọc được, nhưng nếu lỗi thì\n"
            "    gõ có dấu nháy đầu:  '8/2026   hoặc format ô thành Text.)")
    if year < 100:
        year += 2000

    che_do = str(get("Kiểm tra địa chỉ", required=False, default="Linh hoạt") or "Linh hoạt")

    cfg = dict(
        month=month, year=year, thang_label=f"{month}/{year}",
        tu_ngay=parse_date(get("Kỳ công tác — Từ ngày")),
        den_ngay=parse_date(get("Kỳ công tác — Đến ngày")),
        dia_diem=str(get("Địa điểm công tác") or "").strip(),
        muc_dich=str(kv.get("Mục đích công tác") or "").strip(),
        so_dem=int(to_number(get("Số đêm khách sạn")) or 0),
        so_ngay_pd=int(to_number(get("Số ngày Per-diem")) or 0),
        tam_ung=int(to_number(get("Tạm ứng (VND)")) or 0),
        km_override=to_number(kv.get("Tổng KM (ghi đè)")),
        thu_muc_ky=str(get("Thư mục kỳ", required=False, default="") or "").strip(),
        thu_muc_hd=str(get("Thư mục hóa đơn", required=False, default="") or "").strip(),
        file_numbers=str(get("File Numbers")).strip(),
        file_mau=str(get("File Excel mẫu")).strip(),
        file_xuat=str(get("Tên/đường dẫn file xuất", required=False, default="")
                      or get("Thư mục / tên file xuất", required=False, default="") or "").strip(),
        strict_addr=che_do.strip().lower().startswith(("chính xác", "chinh xac", "tuyệt", "strict")),
    )

    invoices = []
    for row in wb["Hóa đơn"].iter_rows(min_row=2, values_only=True):
        row = list(row) + [None] * 5
        stt, so_hd, mota, c4, c5 = row[:5]
        # chỉ nhận dòng có STT là số thứ tự (bỏ qua dòng ghi chú, dòng trống)
        if not isinstance(stt, (int, float)):
            continue
        so_hd_clean = re.sub(r"\D", "", str(so_hd or ""))
        mota_clean = str(mota or "").strip()
        if not so_hd_clean and not mota_clean:
            continue
        # 'Số tiền (ghi đè)' có thể ở cột 4 (mẫu mới) hoặc cột 5 (mẫu cũ có cột 'Dòng bù')
        override = parse_money(c5)
        if override is None:
            override = parse_money(c4)
        invoices.append(dict(so_hd=so_hd_clean or None, mota=mota_clean, override=override))
    return cfg, invoices


def resolve_paths(cfg, folder_override=None):
    """Xác định THƯ MỤC HÓA ĐƠN và FILE XUẤT từ các ô config + kéo-thả.

    Thư mục hóa đơn, ưu tiên:
      1. Kéo-thả khi chạy (folder_override)
      2. Ô 'Thư mục hóa đơn (nếu KHÁC...)'
      3. Ô 'Thư mục kỳ này'
      4. Thư mục của 'Tên/đường dẫn file xuất'
    File xuất:
      - Nếu ô file xuất là đường dẫn .xlsx cụ thể -> dùng nguyên.
      - Ngược lại -> <thư mục kỳ> / "CS Le Cong Bao Long - <M-YYYY>.xlsx"
    """
    MON = ["", "Jan", "Feb", "Mar", "Apr", "May", "Jun",
           "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    ten_file = f"CS Le Cong Bao Long - {MON[cfg['month']]} {cfg['year']}.xlsx"
    xuat_raw = cfg.get("file_xuat", "").strip()

    cands = [folder_override, cfg.get("thu_muc_hd"), cfg.get("thu_muc_ky")]
    if xuat_raw:
        px = Path(xuat_raw).expanduser()
        cands.append(str(px if (px.is_dir() or not px.suffix) else px.parent))
    ky = next((Path(c).expanduser() for c in cands if c), None)
    if ky is None:
        die("Chưa biết thư mục hóa đơn. Điền ô 'Thư mục kỳ này' trong config, "
            "hoặc kéo-thả thư mục khi chạy file .command.")

    if xuat_raw and Path(xuat_raw).expanduser().suffix.lower() == ".xlsx" and not folder_override:
        file_xuat = Path(xuat_raw).expanduser()
    else:
        file_xuat = ky / ten_file

    cfg["thu_muc_hd"] = str(ky)
    cfg["file_xuat"] = str(file_xuat)
    return cfg


# ------------------------------- MAIN ----------------------------------
def main():
    if len(sys.argv) < 2:
        die("Thiếu tham số.  Dùng:  python3 tao_cong_tac_phi.py <config.xlsx> [thư_mục_kỳ]")
    cfg_path = Path(sys.argv[1]).expanduser()
    if not cfg_path.exists():
        die(f"Không thấy file config: {cfg_path}")
    folder_override = None
    if len(sys.argv) >= 3 and str(sys.argv[2]).strip():
        folder_override = str(sys.argv[2]).strip().strip("'\"")

    c, invoices = read_config(cfg_path)
    resolve_paths(c, folder_override)
    if c["den_ngay"] < c["tu_ngay"]:
        die(f"'Đến ngày' ({c['den_ngay']:%d/%m/%Y}) sớm hơn 'Từ ngày' ({c['tu_ngay']:%d/%m/%Y}).")

    folder = Path(c["thu_muc_hd"])
    if not folder.is_dir():
        die(f"Không thấy thư mục kỳ này:\n    {folder}\n"
            "-> Tạo thư mục đó, hoặc sửa config, hoặc kéo-thả thư mục vào cửa sổ khi BOT hỏi.")
    paths = {f.name: f for f in sorted(folder.iterdir())
             if f.suffix.lower() in (".pdf", ".eml")}
    mau, nums = Path(c["file_mau"]).expanduser(), Path(c["file_numbers"]).expanduser()
    if not mau.is_file():
        die(f"Không thấy file Excel mẫu: {mau}")

    print("=" * 64)
    print(f"  CÔNG TÁC PHÍ THÁNG {c['thang_label']}")
    print(f"  Kỳ           : {c['tu_ngay']:%d/%m/%Y}  ->  {c['den_ngay']:%d/%m/%Y}")
    print(f"  Thư mục kỳ   : {folder}")
    print(f"  File sẽ tạo  : {c['file_xuat']}")
    print("=" * 64)

    cfg = core.Config(
        month=c["month"], year=c["year"], tu_ngay=c["tu_ngay"], den_ngay=c["den_ngay"],
        dia_diem=c["dia_diem"], muc_dich=c["muc_dich"], so_dem=c["so_dem"],
        so_ngay_pd=c["so_ngay_pd"], tam_ung=c["tam_ung"], km_override=c["km_override"],
        strict_addr=c["strict_addr"])
    R = core.generate(mau.read_bytes(), [(n, p.read_bytes()) for n, p in paths.items()],
                      cfg, invoices or None,
                      nums.read_bytes() if (nums.is_file() and not c["km_override"]) else None)

    # đổi tên hóa đơn tại chỗ (HĐX_<số> / HĐD_<số> [SAI ĐỊA CHỈ])
    for old, new in R.renamed:
        src, dst = paths[old], paths[old].with_name(new)
        if src == dst:
            continue
        if dst.exists():
            print(f"     [BỎ QUA đổi tên] đã tồn tại: {dst.name}")
        else:
            src.rename(dst)
            print(f"     đổi tên: {old}  ->  {new}")

    for m in R.log:
        print("  " + m)
    for w in R.warnings:
        print("  [!] " + w)
    if not R.ok:
        die("\n".join(R.errors))

    print("-" * 64)
    print(f"  Tổng KM       : {R.km:,.0f}  ({R.km_source})")
    print(f"  Tiền đi lại   : {R.tien_di_lai:>15,.0f}")
    print(f"  Tổng chi phí  : {R.tong_cp:>15,.0f}")
    for r in R.invoices:
        print(f"      HĐ {r['so_hd'] or '(?)':>9}  {r['thanh_toan']:>12,.0f}   {r['mota']}")
    print(f"  Tổng hóa đơn  : {R.tong_hd:>15,.0f}" + ("   => KHỚP." if R.khop else ""))
    if R.thieu:
        print(f"  !!! THIẾU HÓA ĐƠN {R.thieu:,.0f} đồng — bổ sung rồi chạy lại.")

    out = Path(c["file_xuat"])
    if out.resolve() == mau.resolve():
        die("File xuất trùng file mẫu.")
    existed = out.exists()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(R.xlsx_bytes)
    print("=" * 64)
    print(f"  {'ĐÃ GHI ĐÈ' if existed else 'ĐÃ TẠO'} FILE:\n     {out}")
    print("  -> Mở bằng Excel/Numbers 1 lần cho công thức tự tính lại.")
    print("=" * 64)
    if sys.platform == "darwin":
        import subprocess
        subprocess.run(["open", "-R", str(out)], check=False)
    _pause()


if __name__ == "__main__":
    main()
