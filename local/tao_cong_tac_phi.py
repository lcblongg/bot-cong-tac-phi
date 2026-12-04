#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BÓT TẠO FILE EXCEL CÔNG TÁC PHÍ  (v2)

Chạy:
    python3 tao_cong_tac_phi.py "config_cong_tac_phi.xlsx"
hoặc bấm đúp:  "Tao cong tac phi.command"

BOT sẽ:
  1. Đọc file config (sheet "Thông tin kỳ" + "Hóa đơn").
  2. Quét THƯ MỤC HÓA ĐƠN: đọc từng file .pdf / .eml, lấy số hóa đơn,
     số tiền, mã tra cứu, website tra cứu, MST bên bán, ĐỊA CHỈ người mua.
       - ĐỔI TÊN file  ->  HĐX_<số hóa đơn>.pdf / .eml
       - KIỂM TRA địa chỉ người mua. Sai  ->  đổi tên thành
         "HĐX_<số> [SAI ĐỊA CHỈ].pdf"  và cảnh báo.
  3. Tính tổng KM từ file Numbers (CHỈ ĐỌC) theo kỳ Từ ngày - Đến ngày.
  4. Tính tiền claim (bậc thang 1.500 / 1.900 đ/km) + điền số bù.
  5. Sao file Excel mẫu -> điền DNTT, Bảng kê chi tiết, và MỤC TRA CỨU HĐ
     (lấy từ PDF) -> lưu file xuất.

KHÔNG chạm vào: file Numbers, file Excel mẫu.
"""

import sys
import re
import html
import email
import email.header
import unicodedata
import datetime as dt
from pathlib import Path

import openpyxl

# ============ ĐỊA CHỈ NGƯỜI MUA BẮT BUỘC (CPM VIỆT NAM) ============
DIA_CHI_CHUAN = "Tầng 5, Số 231 – 233 Lê Thánh Tôn, Phường Bến Thành, TP Hồ Chí Minh, Việt Nam"
TEN_NGUOI_MUA = "CÔNG TY CỔ PHẦN CPM VIỆT NAM"
MST_NGUOI_MUA = "0305908974"

DNTT_INV_ROW0 = 27
DNTT_INV_ROW_MAX = 33
TRACUU_ROW0 = 3


# --------------------------------------------------------------------------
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


def collapse(s):
    return re.sub(r"\s+", " ", (s or "")).strip()


def parse_money(s):
    if s is None:
        return None
    s = str(s).strip()
    s = re.sub(r"[^\d]", "", s)          # "660.088" -> "660088"
    return int(s) if s else None


def parse_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if v in (None, ""):
        return None
    s = str(v).strip().replace("-", "/").replace(".", "/")
    for fmt in ("%d/%m/%Y", "%m/%d/%Y", "%d/%m/%y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    die(f"Không đọc được ngày: {v!r}")


def to_number(v):
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[.,\s]", "", str(v))
    try:
        return float(s)
    except ValueError:
        die(f"Không đọc được số: {v!r}")


def chia_ky_cong_tac(tu, den, n):
    """Chia kỳ [tu..den] (tính cả 2 đầu) thành n đoạn ngày liền nhau, gần bằng nhau.
    Đoạn dài hơn dồn về CUỐI. Đoạn cuối luôn kết thúc đúng ngày 'den'.
    VD 21/07 - 20/08 (31 ngày), 4 hóa đơn -> 7,8,8,8 ngày:
        21/07-27/07 · 28/07-04/08 · 05/08-12/08 · 13/08-20/08
    """
    n = max(1, n)
    tong = (den - tu).days + 1
    base, rem = divmod(tong, n)
    doan, cur = [], tu
    for i in range(n):
        dai = base + (1 if i >= n - rem else 0)
        end = den if i == n - 1 else cur + dt.timedelta(days=max(1, dai) - 1)
        doan.append((cur, end))
        cur = end + dt.timedelta(days=1)
    return doan


def mileage_amount(km):
    if km < 1000:
        return round(km * 1500)
    return round(1000 * 1500 + (km - 1000) * 1900)


def tidy_url(u):
    """Chuẩn hóa link tra cứu về dạng đầy đủ, bấm được."""
    u = (u or "").strip().rstrip("/#")
    if not u:
        return ""
    if not u.startswith("http"):
        u = "https://" + u
    if "pvoil.vn" in u:
        return "https://hoadon.pvoil.vn/Invoice/search#"
    if "vnpt-invoice.com.vn" in u:
        return u + "/"
    return u


def norm_addr(s):
    s = unicodedata.normalize("NFC", s or "").lower().strip()
    s = s.replace("–", "-").replace("—", "-")
    s = re.sub(r"\s*-\s*", "-", s)
    s = re.sub(r"tp\.?\s*hồ chí minh|thành phố hồ chí minh|tp\s*hcm|tphcm|hcmc", "hcm", s)
    s = re.sub(r"\bsố\b", " ", s)
    s = s.replace(".", " ").replace(",", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


# --------------------------- ĐỌC PDF HÓA ĐƠN --------------------------------
def read_pdf_text(path):
    from pypdf import PdfReader
    try:
        r = PdfReader(str(path))
        return "\n".join((p.extract_text() or "") for p in r.pages)
    except Exception as e:
        return ""


def extract_invoice(path):
    raw = read_pdf_text(path)
    t = collapse(raw)
    d = {"file": path, "so_hd": None, "so_tien": None, "vat": 0,
         "web": "", "ma_tra_cuu": "", "mst_ban": "", "dia_chi_mua": "",
         "dia_chi_ok": False, "ngay": None}
    if not t:
        return d

    # ----- số hóa đơn -----
    m = (re.search(r"Số\s*\(No\)?\s*:\s*(\d{5,10})", t)
         or re.search(r"Ký hiệu[^0-9]{0,20}?Số:\s*(\d{5,10})", t)
         or re.search(r"\bSố:\s*(\d{5,10})\b", t))
    if m:
        d["so_hd"] = m.group(1)

    # ----- website + mã tra cứu -----
    m = re.search(r"[Tt]ra cứu hóa đơn[^:]*tại:\s*(https?://[^\s,)]+|[a-z0-9.\-]+\.vn)", t)
    if m:
        d["web"] = tidy_url(m.group(1))
    m = re.search(r"[Mm]ã tra cứu[^:]*:\s*([A-Za-z0-9\-]+)", t)
    if m:
        d["ma_tra_cuu"] = m.group(1)

    # ----- MST bên bán -----
    m = re.search(r"Đơn vị bán hàng[^:]*:\s*(.+?)\s*Mã số thuế[^:]*:\s*(\d{10,13})", t)
    if m:
        d["mst_ban"] = m.group(2)
    else:
        m = re.search(r"(SƠN HẢI|XĂNG DẦU[^0-9]{0,40})\s*(\d{10})", t)
        if m:
            d["mst_ban"] = m.group(2)

    # ----- số tiền + VAT -----
    kkknt = "KKKNT" in t
    m = (re.search(r"Tổng cộng tiền thanh toán[^:]*:\s*([\d.]+)", t)
         or re.search(r"Cộng tiền hàng[^:]*:\s*([\d.]+)", t))
    if m:
        d["so_tien"] = parse_money(m.group(1))
    if kkknt:
        d["vat"] = 0
    else:
        m = re.search(r"Tiền thuế GTGT[^:]*:\s*([\d.]+)", t)
        d["vat"] = parse_money(m.group(1)) or 0 if m else 0

    # ----- ngày hóa đơn -----
    m = re.search(r"Ngày\s*(\d{1,2})\s*tháng\s*(\d{1,2})\s*năm\s*(\d{4})", t)
    if m:
        try:
            d["ngay"] = dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            pass

    # ----- loại hàng: Xăng (X) hay Dầu (D) -----
    d["loai"] = "X"
    m = re.search(r"(Xăng|Dầu)\s+[^\n]{0,40}?(Lít|Kg|lít|kg)\b", t, re.I)
    if m:
        d["loai"] = "D" if m.group(1)[0].lower() == "d" else "X"

    # ----- địa chỉ người mua -----
    m = re.search(r"(Tầng\s*\d+[^:]*?Lê Thánh Tôn[^:]*?(?:Việt Nam|Vietnam)\.?)", t, re.I)
    if m:
        d["dia_chi_mua"] = collapse(m.group(1))
    d["dia_chi_ok"] = (
        TEN_NGUOI_MUA.lower() in t.lower()
        and MST_NGUOI_MUA in t
        and bool(d["dia_chi_mua"])
        and norm_addr(d["dia_chi_mua"]) == norm_addr(DIA_CHI_CHUAN)
    )
    return d


def eml_invoice_no(path):
    try:
        m = email.message_from_file(open(path, errors="replace"))
    except Exception:
        return None
    subj = str(email.header.make_header(email.header.decode_header(m.get("Subject", ""))))
    body = ""
    for p in m.walk():
        if p.get_content_type() in ("text/plain", "text/html"):
            try:
                body += p.get_payload(decode=True).decode(
                    p.get_content_charset() or "utf-8", errors="replace")
            except Exception:
                pass
    text = html.unescape(re.sub(r"<[^>]+>", " ", body))
    for pat in (r"[Ss]ố hóa đơn[:\s]*0*(\d{5,10})",
                r"[Hh]óa đơn điện tử số[:\s]*0*(\d{5,10})",
                r"Số[:\s]*0*(\d{6,10})"):
        mm = re.search(pat, subj + " " + text)
        if mm:
            return mm.group(1).zfill(8) if mm.group(1).isdigit() else mm.group(1)
    return None


# ------------------- QUÉT + ĐỔI TÊN FILE HÓA ĐƠN --------------------------
def safe_rename(src: Path, new_stem: str):
    if src.stem == new_stem:
        return src
    dst = src.with_name(new_stem + src.suffix)
    if dst.exists() and dst.resolve() != src.resolve():
        print(f"     [BỎ QUA đổi tên] đã tồn tại: {dst.name}")
        return src
    src.rename(dst)
    print(f"     đổi tên: {src.name}  ->  {dst.name}")
    return dst


def process_folder(folder: Path):
    """Trả về dict {số hóa đơn: thông tin} từ các PDF trong thư mục."""
    if not folder.is_dir():
        die(f"Không thấy thư mục kỳ này:\n    {folder}\n"
            "-> Tạo thư mục đó, hoặc sửa ô 'Thư mục hóa đơn' / 'file xuất' trong config,\n"
            "   hoặc kéo-thả thư mục vào cửa sổ khi BOT hỏi.")

    pdfs = sorted(folder.glob("*.pdf"))
    emls = sorted(folder.glob("*.eml"))
    if not pdfs:
        co = "\n".join(f"       - {f.name}" for f in sorted(folder.iterdir())) or "       (trống)"
        die(f"Không có file .pdf hóa đơn nào trong thư mục kỳ này:\n    {folder}\n"
            f"   File đang có ở đó:\n{co}\n"
            "-> Chép các file hóa đơn (.pdf và .eml) vào đúng thư mục này rồi chạy lại.")

    print(f"\n  Quét {len(pdfs)} PDF + {len(emls)} EML trong: {folder}")
    data = {}
    for pdf in pdfs:
        inv = extract_invoice(pdf)
        so = inv["so_hd"]
        if not so:
            print(f"     [!] Không đọc được số hóa đơn: {pdf.name}")
            continue
        pre = "HĐD" if inv["loai"] == "D" else "HĐX"   # Xăng -> HĐX, Dầu -> HĐD
        mark = "" if inv["dia_chi_ok"] else " [SAI ĐỊA CHỈ]"
        newp = safe_rename(pdf, f"{pre}_{so}{mark}")
        inv["file"] = newp
        inv["_pre"] = pre
        if not inv["dia_chi_ok"]:
            print(f"     [!] SAI/THIẾU ĐỊA CHỈ hóa đơn {so}:")
            print(f"         thấy : {inv['dia_chi_mua'] or '(không tìm thấy dòng địa chỉ Lê Thánh Tôn)'}")
            print(f"         cần  : {DIA_CHI_CHUAN}")
        data[so] = inv

    # đổi tên EML theo số hóa đơn (dùng loại X/D của PDF tương ứng)
    for eml in emls:
        so = eml_invoice_no(eml)
        so = (so or "").lstrip("0")
        match = next((k for k in data if k.lstrip("0") == so and so), None)
        if match:
            pre = data[match].get("_pre", "HĐX")
            mark = "" if data[match]["dia_chi_ok"] else " [SAI ĐỊA CHỈ]"
            safe_rename(eml, f"{pre}_{match}{mark}")
        else:
            print(f"     [!] EML không khớp hóa đơn nào: {eml.name}")
    return data


# ----------------------- KM TỪ FILE NUMBERS ------------------------------
def tinh_km(path, tu_ngay, den_ngay):
    try:
        from numbers_parser import Document
    except ImportError:
        die("Chưa cài numbers-parser.  Chạy:  pip3 install --user numbers-parser")
    p = Path(path)
    if not p.exists():
        die(f"Không thấy file Numbers: {path}")

    doc = Document(str(p))
    routes = {}
    for sh in doc.sheets:
        for tb in sh.tables:
            if tb.name.strip() == "Route Plan":
                routes[sh.name] = tb

    thang = set()
    d = tu_ngay
    while d <= den_ngay:
        thang.add((d.month, d.year))
        d += dt.timedelta(days=1)

    tong, chi_tiet, thieu = 0.0, {}, []
    for (mm, yy) in sorted(thang):
        ten = f"Lịch đi shop {mm}/{yy % 100}"
        tb = routes.get(ten) or next((routes[k] for k in routes if k.strip() == ten), None)
        if tb is None:
            thieu.append(ten)
            continue
        for r, cells in enumerate(tb.rows(values_only=True)):
            if r == 0 or len(cells) < 7:
                continue
            ngay, km = cells[2], cells[6]
            if isinstance(ngay, dt.datetime):
                ngay = ngay.date()
            if isinstance(ngay, dt.date) and isinstance(km, (int, float)):
                if tu_ngay <= ngay <= den_ngay:
                    tong += km
                    chi_tiet[ngay] = chi_tiet.get(ngay, 0.0) + km
    if thieu:
        die("Không thấy sheet Route Plan cho: " + ", ".join(thieu) +
            "\n-> Kiểm tra tên sheet trong file Numbers hoặc nhập tay ô 'Tổng KM (ghi đè)'.")
    return tong, chi_tiet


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


# --------------------------- ĐIỀN EXCEL ---------------------------------
def fill_workbook(cfg, invoices, km, out_path):
    wb = openpyxl.load_workbook(cfg["file_mau"])

    dn = wb["DNTT"]
    dn["G3"] = f"Thời gian/ Time: {cfg['thang_label']}"
    # giữ nguyên câu mẫu của DNTT!C10, chỉ đổi phần "tháng <M/YYYY>" ở cuối
    c10 = str(dn["C10"].value or "Công tác phí tháng")
    c10 = re.sub(r"th[áa]ng\s*\S*\s*$", f"tháng {cfg['thang_label']}", c10.strip())
    if "tháng" not in c10:
        c10 += f" tháng {cfg['thang_label']}"
    dn["C10"] = c10
    for r in range(DNTT_INV_ROW0, DNTT_INV_ROW_MAX + 1):
        for col in ("B", "F", "G", "H", "I", "J"):
            dn[f"{col}{r}"].value = None
            dn[f"{col}{r}"].hyperlink = None
    # D27 (mã dự án) đã có sẵn trong file mẫu — không đụng
    for i, inv in enumerate(invoices):
        r = DNTT_INV_ROW0 + i
        if r > DNTT_INV_ROW_MAX:
            die("Quá nhiều hóa đơn - mẫu DNTT chỉ đủ 7 dòng.")
        dn[f"A{r}"] = i + 1
        dn[f"B{r}"] = inv["mota"]
        dn[f"F{r}"] = cfg["thang_label"]
        dn[f"G{r}"] = inv["_g"]
        dn[f"H{r}"] = inv["_h"]
        dn[f"I{r}"] = inv["_i"]
        dn[f"J{r}"] = inv["so_hd"]

    bk = wb[next(s for s in wb.sheetnames if s.strip() == "Bảng kê chi tiết")]
    bk["H3"] = f"Thời gian/ Time: {cfg['month']:02d}/{cfg['year']}"
    if cfg["muc_dich"]:
        bk["C4"] = cfg["muc_dich"]
    bk["C7"] = cfg["dia_diem"]
    bk["D7"] = (f"{cfg['tu_ngay'].month}/{cfg['tu_ngay'].day}/{cfg['tu_ngay'].year} - "
                f"{cfg['den_ngay'].month}/{cfg['den_ngay'].day}/{cfg['den_ngay'].year}")
    bk["E7"] = cfg["so_dem"]
    bk["G7"] = cfg["so_ngay_pd"]
    bk["D16"] = round(km)
    bk["H23"] = cfg["tam_ung"] if cfg["tam_ung"] else None

    tc = wb[next(s for s in wb.sheetnames if s.strip() == "Tra cứu HĐ")]
    for r in range(TRACUU_ROW0, TRACUU_ROW0 + 30):
        for col in ("B", "C", "D", "E"):
            tc[f"{col}{r}"].value = None
            tc[f"{col}{r}"].hyperlink = None
    for i, inv in enumerate(invoices):
        r = TRACUU_ROW0 + i
        tc[f"B{r}"] = inv.get("_loai_hd", "HĐX")
        tc[f"C{r}"] = inv["_web"]
        tc[f"D{r}"] = inv["_ma_tra_cuu"]
        tc[f"E{r}"] = inv["_pdf"]["mst_ban"]

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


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

    cfg, invoices = read_config(cfg_path)
    resolve_paths(cfg, folder_override)

    print("=" * 64)
    print(f"  CÔNG TÁC PHÍ THÁNG {cfg['thang_label']}")
    print(f"  Kỳ           : {cfg['tu_ngay']:%d/%m/%Y}  ->  {cfg['den_ngay']:%d/%m/%Y}")
    print(f"  Thư mục kỳ   : {cfg['thu_muc_hd']}")
    print(f"  File sẽ tạo  : {cfg['file_xuat']}")
    print("=" * 64)

    # 1) quét thư mục hóa đơn + đổi tên + kiểm tra địa chỉ
    pdf_data = process_folder(Path(cfg["thu_muc_hd"]))

    sai_dc = [k for k, v in pdf_data.items() if not v["dia_chi_ok"]]
    if sai_dc:
        print("\n  ===> HÓA ĐƠN SAI ĐỊA CHỈ (đã gắn nhãn [SAI ĐỊA CHỈ]): "
              + ", ".join(sai_dc))

    # 1b) nếu sheet 'Hóa đơn' để trống -> TỰ lập danh sách từ MỌI PDF trong thư mục
    if not invoices:
        print("\n  Sheet 'Hóa đơn' trống -> dùng TẤT CẢ PDF trong thư mục.")
        items = list(pdf_data.values())

        # cảnh báo hóa đơn ngoài kỳ (chỉ nhắc, KHÔNG bỏ)
        for v in items:
            if v["ngay"] and not (cfg["tu_ngay"] <= v["ngay"] <= cfg["den_ngay"]):
                print(f"     [nhắc] HĐ {v['so_hd']} ghi ngày {v['ngay']:%d/%m/%Y} — ngoài kỳ "
                      f"{cfg['tu_ngay']:%d/%m}–{cfg['den_ngay']:%d/%m} (ngày phát hành HĐ có thể trễ, "
                      f"vẫn dùng).")

        # sắp theo NGÀY tăng dần; trùng ngày -> số tiền NHỎ trước, LỚN sau
        # => hóa đơn to nhất của ngày trễ nhất nằm cuối cùng (= hóa đơn được chỉnh)
        order = sorted(items, key=lambda v: (v["ngay"] or dt.date(2100, 1, 1),
                                             v["so_tien"] or 0, v["so_hd"]))
        for v in order:
            invoices.append(dict(so_hd=v["so_hd"], mota="", override=None))
        print(f"     -> {len(invoices)} hóa đơn (giữ hết), sắp theo ngày; hóa đơn cuối = "
              f"HĐ to nhất của ngày trễ nhất -> được chỉnh cho khớp KM.")
        print("        (Muốn tự đặt thứ tự / hóa đơn cuối thì điền sheet 'Hóa đơn'.)")

    if not invoices:
        die("Không có hóa đơn nào: sheet 'Hóa đơn' trống và thư mục cũng không có PDF đọc được.")

    # 2) ghép hóa đơn trong config với PDF
    missing = []
    for inv in invoices:
        so = inv["so_hd"]
        pd_ = pdf_data.get(so) or next(
            (v for k, v in pdf_data.items() if k.lstrip("0") == (so or "").lstrip("0")), None)
        if pd_ is None:
            missing.append(so or inv["mota"])
            continue
        inv["_pdf"] = pd_
        inv["_web"] = pd_["web"]
        inv["_ma_tra_cuu"] = pd_["ma_tra_cuu"]
        inv["_vat"] = pd_["vat"] or 0
        inv["_loai_hd"] = "HĐD" if pd_.get("loai") == "D" else "HĐX"
        inv["_real"] = inv["override"] if inv["override"] is not None else pd_["so_tien"]
        if cfg["strict_addr"] and not pd_["dia_chi_ok"]:
            die(f"Hóa đơn {so} SAI ĐỊA CHỈ (chế độ 'Chính xác tuyệt đối'). "
                f"Xin hóa đơn đúng địa chỉ rồi chạy lại.")
    if missing:
        co = ", ".join(sorted(pdf_data)) or "(không có)"
        die("Sheet 'Hóa đơn' có hóa đơn KHÔNG thấy PDF trong thư mục: "
            + ", ".join(dict.fromkeys(str(m) for m in missing))
            + f"\n   Thư mục         : {cfg['thu_muc_hd']}"
            + f"\n   PDF đang có ở đó: {co}"
            + "\n-> Sửa 'Số hóa đơn' trong sheet 'Hóa đơn' cho khớp, "
              "hoặc để TRỐNG cả sheet 'Hóa đơn' để BOT tự lập danh sách từ PDF.")

    used = {inv["so_hd"] for inv in invoices}
    thua = [k for k in pdf_data if k not in used and k.lstrip("0") not in {u.lstrip('0') for u in used if u}]
    if thua:
        print("\n  [Ghi chú] PDF có trong thư mục nhưng KHÔNG đưa vào Excel: " + ", ".join(thua))

    # 2b) NỘI DUNG DNTT: chia kỳ công tác thành N đoạn ngày liền nhau (N = số hóa đơn)
    if cfg["den_ngay"] < cfg["tu_ngay"]:
        die(f"'Đến ngày' ({cfg['den_ngay']:%d/%m/%Y}) sớm hơn 'Từ ngày' "
            f"({cfg['tu_ngay']:%d/%m/%Y}) — kiểm tra lại config.")
    doan = chia_ky_cong_tac(cfg["tu_ngay"], cfg["den_ngay"], len(invoices))
    for inv, (s, e) in zip(invoices, doan):
        loai_txt = "dầu" if inv.get("_loai_hd") == "HĐD" else "xăng"
        auto = f"CP {loai_txt} xe: {s:%d/%m/%Y} - {e:%d/%m/%Y}"
        if not inv["mota"]:
            inv["mota"] = auto
        inv["_khoang"] = auto

    # 3) KM + tiền claim
    if cfg["km_override"]:
        km = cfg["km_override"]
        print(f"\n  Tổng KM: {km:,.0f}  (nhập tay)")
    else:
        km, ct = tinh_km(cfg["file_numbers"], cfg["tu_ngay"], cfg["den_ngay"])
        print(f"\n  Tổng KM: {km:,.0f}  (tự tính từ {Path(cfg['file_numbers']).name})")
        for d in sorted(ct):
            print(f"      {d:%d/%m}: {ct[d]:>6,.0f}")

    tien_di_lai = mileage_amount(km)
    tien_ks = cfg["so_dem"] * 500_000
    tien_pd = cfg["so_ngay_pd"] * 200_000
    tong_cp = tien_di_lai + tien_ks + tien_pd
    print("-" * 64)
    print(f"  Đi lại (KM) : {tien_di_lai:>15,.0f}")
    if tien_ks:
        print(f"  Khách sạn   : {tien_ks:>15,.0f}")
    if tien_pd:
        print(f"  Per-diem    : {tien_pd:>15,.0f}")
    print(f"  TỔNG CHI PHÍ: {tong_cp:>15,.0f}")
    if cfg["tam_ung"]:
        print(f"  Tạm ứng     : {cfg['tam_ung']:>15,.0f}")
        print(f"  Thu/chi thêm: {tong_cp - cfg['tam_ung']:>15,.0f}")

    # 4) SỐ TIỀN HÓA ĐƠN:
    #    - Các hóa đơn (trừ hóa đơn CUỐI): giữ ĐÚNG số trên PDF.
    #    - Hóa đơn CUỐI: chỉnh xuống cho TỔNG = tiền đi lại theo KM.
    #      Nếu tổng đã khớp sẵn -> hóa đơn cuối giữ nguyên.
    for inv in invoices:
        if inv["_real"] is None:
            die(f"Không đọc được số tiền hóa đơn {inv['so_hd']} từ PDF.\n"
                f"-> Nhập tay cột 'Số tiền (ghi đè)' trong sheet 'Hóa đơn'.")
        inv["_i"] = int(round(inv["_real"]))
        inv["_h"] = int(round(inv["_vat"]))
        inv["_g"] = inv["_i"] - inv["_h"]

    last = invoices[-1]
    goc_last = last["_i"]                       # số thật trên PDF của hóa đơn cuối
    tong_khac = sum(v["_i"] for v in invoices[:-1])
    can_co = int(round(tien_di_lai - tong_khac))  # số hóa đơn cuối CẦN để tổng = tiền đi lại

    print("\n  Hóa đơn xăng đưa vào DNTT:")

    thieu = 0
    if can_co < 0:
        die(f"Các hóa đơn TRƯỚC hóa đơn cuối ({tong_khac:,.0f}) đã vượt tiền đi lại theo KM "
            f"({tien_di_lai:,.0f}).\n-> Bỏ bớt hóa đơn, hoặc kiểm tra lại KM / kỳ ngày.")
    elif can_co < goc_last:
        # cần ít hơn số thật -> CHỈNH XUỐNG hóa đơn cuối
        last["_i"] = can_co
        last["_g"] = can_co - last["_h"]
        adj_msg = (f"  Hóa đơn cuối HĐ {last['so_hd']}: {goc_last:,.0f}  ->  {can_co:,.0f}  "
                   f"(chỉnh XUỐNG cho tổng khớp tiền đi lại theo KM)")
    elif can_co == goc_last:
        adj_msg = "  (Tổng hóa đơn khớp sẵn tiền đi lại theo KM — không chỉnh gì.)"
    else:
        # cần NHIỀU hơn số thật -> KHÔNG bịa số. Giữ nguyên, báo thiếu.
        thieu = can_co - goc_last
        adj_msg = None

    for j, inv in enumerate(invoices):
        cuoi = "  <- hóa đơn cuối" if j == len(invoices) - 1 else ""
        print(f"      HĐ {inv['so_hd'] or '(?)':>9}  {inv['_i']:>12,.0f}   {inv['mota']}{cuoi}")

    print("-" * 64)
    tong_hd = sum(v["_i"] for v in invoices)
    if adj_msg:
        print(adj_msg)
    if thieu > 0:
        print(f"  !!! THIẾU HÓA ĐƠN: tổng hóa đơn {tong_hd:,.0f} < tiền đi lại theo KM "
              f"{tien_di_lai:,.0f}")
        print(f"      -> còn thiếu {thieu:,.0f} đồng. Bổ sung thêm hóa đơn xăng cho kỳ này")
        print(f"         rồi chạy lại. (BOT KHÔNG bịa tăng số hóa đơn cuối.)")
    print(f"  Tổng hóa đơn xăng : {tong_hd:>15,.0f}")
    print(f"  Tiền đi lại (KM)  : {tien_di_lai:>15,.0f}"
          + ("   => KHỚP." if abs(tong_hd - tien_di_lai) < 1 else ""))

    print("\n  Mục tra cứu HĐ (điền từ PDF):")
    for inv in invoices:
        print(f"      HĐ {inv['so_hd']:>8}  {inv['_web'] or '(?)':45}  {inv['_ma_tra_cuu'] or '(?)'}")

    # 5) xuất file  (resolve_paths đã tính sẵn đường dẫn đầy đủ)
    out = Path(cfg["file_xuat"])
    if out.is_dir() or not out.suffix:
        MON = ["", "Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        out = out / f"CS Le Cong Bao Long - {MON[cfg['month']]} {cfg['year']}.xlsx"
    if out.resolve() == Path(cfg["file_mau"]).resolve():
        die("File xuất trùng file mẫu.")
    existed = out.exists()
    fill_workbook(cfg, invoices, km, str(out))
    print("=" * 64)
    print(f"  {'ĐÃ GHI ĐÈ' if existed else 'ĐÃ TẠO'} FILE:")
    print(f"     {out}")
    print(f"     (thư mục: {out.parent})")
    print("  -> Mở bằng Excel/Numbers 1 lần cho công thức tự tính lại.")
    print("=" * 64)
    # mở Finder ngay tại file vừa tạo (macOS)
    try:
        import subprocess
        if sys.platform == "darwin":
            subprocess.run(["open", "-R", str(out)], check=False)
    except Exception:
        pass
    _pause()


if __name__ == "__main__":
    main()
