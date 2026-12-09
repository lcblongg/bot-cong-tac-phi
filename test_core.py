# -*- coding: utf-8 -*-
"""Chạy:  python3 test_core.py   (hoặc pytest). Không cần file thật."""
import io
import datetime as dt
import openpyxl
import core


def test_mileage_tiers():
    assert core.mileage_amount(999) == 999 * 1500
    assert core.mileage_amount(1000) == 1_500_000
    assert core.mileage_amount(1500) == 1_500_000 + 500 * 1900


def test_chia_ky():
    d = core.chia_ky_cong_tac(dt.date(2026, 7, 21), dt.date(2026, 8, 20), 4)
    assert [(e - s).days + 1 for s, e in d] == [7, 8, 8, 8]
    assert d[0][0] == dt.date(2026, 7, 21) and d[-1][1] == dt.date(2026, 8, 20)
    try:
        core.chia_ky_cong_tac(dt.date(2026, 8, 1), dt.date(2026, 8, 3), 5)
        assert False, "phải báo lỗi khi hóa đơn nhiều hơn số ngày"
    except ValueError:
        pass


def test_extract_invoice_fields(monkeypatch=None):
    text = ("CÔNG TY CỔ PHẦN CPM VIỆT NAM Mã số thuế: 0305908974 "
            "Tầng 5, Số 231 – 233 Lê Thánh Tôn, Phường Bến Thành, TP Hồ Chí Minh, Việt Nam "
            "Đơn vị bán hàng: CÔNG TY XĂNG DẦU ABC Mã số thuế: 0301234567 "
            "Số (No): 00128208 Ngày 25 tháng 07 năm 2026 Xăng RON95 Lít "
            "Tổng cộng tiền thanh toán: 660.088 Tiền thuế GTGT: 48.896 Mã tra cứu: ABC-123")
    orig, core._pdf_text = core._pdf_text, lambda b: text
    try:
        d = core.extract_invoice(b"x")
    finally:
        core._pdf_text = orig
    assert d["so_hd"] == "00128208"
    assert d["mst_ban"] == "0301234567"          # MST người bán, không phải của CPM
    assert d["so_tien"] == 660088 and d["vat"] == 48896
    assert d["dia_chi_ok"] and d["loai"] == "X"


def _template(labels=True, shift=0, pd_rate=None):
    """Mẫu tối giản. labels=False: mẫu trống. shift: chèn thêm dòng trước bảng hóa đơn DNTT."""
    wb = openpyxl.Workbook()
    dn = wb.active
    dn.title = "DNTT"
    bk = wb.create_sheet(" Bảng kê chi tiết ")
    tc = wb.create_sheet("Tra cứu HĐ")
    if labels:
        dn["A9"], dn["A11"] = "STT", "Tổng cộng/ Total:"
        dn[f"A{24 + shift}"], dn[f"A{25 + shift}"] = "BẢNG KÊ CHỨNG TỪ", "STT"
        dn[f"G{34 + shift}"] = f"=SUM(G{27 + shift}:G{33 + shift})"
        bk["B4"], bk["B5"], bk["D12"] = "Mục đích công tác", "Địa điểm công tác", "Tổng:"
        bk["B15"], bk["B21"] = "(No.)", "Tổng cộng (Total)"
        bk["E22"], bk["E23"] = "Tổng chi phí", "Tạm ứng (Advance)"
        if pd_rate:
            bk["H6"], bk["I6"] = "Per-diem", pd_rate
        tc["B2"] = "Loại HĐ"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_tracuu_column_E_is_seller_mst():
    cfg = core.Config(month=8, year=2026, tu_ngay=dt.date(2026, 7, 21),
                      den_ngay=dt.date(2026, 8, 20))
    inv = [{"mota": "x", "chua_vat": 100, "vat": 8, "thanh_toan": 108, "so_hd": "00128208",
            "loai_hd": "HĐX", "web": "https://w", "ma_tra_cuu": "MA1", "mst_ban": "0301234567"}]
    out = core.fill_workbook(_template(), cfg, inv, 100)
    tc = openpyxl.load_workbook(io.BytesIO(out))["Tra cứu HĐ"]
    assert tc["E3"].value == "0301234567" and tc["D3"].value == "MA1"


def test_layout_missing_label_is_error_not_guess():
    try:
        core.detect_layout(openpyxl.load_workbook(io.BytesIO(_template(labels=False))))
        assert False, "mẫu thiếu nhãn phải báo lỗi"
    except ValueError as e:
        assert "thiếu nhãn" in str(e)


def _gen(invs, km, tmpl=None, so_ngay_pd=0):
    fake = iter(invs)
    orig, core.extract_invoice = core.extract_invoice, lambda b, buyer=None: dict(next(fake))
    try:
        cfg = core.Config(month=8, year=2026, tu_ngay=dt.date(2026, 7, 21),
                          den_ngay=dt.date(2026, 8, 20), km_override=km, so_ngay_pd=so_ngay_pd)
        files = [(f"f{i}.pdf", b"x") for i in range(len(invs))]
        return core.generate(tmpl or _template(), files, cfg)
    finally:
        core.extract_invoice = orig


def _inv(so, tien, vat=0, ocr=False, ngay=dt.date(2026, 8, 1)):
    return {"so_hd": so, "so_tien": tien, "vat": vat, "web": "w", "ma_tra_cuu": "m",
            "mst_ban": "0301234567", "dia_chi_mua": "x", "dia_chi_ok": True, "ngay": ngay,
            "loai": "X", "is_hotel": False, "from_ocr": ocr}


def test_generate_ok_ocr_warning_and_duplicate():
    R = _gen([_inv("1", 500_000), _inv("2", 900_000, ocr=True, ngay=dt.date(2026, 8, 9)),
              _inv("2", 900_000, ocr=True)], km=800)       # 800km = 1.200.000
    assert R.ok and R.tong_hd == 1_200_000 and R.khop
    assert any("OCR" in w for w in R.warnings)
    assert any("trùng" in w for w in R.warnings) and len(R.invoices) == 2


def test_generate_negative_vat_after_adjust_is_error():
    R = _gen([_inv("1", 1_000_000), _inv("2", 300_000, vat=50_000, ngay=dt.date(2026, 8, 9))], km=680)  # cần 1.020.000
    assert not R.ok and any("VAT" in e for e in R.errors)


def test_simple_mode_rejects_shifted_template_and_reads_perdiem_rate():
    R = _gen([_inv("1", 1_200_000)], km=800, tmpl=_template(shift=1))
    assert not R.ok and any("lệch vị trí" in e for e in R.errors)
    R = _gen([_inv("1", 1_200_000)], km=800, tmpl=_template(pd_rate=250_000), so_ngay_pd=2)
    assert R.ok and R.tien_pd == 500_000                   # định mức lấy từ mẫu, không phải 200.000


def test_ocr_address_tolerates_small_errors_text_pdf_does_not():
    sai1chu = ("CÔNG TY CỔ PHẦN CPM VIỆT NAM Mã số thuế: 0305908974 "
               "Tầng 5, Số 231 – 233 Lô Thánh Tôn, Phường Bến Thành, TP Hồ Chí Minh, Việt Nam "
               "Số (No): 00128208 Tổng cộng tiền thanh toán: 660.088")
    o_pdf, o_ocr = core._pdf_text, core.ocr_text
    try:
        core._pdf_text = lambda b: sai1chu
        assert not core.extract_invoice(b"x")["dia_chi_ok"]          # PDF chữ: phải khớp tuyệt đối
        core._pdf_text, core.ocr_text = (lambda b: ""), (lambda b: sai1chu)
        d = core.extract_invoice(b"x")
        assert d["from_ocr"] and d["dia_chi_ok"]                      # OCR: sai 1 chữ vẫn nhận
        core.ocr_text = lambda b: sai1chu.replace("Lô Thánh Tôn, Phường Bến Thành", "Nguyễn Huệ, Quận 1")
        assert not core.extract_invoice(b"x")["dia_chi_ok"]          # OCR: địa chỉ khác hẳn -> sai
    finally:
        core._pdf_text, core.ocr_text = o_pdf, o_ocr


if __name__ == "__main__":
    for n, f in list(globals().items()):
        if n.startswith("test_"):
            f()
            print("ok", n)
