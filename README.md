# BOT Công tác phí — bản web

Tự tạo file Excel công tác phí hàng tháng từ hóa đơn xăng. Thiết kế bởi lcblongg.

## Dùng
1. Điền **Thông tin kỳ** (tháng, kỳ từ/đến ngày, địa điểm, tạm ứng…).
2. Upload **hóa đơn** (.pdf + .eml của kỳ).
3. **Số KM**: upload file Numbers (bảng *Route Plan*) — hoặc gõ tay tổng KM.
4. Upload **file Excel mẫu** = file công tác phí tháng trước của bạn.
5. Bấm **Tạo file công tác phí** → tải file `.xlsx` + file zip hóa đơn đã đổi tên.
6. Mở file Excel bằng Excel/Numbers 1 lần cho công thức tự tính lại.

## BOT làm gì
- Đọc từng PDF: số hóa đơn, số tiền ("Tổng cộng tiền thanh toán"), VAT, mã tra cứu,
  website, loại hàng (Xăng→HĐX / Dầu→HĐD), địa chỉ người mua.
- Đổi tên file → `HĐX_<số>` / `HĐD_<số>`; địa chỉ sai → gắn nhãn `[SAI ĐỊA CHỈ]`.
- **KM**: cộng cột "Km di chuyển" bảng *Route Plan* trong kỳ Từ–Đến ngày.
- **Tiền đi lại** = `KM<1000 ? KM×1.500 : 1.000×1.500 + (KM−1000)×1.900`.
- **Nội dung DNTT** = chia kỳ thành N đoạn ngày liền nhau (N = số hóa đơn).
- **Hóa đơn cuối** (ngày trễ nhất / dòng cuối) được chỉnh XUỐNG cho tổng khớp tiền
  đi lại theo KM. Không đủ → báo THIẾU, không bịa tăng.
- Điền: **DNTT**, **Bảng kê chi tiết** (KM, địa điểm), **Tra cứu HĐ** (từ PDF).

## File
- `app.py` — giao diện Streamlit
- `core.py` — toàn bộ logic (dùng chung, làm việc trên bytes)
- `requirements.txt` · `.streamlit/config.toml`
- `HƯỚNG DẪN DEPLOY.md` — cách đưa lên web

## Chạy tại máy
```
pip3 install --user -r requirements.txt
streamlit run app.py
```

## Bản HTML (mở bằng trình duyệt, không cần server)
`bot-cong-tac-phi.html` — bấm đúp để mở. Cùng logic với `core.py` (cả chế độ lưu trú/nhiều chuyến và OCR),
chạy hoàn toàn trong trình duyệt: file không rời khỏi máy. Cần có mạng để tải thư viện (PDF.js, ExcelJS, JSZip,
Tesseract). Không đọc được file Numbers → gõ tay tổng KM. Ô "Địa điểm công tác" và "Khu vực chung"
nhớ giá trị gõ lần trước (lưu trong trình duyệt). Thư viện được ghim phiên bản + mã băm `integrity`:
đổi phiên bản thì phải tính lại mã băm, nếu không trình duyệt sẽ chặn.
Sửa logic ở `core.py` thì sửa cả trong file HTML — `npm test` sẽ báo nếu hai bên lệch nhau.

## Bản chạy tại máy (không cần web)
`local/tao_cong_tac_phi.py` + `local/Tao cong tac phi.command` — lớp mỏng: chỉ đọc file
`config_cong_tac_phi.xlsx` + thư mục hóa đơn, gọi `core.generate` (cùng logic bản web, kể cả OCR
và các kiểm tra), rồi ghi file Excel và đổi tên hóa đơn tại chỗ. Script tự tìm `core.py` ở cùng
thư mục, thư mục cha hoặc `data/`; đem sang máy khác thì chép kèm `core.py`.
Chế độ có lưu trú / nhiều chuyến chỉ có ở bản web. File config/số liệu không đưa lên git.

## Test
```
python3 test_core.py          # logic Python
npm install && npm test       # bản HTML: chạy cùng dữ liệu giả qua JS và core.py, so kết quả
```
