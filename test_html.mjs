// Test bản HTML: chạy cùng dữ liệu giả qua JS (bot-cong-tac-phi.html) và Python (core.py), so kết quả.
// Chạy:  npm install && npm test        (cần python3 + các gói trong requirements.txt)
// Không dùng hóa đơn thật — repo public.
import { JSDOM } from "jsdom";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import assert from "node:assert/strict";

const require = createRequire(import.meta.url);
const ExcelJS = require("exceljs");
const pdfjs = require("pdfjs-dist/legacy/build/pdf.js");
const here = fileURLToPath(new URL(".", import.meta.url));

const dom = new JSDOM(fs.readFileSync(here + "bot-cong-tac-phi.html", "utf8"), { runScripts: "dangerously", url: "http://localhost/" });
Object.assign(dom.window, { ExcelJS, pdfjsLib: pdfjs });   // thư viện CDN -> bản npm
const B = dom.window.BOT;

// ---- dữ liệu giả ----
const CPM = "CÔNG TY CỔ PHẦN CPM VIỆT NAM Mã số thuế: 0305908974 ";
const DC = "Tầng 5, Số 231 – 233 Lê Thánh Tôn, Phường Bến Thành, TP Hồ Chí Minh, Việt Nam ";
const inv = (so, tien, { vat = 0, ngay = "01", dc = DC } = {}) => CPM + dc +
  `Đơn vị bán hàng: CÔNG TY XĂNG DẦU ABC Mã số thuế: 0301234567 Số (No): ${so} Ngày ${ngay} tháng 08 năm 2026 ` +
  `Xăng RON95 Lít Tổng cộng tiền thanh toán: ${tien} Tiền thuế GTGT: ${vat} Mã tra cứu: MA-${so}`;
const DC_SAI1 = DC.replace("Lê Thánh", "Lô Thánh"), DC_KHAC = "Số 1 Nguyễn Huệ, Quận 1, TP Hồ Chí Minh, Việt Nam ";

const EXTRACT = [   // [text, ocr?]
  [inv("00128208", "660.088", { vat: "48.896" }), false],
  [inv("00128209", "500.000", { dc: DC_SAI1 }), false],     // PDF chữ sai 1 chữ -> sai địa chỉ
  [inv("00128210", "500.000", { dc: DC_SAI1 }), true],      // OCR sai 1 chữ -> vẫn nhận
  [inv("00128211", "500.000", { dc: DC_KHAC }), true],      // OCR khác hẳn -> sai
  [CPM + DC + "Hóa đơn tiền phòng khách sạn Số (No): 00000777 Tổng cộng tiền thanh toán: 1.000.000", false],
];
const GEN = [   // [tên, [[text, ocr]...], km, {shift, pd_rate, so_ngay_pd}]
  ["chỉnh xuống", [[inv("10001", "500.000"), false], [inv("10002", "900.000", { ngay: "09" }), false]], 800, {}],
  ["thiếu", [[inv("10001", "300.000"), false]], 800, {}],
  ["trùng + OCR", [[inv("10001", "500.000"), false], [inv("10002", "700.000", { ngay: "09" }), true], [inv("10002", "700.000"), true]], 800, {}],
  ["mẫu lệch dòng", [[inv("10001", "1.200.000"), false]], 800, { shift: 1 }],
  ["per-diem từ mẫu", [[inv("10001", "1.200.000"), false]], 800, { pd_rate: 250000, so_ngay_pd: 2 }],
];

async function template({ shift = 0, pd_rate = null } = {}) {   // giống _template() trong test_core.py
  const wb = new ExcelJS.Workbook(), dn = wb.addWorksheet("DNTT"), bk = wb.addWorksheet(" Bảng kê chi tiết "), tc = wb.addWorksheet("Tra cứu HĐ");
  dn.getCell("A9").value = "STT"; dn.getCell("A11").value = "Tổng cộng/ Total:";
  dn.getCell(`A${24 + shift}`).value = "BẢNG KÊ CHỨNG TỪ"; dn.getCell(`A${25 + shift}`).value = "STT";
  dn.getCell(`G${34 + shift}`).value = { formula: `SUM(G${27 + shift}:G${33 + shift})` };
  for (const [c, v] of [["B4", "Mục đích công tác"], ["B5", "Địa điểm công tác"], ["D12", "Tổng:"], ["B15", "(No.)"],
    ["B21", "Tổng cộng (Total)"], ["E22", "Tổng chi phí"], ["E23", "Tạm ứng (Advance)"]]) bk.getCell(c).value = v;
  if (pd_rate) { bk.getCell("H6").value = "Per-diem"; bk.getCell("I6").value = pd_rate; }
  tc.getCell("B2").value = "Loại HĐ";
  return Buffer.from(await wb.xlsx.writeBuffer());
}

// ---- phía JS ----
const pickInv = d => ({ so_hd: d.so_hd, so_tien: d.so_tien, vat: d.vat, mst_ban: d.mst_ban, dia_chi_ok: d.dia_chi_ok,
  loai: d.loai, from_ocr: d.from_ocr, ngay: d.ngay == null ? null : B.fmtD(d.ngay) });
const pickRes = R => ({ ok: R.ok, has_err: R.errors.length > 0, tong_hd: R.tong_hd ?? 0, thieu: R.thieu ?? 0, tien_pd: R.tien_pd,
  invoices: (R.invoices || []).map(r => [r.so_hd, r.thanh_toan, r.thanh_toan - r.vat]) });
const doc = ([t, ocr]) => ({ raw: t, t: t.replace(/\s+/g, " ").trim(), ocr });

const js = { extract: EXTRACT.map(c => pickInv(B.extractInvoice(doc(c)))), gen: [] };
for (const [, files, km, o] of GEN) {
  const fs_ = files.map((c, i) => ({ name: `f${i}.pdf`, bytes: new Uint8Array(1), _doc: Promise.resolve(doc(c)) }));
  const cfg = { month: 8, year: 2026, tu_ngay: B.mkD(2026, 7, 21), den_ngay: B.mkD(2026, 8, 20), dia_diem: "", muc_dich: "",
    so_dem: 0, so_ngay_pd: o.so_ngay_pd || 0, tam_ung: 0, km_override: km, strict_addr: false, buyer: {} };
  js.gen.push(pickRes(await B.generate(await template(o), fs_, cfg, null)));
}

// ---- phía Python (core.py), cùng dữ liệu ----
const tmpls = await Promise.all(GEN.map(([, , , o]) => template(o)));
const py = JSON.parse(execFileSync("python3", ["-c", `
import sys, json, base64, datetime as dt, core
inp = json.load(sys.stdin)
cur = {}
core._pdf_text = lambda b: "" if cur["ocr"] else cur["t"]
core.ocr_text = lambda b: cur["t"]
def ex(t, ocr):
    cur.update(t=t, ocr=ocr); d = core.extract_invoice(b"x")
    return dict(so_hd=d["so_hd"], so_tien=d["so_tien"], vat=d["vat"], mst_ban=d["mst_ban"], dia_chi_ok=d["dia_chi_ok"],
                loai=d["loai"], from_ocr=d["from_ocr"], ngay=d["ngay"].strftime("%d/%m/%Y") if d["ngay"] else None)
out = {"extract": [ex(t, o) for t, o in inp["extract"]], "gen": []}
for (name, files, km, o), tb in zip(inp["gen"], inp["tmpl"]):
    it = iter(files)
    orig = core.extract_invoice
    core.extract_invoice = lambda b, buyer=None, _it=it: (cur.update(t=(n := next(_it))[0], ocr=n[1]), orig(b, buyer))[1]
    cfg = core.Config(month=8, year=2026, tu_ngay=dt.date(2026, 7, 21), den_ngay=dt.date(2026, 8, 20),
                      km_override=km, so_ngay_pd=o.get("so_ngay_pd", 0))
    R = core.generate(base64.b64decode(tb), [(f"f{i}.pdf", b"x") for i in range(len(files))], cfg)
    core.extract_invoice = orig
    out["gen"].append(dict(ok=R.ok, has_err=bool(R.errors), tong_hd=R.tong_hd or 0, thieu=R.thieu or 0, tien_pd=R.tien_pd,
                           invoices=[[r["so_hd"], r["thanh_toan"], r["thanh_toan"] - r["vat"]] for r in (R.invoices or [])]))
print(json.dumps(out))
`], { cwd: here, input: JSON.stringify({ extract: EXTRACT, gen: GEN, tmpl: tmpls.map(b => b.toString("base64")) }) }));

Object.assign(js, JSON.parse(JSON.stringify(js)));   // object từ jsdom -> object Node, để deepEqual so được
// ---- so sánh + vài kỳ vọng cứng (để cả hai cùng sai cũng bị bắt) ----
EXTRACT.forEach((c, i) => assert.deepEqual(js.extract[i], py.extract[i], `đọc hóa đơn #${i} lệch JS/Python`));
GEN.forEach(([n], i) => assert.deepEqual(js.gen[i], py.gen[i], `generate "${n}" lệch JS/Python`));
assert.deepEqual(js.extract.map(d => d.dia_chi_ok), [true, false, true, false, true]);
assert.equal(js.extract[4].loai, "KS");
assert.deepEqual(js.gen[0].invoices, [["10001", 500000, 500000], ["10002", 700000, 700000]]);   // 800km = 1.200.000
assert.equal(js.gen[1].thieu, 900000);
assert.equal(js.gen[2].invoices.length, 2);
assert.ok(!js.gen[3].ok && js.gen[3].has_err);
assert.equal(js.gen[4].tien_pd, 500000);

// ---- ghép chữ PDF (pdf.js tách từng mảnh; phải ghép như pypdf) ----
function tinyPdf(pieces) {   // pieces: [[x, y, text]], Helvetica 12
  const content = pieces.map(([x, y, s]) => `BT /F1 12 Tf ${x} ${y} Td (${s}) Tj ET`).join("\n");
  const objs = ["<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"];
  let pdf = "%PDF-1.4\n"; const off = [];
  objs.forEach((o, i) => { off.push(pdf.length); pdf += `${i + 1} 0 obj\n${o}\nendobj\n`; });
  const x = pdf.length;
  pdf += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n` + off.map(o => String(o).padStart(10, "0") + " 00000 n \n").join("") +
    `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${x}\n%%EOF`;
  return new Uint8Array(Buffer.from(pdf, "latin1"));
}
const w0 = 12 * 0.556;   // bề rộng chữ số Helvetica 12pt
const txt = await B.pdfText(tinyPdf([[100, 700, "03"], [100 + 2 * w0, 700, "40"], [200, 700, "Tong"], [100, 680, "No"]]));
assert.equal(txt.replace(/\s+/g, " ").trim(), "0340 Tong No", "ghép chữ PDF sai: " + JSON.stringify(txt));

console.log("ok: bản HTML khớp core.py trên", EXTRACT.length, "hóa đơn +", GEN.length, "tình huống tạo file; ghép chữ PDF đúng");
process.exit(0);
