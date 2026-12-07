# -*- coding: utf-8 -*-
"""Hồ sơ Q326D137792 — Crown Đồng Nai, vi sinh khí nén: TBKQ tiếng Anh dựng từ TBKQ tiếng Việt người dùng sửa.

Nguồn
- `Input/137792/_Z_02-12/TBKQ - viet - khi nen - Q326D137792.docx` = bản người dùng sửa tay trên Z 27/11/2026 16:35
  (bỏ mô tả hệ thống 16 máy, bỏ mục 9.2.1, bỏ nhãn ảnh, gộp ô chỉ tiêu, ngày 27/11/2026, 3 trang).
- Chữ tiếng Anh: TBKQ EN 23/11/2026 (`Input/137792/TBKQ`, template Core) và TBKQ EN 2025 (1000 - TBKQ - E).
- Báo giá QONV26016917 (trên Z 02/12/2026): có "Chứng thư tiếng Anh"; không ghi tên EN, không ghi MST.

Quyết định của người dùng
- 02/12/2026: "hồ sơ 137792 làm thêm một bản tiếng anh giúp tôi".
- 02/12/2026: tên EN "Crown Beverage Cans (Dong Nai) Limited" — "Đúng, bỏ tô vàng" (thay "cứ tô vàng đi" 23/11).

- 02/12/2026: "chạy lại theo form cũ … bản tiếng việt lẫn bản tiếng anh, ngày thì giữ nguyên" -> xuất lại PDF cả VN (DOCX
  người dùng sửa, giữ nguyên chữ) và EN trên nền BM201.05, ngày 27/11/2026.

- 07/12/2026: "Dựng lại form mới" (thay "form cũ, ngày giữ nguyên" 02/12) -> VN (chữ người dùng) + EN header chỉ
  "Số / No: <số>", nền BM201.06, tên PDF Odoo; ngày 27/11/2026 không còn in trên chứng thư.

Suy luận của AI (cần người dùng xác nhận)
- Số /E, ngày 27/11/2026 và nền BM201.05 theo đúng bản VN đã làm (cùng một chứng thư), không theo form BM201.06 02/12.

Chạy: python fill_137792_en.py [--pdf]
"""
import os
import re
import sys
import unicodedata

import docx

sys.stdout.reconfigure(encoding="utf-8")
ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

CODE = "Q326D137792"
INPUT_DIR = os.path.join(ROOT, "Input", "137792")
SRC = os.path.join(INPUT_DIR, "_Z_02-12", f"TBKQ - viet - khi nen - {CODE}.docx")
DST = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - en - khi nen - {CODE}.docx")
CERT_DATE = "27/11/2026"
NAME_EN = "Crown Beverage Cans (Dong Nai) Limited"
ADDR_EN = "Road No. 4, Tam Phuoc Industrial Park, Tam Phuoc ward, Dong Nai City"

# chữ cả đoạn (không tính run chỉ số trên) -> tiếng Anh
PARA = {
    "Đơn vị yêu cầu giám định": "Client",
    "Công ty TNHH Bao bì Nước giải khát Crown Đồng Nai": NAME_EN,
    "Địa chỉ": "Address",
    "Đường số 4, Khu công nghiệp Tam Phước, phường Tam Phước, Thành phố Đồng Nai": ADDR_EN,
    "Văn bản yêu cầu giám định": "Inspection request documentation",
    "Giấy yêu cầu và nhận giám định số:": "Inspection application no. :",
    "Q326D137792 ngày 29/10/2026": "Q326D137792 dated on 29/10/2026",
    "Nội dung yêu cầu giám định": "Inspection request content",
    "Lấy mẫu/ phân tích chất lượng khí nén": "Sampling/ analyzing compressed air quality",
    "Thời gian giám định": "Inspection time",
    "Từ ngày 12/11/2026": "From 12/11/2026",
    "Địa điểm giám định": "Inspection address",
    "Nhà máy của Công ty TNHH Bao bì Nước giải khát Crown Đồng Nai - Đường số 4, Khu công nghiệp Tam Phước, phường "
    "Tam Phước, Thành phố Đồng Nai": f"Factory of {NAME_EN} - {ADDR_EN}",
    "Quy trình thực hiện": "Inspection procedure",
    "Thiết bị sử dụng": "Equipment used",
    "Căn cứ áp dụng/ đánh giá": "Applicable standard/ Evaluation criteria",
    "Kết quả giám định": "Inspection result",
    "Xem Phụ lục đính kèm": "See the attached Appendix",
    "GIÁM ĐỊNH VIÊN": "INSPECTOR",
    "Phạm Quốc Nghĩa": "Pham Quoc Nghia",
    "KT. GIÁM ĐỐC": "FOR DIRECTOR",
    "PHÓ GIÁM ĐỐC": "VICE DIRECTOR",
    "Lê Đăng Huyền": "Le Dang Huyen",
    "Nội dung thực hiện": "Performance content",
    "Số lượng vị trí thực hiện theo chỉ định của Công ty TNHH Bao bì Nước giải khát Crown Đồng Nai: 03 vị trí":
        f"The number of performance locations was indicated by {NAME_EN}: 03 locations",
    "Tên gọi vị trí thực hiện/ Mô tả": "Performance location/ Description",
    "Ký hiệu vị trí": "Code of location",
    "Chỉ tiêu thực hiện": "Parameter",
    "Ống dẫn khí nén tại Can line 3-4 và End line 3-4-5": "Compressed air pipeline at Can line 3-4 and End line 3-4-5",
    "Ống dẫn khí nén tại Can line 5": "Compressed air pipeline at Can line 5",
    "Ống dẫn khí nén tại End line 1-2-6-7": "Compressed air pipeline at End line 1‑2‑6‑7",   # gạch nối không ngắt dòng
    "Độ nhiễm bẩn vi sinh vật.": "Microbial contamination.",
    "Tên gọi vị trí thực hiện/ mô tả do đại diện công ty cung cấp, chỉ tiêu thực hiện tại mỗi vị trí theo yêu cầu của "
    "công ty.": "Name/ description of performance locations were supplied by representative of company, parameters at "
                "each location were performed as required by the company.",
    "Hình ảnh vị trí thực hiện:": "Photo of performance location:",
    "Chỉ tiêu": "Parameter",
    "Số khuẩn lạc trong khí nén, CFU/m³": "Colony-forming units in compressed air, CFU/m³ ",
    "Tổng số vi sinh vật hiếu khí": "Total aerobic microorganisms",
    "Tổng số nấm men": "Total yeasts",
    "Tổng số nấm mốc": "Total molds",
    "Staphylococci có phản ứng dương tính coagulase (Staphylococcus aureus và các loài khác)":
        "Coagulase-positive staphylococci (Staphylococcus aureus and other species)",
    "Bacillus cereus giả định": "Presumptive Bacillus cereus",
    "Không có chỉ thị": "No indication",
    "Kết quả quy về điều kiện áp suất tuyệt đối 1 bar, nhiệt độ 20 °C theo ISO 8573-7:2003.":
        "Result converted to reference conditions of absolute pressure of 1 bar and temperature of 20 °C according to "
        "ISO 8573-7:2003.",
    "Kết quả được biểu thị “Không có chỉ thị” khi không phát hiện vi sinh vật mục tiêu trong khí nén được lấy mẫu.":
        "The result is expressed as “No indication” when no target organism is detected in the sampled compressed air.",
    "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004.":
        "The performance field is accredited to ISO 17020 - VIAS 004.",
    "Ghi chú: Kết quả giám định này chỉ có giá trị đối với các đối tượng giám định nêu trên.":
        "Notes : This certificate is valid for the above declared commodities",
    "Phụ lục": "Appendix",
    "CHỨNG THƯ GIÁM ĐỊNH": "INSPECTION CERTIFICATE",
    f"Số: {CODE}": f"No: {CODE}/E",                        # header form mới (new_form_headers trước khi dịch)
}
# từng mẩu chữ (giữ nguyên cấu trúc run: gạch chân "Ghi chú", tab dấu ':', ngắt dòng, trường số trang)
PIECE = {
    "Ghi chú": "Note",
    "Trang ": "Page ",
    "Trạng thái hệ thống khí nén": "Status of compressed air system",
    ": Đang hoạt động": ": In operation",
    "Trạng thái nhà xưởng": "Status of the factory",
    ": Đang hoạt động sản xuất": ": In operation",
    "- Thiết bị lấy mẫu vi sinh khí nén SAS Pinocchio Super II, Italy;":
        "- Compressed air microbial sampler SAS Pinocchio Super II, Italy;",
    "- Thiết bị đo nhiệt độ điểm sương CS Instruments DP510, Germany.":
        "- Dew point meter CS Instruments DP510, Germany.",
}
VN = re.compile(r"[ăâđêôơưĂÂĐÊÔƠƯẠ-ỹáàãảạéèíìĩóòõúùũýÁÀÃÉÈÍÌÓÒÕÚÙÝ]")


def nfc(s):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", s or "")).strip()


def own_texts(p):
    """Các w:t của đoạn, bỏ run chỉ số trên."""
    out = []
    for r in p.iter(W + "r"):
        if r.find(W + "rPr/" + W + "vertAlign") is None:
            out += r.findall(W + "t")
    return out


def build():
    from Core.Styling.elements import new_form_headers
    doc = docx.Document(SRC)
    print("  header form mới BM201.06:", new_form_headers(doc))
    doc.save(os.path.join(INPUT_DIR, "TBKQ", os.path.basename(SRC)))   # VN = chữ người dùng, chỉ đổi header
    roots = [doc.element.body]
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            if not part.is_linked_to_previous:
                roots.append(part._element)
    used, left = set(), []
    for root in roots:
        for p in root.iter(W + "p"):
            ts = own_texts(p)
            full = nfc("".join(t.text or "" for t in ts))
            if full in PARA:
                ts = [t for t in ts if t.text]
                ts[0].text = PARA[full]
                ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                for t in ts[1:]:
                    t.text = ""
                used.add(full)
            else:
                for t in ts:
                    key = unicodedata.normalize("NFC", t.text or "")
                    if key in PIECE:
                        t.text = PIECE[key]
                        used.add(key)
            now = "".join(t.text or "" for t in p.iter(W + "t"))
            if VN.search(unicodedata.normalize("NFC", now)):
                left.append(now)
    unused = [k for k in list(PARA) + list(PIECE) if k not in used]
    assert not left, f"còn chữ tiếng Việt: {left}"
    assert not unused, f"câu không khớp bản VN: {unused}"
    for p in doc.tables[0]._tbl.iter(W + "p"):             # nhãn EN 2 dòng: căn trái, không dãn chữ
        if nfc("".join(t.text or "" for t in p.iter(W + "t"))) in ("Inspection request documentation",
                                                                  "Applicable standard/ Evaluation criteria"):
            docx.text.paragraph.Paragraph(p, doc).alignment = 0
    doc.save(DST)
    print("[fill_137792_en]", DST)


def export_pdf():
    from Core.Exporters.pdf_exporter import PDFExporter
    from Core.Models import ClientInfo, Dossier, PersonnelInfo
    d = Dossier(code=CODE, cert_date=CERT_DATE, keep_cert_date=True, sample_date="12/11/2026", reg_date="29/10/2026",
                dossier_type="compressed_air", client=ClientInfo(name_vn="Crown Đồng Nai", address_vn="Đồng Nai"),
                personnel=PersonnelInfo(executor="Nghĩa"), input_dir=INPUT_DIR, output_dir="", network_dir="")
    PDFExporter(d).export_files([os.path.join(INPUT_DIR, "TBKQ", os.path.basename(SRC)), DST])   # VN = bản người dùng sửa


if __name__ == "__main__":
    build()
    if "--pdf" in sys.argv:
        export_pdf()
