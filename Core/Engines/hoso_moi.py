# -*- coding: utf-8 -*-
r"""
Sinh khung ``HoSo/<6 số mới>.yaml`` từ file HoSo của một hồ sơ cùng loại (người dùng yêu cầu 11/12/2026: "tạo script
dùng chung của nhiều hồ sơ, mục tiêu là hạn chế dùng token AI") — AI chỉ điền các ô ``………`` thay vì viết cả file.

    python lam.py <6 số mới> --moi --tu <6 số mẫu> [--tu-phan <phần>] [--ten <phần mới>]   # chạy thử: in khung
    python lam.py <6 số mới> --moi --tu <6 số mẫu> --ghi                                    # ghi HoSo/<6 số>.yaml

Làm trên chữ của file mẫu (giữ nguyên thẻ ``!in``, ``!draft_params``…, khóa ``$…``, khung chỉ tiêu / mức / form):
  - đổi mã hồ sơ mẫu (``Q326D<mẫu>``, ``<mẫu>``) sang mã mới ở mọi chỗ (đường dẫn form, ký hiệu mẫu…);
  - ô riêng của hồ sơ (khách hàng, địa chỉ, ngày, giờ, người thực hiện, người chứng kiến, vị trí, số đo hiện trường…)
    -> ``'………'`` (nuoc_common tô vàng, final-check ra [CHO_SO_LIEU] cho tới khi điền đủ); ảnh -> ``null``;
  - bỏ khóa là quyết định riêng của hồ sơ mẫu (``cert_date``, ``keep_cert_date``, ``chot_ban_z``, ``highlight``,
    ``kqtn_map``…) — AGENTS mục 0 "không tự áp tiền lệ" cho thông tin khách hàng;
  - ``mo_ta`` thay bằng khuôn 4 khối (Nguồn / Quyết định / Suy luận / Chạy) ghi rõ khung lấy từ hồ sơ nào.
Khung là SUY LUẬN: soát với BBLM / PYC / KQTN của hồ sơ mới trước khi dựng (AGENTS mục 13, 15).

Chỉ cho bộ dựng ``nuoc`` (khung = chỉ tiêu / mức / form / phương pháp — phần dùng lại được). Bộ dựng ``tu``, ``khinen``,
``khinen_tong_dau`` mang số đọc, hệ số, ô Excel của chính hồ sơ mẫu -> không sinh khung (để sót số cũ là sai số liệu).
"""
from __future__ import annotations

import datetime
import os
import re

import yaml

from .hoso_yaml import HOSO_DIR, find

P = "………"
SUPPORTED = ("nuoc",)
BLANK = {  # khóa -> ô chờ điền
    "client_vn", "client_en", "address_vn", "address_en", "reg_date", "time_bckq", "site_vn", "site_en",
    "witness_vn", "witness_en", "req_date", "send_date", "executor", "executor_bckq", "reporter", "ngay_nhan_mau",
    "nguoi_gui", "time", "vi_tri", "vi_tri_en", "mo_ta", "ten_mau", "sample_date", "ngay_do", "gio_do",
}
LIST_BLANK = {"dates"}                      # -> [………]
NULL = {"photo", "photos", "anh"}           # -> null
VALUES = {"field", "do_hien_truong"}        # giữ tên chỉ tiêu, xóa số đo
DROP = {"cert_date", "keep_cert_date", "chot_ban_z", "highlight", "highlight_en", "kqtn_map", "bckq_notes",
        "khac_phuc", "tinh_toan_san", "header_ngay"}
SUB_RE = re.compile(r"^(\s*-?\s*)([^:#\s][^:#]*?):\s*\S.*$")   # "Nhiệt độ: 31,5" (khóa có dấu cách)
KEY_RE = re.compile(r"^(\s*)(-\s+)?([$\w]+):(\s*)(.*)$")


def _indent(line: str) -> int:
    return len(line) - len(line.lstrip(" "))


def _blank_flow(text: str) -> str:
    """``{pH: '7,05', Mùi: …}`` -> cùng khóa, giá trị ``………``."""
    try:
        d = yaml.safe_load(text)
    except yaml.YAMLError:
        return "{}"
    if not isinstance(d, dict) or not d:
        return text
    return "{" + ", ".join(f"{k}: '{P}'" for k in d) + "}"


def make(new6: str, src_text: str, src6: str, src_name: str) -> str:
    text = src_text.replace(f"Q326D{src6}", f"Q326D{new6}").replace(src6, new6)
    lines = text.split("\n")
    out, i = [], 0
    while i < len(lines):
        line = lines[i]
        m = KEY_RE.match(line)
        if not m or line.lstrip().startswith("#"):
            out.append(line)
            i += 1
            continue
        ind, dash, key, sp, val = m.groups()
        col = len(ind) + len(dash or "")
        j = i + 1                                  # khối con / dòng nối (thụt sâu hơn cột khóa)
        while j < len(lines) and (not lines[j].strip() or _indent(lines[j]) > col):
            j += 1
        while j > i + 1 and not lines[j - 1].strip():   # dòng trống cuối khối thuộc phần sau
            j -= 1
        block = lines[i + 1:j]
        head = f"{ind}{dash or ''}{key}:"
        if col == 0 and key == "mo_ta":
            out += _mo_ta(new6, src_name)
        elif key in DROP:
            if dash:                               # khóa đầu của phần tử danh sách: giữ dấu "-" cho khóa sau
                if j < len(lines) and _indent(lines[j]) == col and lines[j].strip():
                    lines[j] = " " * len(ind) + (dash or "") + lines[j][col:]
            i = j
            continue
        elif key in BLANK and not (val.startswith(("[", "{")) or (not val and block)):
            out.append(f"{head} '{P}'")
        elif key in BLANK and not val and block:   # khối con (vd mo_ta mẫu nhiều dòng) -> 1 ô
            out.append(f"{head} '{P}'")
        elif key in LIST_BLANK:
            out.append(f"{head} ['{P}']")
        elif key in NULL:
            out.append(f"{head} null")
        elif key in VALUES:
            if val.startswith("{"):
                out.append(f"{head} {_blank_flow(' '.join([val] + [b.strip() for b in block]))}")
            else:
                out.append(f"{head}{sp}{val}")
                for b in block:
                    mb = SUB_RE.match(b)
                    out.append(f"{mb.group(1)}{mb.group(2)}: '{P}'" if mb else b)
        else:                                      # khóa giữ nguyên: xét tiếp từng dòng con
            out.append(line)
            i += 1
            continue
        i = j
    return "\n".join(out)


def _mo_ta(new6: str, src_name: str) -> list:
    today = datetime.date.today().strftime("%d/%m/%Y")
    return [
        "mo_ta: |",
        f"  Q326D{new6} — {P} (khách hàng) — {P} (loại mẫu / đối tượng).",
        f"  Khung sinh {today} từ HoSo/{src_name}.yaml (python lam.py {new6} --moi --tu …): khung chỉ tiêu, mức, form,",
        f"  phương pháp theo hồ sơ mẫu; ô '{P}' là thông tin riêng của hồ sơ này, chưa điền.",
        "",
        "  Nguồn:",
        f"    - {P} (PYC, BBLM, phiếu ghi chép, KQTN, ảnh — từng file, nội dung từng trang scan)",
        "",
        "  Quyết định của người dùng:",
        "    - không",
        "",
        "  Suy luận của AI (cần người dùng xác nhận):",
        f"    1. Khung chỉ tiêu / mức / căn cứ / form lấy theo hồ sơ {src_name} cùng loại — soát lại với BBLM / PYC / KQTN.",
        "",
        "  Chạy:  python lam.py " + new6 + " [--pdf]",
    ]


def run(new6: str, src6: str, src_phan: str | None = None, ten: str | None = None, ghi: bool = False) -> str:
    fs = find(src6, src_phan)
    if len(fs) != 1:
        raise SystemExit(f"[LỖI] HoSo mẫu {src6}{' - ' + src_phan if src_phan else ''}: tìm thấy {len(fs)} file "
                         f"({', '.join(os.path.basename(f) for f in fs) or 'không có'}) — thêm --tu-phan")
    src_name = os.path.basename(fs[0])[:-5]
    with open(fs[0], encoding="utf-8") as f:
        eng = next((ln.split(":", 1)[1].strip() for ln in f if ln.startswith("bo_dung:")), "?")
    if eng not in SUPPORTED:
        raise SystemExit(f"[LỖI] HoSo/{src_name}.yaml dùng bộ dựng '{eng}' — --moi chỉ hỗ trợ {', '.join(SUPPORTED)} "
                         f"(khung tủ / khí nén mang số đọc, ô Excel của hồ sơ mẫu). Chép tay rồi thay hết số liệu.")
    name = f"{new6} - {ten}" if ten else new6
    out = os.path.join(HOSO_DIR, f"{name}.yaml")
    if os.path.exists(out):
        raise SystemExit(f"[LỖI] {os.path.relpath(out)} đã có — không ghi đè (sửa file đó, hoặc xóa khi người dùng đồng ý)")
    with open(fs[0], encoding="utf-8") as f:
        text = make(new6, f.read(), src6, src_name)
    if ghi:
        with open(out, "x", encoding="utf-8", newline="\n") as f:
            f.write(text)
        print(f"[khung] HoSo/{name}.yaml <- HoSo/{src_name}.yaml — điền các ô '{P}', soát mo_ta rồi: python lam.py {new6}")
    else:
        print(text)
        print(f"\n[khung] chạy thử — thêm --ghi để ghi HoSo/{name}.yaml")
    return out
