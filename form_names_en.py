# -*- coding: utf-8 -*-
"""Tên thông số tiếng Anh theo cặp form người dùng (TBKQ VN + TBKQ EN cùng hồ sơ cũ): ghép theo STT của bảng kết quả.

    from form_names_en import names_en_from_forms
    NAMES_EN = names_en_from_forms(FORM_VN, FORM_EN)   # {tên VN (như params_from_draft): tên EN}
"""
import re

from docx import Document

from nuoc_common import params_from_draft


def _en_rows(path):
    d = Document(path)
    for t in d.tables:
        head = [c.text.strip().lower() for c in t.rows[0].cells]
        if not head or not head[0].startswith("no") or "method" not in " ".join(head):
            continue
        out = []
        for r in t.rows[1:]:
            cells = [c.text.strip() for c in r.cells]
            if cells and cells[0].isdigit():
                name = re.sub(r"[ \t]*\n[ \t]*", "\n", cells[1]).strip()
                if "\n" in name and not name.split("\n")[1].startswith("+"):
                    name = " ".join(name.split("\n"))
                for a, b in (("BOD5", "BOD₅"), ("O2", "O₂"), ("CN-", "CN⁻"), ("S2-", "S²⁻"), ("PCB-", "PCB ")):
                    name = name.replace(a, b)
                out.append(name)
        return out
    return []


def names_en_from_forms(form_vn, form_en):
    vn = [n for n, _u, _m in params_from_draft(form_vn)]
    en = _en_rows(form_en)
    if len(vn) != len(en):
        print(f"[form_names_en] số dòng VN {len(vn)} khác EN {len(en)} — ghép theo thứ tự tới dòng ngắn hơn")
    return dict(zip(vn, en))
