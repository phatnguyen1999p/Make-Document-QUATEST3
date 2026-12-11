"""143325 — hậu xử lý sau `python lam.py 143325` (form GĐV thay bảng kết quả nên mất in đậm ô không đạt; tô vàng pH VT6-3 "7,5"
và ô Chỉ tiêu thử nghiệm của PQL theo trả lời 09/12/2026). Chạy: python lam.py 143325 && python fix_143325.py, rồi xuất PDF."""
# Hậu xử lý 143325 sau lam.py (form GĐV thay bảng kết quả nên mất tô vàng / in đậm của bản dựng)
import sys, re, glob, docx
sys.path.insert(0, '.')
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from nuoc_common import evaluate
def hl(r):
    rp = r.find(qn('w:rPr'))
    if rp is None: rp = OxmlElement('w:rPr'); r.insert(0, rp)
    for x in rp.findall(qn('w:highlight')): rp.remove(x)
    e = OxmlElement('w:highlight'); e.set(qn('w:val'), 'yellow'); rp.append(e)
def bold(r):
    rp = r.find(qn('w:rPr'))
    if rp is None: rp = OxmlElement('w:rPr'); r.insert(0, rp)
    if rp.find(qn('w:b')) is None: rp.insert(0, OxmlElement('w:b'))
for f in sorted(glob.glob('Input/143325/TBKQ/TBKQ - viet - * - nuoc duoi dat - Q326D143325.docx')):
    n = int(re.search(r'viet - (\d+) -', f).group(1)); d = docx.Document(f); ch = []
    rt = [t for t in d.tables if t.rows[0].cells[0].text.strip() == 'STT'][0]
    for row in rt.rows[1:]:
        cs = row.cells
        if len(cs) < 6 or cs[1].text.strip() == cs[2].text.strip(): continue
        val, lim = cs[4].text.strip(), cs[5].text.strip()
        if '…' not in val:
            v = evaluate(val, lim)
            if v is False:
                for r in cs[4]._tc.iter(qn('w:r')): bold(r)
                ch.append('đậm ' + cs[1].text.strip().split('\n')[0] + ' ' + val)
        if cs[1].text.strip() == 'pH' and n == 6:
            for r in cs[4]._tc.iter(qn('w:r')): hl(r)
            ch.append('vàng pH 7,5')
    if n in (15, 16):                                 # bộ thông số PQL: điểm GĐV trả lời -> tô vàng (09/12/2026)
        t1 = d.tables[1]
        for r in t1.rows[1].cells[2]._tc.iter(qn('w:r')): hl(r)
        ch.append('vàng chỉ tiêu PQL')
    d.save(f); print(n, ch)
