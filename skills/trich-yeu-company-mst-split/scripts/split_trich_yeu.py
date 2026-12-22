# -*- coding: utf-8 -*-
"""Tách cột 'Trích yếu' thành 2 cột 'Tên công ty' + 'Mã số thuế'.

Cách dùng:
    python -I split_trich_yeu.py "<file_goc.xlsx>" [ten_sheet] [thu_muc_output]

- Không sửa file gốc; xuất <tên>_TachTrichYeu_<YYYYMMDD_HHMMSS>.xlsx.
- 2 cột mới nối tiếp bên phải, giữ nguyên 100% dữ liệu cũ.
- Auto-detect cột 'Trích yếu' bằng so khớp bỏ dấu (quét 5 dòng đầu).
"""
import sys, re, os, unicodedata
from copy import copy
from datetime import datetime
sys.stdout.reconfigure(encoding='utf-8')
import openpyxl

RE_MST_KW = re.compile(r'(?:\bmst\b|ma so thue)')
RE_START = re.compile(r'cty\b|cong\s*ty\b|cong\s*t\b')
RE_MST_NEAR_KW = re.compile(r'(?:\bmst\b|ma so thue)\D{0,15}?(\d{10})')
RE_MST_ANY = re.compile(r'(\d{10})')


def norm_map(text):
    """Bỏ dấu tiếng Việt để so khớp; trả về (chuỗi chuẩn hóa, map vị trí -> chỉ số gốc)."""
    parts, idx_map = [], []
    for i, ch in enumerate(text):
        base = unicodedata.normalize('NFD', ch)
        kept = [c for c in base if unicodedata.combining(c) == 0]
        if not kept:
            idx_map.append(i)
            continue
        parts.append(kept[0].lower())
        idx_map.append(i)
    return ''.join(parts), idx_map


def norm_str(s):
    return norm_map(s)[0]


def extract(text):
    """Trả về (tên công ty, MST) từ nội dung cột trích yếu."""
    if not text:
        return '', ''
    ntext, imap = norm_map(text)
    # MST: ưu tiên số sau từ khóa 'mst'/'mã số thuế', fallback số 10 chữ số độc lập
    m = RE_MST_NEAR_KW.search(ntext) or RE_MST_ANY.search(ntext)
    mst = m.group(1) if m else ''
    # Tên công ty: từ điểm bắt đầu đến dấu ngắt gần nhất
    s = RE_START.search(ntext)
    if not s:
        return '', mst
    start = imap[s.start()]
    end = len(text)
    for cand in (text.find('\n', start), text.find(';', start)):
        if cand != -1:
            end = min(end, cand)
    kw = RE_MST_KW.search(ntext[s.start():])
    if kw:
        end = min(end, imap[s.start() + kw.start()])
    d = RE_MST_ANY.search(ntext[s.start():])
    if d:
        end = min(end, imap[s.start() + d.start()])
    name = text[start:end].strip().strip(',;-. ').strip()
    return name, mst


def find_trich_yeu(ws):
    """Tìm (header_row, col) chứa 'Trích yếu'; None nếu không thấy."""
    for r in range(1, min(6, ws.max_row + 1)):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v and 'trich yeu' in norm_str(str(v)):
                return r, c
    return None


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    src = sys.argv[1]
    sheet_name = sys.argv[2] if len(sys.argv) > 2 else None
    out_dir = sys.argv[3] if len(sys.argv) > 3 else os.path.join(os.path.dirname(src), 'output')
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(src))[0]
    out = os.path.join(out_dir, f'{stem}_TachTrichYeu_{datetime.now():%Y%m%d_%H%M%S}.xlsx')

    wb = openpyxl.load_workbook(src)  # giữ format/công thức
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]
    found = find_trich_yeu(ws)
    if not found:
        sys.exit('KHÔNG TÌM THẤY CỘT "TRÍCH YẾU" — kiểm tra lại header file.')
    hdr_row, src_col = found

    c_name, c_mst = ws.max_column + 1, ws.max_column + 2
    ws.cell(hdr_row, c_name, 'Tên công ty')
    ws.cell(hdr_row, c_mst, 'Mã số thuế')
    for col in (c_name, c_mst):  # sao chép style tiêu đề hiện có
        s_c, d_c = ws.cell(hdr_row, src_col), ws.cell(hdr_row, col)
        d_c.font = copy(s_c.font); d_c.fill = copy(s_c.fill)
        d_c.border = copy(s_c.border); d_c.alignment = copy(s_c.alignment)
    ws.column_dimensions[openpyxl.utils.get_column_letter(c_name)].width = 55
    ws.column_dimensions[openpyxl.utils.get_column_letter(c_mst)].width = 14

    stats = {'rows': 0, 'name_ok': 0, 'mst_ok': 0, 'empty': []}
    for r in range(hdr_row + 1, ws.max_row + 1):
        text = ws.cell(r, src_col).value
        name, mst = extract(str(text) if text else '')
        ws.cell(r, c_name, name)
        ws.cell(r, c_mst, mst)
        stats['rows'] += 1
        stats['name_ok'] += bool(name)
        stats['mst_ok'] += bool(mst) and len(mst) == 10
        if not name and not mst:
            stats['empty'].append(r)
    wb.save(out)

    # ---------- Cổng đối chiếu ----------
    wb2 = openpyxl.load_workbook(out)
    ws2 = wb2[ws.title]
    n_old = ws.max_column - 2
    diff = sum(1 for r in range(1, ws.max_row + 1) for c in range(1, n_old + 1)
               if ws.cell(r, c).value != ws2.cell(r, c).value)
    print(f'FILE GOC: {src}')
    print(f'FILE MOI: {out}')
    print(f'Sheet "{ws.title}", cot "Trich yeu" = cot {src_col}; them cot {c_name}, {c_mst}')
    print(f"So dong du lieu: {stats['rows']} | Ten cong ty: {stats['name_ok']}/{stats['rows']} | "
          f"MST 10 chu so: {stats['mst_ok']}/{stats['rows']} | Trong ca 2 cot: dong {stats['empty']}")
    print(f'Kiem tra giu nguyen {n_old} cot cu: {"PASS" if diff == 0 else f"FAIL ({diff} o khac)"}')
    print('--- Du lieu da tach (toi da 20 dong) ---')
    for r in range(hdr_row + 1, min(hdr_row + 21, ws2.max_row + 1)):
        print(f'{r}: [{ws2.cell(r, c_mst).value}] {ws2.cell(r, c_name).value}')


if __name__ == '__main__':
    main()