"""Đối chiếu cấu kiện trên bản vẽ (JSON từ read_dwg.mjs) với một mục trong sheet DBKL.

Hai kiểu đối chiếu:
  tiet-dien : cấu kiện vẽ bằng hình chữ nhật kín (bổ trụ) → so số lượng theo tiết diện
  chieu-dai : cấu kiện vẽ bằng đường (lanh tô, giằng tường) → so số lượng và chiều dài

Ví dụ:
  python doi_chieu_dbkl.py tiet-dien t2.json "HO SO THANH TOAN DOT 9.xlsx" \
      --sheet "DBKL-HT 4.7" --dong 16-104 --layer "0AL-BỔ TRỤ TR1" --layer "0AL-BỔ TRỤ TR2"

  python doi_chieu_dbkl.py chieu-dai t2.json "HO SO THANH TOAN DOT 9.xlsx" \
      --sheet "DBKL-HT 4.7" --dong 106-256 --loc LT-02 --layer "0AL-LANH TÔ LT-02"

Ghi chú:
  - Layer con dạng "<layer>.1", "<layer>.2" được tính gộp (bản vẽ tầng 2 có 0AL-LANH TÔ LT-01.1).
  - Cột theo mẫu DBKL: C nội dung, E số bộ phận, F dài, G rộng (m). Đơn vị bản vẽ: mm.
  - Không ghi gì vào file Excel gốc.
"""
import argparse
import collections
import json
import math

import openpyxl


def doc_dbkl(xlsx, sheet, dong, loc):
    a, b = (int(x) for x in dong.split('-'))
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    out = []
    for i, r in enumerate(wb[sheet].iter_rows(min_row=a, max_row=b, max_col=8, values_only=True), a):
        ten, sl = r[2], r[4]
        if not isinstance(sl, (int, float)) or sl <= 0 or not ten:
            continue
        if loc and not str(ten).startswith(loc):
            continue
        out.append({'dong': i, 'ten': str(ten), 'sl': int(sl), 'dai': float(r[5] or 0), 'rong': float(r[6] or 0)})
    return out


def lay_doi_tuong(js, layers):
    E = json.load(open(js, encoding='utf-8'))['entities']
    keep = []
    for e in E:
        L = e.get('layer', '')
        if e.get('type') == 'LWPOLYLINE' and any(L == x or L.startswith(x + '.') for x in layers):
            keep.append(e)
    return keep


def chieu_dai(e):
    v = e['vertices']
    return sum(math.hypot(v[i + 1]['x'] - v[i]['x'], v[i + 1]['y'] - v[i]['y']) for i in range(len(v) - 1))


def tiet_dien(e):
    xs = [p['x'] for p in e['vertices']]
    ys = [p['y'] for p in e['vertices']]
    a, b = sorted((round((max(xs) - min(xs)) / 5) * 5, round((max(ys) - min(ys)) / 5) * 5))
    return f'{a}x{b}'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('kieu', choices=['tiet-dien', 'chieu-dai'])
    ap.add_argument('json_ban_ve')
    ap.add_argument('xlsx')
    ap.add_argument('--sheet', required=True)
    ap.add_argument('--dong', required=True, help='khoảng dòng của mục trong sheet, vd 16-104')
    ap.add_argument('--layer', action='append', required=True)
    ap.add_argument('--loc', default='', help='chỉ lấy dòng có nội dung bắt đầu bằng chuỗi này, vd LT-02')
    ap.add_argument('--sai-so', type=int, default=10, help='mm, cho kiểu chieu-dai')
    a = ap.parse_args()

    cad = lay_doi_tuong(a.json_ban_ve, a.layer)
    xl = doc_dbkl(a.xlsx, a.sheet, a.dong, a.loc)

    if a.kieu == 'tiet-dien':
        C = collections.Counter(tiet_dien(e) for e in cad)
        X = collections.Counter()
        for r in xl:
            m, n = sorted((round(r['dai'] * 1000), round(r['rong'] * 1000)))
            X[f'{m}x{n}'] += r['sl']
        print(f"{'Tiết diện':<12}{'Bản vẽ':>8}{'DBKL':>8}  Kết luận")
        for k in sorted(set(C) | set(X), key=lambda s: tuple(map(int, s.split('x')))):
            kl = 'Khớp' if C[k] == X[k] else 'KIỂM TRA'
            print(f'{k:<12}{C[k]:>8}{X[k]:>8}  {kl}')
        print(f"{'TỔNG':<12}{sum(C.values()):>8}{sum(X.values()):>8}")
    else:
        q = a.sai_so
        c = [round(chieu_dai(e)) for e in cad]
        x = [round(r['dai'] * 1000) for r in xl for _ in range(r['sl'])]
        C = collections.Counter(round(v / q) for v in c)
        X = collections.Counter(round(v / q) for v in x)
        print(f'Số lượng  bản vẽ {len(c)} / DBKL {len(x)}')
        print(f'Tổng dài  bản vẽ {sum(c)/1000:.3f} m / DBKL {sum(x)/1000:.3f} m')
        print('Chỉ có trên bản vẽ (mm):', sorted(v * q for v in (C - X).elements()))
        print('Chỉ có trong DBKL (mm): ', sorted(v * q for v in (X - C).elements()))


if __name__ == '__main__':
    main()
