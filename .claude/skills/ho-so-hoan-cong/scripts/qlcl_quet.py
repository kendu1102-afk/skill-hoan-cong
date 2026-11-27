#!/usr/bin/env python3
"""Quét template QLCL GXD (.xlsm) -> qlcl_mau.json + tóm tắt để lập ke_hoach_qlcl.json.

  python3 qlcl_quet.py mau.xlsm -o qlcl_mau.json
  python3 qlcl_quet.py mau.xlsm --khoi "BM Cao do" 81      # in chi tiết một khối mẫu (ô, công thức, ô gộp)
  python3 qlcl_quet.py mau.xlsm --dong 9 60                 # in các dòng Danh muc NT cong viec

In ra: thông tin chung (tên vùng TTIN_*), sức chứa vùng nhập liệu, các khối mẫu trong từng sheet
bảng mẫu (giữ lại / sẽ bỏ khi lập hồ sơ mới), nhóm tiêu chuẩn, và rủi ro trong file mẫu.
"""
import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from chung import ghi_json  # noqa: E402
from qlcl_chung import (MAC_DINH_BO_KHOI, SHEET_BM, SHEET_CV, SHEET_VL, cot_theo_vung,  # noqa: E402
                        nhom_tieu_chuan, rui_ro_mau, tim_khoi, vung_du_lieu)
from xlsx_phau_thuat import Goi, col_chu, tach_o  # noqa: E402


def in_khoi(goi, ten_sheet, dong):
    sh = goi.sheet(ten_sheet)
    k = next((k for k in tim_khoi(sh) if k["dong_dau"] == dong), None)
    if not k:
        sys.exit(f"Không có khối bắt đầu ở dòng {dong} trong {ten_sheet}")
    print(f"KHỐI '{k['tieu_de']}'  dòng {k['dong_dau']}-{k['dong_cuoi']}, dữ liệu từ dòng {k['dong_du_lieu']}")
    print("Tiêu đề cột:", k["tieu_de_cot"])
    print("Cột số liệu hiện trường (để trống nếu chưa có):", k["cot_hien_truong"])
    gop = [f"{col_chu(a)}{b}:{col_chu(c)}{d}" for a, b, c, d in sh.cac_o_gop() if k["dong_dau"] <= b <= k["dong_cuoi"]]
    print("Ô gộp:", gop)
    for d in range(k["dong_dau"], k["dong_cuoi"] + 1):
        o = [(r, sh.gia_tri(r)) for r in sh.o_trong_dong(d) if sh.gia_tri(r) not in (None, "")]
        if o:
            print(d, o)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("mau")
    ap.add_argument("-o", "--out", default="qlcl_mau.json")
    ap.add_argument("--khoi", nargs=2, metavar=("SHEET", "DONG"))
    ap.add_argument("--dong", nargs=2, type=int, metavar=("TU", "DEN"))
    ap.add_argument("--bo-khoi", default=MAC_DINH_BO_KHOI, help="regex tiêu đề khối của công trình cũ (sẽ bỏ)")
    a = ap.parse_args()
    goi = Goi(a.mau)
    if SHEET_CV not in goi.ten_sheet:
        sys.exit("Không phải template QLCL GXD (thiếu sheet 'Danh muc NT cong viec'). Dùng quet_file_mau.py.")

    if a.khoi:
        in_khoi(goi, a.khoi[0], int(a.khoi[1]))
        return
    sh = goi.sheet(SHEET_CV)
    cot = cot_theo_vung(goi, "DMBB_")
    if a.dong:
        ten_cot = {v: k for k, v in cot.items()}
        for d in range(a.dong[0], a.dong[1] + 1):
            o = []
            for r in sh.o_trong_dong(d):
                v = sh.gia_tri(r)
                if v not in (None, "", " "):
                    c = tach_o(r)[0]
                    o.append(f"{col_chu(c)}[{ten_cot.get(c, '')}]={str(v)[:50]!r}")
            if o:
                print(d, " | ".join(o))
        return

    d1, d2 = vung_du_lieu(sh)
    dang_dung = max([d for d in range(d1, d2 + 1) if any(sh.gia_tri(f"{c}{d}") not in (None, "", " ") for c in "ABCDEFG")] or [d1 - 1])
    thong_tin = {}
    for ten in sorted(goi.ten_vung):
        if ten.startswith("TTIN_"):
            v = goi.vung(ten)
            if v and v[0] in goi.ten_sheet:
                thong_tin[ten] = {"o": f"{v[0]}!{v[1]}", "gia_tri": goi.sheet(v[0]).gia_tri(v[1])}
    khoi = {}
    for ten in SHEET_BM:
        if ten not in goi.ten_sheet:
            continue
        ds = tim_khoi(goi.sheet(ten))
        for k in ds:
            k["bo"] = bool(re.search(a.bo_khoi, k["tieu_de"]))
        khoi[ten] = ds
    nhom = nhom_tieu_chuan(goi)
    rui_ro = rui_ro_mau(goi)
    dl_vl = vung_du_lieu(goi.sheet(SHEET_VL)) if SHEET_VL in goi.ten_sheet else None
    ghi_json(a.out, {"mau": a.mau, "cot_cong_viec": cot, "cot_vat_lieu": cot_theo_vung(goi, "DMVL_"),
                     "vung_cong_viec": [d1, d2], "vung_vat_lieu": dl_vl, "thong_tin": thong_tin, "khoi": khoi,
                     "nhom_tieu_chuan": nhom, "rui_ro": rui_ro})

    print(f"Template: {a.mau}  ({len(goi.ten_sheet)} sheet)")
    print(f"Danh muc NT cong viec: vùng nhập dòng {d1}-{d2} ({d2 - d1 + 1} dòng), đang dùng tới dòng {dang_dung}")
    print("Thông tin chung:")
    for k, v in thong_tin.items():
        print(f"  {k:12} {v['o']:22} {str(v['gia_tri'])[:70]!r}")
    for ten, ds in khoi.items():
        print(f"{ten}: {len(ds)} khối")
        for k in ds:
            print(f"  [{'BỎ ' if k['bo'] else 'GIỮ'}] dòng {k['dong_dau']:>4}-{k['dong_cuoi']:<4} {k['tieu_de'][:60]:60}"
                  f" cột: {', '.join(f'{c}={n[:12]}' for c, n in list(k['tieu_de_cot'].items())[:9])}"
                  f"{'  (có RANDBETWEEN)' if k['co_ngau_nhien'] else ''}")
    print(f"Nhóm tiêu chuẩn: {len(nhom)} nhóm (xem qlcl_mau.json)")
    print("RỦI RO TRONG FILE MẪU:")
    print("  Công thức số ngẫu nhiên (RANDBETWEEN):", rui_ro["ngau_nhien"] or "không")
    print("  Công thức lỗi #REF!:", rui_ro["ref_loi"] or "không")
    print("  Tham chiếu file ngoài ([1],[2]...):", rui_ro["lien_ket_ngoai"] or "không")
    print(f"Đã ghi {a.out}")


if __name__ == "__main__":
    main()
