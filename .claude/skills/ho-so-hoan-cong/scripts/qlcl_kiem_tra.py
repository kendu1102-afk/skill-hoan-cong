#!/usr/bin/env python3
"""Soát file QLCL đã sinh - những lỗi thanh tra/kiểm toán hay bắt.

  python3 qlcl_kiem_tra.py "QLCL <ten>.xlsm" [--khoi-cong 01/03/2026 --hoan-thanh 30/06/2026]

Tính lại toàn bộ công thức bằng LibreOffice (nếu có) rồi kiểm tra trên 'Danh muc NT cong viec':
  - tham chiếu khối mẫu (cột G/AZ/BD/BE) trỏ tới ô trống hoặc lỗi;
  - trình tự ngày trong một biên bản: thi công xong <= lấy mẫu <= phiếu yêu cầu <= nghiệm thu,
    phiếu kiểm tra không trước ngày thi công xong;
  - ngày ngoài thời gian khởi công - hoàn thành;
  - biên bản chưa có ngày nghiệm thu; trùng mã hồ sơ nghiệm thu;
  - công thức số ngẫu nhiên (RANDBETWEEN), #REF!, liên kết file ngoài còn trong file.
"""
import argparse
import shutil
import subprocess
import sys
import tempfile
import warnings
from datetime import date, datetime, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from qlcl_chung import SHEET_CV, cot_theo_vung, rui_ro_mau, vung_du_lieu  # noqa: E402
from xlsx_phau_thuat import Q, Goi, col_chu, ngay_excel  # noqa: E402


def tinh_lai(duong_dan):
    """Tính lại mọi công thức bằng LibreOffice trên một bản tạm đã xoá giá trị lưu sẵn
    (LibreOffice không tự tính lại công thức còn giá trị cũ, Excel thì có)."""
    if not shutil.which("soffice"):
        return None
    tam = Path(tempfile.mkdtemp(prefix="qlcl_kt_"))
    goi = Goi(duong_dan)
    for ten in goi.ten_sheet:
        sh = goi.sheet(ten)
        for f in sh.root.iter(Q + "f"):
            v = f.getparent().find(Q + "v")
            if v is not None:
                f.getparent().remove(v)
                f.getparent().attrib.pop("t", None)
        sh.da_sua = True
    ban_tam = tam / ("tam_" + Path(duong_dan).name)
    goi.luu(ban_tam)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(tam), str(ban_tam)],
                   capture_output=True, timeout=900)
    p = tam / (ban_tam.stem + ".xlsx")
    return p if p.exists() else None


def ve_ngay(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return date(1899, 12, 30) + timedelta(days=int(v))
    return None


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--khoi-cong")
    ap.add_argument("--hoan-thanh")
    a = ap.parse_args()
    loi, cb = [], []
    goi = Goi(a.file)
    cot = {k: col_chu(v) for k, v in cot_theo_vung(goi, "DMBB_").items()}
    d1, d2 = vung_du_lieu(goi.sheet(SHEET_CV))

    p = tinh_lai(a.file)
    if p is None:
        print("Không tính lại được (thiếu LibreOffice) - chỉ soát công thức, không soát ngày.")
        ws = None
    else:
        import openpyxl
        warnings.filterwarnings("ignore")
        ws = openpyxl.load_workbook(p, data_only=True)[SHEET_CV]

    kc = ve_ngay(ngay_excel(a.khoi_cong)) if a.khoi_cong else None
    ht = ve_ngay(ngay_excel(a.hoan_thanh)) if a.hoan_thanh else None
    if ws is not None:
        g = lambda ten, d: ws[f"{cot[ten]}{d}"].value  # noqa: E731
        bb, ma_hs = None, {}
        nhom = []
        for d in range(d1, d2 + 1):
            stt, mh = g("STT", d), str(g("MH", d) or "").strip().upper()
            if isinstance(stt, (int, float)) and g("MAHS", d):
                bb = {"d": d, "ma": g("MAHS", d), "cv": [], "lm": [], "kt": [],
                      "yc": ve_ngay(g("PHIEUYC", d)), "nt": ve_ngay(g("AB_NGAY", d))}
                nhom.append(bb)
                ma_hs.setdefault(str(g("MAHS", d)), []).append(d)
            elif mh in ("CV", "LM", "KT") and bb:
                ngay = ve_ngay(g("HK_NGAYKT", d)) if mh == "CV" else ve_ngay(g("TN_NGAY", d))
                bb[mh.lower()].append((d, ngay))
                if mh in ("KT", "LM"):
                    for ten in (["ND", "BBKT"] if mh == "KT" else ["ND", "MAUKTBT", "MAUTDBT"]):
                        f = goi.sheet(SHEET_CV).gia_tri(f"{cot[ten]}{d}")
                        v = g(ten, d)
                        if isinstance(f, str) and f.startswith("=") and (v in (None, "", 0) or str(v).startswith("#")):
                            loi.append(f"Dòng {d} ({mh}): tham chiếu {cot[ten]} = {f} trỏ tới ô trống/lỗi")
        for ma, ds in ma_hs.items():
            if len(ds) > 1:
                loi.append(f"Trùng mã HSNT '{ma}' ở các dòng {ds}")
        for b in nhom:
            xong = max([n for _, n in b["cv"] if n] or [None]) if b["cv"] else None
            if b["nt"] is None:
                cb.append(f"Biên bản {b['ma']} (dòng {b['d']}) chưa có ngày nghiệm thu")
            if b["yc"] and b["nt"] and b["nt"] < b["yc"]:
                loi.append(f"Biên bản {b['ma']}: ngày nghiệm thu {b['nt']:%d/%m/%Y} trước phiếu yêu cầu {b['yc']:%d/%m/%Y}")
            if xong and b["yc"] and b["yc"] < xong:
                loi.append(f"Biên bản {b['ma']}: phiếu yêu cầu {b['yc']:%d/%m/%Y} trước khi thi công xong {xong:%d/%m/%Y}")
            for d, n in b["lm"]:
                if n and b["yc"] and n > b["yc"]:
                    loi.append(f"Biên bản {b['ma']}: lấy mẫu dòng {d} ({n:%d/%m/%Y}) sau phiếu yêu cầu nghiệm thu")
            for d, n in b["kt"]:
                if n and xong and n < xong:
                    loi.append(f"Biên bản {b['ma']}: phiếu kiểm tra dòng {d} ({n:%d/%m/%Y}) trước khi thi công xong")
            for ten, n in [("yêu cầu", b["yc"]), ("nghiệm thu", b["nt"])] + [("thi công", n) for _, n in b["cv"]]:
                if n and ((kc and n < kc) or (ht and n > ht)):
                    loi.append(f"Biên bản {b['ma']}: ngày {ten} {n:%d/%m/%Y} ngoài thời gian thi công")
        print(f"Đã soát {len(nhom)} biên bản trên '{SHEET_CV}'.")

    rr = rui_ro_mau(goi)
    for loai, nhan in (("ngau_nhien", "Công thức số ngẫu nhiên RANDBETWEEN"), ("ref_loi", "Công thức lỗi #REF!"),
                       ("lien_ket_ngoai", "Tham chiếu tới file khác ([1],[2]...)")):
        for sheet, n in rr[loai].items():
            (loi if loai != "lien_ket_ngoai" else cb).append(f"{nhan}: {n} ô trong sheet '{sheet}'")
    print(f"KẾT QUẢ: {len(loi)} lỗi, {len(cb)} cảnh báo")
    for x in loi:
        print("LỖI:", x)
    for x in cb:
        print("CẢNH BÁO:", x)
    raise SystemExit(1 if loi else 0)


if __name__ == "__main__":
    main()
