#!/usr/bin/env python3
"""Điền dữ liệu công trình vào bản sao template QLCL GXD (.xlsm) theo ke_hoach_qlcl.json.

  python3 qlcl_tao_ho_so.py ke_hoach_qlcl.json -o "QLCL <ten cong trinh>.xlsm" [--mau template.xlsm]

Ghi vào: Thong tin, Danh muc NT cong viec, Danh muc NT vat lieu, các khối số liệu trong
BM Cao do / Bang mau / BM Khoi luong / BM Lay mau. Không đụng tới macro, nút bấm, biểu mẫu in.
Sau đó người dùng mở file trong Excel có phần mềm QLCL GXD để xuất/in biên bản.

Cấu trúc ke_hoach_qlcl.json: xem references/qlcl-gxd.md.
"""
import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from chung import doc_json, ghi_json  # noqa: E402
from qlcl_chung import (MAC_DINH_BO_KHOI, SHEET_BM, SHEET_CV, SHEET_GD, SHEET_VL, chup_dong, cot_theo_vung,  # noqa: E402
                        la_cong_thuc_ngau_nhien, nhom_tieu_chuan, tim_khoi, tim_nhom_tc, vung_du_lieu)
from xlsx_phau_thuat import Goi, col_chu, col_so, ngay_excel, sao_cong_thuc, tach_o  # noqa: E402

NGAY_RE = re.compile(r"^\s*\d{1,2}[/.-]\d{1,2}[/.-]\d{4}\s*$")


class Loi(Exception):
    pass


class BaoCao:
    def __init__(self):
        self.canh_bao, self.thieu, self.da_xoa_ngau_nhien = [], [], []

    def cb(self, s):
        self.canh_bao.append(s)


def gia_tri_o(v, dong=None):
    """Chuẩn hoá giá trị người dùng: dd/mm/yyyy -> ngày, '{r}' -> số dòng."""
    if isinstance(v, str):
        if dong is not None:
            v = v.replace("{r}", str(dong))
        if NGAY_RE.match(v):
            return ngay_excel(v)
    return v


# ======================================================================= khối bảng mẫu
def chup_khoi(sh, k, cot_max=60):
    return {
        "k": k,
        "dong": {d: chup_dong(sh, d, cot_max) for d in range(k["dong_dau"], k["dong_cuoi"] + 1)},
        "gop": [g for g in sh.cac_o_gop() if k["dong_dau"] <= g[1] and g[3] <= k["dong_cuoi"]],
    }


def ghi_o_mau(sh, cot, dong_dich, kieu, v, dong_goc, bc, ten_khoi):
    """Sao một ô của khối mẫu sang dòng đích (dịch công thức; bỏ công thức ngẫu nhiên)."""
    ref = f"{col_chu(cot)}{dong_dich}"
    if isinstance(v, str) and v.startswith("=") and not re.search(r"\$?[A-Z]{1,3}\$?\d+|[A-Z_]{3,}", v[1:]):
        v = None  # công thức hằng số (=190.02) là số liệu của công trình cũ, không phải phép tính
    if isinstance(v, str) and v.startswith("="):
        if la_cong_thuc_ngau_nhien(v):
            bc.da_xoa_ngau_nhien.append(f"{sh.ten}!{ref} ({ten_khoi})")
            v = None
        else:
            try:
                v = sao_cong_thuc(v, f"{col_chu(cot)}{dong_goc}", ref)
            except Exception:
                v = None
    sh.ghi(ref, v, kieu=kieu, giu_kieu=False)


def ghi_khoi(sh, mau, dong_bd, spec, bc):
    k = mau["k"]
    ten = spec.get("tieu_de") or k["tieu_de"]
    co_dong = "dong" in spec
    dd = spec.get("dong_dau_du_lieu") or k["dong_du_lieu"]
    dong_tieu_de = list(range(k["dong_dau"], dd)) if co_dong else list(range(k["dong_dau"], k["dong_cuoi"] + 1))
    lech = dong_bd - k["dong_dau"]
    cot_ht = set(spec.get("cot_hien_truong", k["cot_hien_truong"]))
    # 1) phần đầu khối (hoặc cả khối nếu chép nguyên)
    for d in dong_tieu_de:
        anh = mau["dong"][d]
        sh.dat_thuoc_tinh_dong(d + lech, anh["tt"])
        for cot, (kieu, v) in anh["o"].items():
            chu = col_chu(cot)
            if not co_dong and d >= k["dong_du_lieu"] and chu in cot_ht and not spec.get("giu_ket_qua_mau"):
                if v not in (None, "", " "):
                    bc.thieu.append(f"{sh.ten}!{chu}{d + lech} ({ten}: {k['tieu_de_cot'].get(chu, '')})")
                v = None  # kết quả hiện trường của công trình cũ
            ghi_o_mau(sh, cot, d + lech, kieu, v, d, bc, ten)
    for c1, d1, c2, d2 in mau["gop"]:
        if d2 < (dd if co_dong else k["dong_cuoi"] + 1):
            sh.gop(c1, d1 + lech, c2, d2 + lech)
    dong_cuoi = k["dong_cuoi"] + lech
    # 2) các dòng số liệu
    if co_dong:
        mau_dong = mau["dong"][dd]
        gop_ngang = [(c1, c2) for c1, d1, c2, d2 in mau["gop"] if d1 == d2 == dd]
        if any(d1 <= dd <= d2 and d1 != d2 for c1, d1, c2, d2 in mau["gop"]):
            bc.cb(f"Khối '{ten}': khối mẫu có ô gộp dọc qua dòng số liệu - các dòng sinh ra không gộp dọc.")
        cot_stt = next((c for c, n in k["tieu_de_cot"].items() if n.strip().upper() in ("STT", "TT")), None)
        dong_dl = spec["dong"] or [{}]
        d0 = dd + lech
        for j, muc in enumerate(dong_dl):
            dich = d0 + j
            sh.dat_thuoc_tinh_dong(dich, mau_dong["tt"])
            muc = {kk.upper(): vv for kk, vv in muc.items()}
            for cot, (kieu, v) in mau_dong["o"].items():
                chu = col_chu(cot)
                if chu == "A":
                    v = None
                elif chu in muc:
                    v = gia_tri_o(muc[chu], dich)
                elif chu == cot_stt:
                    v = j + 1
                elif chu in cot_ht or not (isinstance(v, str) and v.startswith("=")):
                    v = None  # cột hiện trường: không suy từ số thiết kế như công thức mẫu
                if chu in muc or chu == cot_stt or chu == "A" or v is None:
                    sh.ghi(f"{chu}{dich}", v, kieu=kieu, giu_kieu=False)
                else:
                    ghi_o_mau(sh, cot, dich, kieu, v, dd, bc, ten)
            for chu, v in muc.items():  # cột không có trong dòng mẫu
                if col_so(chu) not in mau_dong["o"]:
                    sh.ghi(f"{chu}{dich}", gia_tri_o(v, dich))
            for c1, c2 in gop_ngang:
                sh.gop(c1, dich, c2, dich)
            for chu in cot_ht:
                if chu not in muc:
                    bc.thieu.append(f"{sh.ten}!{chu}{dich} ({ten}: {k['tieu_de_cot'].get(chu, '')})")
        dong_cuoi = d0 + len(dong_dl) - 1
    # 3) tiêu đề, mô tả, END, ô ghi đè
    sh.ghi(f"A{dong_bd}", ten)
    for chu, v in zip(("AE", "AF", "AG"), spec.get("mo_ta") or []):
        if v is not None:
            sh.ghi(f"{chu}{dong_bd}", v)
    for d in range(dong_bd + 1, dong_cuoi + 1):
        if str(sh.gia_tri(f"A{d}") or "").upper() == "END":
            sh.ghi(f"A{d}", None)
    sh.ghi(f"A{dong_cuoi}", "END")
    for ref, v in (spec.get("o") or {}).items():
        c, d = tach_o(ref.upper())
        sh.ghi(f"{col_chu(c)}{d + lech}", gia_tri_o(v, d + lech))
    return dong_bd, dong_cuoi


def lap_cac_khoi(goi, kh, bc, bo_khoi):
    """Dọn khối của công trình cũ, ghi khối mới. Trả về {id hoặc (sheet,tiêu đề): (sheet, dòng tiêu đề)}."""
    theo_sheet = {}
    for i, spec in enumerate(kh.get("khoi") or []):
        spec.setdefault("id", f"K{i + 1}")
        theo_sheet.setdefault(spec["sheet"], []).append(spec)
    vi_tri = {}
    can_don = [t for t in SHEET_BM if t in goi.ten_sheet]
    for ten in can_don + sorted({s["sheet"] for s in kh.get("khoi") or []} - set(can_don)):
        if ten not in goi.ten_sheet:
            raise Loi(f"Không có sheet '{ten}' trong template")
        sh = goi.sheet(ten)
        cac_khoi = tim_khoi(sh)
        mau = {k["tieu_de"]: chup_khoi(sh, k) for k in cac_khoi}
        mau_theo_dong = {k["dong_dau"]: mau[k["tieu_de"]] for k in cac_khoi}
        giu = [k for k in cac_khoi if not re.search(bo_khoi, k["tieu_de"])]
        bo = [k for k in cac_khoi if re.search(bo_khoi, k["tieu_de"])]
        for k in bo:
            goi.xoa_anh_trong_vung(ten, k["dong_dau"], k["dong_cuoi"])
            sh.xoa_vung(k["dong_dau"], k["dong_cuoi"])
        for k in giu:  # khối thư viện giữ lại: bỏ công thức ngẫu nhiên
            for d in range(k["dong_dau"], k["dong_cuoi"] + 1):
                for ref in sh.o_trong_dong(d):
                    if la_cong_thuc_ngau_nhien(sh.gia_tri(ref)):
                        sh.ghi(ref, None)
                        bc.da_xoa_ngau_nhien.append(f"{ten}!{ref} ({k['tieu_de']})")
            vi_tri[(ten, k["tieu_de"])] = (ten, k["dong_dau"])
        cuoi_giu = max([k["dong_cuoi"] for k in giu] or [0])
        dau_bo = min([k["dong_dau"] for k in bo if k["dong_dau"] > cuoi_giu] or [sh.dong_cuoi() + 2])
        dong = max(dau_bo, cuoi_giu + 2)
        for spec in theo_sheet.get(ten, []):
            m = spec["mau_khoi"]
            goc = mau_theo_dong.get(m) if isinstance(m, int) else mau.get(m)
            if goc is None:
                raise Loi(f"Khối '{spec['id']}': không tìm thấy khối mẫu '{m}' trong {ten}. Có: {list(mau)}")
            can = (goc["k"]["dong_du_lieu"] - goc["k"]["dong_dau"] + len(spec["dong"] or [1])) if "dong" in spec else \
                goc["k"]["dong_cuoi"] - goc["k"]["dong_dau"] + 1
            while any(sh.o_trong_dong(d) for d in range(dong, dong + can + 1)):
                dong += 1  # tránh đè lên nội dung còn lại
            d1, d2 = ghi_khoi(sh, goc, dong, spec, bc)
            vi_tri[spec["id"]] = (ten, d1)
            vi_tri[(ten, spec.get("tieu_de") or goc["k"]["tieu_de"])] = (ten, d1)
            dong = d2 + 2
    return vi_tri


def tham_chieu(vi_tri, khoa, sheet_mac_dinh, bc, nhan):
    if khoa is None:
        return None
    v = vi_tri.get(khoa) or vi_tri.get((sheet_mac_dinh, khoa))
    if v is None and isinstance(khoa, str) and "!" in khoa:
        s, t = khoa.split("!", 1)
        v = vi_tri.get((s, t))
    if v is None:
        bc.cb(f"{nhan}: không tìm thấy khối '{khoa}' -> để trống tham chiếu")
        return None
    return f"='{v[0]}'!$A${v[1]}"


# ======================================================================= danh mục
class BoGhiDanhMuc:
    def __init__(self, goi, ten_sheet, tien_to, ham_loai, bc):
        self.sh = goi.sheet(ten_sheet)
        self.cot = cot_theo_vung(goi, tien_to)
        self.d1, self.d2 = vung_du_lieu(self.sh)
        self.cot_max = max(max(self.cot.values()), 40) + 6
        self.kieu = {}
        for d in range(self.d1, self.d2 + 1):
            loai = ham_loai(self.sh, d, self.cot)
            if loai and loai not in self.kieu:
                self.kieu[loai] = chup_dong(self.sh, d, self.cot_max)
        self.kieu["_trong"] = chup_dong(self.sh, self.d2, self.cot_max)
        self.sh.xoa_vung(self.d1, self.d2, 1, self.cot_max)
        self.dong, self.bc = self.d1, bc

    def c(self, ten):
        """Tên cột theo tên vùng (ND, VT, KL...) được ưu tiên; '$AU' hoặc chữ cột không trùng tên vùng = cột Excel."""
        if ten.startswith("$"):
            return ten[1:].upper()
        if ten in self.cot:
            return col_chu(self.cot[ten])
        if re.fullmatch(r"[A-Z]{1,3}", ten):
            return ten
        raise Loi(f"Template không có tên vùng cột '{ten}' trên sheet {self.sh.ten}")

    def dong_moi(self, loai, gia_tri):
        if self.dong > self.d2:
            raise Loi(f"Vượt sức chứa sheet {self.sh.ten} (dòng {self.d1}-{self.d2}). Chèn thêm dòng trong Excel "
                      "phía trên dòng vàng rồi chạy lại.")
        d = self.dong
        mau = self.kieu.get(loai) or self.kieu["_trong"]
        self.sh.dat_thuoc_tinh_dong(d, mau["tt"])
        for cot, (kieu, _) in mau["o"].items():
            self.sh.dat_kieu(f"{col_chu(cot)}{d}", kieu)
        for ten, v in gia_tri.items():
            if v is None or v == "":
                continue
            self.sh.ghi(f"{self.c(ten)}{d}", gia_tri_o(v, d))
        self.dong += 1
        return d

    def ket_thuc(self):
        mau = self.kieu["_trong"]
        for d in range(self.dong, self.d2 + 1):
            self.sh.dat_thuoc_tinh_dong(d, mau["tt"])
            for cot, (kieu, _) in mau["o"].items():
                self.sh.dat_kieu(f"{col_chu(cot)}{d}", kieu)
        return self.dong - self.d1


def loai_dong_cv(sh, d, cot):
    g = lambda ten: sh.gia_tri(f"{col_chu(cot[ten])}{d}")  # noqa: E731
    if str(g("MACV") or "").strip().upper() in ("HM", "GD"):
        return str(g("MACV")).strip().upper()
    mh = str(g("MH") or "").strip().upper()
    if mh in ("CV", "KT", "LM"):
        return mh
    if isinstance(g("STT"), (int, float)) and g("MAHS"):
        return "BB"
    return None


def loai_dong_vl(sh, d, cot):
    b = str(sh.gia_tri(f"{col_chu(cot['MAVL'])}{d}") or "").strip().upper()
    if b in ("HM", "GD"):
        return b
    if str(sh.gia_tri(f"{col_chu(cot['MHDG'])}{d}") or "").strip().upper() == "LM":
        return "LM"
    if isinstance(sh.gia_tri(f"{col_chu(cot['STT'])}{d}"), (int, float)):
        return "VL"
    return None


def ghi_cong_viec(bg, kh, vi_tri, nhom_tc, bc):
    stt = 0
    for i, m in enumerate(kh.get("cong_viec") or []):
        loai = m.get("loai", "BB").upper()
        tc = m.get("tieu_chuan")
        if tc and not str(tc).startswith("="):
            dtc = tim_nhom_tc(nhom_tc, tc)
            if dtc is None:
                bc.cb(f"Không có nhóm tiêu chuẩn '{tc}' trong sheet Tieu chuan (biên bản {m.get('ma_hsnt', i)})")
                tc = None
            else:
                tc = f"='Tieu chuan'!$B${dtc}"
        if loai in ("HM", "GD"):
            bg.dong_moi(loai, {"MACV": loai, "MAHS": m.get("ma"), "ND": m.get("ten"), **(m.get("cot") or {})})
            continue
        stt += 1
        gio = m.get("gio_nghiem_thu")
        dbb = bg.dong_moi("BB", {
            "STT": stt, "MADM": m.get("ma_dm"), "MAVUA": m.get("ma_vua"), "MACV": m.get("ma_cv"),
            "MAHS": m.get("ma_hsnt"), "ND": m.get("ten"), "DTLMAU": m.get("ten_thay_the"), "DOT": m.get("dot", 1),
            "DV": m.get("don_vi"), "KL": m.get("khoi_luong"), "VT": m.get("vi_tri"), "KH": m.get("ban_ve"), "TC": tc,
            "AB_GIO": gio, **(m.get("cot") or {}),
        })
        ref = lambda ten, d: f"{bg.c(ten)}{d}"  # noqa: E731
        dong_cv, co_ngay = [], False
        for cv in m.get("cong_viec") or []:
            co_ngay |= bool(cv.get("ngay_bat_dau"))
            d = bg.dong
            dong_cv.append(bg.dong_moi("CV", {
                "MH": "CV", "ND": cv.get("ten", m.get("ten")), "DTLMAU": cv.get("ten_thay_the"),
                "DV": cv.get("don_vi"), "KL": cv.get("khoi_luong"), "VT": cv.get("vi_tri") or f"={ref('VT', dbb)}",
                "TC": cv.get("tieu_chuan", tc), "HK_DMNC": cv.get("dinh_muc_nc"), "HK_HESO": cv.get("he_so"),
                "HK_TONGCONG": f"={ref('KL', d)}*{ref('HK_DMNC', d)}*{ref('HK_HESO', d)}" if cv.get("dinh_muc_nc") else None,
                "HK_NCTN": cv.get("nhan_cong"), "HK_TONGNGAY": cv.get("so_ngay"), "HK_TONGNGHI": cv.get("so_ngay_nghi"),
                "HK_NGAYBD": cv.get("ngay_bat_dau"),
                "HK_NGAYKT": f"=IF({ref('HK_TONGNGAY', d)}>0,{ref('HK_NGAYBD', d)}+{ref('HK_TONGNGAY', d)}-1,"
                             f"{ref('HK_NGAYBD', d)})+{ref('HK_TONGNGHI', d)}" if cv.get("ngay_bat_dau") else None,
                "HK_TNNC": cv.get("nhan_luc"), "HK_TNMAY": cv.get("may"), **(cv.get("cot") or {}),
            }))
        ngay = m.get("ngay") or {}
        noi = kh.get("noi_ngay", True) and co_ngay and dong_cv
        w_cuoi = f"={ref('HK_NGAYKT', dong_cv[-1])}" if dong_cv else None
        dat = {
            "NB_NGAY": ngay.get("noi_bo") or (w_cuoi if noi and m.get("nghiem_thu_noi_bo") else None),
            "PHIEUYC": ngay.get("phieu_yc") or (w_cuoi if noi else None),
            "AB_NGAY": ngay.get("nghiem_thu") or (f"={ref('PHIEUYC', dbb)}+1" if noi else None),
        }
        for ten, v in dat.items():
            if v:
                bg.sh.ghi(f"{ref(ten, dbb)}", gia_tri_o(v, dbb))
        if not (ngay.get("nghiem_thu") or noi):
            bc.thieu.append(f"Ngày nghiệm thu biên bản {m.get('ma_hsnt')} (chưa có ngày thi công/nghiệm thu)")
        for lm in m.get("lay_mau") or []:
            d = bg.dong
            ngay_lm = lm.get("ngay") or (f"={ref('HK_NGAYKT', dong_cv[-1])}" if noi else None)
            bg.dong_moi("LM", {
                "MH": "LM", "ND": tham_chieu(vi_tri, lm.get("khoi"), "BM Lay mau", bc, f"LM {m.get('ma_hsnt')}"),
                "DTLMAU": lm.get("ten") or m.get("ten_thay_the"), "VT": f"={ref('VT', dbb)}",
                "TN_NGAY": ngay_lm, "TN_GIO": lm.get("gio"),
                "DKDBT_NGAY": f"={ref('TN_NGAY', d)}" if lm.get("dk_do_bt") and ngay_lm else None,
                "TDDBT_NGAY": f"={ref('DKDBT_NGAY', d)}" if lm.get("theo_doi") and lm.get("dk_do_bt") and ngay_lm else None,
                "MAUKTBT": tham_chieu(vi_tri, lm.get("dk_do_bt"), "BM Lay mau", bc, "Kiểm tra đổ BT"),
                "MAUTDBT": tham_chieu(vi_tri, lm.get("theo_doi"), "BM Lay mau", bc, "Theo dõi đổ BT"),
                **(lm.get("cot") or {}),
            })
        for kt in m.get("kiem_tra") or []:
            r = tham_chieu(vi_tri, kt.get("khoi"), None, bc, f"KT {m.get('ma_hsnt')}")
            bg.dong_moi("KT", {
                "MH": "KT", "ND": r, "BBKT": r, "DTLMAU": kt.get("ten"), "VT": f"={ref('VT', dbb)}",
                "TN_NGAY": kt.get("ngay") or (f"={ref('AB_NGAY', dbb)}" if noi else None),
                "TN_GIO": kt.get("gio"), **(kt.get("cot") or {}),
            })


def ghi_vat_lieu(bg, kh, nhom_tc, bc):
    stt = 0
    for m in kh.get("vat_lieu") or []:
        loai = m.get("loai", "VL").upper()
        tc = m.get("tieu_chuan")
        if tc and not str(tc).startswith("="):
            dtc = tim_nhom_tc(nhom_tc, tc)
            tc = f"='Tieu chuan'!$B${dtc}" if dtc else None
            if not dtc:
                bc.cb(f"Không có nhóm tiêu chuẩn '{m.get('tieu_chuan')}' (vật liệu {m.get('ten')})")
        if loai in ("HM", "GD"):
            bg.dong_moi(loai, {"MAVL": loai, "MAHS": m.get("ma"), "ND": m.get("ten"), **(m.get("cot") or {})})
        elif loai == "LM":
            bg.dong_moi("LM", {"MHDG": "LM", "ND": m.get("ten"), **(m.get("cot") or {})})
        else:
            stt += 1
            bg.dong_moi("VL", {"STT": stt, "MAVL": m.get("ma_vl"), "MAHS": m.get("ma_hsnt"), "ND": m.get("ten"),
                               "DTLMAU": m.get("ten_thay_the"), "XXU": m.get("xuat_xu"), "DOT": m.get("dot", 1),
                               "TC": tc, **(m.get("cot") or {})})


def sua_lien_ket_ngoai(goi, bc):
    """'[3]Ky bien ban'!B85 -> 'Ky bien ban'!B85 khi file có sheet cùng tên (template cùng phiên bản)."""
    mau = re.compile(r"'?\[\d+\]([^'!\[\]]+?)'?!")
    for ten in goi.ten_sheet:
        if ten in (SHEET_CV, SHEET_VL):
            continue
        sh = goi.sheet(ten)
        for d in list(sh.dong):
            for ref in sh.o_trong_dong(d):
                v = sh.gia_tri(ref)
                if not (isinstance(v, str) and v.startswith("=") and "[" in v):
                    continue
                moi = mau.sub(lambda m: f"'{m[1]}'!" if m[1] in goi.ten_sheet else m[0], v)
                if moi != v:
                    sh.ghi(ref, moi)
                    bc.cb(f"Đã trỏ liên kết file ngoài về sheet trong file: {ten}!{ref}")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("ke_hoach")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--mau")
    ap.add_argument("--bo-khoi", default=MAC_DINH_BO_KHOI)
    a = ap.parse_args()
    kh = doc_json(a.ke_hoach)
    duong_mau = a.mau or kh.get("mau")
    if not duong_mau:
        sys.exit("Thiếu đường dẫn template (--mau hoặc 'mau' trong ke_hoach)")
    if not a.out.lower().endswith(Path(duong_mau).suffix.lower()):
        sys.exit(f"File kết quả phải cùng đuôi với template ({Path(duong_mau).suffix}) để giữ macro.")
    goi, bc = Goi(duong_mau), BaoCao()
    con_cho = sorted(set(re.findall(r"<[^<>=\d\s][^<>=]{0,40}>", str({k: v for k, v in kh.items() if not k.startswith("_")}))))
    if con_cho:
        bc.cb(f"Kế hoạch còn chỗ chưa điền: {', '.join(con_cho)}")
    try:
        nhom_tc = nhom_tieu_chuan(goi)
        for khoa, v in (kh.get("o") or {}).items():
            if "!" in khoa:
                s, ref = khoa.rsplit("!", 1)
                s = s.strip("'")
            else:
                s, ref = goi.vung(khoa) or (None, None)
                if not s:
                    raise Loi(f"Không có tên vùng '{khoa}'")
            goi.sheet(s).ghi(ref.replace("$", ""), gia_tri_o(v))
        vi_tri = lap_cac_khoi(goi, kh, bc, a.bo_khoi)
        bg = BoGhiDanhMuc(goi, SHEET_CV, "DMBB_", loai_dong_cv, bc)
        ghi_cong_viec(bg, kh, vi_tri, nhom_tc, bc)
        so_cv = bg.ket_thuc()
        so_vl = None
        if SHEET_VL in goi.ten_sheet and kh.get("xoa_vat_lieu_cu", True):
            bv = BoGhiDanhMuc(goi, SHEET_VL, "DMVL_", loai_dong_vl, bc)
            ghi_vat_lieu(bv, kh, nhom_tc, bc)
            so_vl = bv.ket_thuc()
        if SHEET_GD in goi.ten_sheet and kh.get("xoa_giai_doan_cu", True):
            sg = goi.sheet(SHEET_GD)
            d1, d2 = 8, sg.dong_cuoi()
            for d in range(d1, d2 + 1):
                if any("Xuất danh mục" in str(sg.gia_tri(r) or "") for r in sg.o_trong_dong(d)):
                    d2 = d - 1
                    break
            sg.xoa_vung(d1, d2, 1, 25, giu_kieu=True, giu_dong=True)
        if kh.get("sua_lien_ket_ngoai"):
            sua_lien_ket_ngoai(goi, bc)
    except Loi as e:
        sys.exit(f"LỖI: {e}")
    goi.luu(a.out)

    bao_cao = {"file": a.out, "dong_danh_muc_cong_viec": so_cv, "dong_danh_muc_vat_lieu": so_vl,
               "canh_bao": bc.canh_bao, "o_can_so_lieu_hien_truong": bc.thieu,
               "da_xoa_cong_thuc_ngau_nhien": bc.da_xoa_ngau_nhien, "anh_da_go": goi.anh_bi_xoa}
    duong_bc = str(Path(a.out).with_suffix("")) + "_bao-cao.json"
    ghi_json(duong_bc, bao_cao)
    print(f"Đã tạo {a.out}")
    print(f"- Danh mục NT công việc: {so_cv} dòng; vật liệu: {so_vl if so_vl is not None else 'không đổi'} dòng")
    print(f"- Khối số liệu mới: {len(kh.get('khoi') or [])}; ảnh của khối cũ đã gỡ: {goi.anh_bi_xoa}")
    print(f"- Ô cần số liệu hiện trường/ngày: {len(bc.thieu)}")
    print(f"- Đã bỏ {len(bc.da_xoa_ngau_nhien)} công thức số ngẫu nhiên (RANDBETWEEN)")
    for c in bc.canh_bao:
        print("CẢNH BÁO:", c)
    print(f"Chi tiết: {duong_bc}")


if __name__ == "__main__":
    main()
