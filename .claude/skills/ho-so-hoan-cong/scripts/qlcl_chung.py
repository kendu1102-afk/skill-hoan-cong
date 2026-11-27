"""Hiểu cấu trúc template QLCL GXD (bản 9.x) - dùng chung cho qlcl_quet.py và qlcl_tao_ho_so.py.

Quy ước của template (rút ra từ file mẫu người dùng):
- 'Danh muc NT cong viec': dòng 5-6 tiêu đề, dữ liệu từ dòng 9 tới trước "dòng vàng" (ô A có
  =MAX(A8:...)). Loại dòng: D='HM' hạng mục, D='GD' giai đoạn, A=số -> biên bản nghiệm thu,
  E='CV' công việc (nhật ký), E='KT' phiếu kiểm tra, E='LM' lấy mẫu thí nghiệm.
  Cột xác định qua tên vùng DMBB_* nên chèn thêm cột trong template không làm sai.
- Các sheet bảng mẫu (BM Cao do, Bang mau, BM Khoi luong, BM Lay mau...): mỗi "khối" bắt đầu ở
  dòng có tiêu đề trong cột A, kết thúc ở dòng có A='END'. Dòng KT/LM tham chiếu khối bằng công
  thức ='Tên sheet'!$A$<dòng tiêu đề>. AE/AF/AG trên dòng tiêu đề là "mô tả mẫu".
"""
import re

from chung import chuan_hoa
from xlsx_phau_thuat import col_chu, col_so, tach_o

SHEET_CV = "Danh muc NT cong viec"
SHEET_VL = "Danh muc NT vat lieu"
SHEET_GD = "Danh muc NT giai doan"
SHEET_TC = "Tieu chuan"
SHEET_BM = ["BM Cao do", "Bang mau", "BM Khoi luong", "BM Lay mau"]
# khối có lý trình trong tiêu đề = số liệu của công trình cũ -> bỏ khi lập hồ sơ mới
MAC_DINH_BO_KHOI = r"Km\s*\d"
CHU_HIEN_TRUONG = ("tt", "thuc te", "ket qua", "dat", "chenh", "co", "khong", "klt")


def la_cong_thuc_ngau_nhien(v):
    return isinstance(v, str) and v.startswith("=") and re.search(r"RAND(BETWEEN)?\s*\(", v.upper()) is not None


def cot_theo_vung(goi, tien_to):
    """{'MH': 5, 'ND': 7, ...} cho các tên vùng DMBB_* / DMVL_*."""
    kq = {}
    for ten in goi.ten_vung:
        if ten.startswith(tien_to):
            v = goi.vung(ten)
            if v:
                kq[ten[len(tien_to):]] = col_so(re.match(r"[A-Z]+", v[1])[0])
    return kq


def vung_du_lieu(sh, dong_dau=9):
    """(dòng đầu, dòng cuối) vùng nhập liệu: tới trước ô A có =MAX(A..)."""
    for d in range(dong_dau, sh.dong_cuoi() + 1):
        v = sh.gia_tri(f"A{d}")
        if isinstance(v, str) and v.upper().startswith("=MAX(A"):
            return dong_dau, d - 1
    return dong_dau, sh.dong_cuoi()


def chup_dong(sh, dong, cot_max=80):
    """Ảnh chụp một dòng: thuộc tính dòng + {cột: (kiểu, giá trị)}."""
    o = {}
    for ref in sh.o_trong_dong(dong):
        c, _ = tach_o(ref)
        if c <= cot_max:
            o[c] = (sh.kieu(ref), sh.gia_tri(ref))
    return {"dong": dong, "tt": sh.thuoc_tinh_dong(dong), "o": o}


def tim_khoi(sh):
    """Danh sách khối: tiêu đề ở cột A, kết thúc ở A='END'."""
    khoi, mo = [], None
    for d in range(1, sh.dong_cuoi() + 1):
        a = sh.gia_tri(f"A{d}")
        if a in (None, ""):
            continue
        a = str(a)
        if a.strip().upper() == "END":
            if mo:
                mo["dong_cuoi"] = d
                khoi.append(mo)
                mo = None
        elif mo is None:
            mo = {"dong_dau": d, "tieu_de": a.strip()}
    for k in khoi:
        k["mo_ta"] = [sh.gia_tri(f"{c}{k['dong_dau']}") for c in ("AE", "AF", "AG")]
        k["dong_du_lieu"] = doan_dong_du_lieu(sh, k)
        k["tieu_de_cot"] = tieu_de_cot(sh, k)
        k["cot_hien_truong"] = [c for c, nhan in k["tieu_de_cot"].items() if la_cot_hien_truong(nhan)]
        k["co_ngau_nhien"] = any(
            la_cong_thuc_ngau_nhien(sh.gia_tri(r))
            for d in range(k["dong_dau"], k["dong_cuoi"] + 1) for r in sh.o_trong_dong(d)
        )
    return khoi


def doan_dong_du_lieu(sh, k):
    """Dòng dữ liệu đầu tiên: dòng đầu sau tiêu đề có giá trị ở cột STT (cột của ô 'STT'/'TT')."""
    cot_stt = None
    for ref in sh.o_trong_dong(k["dong_dau"]):
        if chuan_hoa(sh.gia_tri(ref)) in ("stt", "tt"):
            cot_stt = col_chu(tach_o(ref)[0])
    kq = k["dong_cuoi"]
    for d in range(k["dong_dau"] + 1, k["dong_cuoi"] + 1):
        if cot_stt and sh.gia_tri(f"{cot_stt}{d}") not in (None, "", " "):
            kq = min(kq, d)
            break
    for d in range(k["dong_dau"] + 1, kq):  # dòng đầu có số hoặc công thức trước cột AE
        for ref in sh.o_trong_dong(d):
            c = tach_o(ref)[0]
            v = sh.gia_tri(ref)
            if 2 <= c < 31 and (isinstance(v, (int, float)) and not isinstance(v, bool) or isinstance(v, str) and v.startswith("=")):
                return d
    return kq


def tieu_de_cot(sh, k):
    """{cột chữ: nhãn tiêu đề thấp nhất} trong phần đầu khối (bỏ A và AE-AG của dòng tiêu đề)."""
    nhan = {}
    for d in range(k["dong_dau"], k["dong_du_lieu"]):
        for ref in sh.o_trong_dong(d):
            c, _ = tach_o(ref)
            chu = col_chu(c)
            if chu == "A" or (d == k["dong_dau"] and chu in ("AE", "AF", "AG")):
                continue
            v = sh.gia_tri(ref)
            if isinstance(v, str) and v.strip() and not v.startswith("="):
                nhan[chu] = re.sub(r"\s+", " ", v).strip()
    return dict(sorted(nhan.items(), key=lambda x: col_so(x[0])))


def la_cot_hien_truong(nhan):
    t = chuan_hoa(nhan)
    if t.strip() in ("tt", "stt"):
        return False
    t = re.sub(r"[()\[\]]", " ", t)
    tu = set(re.findall(r"[a-z]+", t))
    return bool({"tt", "klt", "kltt", "cdtt", "kttt"} & tu) or any(x in t for x in ("thuc te", "ket qua", "chenh"))


def nhom_tieu_chuan(goi):
    """{tên nhóm: số dòng} trong sheet Tieu chuan (cột B)."""
    if SHEET_TC not in goi.ten_sheet:
        return {}
    sh = goi.sheet(SHEET_TC)
    kq = {}
    for d in range(5, sh.dong_cuoi() + 1):
        v = sh.gia_tri(f"B{d}")
        if isinstance(v, str) and v.strip() and not v.startswith("="):
            kq.setdefault(v.strip(), d)
    return kq


def tim_nhom_tc(nhom, ten):
    if ten in nhom:
        return nhom[ten]
    t = chuan_hoa(ten)
    for k, d in nhom.items():
        if chuan_hoa(k) == t:
            return d
    return None


def rui_ro_mau(goi):
    """Đếm công thức ngẫu nhiên, #REF!, liên kết file ngoài theo sheet."""
    kq = {"ngau_nhien": {}, "ref_loi": {}, "lien_ket_ngoai": {}}
    for ten in goi.ten_sheet:
        sh = goi.sheet(ten)
        for d in list(sh.dong):
            for ref in sh.o_trong_dong(d):
                v = sh.gia_tri(ref)
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                if la_cong_thuc_ngau_nhien(v):
                    kq["ngau_nhien"][ten] = kq["ngau_nhien"].get(ten, 0) + 1
                if "#REF!" in v:
                    kq["ref_loi"][ten] = kq["ref_loi"].get(ten, 0) + 1
                if re.search(r"\[\d+\]", v):
                    kq["lien_ket_ngoai"][ten] = kq["lien_ket_ngoai"].get(ten, 0) + 1
    return kq
