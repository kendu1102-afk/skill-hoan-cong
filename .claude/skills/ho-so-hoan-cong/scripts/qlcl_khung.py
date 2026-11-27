#!/usr/bin/env python3
"""Lập khung ke_hoach_qlcl.json từ dự toán đã đọc (du_toan.json) + template đã quét (qlcl_mau.json).

  python3 qlcl_khung.py du_toan.json qlcl_mau.json -o ke_hoach_qlcl.json [--vi-tri "Km0 - Km6"]
                       [--anh-xa assets/qlcl-anh-xa.json] [--sheet "Công trình"]

- HM / GD lấy theo cây nhóm của dự toán (dự toán GXD: *, I, II.1, nhóm con) nếu có; không thì
  theo tên hạng mục.
- Mỗi công tác chính -> một biên bản (dòng BB) với dòng CV mang khối lượng dự toán, nhóm tiêu
  chuẩn, phiếu kiểm tra (khối số liệu tạo từ khối mẫu, dòng số liệu để trống) và lấy mẫu bê tông
  theo mác. Công tác phụ (phá dỡ, khoan lỗ, đào thủ công 5%...) gộp thành dòng CV của biên bản
  chính cùng nhóm theo 'gop_vao_bien_ban' trong file ánh xạ.
- Bỏ: khối lượng 0, nhóm/ công tác trong 'bo_qua' (vận chuyển, đảm bảo giao thông...).
- Vật tư mua sẵn (không mã định mức, ví dụ TT) -> danh sách '_vat_tu' gợi ý nghiệm thu vật liệu.

Đây chỉ là khung: Claude chỉnh theo cách người dùng chia biên bản / đợt, điền số liệu thiết kế
từ bản vẽ vào các khối, rồi chạy qlcl_tao_ho_so.py.
"""
import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from chung import THU_MUC_SKILL, chuan_hoa, doc_json, ghi_json  # noqa: E402


def mh_chuan(s):
    return chuan_hoa(s).replace(" ", "")


def khop(ct, quy_tac):
    ten, mh = chuan_hoa(ct["ten"]), mh_chuan(ct["ma_hieu"])
    tot, diem_tot = None, 0
    for q in quy_tac:
        diem = max([1000 + len(m) for m in q.get("ma_hieu", []) if mh and mh.startswith(mh_chuan(m))] or [0])
        diem = max([diem] + [len(k) for k in q.get("tu_khoa", []) if chuan_hoa(k) in ten])
        if diem > diem_tot:
            tot, diem_tot = q, diem
    return tot


def co_tu(ten, ds):
    t = chuan_hoa(ten)
    return any(chuan_hoa(k) in t for k in ds)


def la_bo_qua(ct, bo):
    mh = mh_chuan(ct["ma_hieu"])
    if any(mh.startswith(mh_chuan(m)) for m in bo.get("ma_hieu", [])) and mh:
        return True
    if co_tu(ct["ten"], bo.get("tu_khoa", [])):
        return True
    return any(co_tu(n, bo.get("nhom", [])) for n in ct.get("nhom", [])[:2])


def viet_tat(s):
    tu = [t for t in re.split(r"[\s,;/()-]+", s or "") if t and t[0].isalpha()]
    return "".join(t[0].upper() for t in tu)[:6] or "CV"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("du_toan")
    ap.add_argument("qlcl_mau")
    ap.add_argument("-o", "--out", default="ke_hoach_qlcl.json")
    ap.add_argument("--anh-xa", default=str(THU_MUC_SKILL / "assets" / "qlcl-anh-xa.json"))
    ap.add_argument("--sheet", help="sheet dự toán (mặc định: nhiều công tác nhất)")
    ap.add_argument("--vi-tri", default="<lý trình>", help="vị trí mặc định cho biên bản, ví dụ 'Km0 - Km6'")
    a = ap.parse_args()
    dt, mau, ax = doc_json(a.du_toan), doc_json(a.qlcl_mau), doc_json(a.anh_xa)
    bang = [b for b in dt["bang"] if not a.sheet or b["sheet"] == a.sheet]
    b = max(bang, key=lambda x: x["so_cong_tac"])
    gop = ax.get("gop_vao_bien_ban", {})

    khoi_mau = mau["khoi"]

    def tim_mau(sheet, bieu_thuc):
        for k in khoi_mau.get(sheet, []):
            if re.search(chuan_hoa(bieu_thuc), chuan_hoa(k["tieu_de"])):
                return k
        return None

    lay_mau_bt = [k["tieu_de"] for k in khoi_mau.get("BM Lay mau", [])]
    cong_viec, khoi, chua_khop, bo_qua, ghi_chu, vat_tu, kl0 = [], [], [], [], [], [], []
    hm_hien = gd_hien = None
    da_dung_vt, vt = set(), "CV"
    so_hm, so_gd, so_bb_gd = 0, 0, 0
    bb_truoc, cho_gop = None, []  # biên bản gần nhất trong nhóm; công tác phụ chờ gộp vào biên bản sau

    def dong_cv(ct, phu=False):
        return {"ten": ct["ten"], "don_vi": ct["don_vi"], "khoi_luong": ct["khoi_luong"], "ma_hieu": ct["ma_hieu"],
                "ngay_bat_dau": None, "so_ngay": None, "_dong_du_toan": ct["dong"], "_phu": phu}

    for ct in b["cong_tac"]:
        nhom = ct.get("nhom") or ["", ct.get("hang_muc") or "Hạng mục"]
        hm_ten = nhom[1] if len(nhom) > 1 else nhom[0]
        gd_ten = " - ".join(nhom[2:]) or hm_ten
        if la_bo_qua(ct, ax.get("bo_qua", {})):
            bo_qua.append(f"[{ct['ma_hieu']}] {ct['ten']} ({ct['khoi_luong']} {ct['don_vi']})")
            continue
        if not ct["khoi_luong"]:
            kl0.append(f"[{ct['ma_hieu']}] {ct['ten']}")
            continue
        if not ct["ma_hieu"] or chuan_hoa(ct["ma_hieu"]) == "tt":
            vat_tu.append({"ten": ct["ten"], "don_vi": ct["don_vi"], "khoi_luong": ct["khoi_luong"], "nhom": gd_ten})
            continue
        if hm_ten != hm_hien:
            so_hm += 1
            hm_hien, gd_hien, bb_truoc = hm_ten, None, None
            cong_viec.append({"loai": "HM", "ma": f"HM{so_hm}", "ten": hm_ten})
        if gd_ten != gd_hien:
            if cho_gop and bb_truoc:
                bb_truoc["cong_viec"] += cho_gop
            cho_gop = []
            so_gd += 1
            gd_hien, so_bb_gd, bb_truoc = gd_ten, 0, None
            phan = gd_ten.split(" - ")
            vt = viet_tat(phan[-1])
            if vt in da_dung_vt and len(phan) > 1:  # nhóm con trùng tên ở nhóm cha khác (Thân rãnh, Tấm đan...)
                vt = f"{viet_tat(phan[-2])}.{vt}"
            goc_vt, k = vt, 2
            while vt in da_dung_vt:
                vt, k = f"{goc_vt}{k}", k + 1
            da_dung_vt.add(vt)
            cong_viec.append({"loai": "GD", "ma": f"{so_gd:02d}/GD", "ten": gd_ten})
        if bb_truoc and co_tu(ct["ten"], gop.get("sau", [])):
            bb_truoc["cong_viec"].append(dong_cv(ct, True))
            continue
        if co_tu(ct["ten"], gop.get("truoc", [])):
            cho_gop.append(dong_cv(ct, True))
            continue
        q = khop(ct, ax["quy_tac"])
        if q is None:
            chua_khop.append(f"[{ct['ma_hieu']}] {ct['ten']} ({ct['khoi_luong']} {ct['don_vi']})")
        so_bb_gd += 1
        bb = {"ma_cv": ct["ma_hieu"], "ma_hsnt": f"{so_bb_gd}/{vt}", "ten": ct["ten"],
              "ten_thay_the": None, "vi_tri": a.vi_tri, "ban_ve": None, "don_vi": ct["don_vi"],
              "tieu_chuan": q.get("tieu_chuan") if q else None, "_dong_du_toan": ct["dong"],
              "_loai": q["ten"] if q else None, "_nhom": nhom,
              "cong_viec": cho_gop + [dong_cv(ct)], "kiem_tra": [], "lay_mau": []}
        cho_gop = []
        if q and q.get("tieu_chuan") is None:
            ghi_chu.append(f"Chưa có nhóm tiêu chuẩn cho loại '{q['ten']}' - người dùng chọn: {ct['ten']}")
        for kt in (q or {}).get("kiem_tra", []):
            km = tim_mau(kt["sheet"], kt["mau_khoi"])
            if not km:
                ghi_chu.append(f"Template không có khối mẫu '{kt['mau_khoi']}' trong {kt['sheet']} ({ct['ten']})")
                continue
            kid = f"K{len(khoi) + 1}"
            spec = {"id": kid, "sheet": kt["sheet"], "mau_khoi": km["dong_dau"],
                    "tieu_de": f"{kt['ten']} - {gd_ten.split(' - ')[-1]} {a.vi_tri}",
                    "mo_ta": [a.vi_tri, q["ten"], kt["ten"]], "_cot": km["tieu_de_cot"],
                    "_cot_hien_truong": km["cot_hien_truong"], "_mau": km["tieu_de"]}
            if kt.get("che_do") != "nguyen":
                spec["dong"] = []
            khoi.append(spec)
            bb["kiem_tra"].append({"khoi": kid, "ten": kt["ten"]})
        if q and q.get("lay_mau") == "be_tong":
            m = re.search(r"\bm\s*(\d{3})\b|mac\s*(\d{3})", chuan_hoa(ct["ten"]))
            mac = (m[1] or m[2]) if m else None
            k_lm = next((t for t in lay_mau_bt if mac and re.search(rf"\bM{mac}\b", t) and "theo doi" not in chuan_hoa(t)), None)
            k_td = next((t for t in lay_mau_bt if mac and "theo doi" in chuan_hoa(t) and re.search(rf"\bM{mac}\b", t)), None)
            k_dk = next((t for t in lay_mau_bt if "dieu kien" in chuan_hoa(t)), None)
            if not k_lm:
                ghi_chu.append(f"Không xác định được mác bê tông hoặc template chưa có khối lấy mẫu M{mac}: {ct['ten']}")
            elif not k_td:
                ghi_chu.append(f"Template chưa có khối 'Theo dõi đổ bê tông M{mac}': {ct['ten']}")
            bb["lay_mau"].append({"khoi": k_lm, "dk_do_bt": k_dk, "theo_doi": k_td})
        cong_viec.append(bb)
        bb_truoc = bb
    if cho_gop and bb_truoc:
        bb_truoc["cong_viec"] += cho_gop

    ghi_json(a.out, {"mau": mau["mau"], "o": {}, "khoi": khoi, "cong_viec": cong_viec, "vat_lieu": [],
                     "_vat_tu": vat_tu, "_chua_khop": chua_khop, "_bo_qua": bo_qua, "_khoi_luong_0": kl0,
                     "_ghi_chu": ghi_chu})
    so_bb = sum(1 for c in cong_viec if c.get("loai") is None)
    print(f"Sheet dự toán '{b['sheet']}': {b['so_cong_tac']} công tác -> {so_bb} biên bản, {len(khoi)} khối kiểm tra, "
          f"{sum(1 for c in cong_viec if c.get('loai') == 'GD')} nhóm")
    print(f"Bỏ qua {len(bo_qua)} (vận chuyển, ĐBGT...), khối lượng 0: {len(kl0)}, vật tư mua sẵn: {len(vat_tu)}")
    for c in chua_khop:
        print("CHƯA KHỚP:", c)
    for g in ghi_chu:
        print("GHI CHÚ:", g)
    print(f"Đã ghi {a.out}. Tiếp theo: chỉnh biên bản/đợt, điền lý trình + số liệu bản vẽ, rồi chạy qlcl_tao_ho_so.py")


if __name__ == "__main__":
    main()
