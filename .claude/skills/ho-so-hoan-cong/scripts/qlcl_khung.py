#!/usr/bin/env python3
"""Lập khung ke_hoach_qlcl.json từ dự toán đã đọc (du_toan.json) + template đã quét (qlcl_mau.json).

  python3 qlcl_khung.py du_toan.json qlcl_mau.json -o ke_hoach_qlcl.json [--anh-xa assets/qlcl-anh-xa.json]

Mỗi công tác dự toán -> một biên bản (dòng BB) với 1 dòng CV mang khối lượng dự toán, nhóm tiêu
chuẩn, các phiếu kiểm tra (khối số liệu tạo từ khối mẫu tương ứng, dòng số liệu để trống) và lấy
mẫu bê tông theo mác. Đây chỉ là khung: Claude gộp/chia biên bản theo trình tự thi công thực tế,
điền số liệu thiết kế từ bản vẽ vào các khối, rồi chạy qlcl_tao_ho_so.py.
"""
import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from chung import THU_MUC_SKILL, chuan_hoa, doc_json, ghi_json  # noqa: E402


def khop(ct, quy_tac):
    ten, mh = chuan_hoa(ct["ten"]), chuan_hoa(ct["ma_hieu"]).replace(" ", "")
    tot, diem_tot = None, 0
    for q in quy_tac:
        diem = max([1000 + len(m) for m in q.get("ma_hieu", []) if mh.startswith(chuan_hoa(m).replace(" ", ""))] or [0])
        diem = max([diem] + [len(k) for k in q.get("tu_khoa", []) if chuan_hoa(k) in ten])
        if diem > diem_tot:
            tot, diem_tot = q, diem
    return tot


def la_bo_qua(ct, bo):
    ten, mh = chuan_hoa(ct["ten"]), chuan_hoa(ct["ma_hieu"]).replace(" ", "")
    return any(mh.startswith(chuan_hoa(m).replace(" ", "")) for m in bo.get("ma_hieu", [])) or \
        any(chuan_hoa(k) in ten for k in bo.get("tu_khoa", []))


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
    a = ap.parse_args()
    dt, mau, ax = doc_json(a.du_toan), doc_json(a.qlcl_mau), doc_json(a.anh_xa)
    bang = [b for b in dt["bang"] if not a.sheet or b["sheet"] == a.sheet]
    b = max(bang, key=lambda x: x["so_cong_tac"])

    khoi_mau = {s: [k for k in ds] for s, ds in mau["khoi"].items()}

    def tim_mau(sheet, bieu_thuc):
        for k in khoi_mau.get(sheet, []):
            if re.search(chuan_hoa(bieu_thuc), chuan_hoa(k["tieu_de"])):
                return k
        return None

    lay_mau_bt = {k["tieu_de"]: k for k in khoi_mau.get("BM Lay mau", [])}
    cong_viec, khoi, chua_khop, bo_qua, ghi_chu = [], [], [], [], []
    gd_hien, so_gd, so_bb_gd = None, 0, 0
    cong_viec.append({"loai": "HM", "ma": "HM1", "ten": "Hạng mục chung - sửa theo bản vẽ"})
    for ct in b["cong_tac"]:
        if la_bo_qua(ct, ax.get("bo_qua", {})):
            bo_qua.append(f"[{ct['ma_hieu']}] {ct['ten']}")
            continue
        q = khop(ct, ax["quy_tac"])
        if q is None:
            chua_khop.append(f"[{ct['ma_hieu']}] {ct['ten']} ({ct['khoi_luong']} {ct['don_vi']})")
        hm = ct.get("hang_muc") or "Hạng mục"
        if hm != gd_hien:
            so_gd += 1
            gd_hien, so_bb_gd = hm, 0
            cong_viec.append({"loai": "GD", "ma": f"{so_gd:02d}/GD", "ten": hm})
        so_bb_gd += 1
        bb = {"ma_cv": ct["ma_hieu"], "ma_hsnt": f"{so_bb_gd}/{viet_tat(hm)}", "ten": ct["ten"],
              "ten_thay_the": None, "vi_tri": None, "ban_ve": None,
              "tieu_chuan": q.get("tieu_chuan") if q else None, "_dong_du_toan": ct["dong"],
              "_loai": q["ten"] if q else None,
              "cong_viec": [{"don_vi": ct["don_vi"], "khoi_luong": ct["khoi_luong"], "ngay_bat_dau": None, "so_ngay": None}],
              "kiem_tra": [], "lay_mau": []}
        if q and q.get("tieu_chuan") is None:
            ghi_chu.append(f"Chưa có nhóm tiêu chuẩn cho loại '{q['ten']}' - người dùng chọn: {ct['ten']}")
        for kt in (q or {}).get("kiem_tra", []):
            km = tim_mau(kt["sheet"], kt["mau_khoi"])
            if not km:
                ghi_chu.append(f"Template không có khối mẫu '{kt['mau_khoi']}' trong {kt['sheet']} ({ct['ten']})")
                continue
            kid = f"K{len(khoi) + 1}"
            spec = {"id": kid, "sheet": kt["sheet"], "mau_khoi": km["dong_dau"], "tieu_de": f"{kt['ten']} <lý trình>",
                    "mo_ta": ["<lý trình>", q["ten"], kt["ten"]], "_cot": km["tieu_de_cot"],
                    "_cot_hien_truong": km["cot_hien_truong"], "_mau": km["tieu_de"]}
            if kt.get("che_do") != "nguyen":
                spec["dong"] = []
            khoi.append(spec)
            bb["kiem_tra"].append({"khoi": kid, "ten": kt["ten"]})
        if q and q.get("lay_mau") == "be_tong":
            m = re.search(r"\bm\s*(\d{3})\b|mac\s*(\d{3})", chuan_hoa(ct["ten"]))
            mac = (m[1] or m[2]) if m else None
            k_lm = next((t for t in lay_mau_bt if mac and re.search(rf"\bM{mac}\b", t)), None)
            k_td = next((t for t in lay_mau_bt if mac and "theo doi" in chuan_hoa(t) and re.search(rf"\bM{mac}\b", t)), None)
            k_dk = next((t for t in lay_mau_bt if "dieu kien" in chuan_hoa(t)), None)
            if not k_lm:
                ghi_chu.append(f"Không xác định được mác bê tông hoặc template chưa có khối lấy mẫu M{mac}: {ct['ten']}")
            bb["lay_mau"].append({"khoi": k_lm, "dk_do_bt": k_dk, "theo_doi": k_td})
        cong_viec.append(bb)

    ghi_json(a.out, {"mau": mau["mau"], "o": {}, "khoi": khoi, "cong_viec": cong_viec, "vat_lieu": [],
                     "_chua_khop": chua_khop, "_bo_qua": bo_qua, "_ghi_chu": ghi_chu})
    so_bb = sum(1 for c in cong_viec if c.get("loai") is None)
    print(f"Sheet dự toán '{b['sheet']}': {b['so_cong_tac']} công tác -> {so_bb} biên bản, {len(khoi)} khối kiểm tra")
    if bo_qua:
        print(f"Bỏ qua {len(bo_qua)} công tác phụ (vận chuyển...): " + "; ".join(bo_qua[:8]))
    for c in chua_khop:
        print("CHƯA KHỚP:", c)
    for g in ghi_chu:
        print("GHI CHÚ:", g)
    print(f"Đã ghi {a.out}. Tiếp theo: gộp/chia biên bản, điền lý trình + số liệu bản vẽ, rồi chạy qlcl_tao_ho_so.py")


if __name__ == "__main__":
    main()
