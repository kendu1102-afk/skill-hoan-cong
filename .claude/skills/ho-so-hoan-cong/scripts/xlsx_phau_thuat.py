"""Sửa trực tiếp XML của từng sheet trong file .xlsx/.xlsm - không đi qua openpyxl khi ghi.

Lý do: template QLCL GXD có macro, nút bấm, chú thích VML, định dạng có điều kiện mở rộng...
openpyxl làm mất hoặc không lưu được (file mẫu thật đã làm openpyxl báo lỗi khi lưu). Ở đây chỉ
các sheet được sửa mới bị ghi lại; mọi phần khác của gói (VBA, styles, drawing, customUI...) giữ
nguyên từng byte.

Giới hạn có chủ ý: không chèn/xoá dòng kiểu Excel (không dời tham chiếu) - chỉ ghi đè nội dung
trong vùng đã có, xoá nội dung, sao định dạng và ô gộp.
"""
import copy
import re
import zipfile
from datetime import date, datetime

from lxml import etree
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as col_so
from openpyxl.utils import get_column_letter as col_chu

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NSR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NSP = "http://schemas.openxmlformats.org/package/2006/relationships"
NSXDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
Q = "{%s}" % NS
# Thứ tự phần tử con của <worksheet> theo đặc tả - cần khi phải thêm <mergeCells>.
THU_TU_WS = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
             "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
             "customSheetViews", "mergeCells"]
O_RE = re.compile(r"^([A-Z]{1,3})(\d+)$")


def tach_o(ref):
    m = O_RE.match(ref)
    return col_so(m[1]), int(m[2])


def ten_o(cot, dong):
    return f"{col_chu(cot)}{dong}"


def ngay_excel(v):
    """dd/mm/yyyy | date | datetime -> số seri ngày Excel (hệ 1900)."""
    if isinstance(v, str):
        m = re.fullmatch(r"\s*(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})\s*", v)
        if not m:
            return None
        v = date(int(m[3]), int(m[2]), int(m[1]))
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, date):
        return (v - date(1899, 12, 30)).days
    return None


class Sheet:
    def __init__(self, goi, ten, duong_dan, xml):
        self.goi, self.ten, self.duong_dan = goi, ten, duong_dan
        self.root = etree.fromstring(xml)
        self.data = self.root.find(Q + "sheetData")
        self.dong = {}  # số dòng -> phần tử <row>
        for r in self.data.findall(Q + "row"):
            self.dong[int(r.get("r"))] = r
        self._mo_cong_thuc_chung()
        self.da_sua = False

    # ---------- đọc ----------
    def _o(self, cot, dong, tao=False):
        r = self.dong.get(dong)
        if r is None:
            if not tao:
                return None
            r = etree.Element(Q + "row", r=str(dong))
            self.dong[dong] = r
        ref = ten_o(cot, dong)
        for c in r.findall(Q + "c"):
            if c.get("r") == ref:
                return c
        if not tao:
            return None
        c = etree.SubElement(r, Q + "c", r=ref)
        return c

    def gia_tri(self, ref):
        """Giá trị hiển thị gần đúng: chuỗi, số, hoặc '=công thức'."""
        cot, dong = tach_o(ref)
        c = self._o(cot, dong)
        if c is None:
            return None
        f = c.find(Q + "f")
        if f is not None and f.text:
            return "=" + f.text
        t = c.get("t")
        if t == "inlineStr":
            return "".join(c.find(Q + "is").itertext())
        v = c.find(Q + "v")
        if v is None:
            return None
        if t == "s":
            return self.goi.chuoi_chung[int(v.text)]
        if t in ("str", "e", "b"):
            return v.text
        try:
            x = float(v.text)
            return int(x) if x.is_integer() else x
        except ValueError:
            return v.text

    def kieu(self, ref):
        cot, dong = tach_o(ref)
        c = self._o(cot, dong)
        return None if c is None else c.get("s")

    def dong_cuoi(self):
        return max(self.dong) if self.dong else 0

    def o_trong_dong(self, dong):
        r = self.dong.get(dong)
        return [] if r is None else [c.get("r") for c in r.findall(Q + "c")]

    # ---------- ghi ----------
    def ghi(self, ref, gia_tri=None, kieu=None, giu_kieu=True):
        """gia_tri: None (xoá nội dung) | số | chuỗi | '=công thức' | date."""
        cot, dong = tach_o(ref)
        c = self._o(cot, dong, tao=True)
        s = c.get("s") if giu_kieu else None
        for k in list(c):
            c.remove(k)
        for a in list(c.attrib):
            if a not in ("r",):
                del c.attrib[a]
        if kieu is not None:
            s = kieu
        if s not in (None, "0"):
            c.set("s", s)
        if isinstance(gia_tri, (date, datetime)):
            gia_tri = ngay_excel(gia_tri)
        if gia_tri is None or gia_tri == "":
            pass
        elif isinstance(gia_tri, bool):
            c.set("t", "b")
            etree.SubElement(c, Q + "v").text = "1" if gia_tri else "0"
        elif isinstance(gia_tri, (int, float)):
            etree.SubElement(c, Q + "v").text = repr(gia_tri) if isinstance(gia_tri, float) else str(gia_tri)
        elif isinstance(gia_tri, str) and gia_tri.startswith("=") and len(gia_tri) > 1:
            etree.SubElement(c, Q + "f").text = gia_tri[1:]
        else:
            c.set("t", "inlineStr")
            is_ = etree.SubElement(c, Q + "is")
            t = etree.SubElement(is_, Q + "t")
            t.text = str(gia_tri)
            if t.text != t.text.strip() or "\n" in t.text:
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        self.da_sua = True

    def dat_kieu(self, ref, kieu):
        cot, dong = tach_o(ref)
        c = self._o(cot, dong, tao=True)
        if kieu in (None, "0"):
            c.attrib.pop("s", None)
        else:
            c.set("s", kieu)
        self.da_sua = True

    def thuoc_tinh_dong(self, dong):
        r = self.dong.get(dong)
        return {} if r is None else {k: v for k, v in r.attrib.items() if k in ("ht", "customHeight", "s", "customFormat", "hidden")}

    def dat_thuoc_tinh_dong(self, dong, tt):
        r = self.dong.get(dong)
        if r is None:
            r = etree.Element(Q + "row", r=str(dong))
            self.dong[dong] = r
        for k in ("ht", "customHeight", "s", "customFormat", "hidden", "spans"):
            r.attrib.pop(k, None)
        for k, v in tt.items():
            r.set(k, v)
        self.da_sua = True

    def xoa_vung(self, dong1, dong2, cot1=1, cot2=16384, giu_kieu=False, giu_dong=False):
        """Xoá nội dung (và định dạng nếu giu_kieu=False) trong vùng; gỡ ô gộp giao với vùng."""
        for d in range(dong1, dong2 + 1):
            r = self.dong.get(d)
            if r is None:
                continue
            for c in r.findall(Q + "c"):
                cot = tach_o(c.get("r"))[0]
                if cot1 <= cot <= cot2:
                    if giu_kieu and c.get("s"):
                        s = c.get("s")
                        c.clear()
                        c.set("r", ten_o(cot, d))
                        c.set("s", s)
                    else:
                        r.remove(c)
            if not giu_dong and len(r) == 0 and cot1 == 1 and cot2 == 16384:
                del self.dong[d]
        self.go_gop(dong1, dong2, cot1, cot2)
        self.da_sua = True

    # ---------- ô gộp ----------
    def _mc(self, tao=False):
        mc = self.root.find(Q + "mergeCells")
        if mc is None and tao:
            mc = etree.Element(Q + "mergeCells")
            vi_tri = 0
            for i, k in enumerate(self.root):
                ten = etree.QName(k).localname
                if ten in THU_TU_WS and THU_TU_WS.index(ten) < THU_TU_WS.index("mergeCells"):
                    vi_tri = i + 1
            self.root.insert(vi_tri, mc)
        return mc

    def cac_o_gop(self):
        mc = self._mc()
        if mc is None:
            return []
        kq = []
        for m in mc.findall(Q + "mergeCell"):
            a, b = m.get("ref").split(":")
            (c1, d1), (c2, d2) = tach_o(a), tach_o(b)
            kq.append((c1, d1, c2, d2))
        return kq

    def go_gop(self, dong1, dong2, cot1=1, cot2=16384):
        mc = self._mc()
        if mc is None:
            return
        for m in list(mc.findall(Q + "mergeCell")):
            a, b = m.get("ref").split(":")
            (c1, d1), (c2, d2) = tach_o(a), tach_o(b)
            if not (d2 < dong1 or d1 > dong2 or c2 < cot1 or c1 > cot2):
                mc.remove(m)
        self.da_sua = True

    def gop(self, c1, d1, c2, d2):
        if (c1, d1) == (c2, d2):
            return
        mc = self._mc(tao=True)
        etree.SubElement(mc, Q + "mergeCell", ref=f"{ten_o(c1, d1)}:{ten_o(c2, d2)}")
        self.da_sua = True

    # ---------- công thức chung (shared formula) ----------
    def _mo_cong_thuc_chung(self):
        """Đổi mọi công thức dùng chung thành công thức thường để xoá/sửa ô an toàn."""
        goc = {}
        for r in self.data.findall(Q + "row"):
            for c in r.findall(Q + "c"):
                f = c.find(Q + "f")
                if f is not None and f.get("t") == "shared" and f.text:
                    goc[f.get("si")] = (f.text, c.get("r"))
        if not goc:
            return
        for r in self.data.findall(Q + "row"):
            for c in r.findall(Q + "c"):
                f = c.find(Q + "f")
                if f is None or f.get("t") != "shared":
                    continue
                cong_thuc, o_goc = goc[f.get("si")]
                if c.get("r") != o_goc:
                    try:
                        cong_thuc = Translator("=" + cong_thuc, origin=o_goc).translate_formula(c.get("r"))[1:]
                    except Exception:
                        pass
                for k in ("t", "si", "ref"):
                    f.attrib.pop(k, None)
                f.text = cong_thuc

    # ---------- xuất ----------
    def xml(self):
        for r in list(self.data):
            self.data.remove(r)
        for d in sorted(self.dong):
            r = self.dong[d]
            r.attrib.pop("spans", None)
            cs = sorted(r.findall(Q + "c"), key=lambda c: tach_o(c.get("r"))[0])
            for c in list(r):
                r.remove(c)
            for c in cs:
                r.append(c)
            self.data.append(r)
        mc = self._mc()
        if mc is not None:
            n = len(mc.findall(Q + "mergeCell"))
            if n:
                mc.set("count", str(n))
            else:
                self.root.remove(mc)
        dim = self.root.find(Q + "dimension")
        if dim is not None and self.dong:
            cot_max = 1
            for r in self.dong.values():
                for c in r.findall(Q + "c"):
                    cot_max = max(cot_max, tach_o(c.get("r"))[0])
            dim.set("ref", f"A1:{ten_o(cot_max, max(self.dong))}")
        return etree.tostring(self.root, xml_declaration=True, encoding="UTF-8", standalone=True)


class Goi:
    """Một file .xlsx/.xlsm mở để sửa từng sheet."""

    def __init__(self, duong_dan):
        self.duong_dan = duong_dan
        with zipfile.ZipFile(duong_dan) as z:
            self.phan = {i.filename: z.read(i.filename) for i in z.infolist()}
            self.thu_tu = [i.filename for i in z.infolist()]
        self.chuoi_chung = []
        if "xl/sharedStrings.xml" in self.phan:
            ss = etree.fromstring(self.phan["xl/sharedStrings.xml"])
            for si in ss.findall(Q + "si"):
                self.chuoi_chung.append("".join(t.text or "" for t in si.iter(Q + "t")))
        wb = etree.fromstring(self.phan["xl/workbook.xml"])
        rels = etree.fromstring(self.phan["xl/_rels/workbook.xml.rels"])
        dich = {r.get("Id"): r.get("Target") for r in rels}
        self.sheet_duong_dan = {}
        for s in wb.find(Q + "sheets"):
            t = dich[s.get("{%s}id" % NSR)].lstrip("/")
            self.sheet_duong_dan[s.get("name")] = t if t.startswith("xl/") else "xl/" + t
        self.ten_vung = {}
        dn = wb.find(Q + "definedNames")
        if dn is not None:
            for d in dn:
                if d.get("localSheetId") is None:
                    self.ten_vung[d.get("name")] = d.text
        self._sheet = {}
        self.anh_bi_xoa = 0

    @property
    def ten_sheet(self):
        return list(self.sheet_duong_dan)

    def sheet(self, ten):
        if ten not in self._sheet:
            p = self.sheet_duong_dan[ten]
            self._sheet[ten] = Sheet(self, ten, p, self.phan[p])
        return self._sheet[ten]

    def vung(self, ten):
        """Tên vùng -> (sheet, ô đầu) ví dụ DMBB_MH -> ('Danh muc NT cong viec', 'E5')."""
        t = self.ten_vung.get(ten)
        if not t:
            return None
        m = re.match(r"^'?(.+?)'?!\$?([A-Z]+)\$?(\d+)", t)
        return (m[1].replace("''", "'"), f"{m[2]}{m[3]}") if m else None

    def xoa_anh_trong_vung(self, ten_sheet, dong1, dong2):
        """Xoá hình neo (góc trên-trái) trong các dòng dong1..dong2 của sheet."""
        p = self.sheet_duong_dan[ten_sheet]
        rels_p = p.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if rels_p not in self.phan:
            return
        rels = etree.fromstring(self.phan[rels_p])
        for r in rels:
            if r.get("Type", "").endswith("/drawing"):
                dp = "xl/" + r.get("Target").replace("../", "")
                d = etree.fromstring(self.phan[dp])
                doi = False
                for neo in list(d):
                    tu = neo.find("{%s}from/{%s}row" % (NSXDR, NSXDR))
                    if tu is not None and dong1 - 1 <= int(tu.text) <= dong2 - 1:
                        d.remove(neo)
                        doi = True
                        self.anh_bi_xoa += 1
                if doi:
                    self.phan[dp] = etree.tostring(d, xml_declaration=True, encoding="UTF-8", standalone=True)

    def luu(self, duong_dan):
        for s in self._sheet.values():
            if s.da_sua:
                self.phan[s.duong_dan] = s.xml()
        # bỏ calcChain (Excel tự lập lại) và buộc tính lại toàn bộ khi mở
        if "xl/calcChain.xml" in self.phan:
            del self.phan["xl/calcChain.xml"]
            rels = etree.fromstring(self.phan["xl/_rels/workbook.xml.rels"])
            for r in list(rels):
                if r.get("Type", "").endswith("/calcChain"):
                    rels.remove(r)
            self.phan["xl/_rels/workbook.xml.rels"] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
            ct = etree.fromstring(self.phan["[Content_Types].xml"])
            for o in list(ct):
                if o.get("PartName") == "/xl/calcChain.xml":
                    ct.remove(o)
            self.phan["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)
        wb = etree.fromstring(self.phan["xl/workbook.xml"])
        cp = wb.find(Q + "calcPr")
        if cp is None:
            cp = etree.SubElement(wb, Q + "calcPr")
        cp.set("fullCalcOnLoad", "1")
        self.phan["xl/workbook.xml"] = etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(duong_dan, "w", zipfile.ZIP_DEFLATED) as z:
            for ten in self.thu_tu:
                if ten in self.phan:
                    z.writestr(ten, self.phan[ten])


def sao_cong_thuc(cong_thuc, tu_o, den_o):
    return Translator(cong_thuc, origin=tu_o).translate_formula(den_o)


__all__ = ["Goi", "Sheet", "tach_o", "ten_o", "col_chu", "col_so", "ngay_excel", "sao_cong_thuc", "copy"]
