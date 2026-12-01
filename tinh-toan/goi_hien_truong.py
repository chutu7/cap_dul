"""Tạo "gói dữ liệu hiện trường" (JSON) từ kết quả tính ở văn phòng.

Gói này nạp vào web ngoài hiện trường (thư mục hien-truong): chọn bó, nhập số đo, so với lý thuyết.
Gói chỉ chứa số liệu cần cho hiện trường (không chứa tọa độ cáp): thông tin bó, độ giãn dài lý thuyết từng
cấp lực, chỉ số đồng hồ (MPa), trạng thái kiểm tra và gợi ý trình tự căng.

Dùng:
    python goi_hien_truong.py nhap_lieu.xlsx goi.json                      # thông tin kích để trống
    python goi_hien_truong.py nhap_lieu.xlsx goi.json --input ket_qua.xlsx # lấy sheet Input của file kết quả
Tùy chọn: --mm (tọa độ nhập mm), --tim (chia 2 đầu tại tim chiều dài thay vì điểm cân bằng lực).
"""

import datetime
import json
import math
import sys

import numpy as np

from kiem_tra import goi_y_hien_truong
from xuat_excel import _cau_hinh, _kich_cua_bo, doc_nhap_lieu, tinh_tat_ca

PHIEN_BAN = 1


def _py(x):
    """Đổi về kiểu Python thuần để ghi JSON (không NaN, không kiểu numpy)."""
    if isinstance(x, dict):
        return {k: _py(v) for k, v in x.items()}
    if isinstance(x, (list, tuple)):
        return [_py(v) for v in x]
    if isinstance(x, np.generic):
        x = x.item()
    if isinstance(x, float) and not math.isfinite(x):
        return None
    return x


def tao_goi(ds: list[dict], don_vi: str = "m", cau_hinh: dict | None = None, chia_hai_dau: str = "can_bang",
            ten_du_an: str = "", hang_muc: str = "") -> dict:
    """ds: danh sách bó như doc_nhap_lieu trả về. cau_hinh: như tham số của xuat_excel (kích, cấp lực, dung sai)."""
    ket_qua = tinh_tat_ca(ds, don_vi, None, chia_hai_dau)
    ch = _cau_hinh(ds, cau_hinh)
    f0 = ch["cap_luc"][0]
    bo_list = []
    for b, r in zip(ds, ket_qua):
        kq = r["kq"]
        kich, ma = _kich_cua_bo(ch, b)
        co_a, co_b = b["dau_cang"] in ("A", "AB"), b["dau_cang"] in ("B", "AB")
        cac_cap = []
        for kk, fac in enumerate(ch["cap_luc"]):
            mpa = kich["mpa"][kk] if kich else None
            cac_cap.append(dict(
                cap=fac, luc_kn=fac * b["P1"], mpa=mpa, dl=r["tong"] * (fac - f0),
                dl_a=r["tong_A"] * (fac - f0) if co_a else None,
                dl_b=r["tong_B"] * (fac - f0) if co_b else None))
        gy = goi_y_hien_truong(b, don_vi, f0, ch["cap_luc"])
        trinh_tu = None
        if gy:
            trinh_tu = dict(khuyen_nghi=gy["khuyen_nghi"], dong_thoi=gy["dong_thoi"], a_truoc=gy["a_truoc"],
                            b_truoc=gy["b_truoc"], dan_truoc=gy["dan_truoc"], cap_chon=gy["cap_chon"],
                            ket_qua_cap_chon=gy["ket_qua_cap_chon"], diem_can_bang=gy["diem_can_bang"],
                            x_can_bang_m=gy["x_can_bang_m"], nhay_dan=gy["nhay_dan"])
        bo_list.append(dict(
            ten=b["ten"], loai_cap=b.get("loai", ""), dau_cang=b["dau_cang"], so_kich=r["so_kich"],
            Ap=b["Ap"], Ep=b["Ep"], P1=b["P1"], m=b["m"], k=b["k"], Lk=b["Lk"], tut_nem=b["tut_nem"],
            chieu_dai_m=kq.chieu_dai / 1000.0, dl_bo_cap=kq.dL_tong, d_kich_1=r["d_kich_1"],
            tong=r["tong"], tong_a=r["tong_A"] if co_a else None, tong_b=r["tong_B"] if co_b else None,
            ma_kich=ma, loai_kich=kich["loai"] if kich else "", dong_ho=kich["dong_ho"] if kich else "",
            trang_thai=r["trang_thai"],
            canh_bao=[dict(muc=p["muc"], ma=p["ma"], noi_dung=p["noi_dung"]) for p in r["kiem_tra"]],
            trinh_tu=trinh_tu, cac_cap=cac_cap))
    return _py(dict(
        phien_ban=PHIEN_BAN, ten_du_an=ten_du_an or ch["cong_trinh"], hang_muc=hang_muc or ch["hang_muc"],
        ngay_tao=datetime.date.today().isoformat(), dung_sai_pct=ch["dung_sai"], cap_luc=ch["cap_luc"],
        cap_dau=f0, chia_hai_dau=chia_hai_dau, bo=bo_list))


def ghi_goi(goi: dict, duong_dan: str) -> None:
    with open(duong_dan, "w", encoding="utf-8") as f:
        json.dump(goi, f, ensure_ascii=False, indent=1)


def doc_cau_hinh_tu_excel(duong_dan: str) -> dict:
    """Đọc sheet Input của file kết quả (cong trinh, thông số, kích, cấp lực, chỉ số đồng hồ) thành cau_hinh."""
    import openpyxl

    ws = openpyxl.load_workbook(duong_dan, data_only=True)["Input"]
    val = lambda o: ws[o].value
    so = lambda o, mac_dinh: float(val(o)) if isinstance(val(o), (int, float)) else mac_dinh
    cap_luc = []
    for r in range(23, 60):
        v = ws.cell(r, 2).value
        if not isinstance(v, (int, float)):
            break
        cap_luc.append(float(v))
    kich = []
    for j in range(3):
        mpa = []
        for kk in range(len(cap_luc)):
            v = ws.cell(23 + kk, 4 + j).value
            mpa.append(float(v) if isinstance(v, (int, float)) else None)
        kich.append(dict(ma=str(val(f"C{16 + j}") or ""), loai=str(val(f"D{16 + j}") or ""),
                         dong_ho=str(val(f"E{16 + j}") or ""), mpa=mpa))
    return dict(cong_trinh=str(val("E3") or ""), hang_muc=str(val("E4") or ""), dung_sai=so("E12", 5.0),
                cap_luc=cap_luc or [0.2, 0.4, 0.6, 0.8, 1.0, 1.05], kich=kich)


def main(argv: list[str]) -> None:
    if len(argv) < 2:
        print(__doc__)
        return
    don_vi = "mm" if "--mm" in argv else "m"
    chia = "tim" if "--tim" in argv else "can_bang"
    cau_hinh = doc_cau_hinh_tu_excel(argv[argv.index("--input") + 1]) if "--input" in argv else None
    goi = tao_goi(doc_nhap_lieu(argv[0]), don_vi, cau_hinh, chia)
    ghi_goi(goi, argv[1])
    print(f"Đã tạo gói hiện trường: {argv[1]} ({len(goi['bo'])} bó)")


if __name__ == "__main__":
    main(sys.argv[1:])
