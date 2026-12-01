"""Sinh dữ liệu MẪU GIẢ LẬP (không phải số liệu dự án thật) để thử chương trình và web hiện trường.

    python tao_du_lieu_mau.py du-lieu-mau          # tạo nhap_lieu_mau.xlsx, ket_qua_mau.xlsx, goi-mau.json
"""

import os
import sys

import numpy as np
import pandas as pd

from goi_hien_truong import ghi_goi, tao_goi
from xuat_excel import doc_nhap_lieu, tao_template, xuat_excel

CAU_HINH = dict(
    cong_trinh="Công trình mẫu (số liệu giả lập)", hang_muc="Dầm hộp mẫu", dung_sai=5.0,
    kich=[dict(ma="KICH-A", loai="Kích mẫu 500T", dong_ho="DH-MAU-01", mpa=[7.4, 14.6, 21.8, 29.0, 36.2, 38.0])])


def _bo(ten, dau, x, y, z, loai="19T15.2", Ap=2660.0, Ep=195000.0, P1=3500.0, m=0.2, k=0.00066, Lk=900.0, tut=6.0):
    return dict(ten=ten, loai=loai, Ap=Ap, Ep=Ep, P1=P1, m=m, k=k, dau_cang=dau, Lk=Lk, tut_nem=tut,
                ngoai_A=0.0, ngoai_B=0.0, toa_do=pd.DataFrame({"X": x, "Y": y, "Z": z}))


def du_lieu_mau() -> list[dict]:
    x30 = np.arange(0.0, 30.01, 1.0)
    t1 = _bo("T1", "A", x30, 0.0 * x30, 0.35 + 0.4 * np.sin(np.pi * x30 / 30.0) ** 2)
    x36 = np.arange(0.0, 36.01, 1.0)
    z2 = 0.3 + 0.5 * np.exp(-((x36 - 8.0) / 4.0) ** 2) + 0.3 * np.exp(-((x36 - 30.0) / 3.0) ** 2)
    t2 = _bo("T2", "B", x36, 0.1 * np.sin(x36 / 10.0), z2)
    x40 = np.arange(0.0, 40.01, 1.0)
    # bó căng 2 đầu không đối xứng: uốn gắt ở nửa đầu A, thoải ở nửa đầu B
    z3 = 0.25 + 1.2 / (1.0 + np.exp(-(x40 - 12.0) / 1.8)) - 0.9 / (1.0 + np.exp(-(x40 - 34.0) / 4.0))
    t3 = _bo("T3", "AB", x40, 0.0 * x40, z3, loai="22T15.2", Ap=3080.0, P1=4000.0)
    z4 = 0.3 + 0.9 * np.sin(np.pi * x40 / 40.0) ** 2
    t4 = _bo("T4", "AB", x40, 0.0 * x40, z4, loai="22T15.2", Ap=3080.0, P1=4000.0)
    return [t1, t2, t3, t4]


def main(thu_muc: str) -> None:
    os.makedirs(thu_muc, exist_ok=True)
    ds = du_lieu_mau()
    nhap = os.path.join(thu_muc, "nhap_lieu_mau.xlsx")
    tao_template(nhap, ds)
    ds2 = doc_nhap_lieu(nhap)
    xuat_excel(ds2, os.path.join(thu_muc, "ket_qua_mau.xlsx"), cau_hinh=CAU_HINH)
    goi = tao_goi(ds2, "m", CAU_HINH)
    ghi_goi(goi, os.path.join(thu_muc, "goi-mau.json"))
    for b in goi["bo"]:
        print(f'{b["ten"]:<4} {b["dau_cang"]:<2} tổng ΔL = {b["tong"]:.2f} mm | kiểm tra: {b["trang_thai"]}')


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "du-lieu-mau")
