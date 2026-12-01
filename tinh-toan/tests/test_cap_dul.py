"""Kiểm thử phần lõi tính toán và xuất Excel bằng số liệu giả lập. Chạy: python -m pytest -q"""

import math
import os

import numpy as np
import pytest

from gian_dai_cap import tinh_gian_dai


def test_cap_thang_1_dau_khop_cong_thuc_dong():
    # Cáp thẳng, không góc: P(x) = P1·e^(-k·x) -> ΔL có nghiệm đóng
    Ap, Ep, P1, k = 1806.0, 199333.33, 2430.0, 0.00066
    x = np.arange(0, 50001, 500.0)
    toa_do = np.c_[x, np.zeros_like(x), np.zeros_like(x)]
    kq = tinh_gian_dai(toa_do, Ap, Ep, P1, m=0.2, k=k, dau_cang="A", don_vi="mm")
    L = 50000.0
    dung = P1 * (1 - math.exp(-k / 1000 * L)) / (k / 1000) / (Ap * Ep) * 1000
    assert kq.dL_tong == pytest.approx(dung, rel=1e-5)


def test_dau_A_va_dau_B_doi_xung():
    rng = np.random.default_rng(1)
    x = np.arange(0, 20001, 1000.0)
    y = np.cumsum(rng.normal(0, 30, len(x)))
    toa_do = np.c_[x, y, np.zeros_like(x)]
    dao = np.c_[-x[::-1], y[::-1], np.zeros_like(x)]
    tham_so = dict(Ap=1806, Ep=199333.33, P1=2430, m=0.2, k=0.00066, don_vi="mm",
                   he_so_goc_nut=0.5)      # 0,5 = đối xứng; mặc định A và B dùng 0 / 1 như bảng gốc
    a_tren_dao = tinh_gian_dai(dao, dau_cang="A", **tham_so).dL_tong
    b_tren_goc = tinh_gian_dai(toa_do, dau_cang="B", **tham_so).dL_tong
    assert a_tren_dao == pytest.approx(b_tren_goc, rel=1e-9)


def test_2_dau_doi_xung_hai_kich_bang_nhau():
    x = np.arange(0, 40001, 1000.0)
    y = 200 * np.sin(np.pi * x / 40000)          # võng đối xứng qua tim
    toa_do = np.c_[x, y, np.zeros_like(x)]
    kq = tinh_gian_dai(toa_do, Ap=1806, Ep=199333.33, P1=2430, m=0.2,
                       k=0.00066, dau_cang="AB", don_vi="mm", he_so_goc_nut=0.5)
    # tim rơi đúng vào nút giữa -> hai kích bằng nhau
    assert kq.dL_A == pytest.approx(kq.dL_B, rel=1e-6)
    assert kq.dL_tong == pytest.approx(kq.dL_A + kq.dL_B)


def test_xuat_excel_vong_tron_mau():
    import tempfile

    import openpyxl

    from xuat_excel import doc_nhap_lieu, tao_template, xuat_excel

    with tempfile.TemporaryDirectory() as tmp:
        vao, ra = os.path.join(tmp, "vao.xlsx"), os.path.join(tmp, "ra.xlsx")
        tao_template(vao)                           # 2 bó ví dụ: VD-1 (A), VD-2 (AB)
        ds = doc_nhap_lieu(vao)
        kqs = xuat_excel(ds, ra)
        wb = openpyxl.load_workbook(ra, data_only=True)
        assert wb.sheetnames == ["Input", "Cơ sở tính toán", "Giải thích công thức", "TongHop", "Kiểm tra", "Bảng tính căng kéo",
                                 "Bảng tính căng kéo thực tế", "VD-1", "VD-2"]
        for i, r in enumerate(kqs):
            hang = 4 + i
            assert wb["TongHop"][f"K{hang}"].value == pytest.approx(r["tong"])
            assert wb[r["sheet"]]["R10"].value == pytest.approx(r["kq"].dL_tong)
        assert kqs[1]["so_kich"] == 2
        assert kqs[1]["kq"].dL_A == pytest.approx(kqs[1]["kq"].dL_B, rel=0.05)


def test_doan_ngoai_be_tong_luc_tai_mat_be_tong_nho_hon_P1():
    import math

    x = np.arange(0, 20.001, 0.5)
    toa_do = np.c_[x, np.zeros_like(x), np.zeros_like(x)]      # mét
    th = dict(Ap=1806, Ep=199333.33, P1=2430, m=0.2, k=0.00066)
    ngoai = 0.478
    kq = tinh_gian_dai(toa_do, dau_cang="B", ngoai_B=ngoai, **th)
    assert kq.bang.P.iloc[-1] == pytest.approx(2430 * math.exp(-0.00066 * ngoai), rel=1e-12)
    goc = tinh_gian_dai(toa_do, dau_cang="B", **th)
    assert goc.bang.P.iloc[-1] == pytest.approx(2430, rel=1e-12)
    assert kq.dL_tong < goc.dL_tong


def test_bang_mau_trong_anh_15_diem_dau_khop_tung_cot():
    """15 điểm đầu của bảng mẫu (căng từ điểm đầu, tọa độ mm): PFi, Pitb, Δi giống ảnh."""
    import pandas as pd

    x = [0, 890, 1890, 2890, 3890, 4890, 5890, 6890, 7890, 8890, 9890, 10890, 11890, 12890, 13890]
    y = [778, 631, 508, 385, 263, 144, 110] + [110] * 8
    td = pd.DataFrame({"X": x, "Y": y, "Z": [1050] * 15})
    kq = tinh_gian_dai(td, Ap=2678.18571428571, Ep=199476.19047619, P1=3661, m=0.25,
                       k=0.00066, dau_cang="A", don_vi="mm")
    t = kq.bang
    pf = [3661.00, 3658.82, 3618.83, 3616.42, 3613.13, 3608.06, 3530.34, 3498.16]
    pitb = [None, 3659.91, 3638.82, 3617.62, 3614.77, 3610.59, 3569.20, 3514.25]
    di = [0.0, 6.18, 6.86, 6.82, 6.82, 6.81, 6.68, 6.58]
    for i in range(8):
        assert t.P.iloc[i] == pytest.approx(pf[i], abs=0.006)
        assert t.dL_doan.iloc[i] == pytest.approx(di[i], abs=0.006)
        if pitb[i] is not None:
            assert t.P_tb.iloc[i] == pytest.approx(pitb[i], abs=0.006)


def test_cot_excel_khop_loi_python():
    import tempfile

    import openpyxl

    from xuat_excel import doc_nhap_lieu, tao_template, xuat_excel

    with tempfile.TemporaryDirectory() as tmp:
        vao = os.path.join(tmp, "vao.xlsx")
        tao_template(vao)
        ds = doc_nhap_lieu(vao)
        for dv in ("mm", "m"):
            ra = os.path.join(tmp, f"ra_{dv}.xlsx")
            kqs = xuat_excel(ds, ra, don_vi_bang=dv)
            wb = openpyxl.load_workbook(ra, data_only=True)
            for r in kqs:
                ws, t = wb[r["sheet"]], r["kq"].bang
                for i in range(len(t)):
                    assert ws.cell(16 + i, 16).value == pytest.approx(t.P.iloc[i], rel=1e-9)   # cột PFi
                    assert ws.cell(16 + i, 18).value == pytest.approx(t.dL_doan.iloc[i], abs=1e-9)  # cột Δi
                assert ws.cell(14, 1).value == "Điểm\nđo" or ws["A15"].value == "Điểm\nđo"


def test_bang_cang_keo_ly_thuyet_va_input():
    import tempfile

    import openpyxl

    from xuat_excel import doc_nhap_lieu, tao_template, xuat_excel

    ch = dict(dung_sai=5.0, kich=[dict(ma="K1", loai="JACK-500", dong_ho="DH001",
                                       mpa=[7.7, 15, 22.5, 29.8, 37.1, 38.9])])
    with tempfile.TemporaryDirectory() as tmp:
        vao, ra = os.path.join(tmp, "vao.xlsx"), os.path.join(tmp, "ra.xlsx")
        tao_template(vao)
        ds = doc_nhap_lieu(vao)
        kqs = xuat_excel(ds, ra, cau_hinh=ch)
        wb = openpyxl.load_workbook(ra, data_only=True)
        ck, ckt, inp = wb["Bảng tính căng kéo"], wb["Bảng tính căng kéo thực tế"], wb["Input"]
        assert inp["E7"].value == pytest.approx(1806.0)            # Ap chung (các bó mẫu giống nhau)
        assert inp["C16"].value == "K1" and inp["D23"].value == pytest.approx(7.7)
        for i, r in enumerate(kqs):
            s0 = 10 + 10 * i                                       # hàng đầu các cấp lực của bó i
            tong = r["tong"]
            assert ck[f"E{s0}"].value == pytest.approx(0.0)        # cấp đầu = số dây
            assert ck[f"E{s0 + 4}"].value == pytest.approx(tong * 0.8)    # 1,0Pk: tổng ΔL × (1,0 - 0,2)
            assert ck[f"E{s0 + 5}"].value == pytest.approx(tong * 0.85)   # 1,05Pk
            assert ck[f"F{s0 + 4}"].value == pytest.approx(tong * 0.8 * 1.05)
            assert ck[f"G{s0 + 4}"].value == pytest.approx(tong * 0.8 * 0.95)
            assert ck[f"D{s0 + 4}"].value == pytest.approx(37.1)
            assert ckt[f"C{7 + i}"].value == pytest.approx(tong * 0.8)    # tổng hợp thực tế: ΔL lý thuyết tại 1,0Pk


def test_excel_co_bieu_do_va_sheet_kiem_tra():
    import tempfile
    import zipfile

    import openpyxl

    from xuat_excel import doc_nhap_lieu, tao_template, xuat_excel

    with tempfile.TemporaryDirectory() as tmp:
        vao, ra = os.path.join(tmp, "vao.xlsx"), os.path.join(tmp, "ra.xlsx")
        tao_template(vao)
        ds = doc_nhap_lieu(vao)
        kqs = xuat_excel(ds, ra)
        with zipfile.ZipFile(ra) as z:
            so_bieu_do = len([n for n in z.namelist() if n.startswith("xl/charts/chart")])
        assert so_bieu_do == 2 * len(ds)                   # mỗi bó 2 biểu đồ: PFi và Δi theo X
        wb = openpyxl.load_workbook(ra, data_only=True)
        assert wb["Kiểm tra"]["A1"].value.startswith("KIỂM TRA")
        for i, r in enumerate(kqs):
            assert wb["TongHop"][f"O{4 + i}"].value == r["trang_thai"]
            assert wb["Kiểm tra"][f"C{7 + i}"].value == r["trang_thai"]


def test_sheet_kiem_tra_co_ghi_chu_hien_truong():
    import tempfile

    import openpyxl

    from xuat_excel import doc_nhap_lieu, tao_template, xuat_excel

    with tempfile.TemporaryDirectory() as tmp:
        vao, ra = os.path.join(tmp, "vao.xlsx"), os.path.join(tmp, "ra.xlsx")
        tao_template(vao)
        xuat_excel(doc_nhap_lieu(vao), ra)
        ws = openpyxl.load_workbook(ra, data_only=True)["Kiểm tra"]
        cot_a = [ws.cell(r, 1).value for r in range(1, ws.max_row + 1)]
        assert any(isinstance(v, str) and v.startswith("GHI CHÚ THỰC HIỆN NGOÀI HIỆN TRƯỜNG") for v in cot_a)
        assert any(isinstance(v, str) and v.startswith("6. Số trong bảng chỉ gồm phần bó cáp") for v in cot_a)
        so = [c for c in (ws.cell(r, 2).value for r in range(1, ws.max_row + 1)) if c == "VD-2"]
        assert so                                                       # bó căng 2 đầu có dòng khuyến nghị


def test_tong_tung_kich_gom_cap_trong_kich_va_tut_nem():
    import tempfile

    import openpyxl

    from xuat_excel import doc_nhap_lieu, tao_template, xuat_excel

    with tempfile.TemporaryDirectory() as tmp:
        vao, ra = os.path.join(tmp, "vao.xlsx"), os.path.join(tmp, "ra.xlsx")
        tao_template(vao)
        ds = doc_nhap_lieu(vao)
        for b in ds:
            b["tut_nem"] = 4.0
        kqs = xuat_excel(ds, ra)
        wb = openpyxl.load_workbook(ra, data_only=True)
        for b, r in zip(ds, kqs):
            ws = wb[r["sheet"]]
            d1 = b["P1"] * b["Lk"] / (b["Ap"] * b["Ep"]) * 1000.0
            if b["dau_cang"] == "AB":
                assert ws["P13"].value == pytest.approx(r["kq"].dL_A + d1 + 4.0)    # kích A: bó cáp + cáp trong kích + tụt nêm
                assert ws["Q13"].value == pytest.approx(r["kq"].dL_B + d1 + 4.0)
                assert ws["R12"].value == pytest.approx(8.0)                          # tụt nêm mỗi kích một lần
            else:
                assert ws["R12"].value == pytest.approx(4.0)
            assert ws["R13"].value == pytest.approx(ws["P13"].value + ws["Q13"].value)
            assert ws["R13"].value == pytest.approx(r["tong"])                          # tổng khớp tổng hai kích
            assert r["tong"] == pytest.approx(r["tong_A"] + r["tong_B"])
