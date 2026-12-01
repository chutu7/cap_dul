"""Kiểm thử gói dữ liệu hiện trường (JSON) bằng số liệu giả lập."""

import json
import os
import tempfile

import pytest

from goi_hien_truong import doc_cau_hinh_tu_excel, tao_goi
from tao_du_lieu_mau import CAU_HINH, du_lieu_mau
from xuat_excel import tinh_tat_ca, xuat_excel


def test_goi_co_du_bo_va_ghi_duoc_json_chuan():
    ds = du_lieu_mau()
    goi = tao_goi(ds, "m", CAU_HINH)
    assert goi["phien_ban"] == 1 and len(goi["bo"]) == len(ds)
    json.dumps(goi, ensure_ascii=False, allow_nan=False)           # không có NaN / Infinity
    assert [b["ten"] for b in goi["bo"]] == ["T1", "T2", "T3", "T4"]


def test_do_gian_dai_tung_cap_theo_cong_thuc_bang_cang_keo():
    ds = du_lieu_mau()
    goi = tao_goi(ds, "m", CAU_HINH)
    ket_qua = tinh_tat_ca(ds, "m")
    f0 = goi["cap_dau"]
    for b, r in zip(goi["bo"], ket_qua):
        assert b["tong"] == pytest.approx(r["tong"])
        for c in b["cac_cap"]:
            assert c["dl"] == pytest.approx(r["tong"] * (c["cap"] - f0))
            assert c["luc_kn"] == pytest.approx(c["cap"] * b["P1"])
        assert b["cac_cap"][0]["dl"] == pytest.approx(0.0)            # cấp đầu là số dây


def test_bo_2_dau_co_so_tung_kich_va_trinh_tu():
    goi = tao_goi(du_lieu_mau(), "m", CAU_HINH)
    t1, t3, t4 = goi["bo"][0], goi["bo"][2], goi["bo"][3]
    assert t1["dau_cang"] == "A" and t1["tong_b"] is None and t1["trinh_tu"] is None
    for b in (t3, t4):
        assert b["dau_cang"] == "AB" and b["so_kich"] == 2
        assert b["tong_a"] + b["tong_b"] == pytest.approx(b["tong"])
        for c in b["cac_cap"]:
            assert c["dl_a"] + c["dl_b"] == pytest.approx(c["dl"])
    assert t3["trinh_tu"]["dan_truoc"] == "A"                        # bó mẫu T3 uốn gắt ở đầu A
    assert t4["trinh_tu"]["dan_truoc"] is None                       # bó đối xứng: căng đồng thời


def test_chi_so_dong_ho_theo_ma_kich():
    goi = tao_goi(du_lieu_mau(), "m", CAU_HINH)
    for b in goi["bo"]:
        assert b["ma_kich"] == "KICH-A"
        assert [c["mpa"] for c in b["cac_cap"]] == CAU_HINH["kich"][0]["mpa"]


def test_doc_lai_cau_hinh_tu_sheet_input():
    ds = du_lieu_mau()
    with tempfile.TemporaryDirectory() as tmp:
        ra = os.path.join(tmp, "ket_qua.xlsx")
        xuat_excel(ds, ra, cau_hinh=CAU_HINH)
        ch = doc_cau_hinh_tu_excel(ra)
    assert ch["cap_luc"] == pytest.approx([0.2, 0.4, 0.6, 0.8, 1.0, 1.05])
    assert ch["kich"][0]["ma"] == "KICH-A" and ch["kich"][0]["dong_ho"] == "DH-MAU-01"
    assert ch["kich"][0]["mpa"] == pytest.approx(CAU_HINH["kich"][0]["mpa"])
    assert ch["kich"][1]["ma"] == "" and ch["dung_sai"] == pytest.approx(5.0)
