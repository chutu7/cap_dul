"""Giao diện Streamlit: tính độ giãn dài cáp dự ứng lực.

Chạy:  streamlit run app.py
Cần:   pip install streamlit pandas numpy openpyxl xlsxwriter
"""

import io
import json

import numpy as np
import pandas as pd
import streamlit as st

from kiem_tra import CANH_BAO, LOI, OK, dong_trinh_tu, goi_y_hien_truong
from goi_hien_truong import tao_goi
from xuat_excel import doc_nhap_lieu, tao_template, tinh_tat_ca, xuat_excel

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Độ giãn dài cáp DƯL", layout="wide")
st.title("Tính độ giãn dài cáp dự ứng lực")

with st.sidebar:
    st.header("Cài đặt")
    don_vi = st.radio("Đơn vị tọa độ nhập vào", ["m", "mm"], index=0, horizontal=True)
    don_vi_bang = st.radio("Đơn vị hiển thị trong bảng Excel kết quả", ["mm", "m"], index=0, horizontal=True,
                           help="mm giống bảng mẫu (Xi, Yi, Zi, ΔLi theo mm).")
    chia_chon = st.radio("Cách chia bó căng 2 đầu", ["Điểm cân bằng lực", "Tim chiều dài (như bảng cũ)"], index=0,
                         help="Bó không đối xứng qua tim thì lực từ hai đầu chỉ bằng nhau tại điểm cân bằng. "
                              "Chia tại tim chiều dài làm lực nhảy và ΔL từng kích sai lệch.")
    chia = "can_bang" if chia_chon.startswith("Điểm") else "tim"
    CAP_LUC = [0.2, 0.4, 0.6, 0.8, 1.0, 1.05]
    with st.expander("Công trình, kích và đồng hồ (cho bảng căng kéo và gói hiện trường)"):
        cong_trinh = st.text_input("Tên công trình")
        hang_muc = st.text_input("Hạng mục")
        dung_sai = st.number_input("Dung sai ΔL so với lý thuyết (± %)", value=5.0, min_value=0.0, format="%.1f")
        st.caption("Mỗi dòng là một kích; nhập chỉ số đồng hồ (MPa) ứng với từng cấp lực (× P1). Tối đa 3 kích.")
        kich_df = st.data_editor(
            pd.DataFrame({"Mã kích": [""], "Loại kích": [""], "Mã số đồng hồ": [""],
                          **{f"{c:g}Pk": [None] for c in CAP_LUC}}),
            num_rows="dynamic", key="bang_kich")
    cau_hinh = dict(cong_trinh=cong_trinh, hang_muc=hang_muc, dung_sai=dung_sai, cap_luc=CAP_LUC, kich=[])
    for _, dong in kich_df.head(3).iterrows():
        mpa = [None if pd.isna(dong[f"{c:g}Pk"]) else float(dong[f"{c:g}Pk"]) for c in CAP_LUC]
        cau_hinh["kich"].append(dict(ma=str(dong["Mã kích"] or ""), loai=str(dong["Loại kích"] or ""),
                                     dong_ho=str(dong["Mã số đồng hồ"] or ""), mpa=mpa))
    mau = io.BytesIO()
    tao_template(mau)
    st.download_button("Tải file nhập liệu mẫu (.xlsx)", mau.getvalue(),
                       "mau_nhap_lieu.xlsx", mime=MIME_XLSX)
    st.caption("X là trục dọc bó, phải tăng dần. Góc đổi hướng tính trong mặt phẳng XY và XZ. "
               "Dau_cang: A = căng từ điểm đầu, B = căng từ điểm cuối, AB = căng 2 đầu cùng lúc "
               "(chia bó tại tim chiều dài).")


def bang_hien_thi(kq) -> pd.DataFrame:
    t = kq.bang
    return pd.DataFrame({
        "Điểm": t.Diem, "X (m)": t.X / 1000, "Y (m)": t.Y / 1000, "Z (m)": t.Z / 1000,
        "Lᵢ (m)": t.L_doan / 1000, "αᵢ (rad)": t.Goc_nut, "Σ chiều dài (m)": t.S / 1000,
        "Số mũ": t.So_mu, "Kích": t.Kich, "Pᵢ (kN)": t.P, "ΔLᵢ (mm)": t.dL_doan})


def hien_ket_qua(r: dict, b: dict) -> None:
    """Hiện số liệu, biểu đồ lực dọc bó và bảng chi tiết của một bó."""
    kq = r["kq"]
    c = st.columns(6)
    c[0].metric("ΔL kích A (mm)", f"{kq.dL_A:.3f}")
    c[1].metric("ΔL kích B (mm)", f"{kq.dL_B:.3f}")
    c[2].metric("ΔL bó cáp (mm)", f"{kq.dL_tong:.3f}")
    c[3].metric("Cáp trong kích (mm)", f"{r['d_kich']:.3f}")
    c[4].metric("Tụt nêm (mm)", f"{b['tut_nem']:.3f}")
    c[5].metric("TỔNG ΔL (mm)", f"{r['tong']:.3f}")
    st.caption(f"Chiều dài bó {kq.chieu_dai / 1000:.3f} m, ΔL/L = {kq.bien_dang:.3f}%"
               + (f", điểm chuyển giữa hai nửa: điểm {kq.diem_chuyen + 1}"
                  if kq.diem_chuyen is not None else ""))
    if r["so_kich"] == 2:
        st.subheader("Độ giãn dài theo từng kích (dùng cho thi công)")
        d1, tn = r["d_kich_1"], b["tut_nem"]
        st.dataframe(pd.DataFrame({
            "Hạng mục": ["ΔL bó cáp trong dầm (mm)", "Cáp trong kích (mm)", "Tụt nêm (mm)", "TỔNG ĐỘ GIÃN DÀI KHI CĂNG (mm)"],
            "Kích A": [kq.dL_A, d1, tn, r["tong_A"]], "Kích B": [kq.dL_B, d1, tn, r["tong_B"]],
            "Tổng": [kq.dL_tong, 2 * d1, 2 * tn, r["tong"]]}), hide_index=True)
    ph = r["kiem_tra"]
    if r["trang_thai"] == LOI:
        st.error(f"Kiểm tra: {sum(p['muc'] == LOI for p in ph)} lỗi, {sum(p['muc'] == CANH_BAO for p in ph)} cảnh báo. Kiểm tra lại số liệu đầu vào và phương pháp trước khi dùng kết quả.")
    elif r["trang_thai"] == CANH_BAO:
        st.warning(f"Kiểm tra: {len(ph)} cảnh báo. Xem lại số liệu đầu vào.")
    else:
        st.success("Kiểm tra: không phát hiện bất thường (chỉ phát hiện số liệu phi lý hoặc kết quả mâu thuẫn, không thay cho tính độc lập).")
    if ph:
        with st.expander("Chi tiết cảnh báo và lỗi", expanded=r["trang_thai"] == LOI):
            for p in ph:
                (st.error if p["muc"] == LOI else st.warning)(f"{p['ma']}: {p['noi_dung']}")
    if r["so_kich"] == 2:
        gy = goi_y_hien_truong(b, don_vi)
        with st.expander("Gợi ý trình tự căng ngoài hiện trường (bó căng 2 đầu)"):
            st.write(gy["khuyen_nghi"])
            st.dataframe(pd.DataFrame(dong_trinh_tu(gy), columns=["Trình tự", "ΔL kích A (mm)", "ΔL kích B (mm)"]), hide_index=True)
            st.caption("Phần bó cáp, tính từ cấp lực đầu tới 1,0Pk (chưa cộng cáp trong kích và tụt nêm). Tổng hai kích không đổi theo trình tự, độ giãn dài từng kích thì đổi.")
    P = kq.bang.P
    st.caption(f"Lực tại điểm 1 = {P.iloc[0]:.1f} kN, tại điểm cuối = {P.iloc[-1]:.1f} kN "
               f"(P1 tại kích = {b['P1']:.1f} kN)")
    t = bang_hien_thi(kq)
    st.subheader("Lực căng theo trục X")
    st.line_chart(t.set_index("X (m)")["Pᵢ (kN)"])
    st.subheader("Bố trí cáp theo trục Y, Z dọc trục X (chỗ cáp cong thì lực đổi nhiều)")
    st.line_chart(t.set_index("X (m)")[["Y (m)", "Z (m)"]])
    st.subheader("Bảng chi tiết")
    st.dataframe(t, hide_index=True)


def bang_tong_hop(ds: list[dict], kqs: list[dict]) -> pd.DataFrame:
    return pd.DataFrame([{
        "Bó": r["ten"], "Loại cáp": b["loai"], "Đầu căng": b["dau_cang"],
        "Số điểm": len(b["toa_do"]), "Chiều dài (m)": r["kq"].chieu_dai / 1000,
        "ΔL kích A (mm)": r["kq"].dL_A, "ΔL kích B (mm)": r["kq"].dL_B,
        "ΔL bó cáp (mm)": r["kq"].dL_tong, "Cáp trong kích (mm)": r["d_kich"],
        "Tụt nêm (mm)": b["tut_nem"], "TỔNG ΔL (mm)": r["tong"],
        "ΔL/L (%)": r["kq"].bien_dang, "Kiểm tra": r["trang_thai"]} for b, r in zip(ds, kqs)])


tab_file, tab_tay = st.tabs(["Nhiều bó từ file Excel", "Nhập tay một bó (dán tọa độ)"])

# ---------------------------------------------------------------- tab 1: file nhiều bó
with tab_file:
    up = st.file_uploader("File nhập liệu (.xlsx, có sheet BoCap và ToaDo)", type=["xlsx"])
    if up is None:
        st.info("Tải file nhập liệu lên, hoặc lấy file mẫu ở thanh bên trái.")
    else:
        try:
            ds = doc_nhap_lieu(up)
            kqs = tinh_tat_ca(ds, don_vi, None, chia)
        except ValueError as e:
            st.error(str(e))
            st.stop()
        st.subheader(f"Tổng hợp {len(ds)} bó cáp")
        st.dataframe(bang_tong_hop(ds, kqs), hide_index=True)
        buf = io.BytesIO()
        xuat_excel(ds, buf, don_vi, don_vi_bang, cau_hinh, chia)
        st.download_button("Tải file Excel kết quả (công thức sống)", buf.getvalue(),
                           "ket_qua_gian_dai.xlsx", mime=MIME_XLSX)
        st.download_button("Tải gói dữ liệu hiện trường (.json) cho web nhập số đo",
                           json.dumps(tao_goi(ds, don_vi, cau_hinh, chia), ensure_ascii=False).encode("utf-8"),
                           "goi_hien_truong.json", mime="application/json")
        st.divider()
        ten = st.selectbox("Xem chi tiết bó", [r["ten"] for r in kqs])
        i = [r["ten"] for r in kqs].index(ten)
        hien_ket_qua(kqs[i], ds[i])

# ---------------------------------------------------------------- tab 2: nhập tay
with tab_tay:
    st.write("Dán tọa độ (copy từ Excel/CAD) vào bảng dưới, đơn vị đang chọn: "
             f"**{don_vi}**. Thêm hoặc xóa hàng bằng bảng.")
    c1 = st.columns(4)
    ten = c1[0].text_input("Tên bó", value="Bó 1")
    dau = c1[1].selectbox("Đầu căng", ["A", "B", "AB"])
    Ap = c1[2].number_input("Ap (mm²)", value=2678.19, min_value=0.0, format="%.2f")
    Ep = c1[3].number_input("Ep (N/mm²)", value=199476.0, min_value=0.0, format="%.1f")
    c2 = st.columns(4)
    P1 = c2[0].number_input("P1 (kN)", value=3661.0, min_value=0.0, format="%.1f")
    mu = c2[1].number_input("m (μ)", value=0.25, min_value=0.0, format="%.3f")
    k = c2[2].number_input("k (1/m)", value=0.00066, min_value=0.0, format="%.5f")
    Lk = c2[3].number_input("Cáp trong kích Lk (mm)", value=0.0, min_value=0.0, format="%.1f")
    c3 = st.columns(3)
    tut = c3[0].number_input("Tụt nêm (mm)", value=0.0, min_value=0.0, format="%.2f")
    ngoai_A = c3[1].number_input(f"Đoạn ngoài bê tông phía A ({don_vi})", value=0.0,
                                 min_value=0.0, format="%.3f",
                                 help="Thường để 0: coi P1 đặt tại điểm đầu bảng tọa độ (mặt bê tông), phần trong kích đã tính ở ô Lk.")
    ngoai_B = c3[2].number_input(f"Đoạn ngoài bê tông phía B ({don_vi})", value=0.0,
                                 min_value=0.0, format="%.3f",
                                 help="Thường để 0: coi P1 đặt tại điểm cuối bảng tọa độ (mặt bê tông), phần trong kích đã tính ở ô Lk.")

    mau_x = np.arange(0.0, 30.1, 5.0)
    goc = pd.DataFrame({"X": mau_x, "Y": 0.3 * np.sin(np.pi * mau_x / 30.0), "Z": 0.0})
    goc.columns = [f"X ({don_vi})", f"Y ({don_vi})", f"Z ({don_vi})"]
    bang = st.data_editor(goc, num_rows="dynamic")

    if st.button("Tính độ giãn dài", type="primary"):
        td = bang.dropna().astype(float)
        td.columns = ["X", "Y", "Z"]
        b = dict(ten=ten, loai="", Ap=Ap, Ep=Ep, P1=P1, m=mu, k=k, dau_cang=dau,
                 Lk=Lk, tut_nem=tut, ngoai_A=ngoai_A, ngoai_B=ngoai_B, toa_do=td.reset_index(drop=True), don_vi_cot=None)
        try:
            r = tinh_tat_ca([b], don_vi, None, chia)[0]
        except ValueError as e:
            st.error(str(e))
            st.stop()
        hien_ket_qua(r, b)
        buf1 = io.BytesIO()
        xuat_excel([b], buf1, don_vi, don_vi_bang, cau_hinh, chia)
        st.download_button("Tải file Excel kết quả bó này", buf1.getvalue(),
                           f"ket_qua_{ten}.xlsx", mime=MIME_XLSX)
        st.download_button("Tải gói dữ liệu hiện trường (.json)",
                           json.dumps(tao_goi([b], don_vi, cau_hinh, chia), ensure_ascii=False).encode("utf-8"),
                           f"goi_hien_truong_{ten}.json", mime="application/json")
