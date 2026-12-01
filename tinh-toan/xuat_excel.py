"""Đọc file Excel nhập liệu nhiều bó cáp -> tính độ giãn dài -> xuất Excel.

Dùng:
    python xuat_excel.py --mau mau_nhap_lieu.xlsx          # tạo file nhập liệu mẫu
    python xuat_excel.py nhap_lieu.xlsx ket_qua.xlsx       # tính, tọa độ nhập bằng MÉT
    python xuat_excel.py nhap_lieu.xlsx ket_qua.xlsx --mm  # tọa độ nhập bằng mm
    python xuat_excel.py nhap_lieu.xlsx ket_qua.xlsx --bang-m    # bảng chi tiết hiển thị bằng m (mặc định mm)

File nhập liệu gồm 2 sheet:
  BoCap : Ten_bo | Loai_cap | Ap | Ep | P1 | m | k | Dau_cang | Lk_mm | Tut_nem_mm | ... | Ma_kich (tùy chọn)
          | Doan_ngoai_A | Doan_ngoai_B   (đoạn cáp ngoài bê tông tới kích, cùng đơn vị tọa độ)
  ToaDo : Ten_bo | X (m) | Y (m) | Z (m)   (các bó dán nối tiếp nhau, mỗi bó theo thứ tự dọc bó)
File kết quả: sheet "Cơ sở tính toán" (nhập thông số các bó) + TongHop + mỗi bó một sheet có đủ cột như bảng mẫu (Điểm đo, Xi, Yi, Zi, Δxi.., PFi, Pitb, Δi)
kèm khối giải thích công thức; chiều dài trong bảng tính bằng mm (hoặc m), ΔL bằng mm,
các cột là công thức Excel sống (sửa tọa độ hoặc thông số thì tự tính lại).
"""

import math
import re
import sys
import unicodedata

import numpy as np
import pandas as pd
import xlsxwriter

from gian_dai_cap import tinh_gian_dai
from kiem_tra import CANH_BAO, LOI, OK, dong_trinh_tu, goi_y_hien_truong, kiem_tra_bo, mo_ta_ma, trang_thai, vn

TEN_CS = "Cơ sở tính toán"      # sheet nhập thông số trong file kết quả
COT_BOCAP = ["Ten_bo", "Loai_cap", "Ap", "Ep", "P1", "m", "k", "Dau_cang",
             "Lk_mm", "Tut_nem_mm", "Doan_ngoai_A", "Doan_ngoai_B", "Ma_kich"]
BAT_BUOC_BOCAP = ["Ten_bo", "Ap", "Ep", "P1", "m", "k", "Dau_cang"]
COT_TOADO = ["Ten_bo", "X", "Y", "Z"]
# tên cột tọa độ chấp nhận thêm (không phân biệt hoa thường, dấu cách, ngoặc)
BIET_DANH_TOADO = {"xm": "X", "ym": "Y", "zm": "Z", "xmm": "X", "ymm": "Y", "zmm": "Z"}


# ----------------------------------------------------------------- đọc nhập liệu
def _chuan(ten: str) -> str:
    s = unicodedata.normalize("NFKD", str(ten)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", s.lower())


def _lay_sheet(sheets: dict, ten: str) -> tuple[pd.DataFrame, str | None]:
    """Tìm sheet theo tên, chuẩn hóa tên cột. Trả về (bảng, đơn vị ghi ở tiêu đề cột tọa độ)."""
    for k, df in sheets.items():
        if _chuan(k) != _chuan(ten):
            continue
        chuan_cot = COT_BOCAP if ten == "BoCap" else COT_TOADO
        anh_xa = {_chuan(c): c for c in chuan_cot}
        if ten == "ToaDo":
            anh_xa.update(BIET_DANH_TOADO)
        don_vi = None
        doi = {}
        for c in df.columns:
            ch = _chuan(c)
            if ch in anh_xa:
                doi[c] = anh_xa[ch]
            if ten == "ToaDo" and ch in ("xm", "ym", "zm"):
                don_vi = "m"
            if ten == "ToaDo" and ch in ("xmm", "ymm", "zmm"):
                don_vi = "mm"
        return df.rename(columns=doi), don_vi
    raise ValueError(f'Thiếu sheet "{ten}" trong file nhập liệu.')


def doc_nhap_lieu(nguon) -> list[dict]:
    """nguon: đường dẫn file .xlsx hoặc đối tượng file (vd. BytesIO từ Streamlit)."""
    sheets = pd.read_excel(nguon, sheet_name=None)
    bo, _ = _lay_sheet(sheets, "BoCap")
    td, don_vi_cot = _lay_sheet(sheets, "ToaDo")
    bo, td = bo.dropna(how="all"), td.dropna(how="all")

    thieu = [c for c in BAT_BUOC_BOCAP if c not in bo.columns]
    if thieu:
        raise ValueError(f"Sheet BoCap thiếu cột: {', '.join(thieu)}")
    thieu = [c for c in COT_TOADO if c not in td.columns]
    if thieu:
        raise ValueError(f"Sheet ToaDo thiếu cột: {', '.join(thieu)}")

    bo["Ten_bo"] = bo["Ten_bo"].astype(str).str.strip()
    td["Ten_bo"] = td["Ten_bo"].astype(str).str.strip()
    trung = bo.loc[bo["Ten_bo"].duplicated(), "Ten_bo"].tolist()
    if trung:
        raise ValueError(f"Tên bó bị trùng trong BoCap: {', '.join(trung)}")

    ds = []
    for _, r in bo.iterrows():
        ten = r["Ten_bo"]
        dau = str(r["Dau_cang"]).strip().upper()
        if dau not in ("A", "B", "AB"):
            raise ValueError(f'Bó {ten}: Dau_cang phải là A, B hoặc AB (đang là "{r["Dau_cang"]}").')
        toa_do = td.loc[td["Ten_bo"] == ten, ["X", "Y", "Z"]].reset_index(drop=True)
        if toa_do.empty:
            raise ValueError(f"Bó {ten}: không có tọa độ trong sheet ToaDo.")
        try:
            toa_do = toa_do.astype(float)
        except ValueError:
            raise ValueError(f"Bó {ten}: tọa độ có ô không phải số.") from None
        if toa_do.isna().any().any():
            raise ValueError(f"Bó {ten}: tọa độ có ô trống.")
        coi = lambda c: r[c] if c in bo.columns and pd.notna(r.get(c)) else None
        ds.append(dict(
            ten=ten, loai="" if coi("Loai_cap") is None else str(coi("Loai_cap")),
            Ap=float(r["Ap"]), Ep=float(r["Ep"]), P1=float(r["P1"]), m=float(r["m"]),
            k=float(r["k"]), dau_cang=dau,
            Lk=float(coi("Lk_mm") or 0.0), tut_nem=float(coi("Tut_nem_mm") or 0.0),
            ngoai_A=float(coi("Doan_ngoai_A") or 0.0), ngoai_B=float(coi("Doan_ngoai_B") or 0.0),
            ma_kich=(str(coi("Ma_kich")).strip() if coi("Ma_kich") is not None else None),
            toa_do=toa_do, don_vi_cot=don_vi_cot))
    lac = sorted(set(td["Ten_bo"]) - set(bo["Ten_bo"]))
    if lac:
        print("Cảnh báo: có tọa độ nhưng không có trong BoCap (bỏ qua):", ", ".join(lac))
    return ds


def kiem_tra_don_vi(ds: list[dict], don_vi: str) -> None:
    """Báo lỗi nếu tiêu đề cột tọa độ ghi (mm) mà đang chọn mét, hoặc ngược lại."""
    for b in ds:
        dv = b.get("don_vi_cot")
        if dv and dv != don_vi:
            raise ValueError(
                f'Tiêu đề cột tọa độ ghi đơn vị "{dv}" nhưng đang chọn nhập bằng "{don_vi}". '
                "Chọn lại đơn vị cho khớp với file.")


# ----------------------------------------------------------------- file mẫu
def _vi_du_tong_hop() -> list[dict]:
    x = np.arange(0, 30.001, 1.0)                      # mét
    def bo(ten, dau, do_vong):
        y = do_vong * np.sin(np.pi * x / 30.0)
        return dict(ten=ten, loai="12T15.2", Ap=1806.0, Ep=199333.33, P1=2430.0,
                    m=0.2, k=0.00066, dau_cang=dau, Lk=820.0, tut_nem=0.0,
                    ngoai_A=0.0, ngoai_B=0.0, toa_do=pd.DataFrame({"X": x, "Y": y, "Z": 0.0}))
    return [bo("VD-1", "A", 0.3), bo("VD-2", "AB", 0.5)]


def tao_template(nguon_ra, ds: list[dict] | None = None) -> None:
    """Ghi file nhập liệu mẫu. ds (nếu có) có toa_do tính bằng MÉT. nguon_ra: đường dẫn hoặc BytesIO."""
    ds = ds or _vi_du_tong_hop()
    with pd.ExcelWriter(nguon_ra, engine="xlsxwriter") as xw:
        pd.DataFrame([{
            "Ten_bo": b["ten"], "Loai_cap": b["loai"], "Ap": b["Ap"], "Ep": b["Ep"],
            "P1": b["P1"], "m": b["m"], "k": b["k"], "Dau_cang": b["dau_cang"],
            "Lk_mm": b["Lk"], "Tut_nem_mm": b["tut_nem"],
            "Doan_ngoai_A": b.get("ngoai_A", 0.0), "Doan_ngoai_B": b.get("ngoai_B", 0.0),
            "Ma_kich": b.get("ma_kich") or ""} for b in ds],
            columns=COT_BOCAP).to_excel(xw, sheet_name="BoCap", index=False)
        td = pd.concat([b["toa_do"].assign(Ten_bo=b["ten"]) for b in ds])[COT_TOADO]
        td = td.rename(columns={"X": "X (m)", "Y": "Y (m)", "Z": "Z (m)"})
        td.to_excel(xw, sheet_name="ToaDo", index=False)
        pd.DataFrame({"Hướng dẫn": [
            "Sheet BoCap: mỗi bó một hàng. Sheet ToaDo: dán tọa độ các bó nối tiếp nhau, cột Ten_bo trùng tên với BoCap.",
            "Tọa độ X, Y, Z nhập bằng MÉT. X là trục dọc bó, phải tăng dần. Góc đổi hướng tính trong mặt phẳng XY và XZ.",
            "Ap [mm²], Ep [N/mm²], P1 [kN] (lực kích, đã cộng tụt nêm nếu tính vào lực), m (μ), k [1/m].",
            "Dau_cang: A = căng từ điểm đầu trong ToaDo, B = căng từ điểm cuối, AB = căng 2 đầu cùng lúc (chia bó tại tim chiều dài).",
            "Lk_mm: chiều dài cáp trong kích (mm), tính thêm 1 lần cho mỗi kích. Tut_nem_mm: độ tụt nêm cộng vào tổng. Để trống = 0.",
            "Doan_ngoai_A / Doan_ngoai_B: đoạn cáp thẳng nằm ngoài bê tông từ điểm đầu / điểm cuối bảng tọa độ tới kích (cùng đơn vị với tọa độ, để trống = 0). "
            "P1 đặt tại kích nên lực tại điểm đầu/cuối bảng nhỏ hơn P1.",
            "Kết quả: chiều dài tính bằng mét, độ giãn dài ΔL bằng mm."]}
        ).to_excel(xw, sheet_name="HuongDan", index=False)
        for ten in ("BoCap", "ToaDo"):
            xw.sheets[ten].set_column(0, 9, 16)
        xw.sheets["HuongDan"].set_column(0, 0, 120)


# ----------------------------------------------------------------- xuất kết quả
def _ten_sheet(ten: str, da_dung: set) -> str:
    s = re.sub(r"[\[\]:*?/\\]", "_", ten).strip("'")[:31] or "Bo"
    goc, i = s, 2
    while s.lower() in da_dung or s.lower() in ("tonghop", TEN_CS.lower(), "input", "giải thích công thức", "kiểm tra", "bảng tính căng kéo", "bảng tính căng kéo thực tế"):
        s = f"{goc[:28]}_{i}"; i += 1
    da_dung.add(s.lower())
    return s


def _ref(ten_sheet: str, o: str) -> str:
    return "'" + ten_sheet.replace("'", "''") + "'!" + o


def tinh_tat_ca(ds: list[dict], don_vi: str = "m", he_so_goc_nut=None, chia_hai_dau: str = "can_bang") -> list[dict]:
    """Tính từng bó. Trả về list dict(ten, kq, d_kich, tong, so_kich)."""
    kiem_tra_don_vi(ds, don_vi)
    out = []
    for b in ds:
        try:
            kq = tinh_gian_dai(b["toa_do"], b["Ap"], b["Ep"], b["P1"], b["m"], b["k"],
                               b["dau_cang"], don_vi, ngoai_A=b.get("ngoai_A", 0.0),
                               ngoai_B=b.get("ngoai_B", 0.0), he_so_goc_nut=he_so_goc_nut,
                               chia_hai_dau=chia_hai_dau)
        except ValueError as e:
            raise ValueError(f'Bó {b["ten"]}: {e}') from e
        so_kich = 2 if b["dau_cang"] == "AB" else 1
        d_kich_1 = b["P1"] * b["Lk"] / (b["Ap"] * b["Ep"]) * 1000.0       # cáp trong kích, một kích
        d_kich = so_kich * d_kich_1
        tut_tong = so_kich * b["tut_nem"]                                   # tụt nêm: mỗi kích một lần
        co_A, co_B = b["dau_cang"] in ("A", "AB"), b["dau_cang"] in ("B", "AB")
        tong_A = kq.dL_A + ((d_kich_1 + b["tut_nem"]) if co_A else 0.0)
        tong_B = kq.dL_B + ((d_kich_1 + b["tut_nem"]) if co_B else 0.0)
        ph, chi_so = kiem_tra_bo(b, kq, don_vi)
        out.append(dict(ten=b["ten"], kq=kq, d_kich=d_kich, so_kich=so_kich, d_kich_1=d_kich_1, tut_tong=tut_tong,
                        tong_A=tong_A, tong_B=tong_B,
                        tong=kq.dL_tong + d_kich + tut_tong,
                        kiem_tra=ph, chi_so=chi_so, trang_thai=trang_thai(ph)))
    return out


def _tinh_bang(t: pd.DataFrame, b: dict, fu: float, ng_A: float, ng_B: float) -> dict:
    """Giá trị tính sẵn cho từng ô của bảng chi tiết (khớp công thức Excel ghi ra).
    fu = số đơn vị bảng trên 1 m (1000 nếu bảng tính bằng mm, 1 nếu bằng m)."""
    n = len(t)
    p = t[["X", "Y", "Z"]].to_numpy() * (fu / 1000.0)           # bảng của lõi tính bằng mm
    d = np.zeros((n, 3)); d[1:] = np.diff(p, axis=0)
    H = np.r_[0.0, np.linalg.norm(d[1:], axis=1)]
    al = np.zeros(n); be = np.zeros(n)
    for i in range(2, n):                                       # góc giữa đoạn i-1 và i, đặt ở hàng i
        al[i] = np.arctan(d[i, 1] / d[i, 0]) - np.arctan(d[i - 1, 1] / d[i - 1, 0])
        be[i] = np.arctan(d[i, 2] / d[i, 0]) - np.arctan(d[i - 1, 2] / d[i - 1, 0])
    K = np.hypot(al, be)
    T = np.cumsum(H)
    kich = t["Kich"].to_numpy()
    k_u = b["k"] / fu
    U = np.zeros(n); V = np.zeros(n); W = np.zeros(n); X = np.zeros(n)
    for i in range(n):                                          # cộng dồn từ đầu A
        U[i] = b["k"] * ng_A if i == 0 else U[i - 1] + k_u * H[i]
        W[i] = 0.0 if i == 0 else W[i - 1] + K[i]
    for i in range(n - 1, -1, -1):                              # cộng dồn từ đầu B
        V[i] = b["k"] * ng_B if i == n - 1 else V[i + 1] + k_u * H[i + 1]
        X[i] = 0.0 if i == n - 1 else X[i + 1] + K[i + 1]
    Lc = np.where(kich == "A", W, X)
    Mc = np.where(kich == "A", U, V)
    Nc = b["m"] * Lc
    Oc = Mc + Nc
    P = b["P1"] * np.exp(-Oc)
    Q = np.r_[0.0, (P[:-1] + P[1:]) / 2.0]
    R = Q * H * (1e6 / fu) / (b["Ap"] * b["Ep"])
    with np.errstate(divide="ignore", invalid="ignore"):
        EPS = np.where(H > 0, R / (H / fu), 0.0)                # độ giãn dài trên 1 m cáp (mm/m)
    return dict(EPS=EPS, p=p, d=d, H=H, al=al, be=be, K=K, T=T, kich=kich, U=U, V=V, W=W, X=X,
                L=Lc, M=Mc, N=Nc, O=Oc, P=P, Q=Q, R=R)


def _viet_co_so(cs, wb, f, so_bo: int, r0: int) -> None:
    """Phần chữ giải thích + tiêu đề bảng thông số của sheet "Cơ sở tính toán"."""
    cs.write("B1", "CƠ SỞ TÍNH TOÁN ĐỘ GIÃN DÀI CÁP DỰ ỨNG LỰC", wb.add_format({"bold": True, "font_size": 14}))
    dong = [
        (3, "1. Công thức tính độ giãn dài của bó cáp dự ứng lực:", True),
        (4, "      ΔL = ∑ (Pitb × ΔLi) / (Ap × Ep),  cộng theo từng đoạn cáp i từ điểm 1 đến điểm n", False),
        (5, "      Trong đó:  Ep: mô đun đàn hồi của bó cáp;  Ap: diện tích bó cáp;  ΔLi: chiều dài đoạn cáp thứ i;", False),
        (6, "                 Pitb: lực căng trung bình trong đoạn cáp thứ i;  ΔL: tổng độ giãn dài của bó cáp.", False),
        (8, "2. Lực căng tại điểm i, kể đến mất mát do ma sát:", True),
        (9, "      PFi = P1 × e^-(K·x + μ·α)          Pitb = (PFi-1 + PFi) / 2", False),
        (10, "      Trong đó:  P1: lực kéo tại đầu kích;  K: hệ số ma sát lắc (1/m);  μ: hệ số ma sát;", False),
        (11, "                 α: tổng góc chuyển hướng của bó cáp từ đầu kích đến điểm i (Rad);", False),
        (12, "                 x: chiều dài bó cáp tính từ đầu kích đến điểm i (m).", False),
        (14, "3. Thông số của từng bó cáp (NHẬP LIỆU: chữ màu xanh dương là ô nhập; các sheet bó cáp tự lấy số từ bảng này):", True),
    ]
    for r, tx, dam in dong:
        cs.write(f"B{r}", tx, f["nhan"] if dam else None)
    tieu = ["TT", "Tên bó", "Loại cáp", "Đầu căng\n(A/B/AB)", "Ap\n(mm²)", "Ep\n(N/mm²)", "P1\n(kN)", "m",
            "k\n(1/m)", "Lk\n(mm)", "Tụt nêm\n(mm)", "Đoạn ngoài\nphía A (m)", "Đoạn ngoài\nphía B (m)", "Mã kích", "Sheet tính"]
    cs.set_row(r0 - 2, 36)
    for j, tx in enumerate(tieu):
        cs.write(r0 - 2, j, tx, f["dau"])
    ghi = [
        "- Ap, Ep lấy theo kết quả thí nghiệm hoặc hồ sơ thiết kế; m, k lấy theo hồ sơ thiết kế / tiêu chuẩn áp dụng.",
        "- Đầu căng: A = căng từ điểm đầu bảng tọa độ, B = căng từ điểm cuối, AB = căng 2 đầu cùng lúc (chia bó tại tim chiều dài).",
        "- Lk: chiều dài cáp nằm trong kích (mm): ΔL cáp trong kích = số kích × P1 × Lk / (Ap × Ep). Tụt nêm cộng thẳng vào tổng.",
        "- Đoạn ngoài bê tông: để 0 khi coi P1 đặt tại mặt bê tông (điểm đầu / điểm cuối bảng tọa độ).",
    ]
    for j, tx in enumerate(ghi):
        cs.write(f"B{r0 + so_bo + 1 + j}", tx, f["ghi_chu"])
    cs.data_validation(f"D{r0}:D{r0 + so_bo + 50}", {"validate": "list", "source": ["A", "B", "AB"]})
    cs.data_validation(f"N{r0}:N{r0 + so_bo + 50}", {"validate": "list", "source": f"={TEN_INPUT}!$C$16:$C$18",
                                                      "ignore_blank": True, "show_error": False})
    cs.set_column("A:A", 5); cs.set_column("B:C", 16); cs.set_column("D:M", 12); cs.set_column("N:N", 12); cs.set_column("O:O", 14)
    cs.set_landscape(); cs.set_paper(9); cs.fit_to_pages(1, 0)


TEN_GT = "Giải thích công thức"
TEN_KT = "Kiểm tra"
TEN_INPUT = "Input"
TEN_CK = "Bảng tính căng kéo"
TEN_CK_TT = "Bảng tính căng kéo thực tế"
NK = 3                                   # số ô kích / đồng hồ trong sheet Input
CAP_LUC_MAC_DINH = [0.2, 0.4, 0.6, 0.8, 1.0, 1.05]


def _chung(vals) -> float:
    """Giá trị chung của các bó: nếu giống nhau thì lấy luôn, khác nhau thì lấy trung bình."""
    v = [float(x) for x in vals]
    return v[0] if all(abs(x - v[0]) <= 1e-12 * max(1.0, abs(v[0])) for x in v) else sum(v) / len(v)


def _cau_hinh(ds: list[dict], ch: dict | None = None) -> dict:
    """Số liệu của sheet Input: thông số chung, kích/đồng hồ, cấp lực. ch (nếu có) ghi đè mặc định."""
    ch = dict(ch or {})
    out = dict(cong_trinh="", hang_muc="", dung_sai=5.0, cap_luc=list(CAP_LUC_MAC_DINH))
    for key in ("Ap", "Ep", "P1", "m", "k"):
        out[key] = _chung([b[key] for b in ds])
    out.update({k: v for k, v in ch.items() if k != "kich"})
    nc = len(out["cap_luc"])
    kich = []
    for j in range(NK):
        k = dict((ch.get("kich") or [])[j]) if j < len(ch.get("kich") or []) else {}
        mpa = list(k.get("mpa") or [])[:nc]
        kich.append(dict(ma=k.get("ma", ""), loai=k.get("loai", ""), dong_ho=k.get("dong_ho", ""),
                         mpa=mpa + [None] * (nc - len(mpa))))
    out["kich"] = kich
    return out


def _kich_cua_bo(ch: dict, b: dict):
    """Kích (dict) mà bó dùng: theo Ma_kich của bó, để trống thì lấy kích số 1. None nếu chưa nhập mã."""
    ma = b.get("ma_kich") or ch["kich"][0]["ma"]
    if not ma:
        return None, ""
    for k in ch["kich"]:
        if k["ma"] == ma:
            return k, ma
    return None, ma


def _viet_input(wi, wb, f, ch: dict) -> dict:
    """Sheet Input: thông số chung, kích và đồng hồ, cấp lực và chỉ số đồng hồ (MPa)."""
    nf = lambda **kw: wb.add_format(kw)
    in_t = nf(font_color="#0000FF", border=1, align="center")
    in_n = lambda fm: nf(font_color="#0000FF", border=1, num_format=fm)
    bd_n = lambda fm: nf(border=1, num_format=fm)
    nc = len(ch["cap_luc"])
    wi.write("B1", "SỐ LIỆU ĐẦU VÀO", nf(bold=True, font_size=14))
    for r, nh, gt in ((3, "Tên công trình", ch["cong_trinh"]), (4, "Hạng mục", ch["hang_muc"])):
        wi.merge_range(f"B{r}:D{r}", nh, f["nhan"])
        wi.merge_range(f"E{r}:K{r}", gt, nf(font_color="#0000FF", border=1))
    wi.write("B6", "1. Thông số chung của bó cáp (lấy trung bình các bó; ô chữ xanh dương là ô nhập):", f["nhan"])
    chung = [(7, "Ap (mm²)", ch["Ap"], "0.000"), (8, "Ep (N/mm²)", ch["Ep"], "0.000"),
             (9, "P1 = Pk, lực kéo tại đầu kích (kN)", ch["P1"], "0.000"), (10, "m (μ)", ch["m"], "0.000"),
             (11, "k (1/m)", ch["k"], "0.00000"),
             (12, "Dung sai ΔL thực tế so với lý thuyết (± %)", ch["dung_sai"], "0.0")]
    for r, nh, v, fm in chung:
        wi.merge_range(f"B{r}:D{r}", nh, f["nhan"])
        wi.write(f"E{r}", v, in_n(fm))
    wi.merge_range("B13:D13", "Cách chia bó căng 2 đầu", f["nhan"])
    wi.write("E13", ch.get("chia_text", "Điểm cân bằng lực"), nf(font_color="#0000FF", border=1, align="center"))
    wi.data_validation("E13", {"validate": "list", "source": ["Điểm cân bằng lực", "Tim chiều dài"]})
    wi.write("B14", "2. Kích căng và đồng hồ áp lực (mã kích của từng bó chọn ở cột Mã kích của sheet Cơ sở tính toán):", f["nhan"])
    for j, tx in enumerate(["Kích số", "Mã kích", "Loại kích", "Mã số đồng hồ"]):
        wi.write(14, 1 + j, tx, f["dau"])
    for j in range(NK):
        r, k = 16 + j, ch["kich"][j]
        wi.write(f"B{r}", j + 1, nf(border=1, align="center"))
        wi.write(f"C{r}", k["ma"], in_t); wi.write(f"D{r}", k["loai"], in_t); wi.write(f"E{r}", k["dong_ho"], in_t)
    wi.write("B20", "3. Cấp lực và chỉ số đồng hồ áp lực (MPa) ứng với từng kích:", f["nhan"])
    wi.set_row(20, 32)
    wi.write("B21", "Cấp lực\n(× Pk)", f["dau"]); wi.write("C21", "Lực kéo\n(kN)", f["dau"])
    wi.merge_range("D21:F21", "Chỉ số đồng hồ áp lực (MPa) của kích có mã:", f["dau"])
    wi.merge_range("B22:C22", "Mã kích →", nf(bold=True, align="right"))
    for j in range(NK):
        wi.write_formula(f"{'DEF'[j]}22", f'=IF($C${16 + j}="","",$C${16 + j})', f["dau_phu"], ch["kich"][j]["ma"])
    for kk in range(nc):
        r = 23 + kk
        wi.write(f"B{r}", ch["cap_luc"][kk], in_n("0.00"))
        wi.write_formula(f"C{r}", f"=B{r}*$E$9", bd_n("0.0"), ch["cap_luc"][kk] * ch["P1"])
        for j in range(NK):
            v = ch["kich"][j]["mpa"][kk]
            if v is None:
                wi.write_blank(f"{'DEF'[j]}{r}", None, in_n("0.0"))
            else:
                wi.write(f"{'DEF'[j]}{r}", float(v), in_n("0.0"))
    ghi = [
        "- Lực kéo = cấp lực × Pk. Chỉ số đồng hồ nhập theo bảng hiệu chuẩn của kích tương ứng với lực kéo đó.",
        "- Bảng tính căng kéo: ΔL từng cấp = Tổng ΔL của bó × (cấp lực đó - cấp lực đầu tiên). Cấp lực đầu tiên là cấp \"số dây\" (ΔL = 0).",
        "- Thông số chữ xanh lá ở sheet Cơ sở tính toán là liên kết về sheet này. Bó nào có thông số riêng thì nhập đè số vào ô đó.",
        "- Bó căng 2 đầu: \"Điểm cân bằng lực\" chia bó tại nơi lực từ hai đầu bằng nhau (đúng khi bó không đối xứng qua tim); \"Tim chiều dài\" chỉ để khớp các bảng cũ.",
        "- Bảng tính căng kéo thực tế: nhập ΔL đo ngoài hiện trường, chương trình so với lý thuyết và báo ĐẠT nếu trong khoảng dung sai.",
    ]
    for j, tx in enumerate(ghi):
        wi.write(f"B{24 + nc + j}", tx, f["ghi_chu"])
    wi.set_column("A:A", 3); wi.set_column("B:B", 14); wi.set_column("C:C", 16)
    wi.set_column("D:F", 22); wi.set_column("G:K", 12)
    wi.set_landscape(); wi.set_paper(9); wi.fit_to_pages(1, 0)
    return dict(Ap="$E$7", Ep="$E$8", P1="$E$9", m="$E$10", k="$E$11", tol="$E$12", chia="$E$13", fac0=23,
                ma="$C$16:$C$18", loai="$D$16:$D$18", dh="$E$16:$E$18", ma_dau="$C$16",
                mpa=f"$D$23:$F${22 + nc}", ma_hang="$D$22:$F$22")


def _viet_kiem_tra(kt, wb, f, ds, kqs, ten_sh) -> None:
    """Sheet Kiểm tra: trạng thái từng bó, các chỉ số đo được và danh sách cảnh báo (tính khi xuất file)."""
    nf = lambda **kw: wb.add_format(kw)
    n = len(ds)
    dem = {OK: 0, CANH_BAO: 0, LOI: 0}
    for r in kqs:
        dem[r["trang_thai"]] += 1
    kt.write("A1", "KIỂM TRA SỐ LIỆU ĐẦU VÀO VÀ KẾT QUẢ TÍNH", nf(bold=True, font_size=14))
    kt.write("A2", "Kết quả kiểm tra tính tại thời điểm xuất file, không tự cập nhật khi sửa số trong Excel (xuất lại để kiểm tra lại).", f["ghi_chu"])
    kt.write("A3", "Kiểm tra chỉ phát hiện số liệu phi lý hoặc kết quả mâu thuẫn nội bộ, không thay cho một lần tính độc lập bằng phần mềm hoặc tính tay.", f["ghi_chu"])
    kt.write("A4", f"Tổng {n} bó: OK {dem[OK]} | CẢNH BÁO {dem[CANH_BAO]} | LỖI {dem[LOI]}", nf(bold=True))
    ok_f = nf(bg_color="#C6EFCE", font_color="#006100", bold=True)
    cb_f = nf(bg_color="#FFEB9C", font_color="#9C5700", bold=True)
    loi_f = nf(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    cb = nf(border=1, align="center"); bd = nf(border=1)
    num = lambda fm: nf(border=1, num_format=fm)
    hdr = f["dau"]
    # ---- bảng 1: chỉ số theo bó
    tieu = ["TT", "Bó", "Trạng thái", "Chiều dài\n(m)", "ΔL tính\n(mm)", "ΔL công thức\ngần đúng (mm)", "Lệch\n(%)",
            "Tổn hao ma sát\nlớn nhất (%)", "ΔL/L\n(%)", "Bán kính cong\nnhỏ nhất (m)", "Góc nút\nlớn nhất (rad)",
            "Tổng góc\n(rad)", "Ứng suất kích\nP1/Ap (MPa)", "Độ dốc\nlớn nhất", "Nhảy ΔL đơn vị\ndài lớn nhất (%)",
            "Điểm chia\n(căng 2 đầu)", "Lực nhảy tại\nđiểm chia (kN)"]
    kt.set_row(5, 46)
    for j, tx in enumerate(tieu):
        kt.write(5, j, tx, hdr)
    for i, (b, r) in enumerate(zip(ds, kqs)):
        R, c = 7 + i, r["chi_so"]
        kt.write(f"A{R}", i + 1, cb)
        kt.write_url(f"B{R}", f"internal:{_ref(ten_sh[i], 'A1')}", string=b["ten"], cell_format=nf(font_color="#0563C1", underline=1, border=1))
        kt.write(f"C{R}", r["trang_thai"], cb)
        for col, v, fm in (("D", c["L_m"], "0.000"), ("E", c["dL_tinh"], "0.000"), ("F", c["dL_cong_thuc"], "0.000"),
                           ("G", c["lech_cong_thuc"] * 100, "+0.00;-0.00;0.00"), ("H", c["ton_hao"] * 100, "0.0"),
                           ("I", c["bien_dang"] * 100, "0.000"),
                           ("J", c["ban_kinh_min_m"] if np.isfinite(c["ban_kinh_min_m"]) else 0.0, "0.0"),
                           ("K", c["goc_nut_max"], "0.000"), ("L", c["tong_goc"], "0.000"), ("M", c["ung_suat_kich"], "0"),
                           ("N", c["do_doc_max"], "0.00"), ("O", c["nhay_max"] * 100, "0.0")):
            kt.write(f"{col}{R}", float(v), num(fm))
        if c["diem_chia"] is None:
            kt.write(f"P{R}", "-", cb); kt.write(f"Q{R}", "-", cb)
        else:
            kt.write(f"P{R}", c["diem_chia"], cb); kt.write(f"Q{R}", float(c["nhay_luc"]), num("0.0"))
    cuoi = 6 + n
    # ---- bảng 2: danh sách cảnh báo
    r2 = cuoi + 3
    kt.write(f"A{r2 - 1}", "DANH SÁCH CẢNH BÁO VÀ LỖI", nf(bold=True))
    kt.write(f"A{r2}", "TT", hdr); kt.write(f"B{r2}", "Bó", hdr); kt.write(f"C{r2}", "Mức", hdr); kt.write(f"D{r2}", "Mã", hdr)
    kt.merge_range(f"E{r2}:N{r2}", "Nội dung", hdr); kt.write(f"O{r2}", "Giá trị", hdr)
    dong = r2 + 1
    stt = 0
    for b, r in zip(ds, kqs):
        for p in r["kiem_tra"]:
            stt += 1
            kt.write(f"A{dong}", stt, cb); kt.write(f"B{dong}", b["ten"], bd)
            kt.write(f"C{dong}", p["muc"], cb); kt.write(f"D{dong}", p["ma"], cb)
            kt.merge_range(f"E{dong}:N{dong}", p["noi_dung"], nf(border=1, text_wrap=True, valign="top"))
            kt.write(f"O{dong}", p["gia_tri"], cb)
            kt.set_row(dong - 1, 30)
            dong += 1
    if stt == 0:
        kt.merge_range(f"A{dong}:O{dong}", "Không phát hiện bất thường theo các phép kiểm tra bên dưới.", nf(border=1, italic=True))
        dong += 1
    # ---- bảng 3: ý nghĩa các mã
    r3 = dong + 2
    kt.write(f"A{r3 - 1}", "Ý NGHĨA CÁC MÃ KIỂM TRA VÀ NGƯỠNG ĐANG DÙNG", nf(bold=True))
    for j, (ma, nd) in enumerate(mo_ta_ma().items()):
        kt.write(f"A{r3 + j}", ma, cb)
        kt.merge_range(f"B{r3 + j}:O{r3 + j}", nd, nf(border=1))

    # ---- bảng 4: ghi chú thực hiện ngoài hiện trường (bó căng 2 đầu)
    r4 = r3 + len(mo_ta_ma()) + 3
    cb = nf(border=1, align="center", valign="vcenter")
    kt.write(f"A{r4 - 1}", "GHI CHÚ THỰC HIỆN NGOÀI HIỆN TRƯỜNG (bó căng 2 đầu)", nf(bold=True, font_size=12, font_color="#C00000"))
    kt.write_url("A5", f"internal:{_ref(TEN_KT, f'A{r4 - 1}')}", string="→ Xem ghi chú thực hiện ngoài hiện trường (cuối sheet)",
                 cell_format=nf(font_color="#0563C1", underline=1, bold=True))
    ghi_chu = [
        "1. Tổng độ giãn dài của bó (cộng hai kích) không phụ thuộc trình tự căng, còn độ giãn dài của từng kích thì phụ thuộc. "
        "Chốt trình tự với TVGS trước khi căng, ghi vào biên bản và so từng kích với số lý thuyết đúng trình tự đó.",
        "2. Căng đồng thời hai đầu: kích ở đầu chịu nhiều ma sát hơn (điểm cân bằng nằm gần đầu đó) có độ giãn dài ngắn hơn. "
        "Bó đối xứng qua tim thì hai kích gần bằng nhau.",
        "3. Bó không đối xứng, muốn hai kích có độ giãn dài tương đương để dễ giải trình với TVGS: cho kích có độ giãn dài ngắn hơn dẫn trước. "
        "Trình tự: (a) cả hai kích lên cấp lực đầu (0,2Pk), đọc số dây; (b) kích dẫn trước lên cấp dẫn trước ghi trong bảng, giữ lực; "
        "(c) kích kia lên 1,0Pk theo từng cấp, ghi áp lực và hành trình; (d) kích dẫn trước lên 1,0Pk theo từng cấp, ghi hành trình; "
        "(e) đóng nêm theo biện pháp thi công đã duyệt.",
        "4. Không nên căng hết một đầu lên 1,0Pk rồi mới căng đầu kia: khi đó kích căng trước chịu gần hết độ giãn dài "
        "(xem cột A trước rồi B và B trước rồi A), lệch ngược lại và khó giải trình hơn.",
        "5. Số liệu theo mô hình ma sát lý thuyết (k, μ), chưa xét trượt nêm của kích dẫn trước khi giữ lực. Cột độ nhạy cho biết μ lệch ±20% "
        "thì độ giãn dài từng kích đổi bao nhiêu %. Nếu hành trình thực tế lệch ngoài ±5% so với số lý thuyết của trình tự đã chọn thì dừng lại "
        "kiểm tra đồng hồ áp lực, ma sát ống ghen và thứ tự căng.",
        "6. Số trong bảng chỉ gồm phần bó cáp từ cấp lực đầu tới 1,0Pk. Hành trình kích thi công = số của kích đó cộng độ giãn dài cáp "
        "trong kích và tụt nêm của kích đó (xem bảng ĐỘ GIÃN DÀI THEO TỪNG KÍCH ở sheet từng bó). Tổng hai kích bằng (1 - cấp đầu) × ΔL bó cáp ở sheet TongHop.",
    ]
    wrap = nf(text_wrap=True, valign="top")
    for j, tx in enumerate(ghi_chu):
        kt.merge_range(f"A{r4 + j}:Q{r4 + j}", tx, wrap)
        kt.set_row(r4 + j - 1, 48 if len(tx) > 330 else 34)
    r5 = r4 + len(ghi_chu) + 2
    ab = [(i, b, r) for i, (b, r) in enumerate(zip(ds, kqs)) if r.get("goi_y")]
    if not ab:
        kt.write(f"A{r5}", "Không có bó căng 2 đầu.", nf(italic=True))
    else:
        kt.write(f"A{r5 - 1}", "Độ giãn dài từng kích theo trình tự căng (mm, phần bó cáp, tính từ cấp lực đầu):", nf(bold=True))
        tieu4 = ["TT", "Bó", "Điểm cân bằng\n(điểm đầu nửa B)", "Cách đầu A\n(m)", "Đồng thời\nA / B", "A trước rồi B\nA / B",
                 "B trước rồi A\nA / B", "Kích dẫn\ntrước", "Cấp dẫn trước\nlý tưởng (×Pk)", "Cấp chọn\n(×Pk)",
                 "Khi dẫn trước\nA / B", "Độ nhạy μ±20%\nđồng thời (%)", "Độ nhạy μ±20%\ndẫn trước (%)"]
        kt.set_row(r5 - 1, 46)
        for j, tx in enumerate(tieu4):
            kt.write(r5 - 1, j, tx, hdr)
        kt.merge_range(f"N{r5}:Q{r5}", "Khuyến nghị", hdr)
        for q, (i, b, r) in enumerate(ab):
            g, R = r["goi_y"], r5 + 1 + q
            kt.write(f"A{R}", q + 1, cb)
            kt.write_url(f"B{R}", f"internal:{_ref(ten_sh[i], 'A1')}", string=b["ten"],
                         cell_format=nf(font_color="#0563C1", underline=1, border=1))
            kt.write(f"C{R}", g["diem_can_bang"], cb); kt.write(f"D{R}", vn(g["x_can_bang_m"]), cb)
            kt.write(f"E{R}", f"{vn(g['dong_thoi'][0])} / {vn(g['dong_thoi'][1])}", cb)
            kt.write(f"F{R}", f"{vn(g['a_truoc'][0])} / {vn(g['a_truoc'][1])}", cb)
            kt.write(f"G{R}", f"{vn(g['b_truoc'][0])} / {vn(g['b_truoc'][1])}", cb)
            if g["dan_truoc"]:
                kt.write(f"H{R}", g["dan_truoc"], cb); kt.write(f"I{R}", vn(g["cap_dan_truoc"], 2), cb)
                kt.write(f"J{R}", vn(g["cap_chon"]), cb)
                kt.write(f"K{R}", f"{vn(g['ket_qua_cap_chon'][0])} / {vn(g['ket_qua_cap_chon'][1])}", cb)
                kt.write(f"M{R}", vn(g["nhay_dan"] * 100), cb)
            else:
                for col in "HIJKM":
                    kt.write(f"{col}{R}", "-", cb)
            kt.write(f"L{R}", vn(g["nhay_dong_thoi"] * 100), cb)
            kt.merge_range(f"N{R}:Q{R}", g["khuyen_nghi"], nf(border=1, text_wrap=True, valign="top"))
            kt.set_row(R - 1, 66)
    rng_tt = f"C7:C{cuoi}"
    for rg in (rng_tt, f"C{r2 + 1}:C{dong}"):
        kt.conditional_format(rg, {"type": "cell", "criteria": "==", "value": f'"{OK}"', "format": ok_f})
        kt.conditional_format(rg, {"type": "cell", "criteria": "==", "value": f'"{CANH_BAO}"', "format": cb_f})
        kt.conditional_format(rg, {"type": "cell", "criteria": "==", "value": f'"{LOI}"', "format": loi_f})
    kt.set_column("A:A", 6); kt.set_column("B:B", 16); kt.set_column("C:C", 13)
    kt.set_column("D:Q", 14)
    kt.set_landscape(); kt.set_paper(8); kt.fit_to_pages(1, 0)


def _viet_cang_keo(wb, f, ck, ckt, ds, kqs, ten_sh, ch, adr, cs_r0) -> None:
    """Hai sheet: Bảng tính căng kéo (lý thuyết) và Bảng tính căng kéo thực tế (nhập ΔL đo được)."""
    nf = lambda **kw: wb.add_format(kw)
    n, nc = len(ds), len(ch["cap_luc"])
    tol = ch["dung_sai"]
    ri = lambda a: _ref(TEN_INPUT, a)
    csr = lambda col, i: _ref(TEN_CS, f"{col}{cs_r0 + i}")
    HH = nc + 4                                             # chiều cao một khối bó (tiêu đề + 2 hàng đầu bảng + các cấp + 1 hàng trống)
    hdr = f["dau"]
    c1 = nf(border=1, num_format="0.0"); c2 = nf(border=1, num_format="0.00")
    cb = nf(border=1, align="center"); cb2 = nf(border=1, align="center", num_format="0.00")
    cg = nf(border=1, font_size=10)
    nhap = nf(font_color="#0000FF", border=1, bg_color="#FFF9E5", num_format="0.00")
    nhap_t = nf(font_color="#0000FF", border=1, bg_color="#FFF9E5", font_size=10)
    ok_f = nf(bg_color="#C6EFCE", font_color="#006100", bold=True)
    sai_f = nf(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    info_fmt = nf(italic=True)

    def thong_tin(i):
        k, ma = _kich_cua_bo(ch, ds[i])
        loai, dh = (k["loai"], k["dong_ho"]) if k else ("", "")
        so_kich = kqs[i]["so_kich"]
        code = csr("N", i)
        fm = (f'="Loại kích: "&IFERROR(INDEX({ri(adr["loai"])},MATCH({code},{ri(adr["ma"])},0))&"","")'
              f'&"   Số kích: "&TEXT({_ref(ten_sh[i], "D5")},"00")'
              f'&"   Số đồng hồ: "&IFERROR(INDEX({ri(adr["dh"])},MATCH({code},{ri(adr["ma"])},0))&"","")')
        return fm, f"Loại kích: {loai}   Số kích: {so_kich:02d}   Số đồng hồ: {dh}"

    def tinh(i):
        """Giá trị lý thuyết của từng cấp lực của bó i (để ghi sẵn vào ô công thức)."""
        b, kq = ds[i], kqs[i]
        k, _ = _kich_cua_bo(ch, b)
        f0 = ch["cap_luc"][0]
        hang = []
        for kk, fac in enumerate(ch["cap_luc"]):
            mpa = k["mpa"][kk] if k else None
            hang.append(dict(fac=fac, luc=fac * b["P1"], mpa="" if mpa is None else float(mpa),
                             dl=kq["tong"] * (fac - f0)))
        return hang

    # ------------------------------------------------------------------ bảng lý thuyết
    ck.merge_range("A1:H1", "", nf(bold=True, font_size=14, align="center"))
    ck.write_formula("A1", f'="BẢNG TÍNH TOÁN ĐỘ GIÃN DÀI CÁP DỰ ỨNG LỰC"&IF({ri("$E$4")}="","",", "&{ri("$E$4")})',
                     nf(bold=True, font_size=14, align="center"),
                     "BẢNG TÍNH TOÁN ĐỘ GIÃN DÀI CÁP DỰ ỨNG LỰC" + (", " + ch["hang_muc"] if ch["hang_muc"] else ""))
    ck.write_formula("A2", f'=IF({ri("$E$3")}="","",{ri("$E$3")})', nf(italic=True), ch["cong_trinh"])
    ck.write("A3", "ΔL từng cấp lực = Tổng ΔL của bó × (cấp lực đó - cấp lực đầu tiên); cấp lực đầu tiên là cấp \"số dây\" (ΔL = 0).", f["ghi_chu"])
    ck.write("A4", "Tổng ΔL của bó = ΔL bó cáp + cáp trong kích + tụt nêm (mỗi kích một lần). Cột Theo từng kích tính theo căng đồng thời hai đầu (sheet TongHop, sheet từng bó). Cột ΔL+ và ΔL- theo dung sai ở sheet Input.", f["ghi_chu"])
    ck.write("A5", "Chỉ số đồng hồ lấy từ sheet Input theo mã kích của từng bó (cột Mã kích ở sheet Cơ sở tính toán).", f["ghi_chu"])
    for i in range(n):
        t, h1, h2 = 7 + i * HH, 8 + i * HH, 9 + i * HH
        s0, s1 = 10 + i * HH, 9 + nc + i * HH
        hang = tinh(i)
        ck.merge_range(f"A{t}:D{t}", "", f["nhan"])
        ck.write_formula(f"A{t}", f'="{i + 1}. Bó "&{csr("B", i)}', f["nhan"], f'{i + 1}. Bó {ds[i]["ten"]}')
        fm, cache = thong_tin(i)
        ck.merge_range(f"E{t}:J{t}", "", info_fmt)
        ck.write_formula(f"E{t}", fm, info_fmt, cache)
        ck.merge_range(f"A{h1}:A{h2}", "STT", hdr); ck.merge_range(f"B{h1}:B{h2}", "Cấp lực", hdr)
        ck.merge_range(f"C{h1}:C{h2}", "Lực kéo\n(kN)", hdr)
        ck.merge_range(f"D{h1}:D{h2}", "Chỉ số đồng hồ\n(MPa)", hdr)
        ck.merge_range(f"E{h1}:G{h1}", "Tổng độ giãn dài tính toán (mm)", hdr)
        ck.merge_range(f"H{h1}:I{h1}", "Theo từng kích (mm)", hdr)
        ck.write(f"H{h2}", "Kích A", hdr); ck.write(f"I{h2}", "Kích B", hdr)
        ck.merge_range(f"J{h1}:J{h2}", "Ghi chú", hdr)
        ck.write(f"E{h2}", "ΔL", hdr)
        ck.write_formula(f"F{h2}", f'="ΔL+"&{ri(adr["tol"])}&"%"', hdr, f"ΔL+{tol:g}%")
        ck.write_formula(f"G{h2}", f'="ΔL-"&{ri(adr["tol"])}&"%"', hdr, f"ΔL-{tol:g}%")
        for kk, hg in enumerate(hang):
            r = s0 + kk
            ck.write(f"A{r}", kk + 1, cb)
            ck.write_formula(f"B{r}", f"={ri('$B$' + str(adr['fac0'] + kk))}", cb2, hg["fac"])
            ck.write_formula(f"C{r}", f"=B{r}*{csr('G', i)}", c1, hg["luc"])
            idx = f"INDEX({ri(adr['mpa'])},{kk + 1},MATCH({csr('N', i)},{ri(adr['ma_hang'])},0))"
            ck.write_formula(f"D{r}", f'=IFERROR(IF({idx}="","",{idx}),"")', c1, hg["mpa"])
            ck.write_formula(f"E{r}", f"={_ref(ten_sh[i], 'R13')}*(B{r}-$B${s0})", c2, hg["dl"])
            ck.write_formula(f"F{r}", f"=E{r}*(1+{ri(adr['tol'])}/100)", c2, hg["dl"] * (1 + tol / 100))
            ck.write_formula(f"G{r}", f"=E{r}*(1-{ri(adr['tol'])}/100)", c2, hg["dl"] * (1 - tol / 100))
            dau_r, tA, tB = _ref(ten_sh[i], "D6"), _ref(ten_sh[i], "P13"), _ref(ten_sh[i], "Q13")
            coA, coB = ds[i]["dau_cang"] in ("A", "AB"), ds[i]["dau_cang"] in ("B", "AB")
            ck.write_formula(f"H{r}", f'=IF(OR({dau_r}="A",{dau_r}="AB"),{tA}*(B{r}-$B${s0}),"")', c2,
                             kqs[i]["tong_A"] * (hg["fac"] - ch["cap_luc"][0]) if coA else "")
            ck.write_formula(f"I{r}", f'=IF(OR({dau_r}="B",{dau_r}="AB"),{tB}*(B{r}-$B${s0}),"")', c2,
                             kqs[i]["tong_B"] * (hg["fac"] - ch["cap_luc"][0]) if coB else "")
            ck.write(f"J{r}", "Số dây (ΔL = 0)" if kk == 0 else "", cg)
    ck.set_column("A:A", 7); ck.set_column("B:C", 13); ck.set_column("D:D", 15)
    ck.set_column("E:I", 13); ck.set_column("J:J", 20)
    ck.set_portrait(); ck.set_paper(9); ck.fit_to_pages(1, 0)

    # ------------------------------------------------------------------ bảng thực tế
    sb0 = 6 + n + 4                                          # hàng đầu của khối bó đầu tiên
    ckt.merge_range("A1:J1", "BẢNG CĂNG KÉO THỰC TẾ VÀ SO SÁNH VỚI LÝ THUYẾT", nf(bold=True, font_size=14, align="center"))
    ckt.write_formula("A2", f'="Công trình: "&{ri("$E$3")}&"   Hạng mục: "&{ri("$E$4")}', nf(italic=True),
                      f'Công trình: {ch["cong_trinh"]}   Hạng mục: {ch["hang_muc"]}')
    ckt.write_formula("A3", f'="Yêu cầu: ΔL thực tế nằm trong khoảng "&(100-{ri(adr["tol"])})&"% đến "&(100+{ri(adr["tol"])})&"% so với ΔL lý thuyết (ô nền vàng, chữ xanh là ô nhập)."',
                      f["ghi_chu"], f"Yêu cầu: ΔL thực tế nằm trong khoảng {100 - tol:g}% đến {100 + tol:g}% so với ΔL lý thuyết (ô nền vàng, chữ xanh là ô nhập).")
    ckt.write("A5", "ΔL thực tế = số đo hành trình kích tại cấp lực đó, đã trừ số đo ở cấp lực đầu tiên (số dây), cùng gốc đo với ΔL lý thuyết.", f["ghi_chu"])
    rs = f"F7:F{6 + n}"
    ckt.write_formula("A4", f'="Kết quả: ĐẠT "&COUNTIF({rs},"ĐẠT")&" bó | KHÔNG ĐẠT "&COUNTIF({rs},"KHÔNG ĐẠT")&" bó | CHƯA NHẬP "&({n}-COUNTIF({rs},"ĐẠT")-COUNTIF({rs},"KHÔNG ĐẠT"))&" bó"',
                      nf(bold=True), f"Kết quả: ĐẠT 0 bó | KHÔNG ĐẠT 0 bó | CHƯA NHẬP {n} bó")
    ckt.set_row(5, 34)
    for j, tx in enumerate(["TT", "Tên bó", "ΔL lý thuyết\ntại 1,0Pk (mm)", "ΔL thực tế\ntại 1,0Pk (mm)",
                            "% so với\nlý thuyết", "Kết luận"]):
        ckt.write(5, j, tx, hdr)
    for i in range(n):
        R = 7 + i
        s0, s1 = sb0 + 3 + i * HH, sb0 + 2 + nc + i * HH
        hang = tinh(i)
        lt = next((h["dl"] for h in hang if h["fac"] == 1), "")
        ckt.write(f"A{R}", i + 1, cb)
        ckt.write_formula(f"B{R}", "=" + csr("B", i), cb, ds[i]["ten"])
        khop = f"MATCH(1,B{s0}:B{s1},0)"
        ckt.write_formula(f"C{R}", f'=IFERROR(INDEX(F{s0}:F{s1},{khop}),"")', c2, lt)
        ckt.write_formula(f"D{R}", f'=IFERROR(IF(INDEX(G{s0}:G{s1},{khop})="","",INDEX(G{s0}:G{s1},{khop})),"")', c2, "")
        ckt.write_formula(f"E{R}", f'=IF(AND(ISNUMBER(C{R}),ISNUMBER(D{R})),IF(C{R}>0,D{R}/C{R}*100,""),"")', c1, "")
        ckt.write_formula(f"F{R}", f'=IF(E{R}="","",IF(AND(E{R}>=100-{ri(adr["tol"])},E{R}<=100+{ri(adr["tol"])}),"ĐẠT","KHÔNG ĐẠT"))', cb, "")
    for i in range(n):
        t, h1, h2 = sb0 + i * HH, sb0 + 1 + i * HH, sb0 + 2 + i * HH
        s0, s1 = sb0 + 3 + i * HH, sb0 + 2 + nc + i * HH
        sc = 10 + i * HH                                     # hàng đầu các cấp của bó này trong sheet lý thuyết
        hang = tinh(i)
        ckt.merge_range(f"A{t}:E{t}", "", f["nhan"])
        ckt.write_formula(f"A{t}", f'="{i + 1}. Bó "&{csr("B", i)}', f["nhan"], f'{i + 1}. Bó {ds[i]["ten"]}')
        fm, cache = thong_tin(i)
        ckt.merge_range(f"F{t}:J{t}", "", info_fmt)
        ckt.write_formula(f"F{t}", fm, info_fmt, cache)
        for col, tx in (("A", "STT"), ("B", "Cấp lực"), ("C", "Lực kéo\n(kN)"),
                        ("D", "Chỉ số đồng hồ\nlý thuyết (MPa)"), ("E", "Chỉ số đồng hồ\nthực tế (MPa)"),
                        ("F", "ΔL lý thuyết\n(mm)"), ("G", "ΔL thực tế\n(mm)"), ("H", "% so với\nlý thuyết"),
                        ("I", "Kết luận"), ("J", "Ghi chú")):
            ckt.merge_range(f"{col}{h1}:{col}{h2}", tx, hdr)
        for kk, hg in enumerate(hang):
            r, rl = s0 + kk, sc + kk
            ckt.write(f"A{r}", kk + 1, cb)
            ckt.write_formula(f"B{r}", f"={_ref(TEN_CK, 'B' + str(rl))}", cb2, hg["fac"])
            ckt.write_formula(f"C{r}", f"={_ref(TEN_CK, 'C' + str(rl))}", c1, hg["luc"])
            ckt.write_formula(f"D{r}", f"={_ref(TEN_CK, 'D' + str(rl))}", c1, hg["mpa"])
            ckt.write_blank(f"E{r}", None, nhap)
            ckt.write_formula(f"F{r}", f"={_ref(TEN_CK, 'E' + str(rl))}", c2, hg["dl"])
            ckt.write_blank(f"G{r}", None, nhap)
            ckt.write_formula(f"H{r}", f'=IF(AND(ISNUMBER(G{r}),F{r}>0),G{r}/F{r}*100,"")', c1, "")
            ckt.write_formula(f"I{r}", f'=IF(H{r}="","",IF(AND(H{r}>=100-{ri(adr["tol"])},H{r}<=100+{ri(adr["tol"])}),"ĐẠT","KHÔNG ĐẠT"))', cb, "")
            ckt.write_blank(f"J{r}", None, nhap_t)
    cuoi = sb0 + n * HH
    for rg in (f"F7:F{6 + n}", f"I{sb0}:I{cuoi}"):
        ckt.conditional_format(rg, {"type": "cell", "criteria": "==", "value": '"ĐẠT"', "format": ok_f})
        ckt.conditional_format(rg, {"type": "cell", "criteria": "==", "value": '"KHÔNG ĐẠT"', "format": sai_f})
    ckt.set_column("A:A", 7); ckt.set_column("B:B", 16); ckt.set_column("C:E", 16)
    ckt.set_column("F:H", 14); ckt.set_column("I:I", 14); ckt.set_column("J:J", 26)
    ckt.set_landscape(); ckt.set_paper(9); ckt.fit_to_pages(1, 0)


GIAI_THICH_DAI = [
    ("1. Ý nghĩa các cột của bảng chi tiết (mỗi bó một sheet)", True),
    ("Xi, Yi, Zi: tọa độ các điểm dọc bó cáp. X là trục dọc bó, tăng dần theo thứ tự điểm; Y, Z là hai mặt phẳng còn lại.", False),
    ("Δxi, Δyi, Δzi = hiệu tọa độ điểm i so với điểm i-1;   ΔLi = √(Δxi² + Δyi² + Δzi²): chiều dài đoạn cáp.", False),
    ("Δαi = arctan(Δyi/Δxi) - arctan(Δyi-1/Δxi-1): góc đổi hướng trong mặt phẳng XY giữa hai đoạn kề nhau (đặt ở hàng i, như bảng mẫu).", False),
    ("Δβi = arctan(Δzi/Δxi) - arctan(Δzi-1/Δxi-1): góc đổi hướng trong mặt phẳng XZ giữa hai đoạn kề nhau.", False),
    ("Δ(α+β)i = √(Δαi² + Δβi²): góc đổi hướng trong không gian.", False),
    ("∑Δ(α+β)i: tổng góc đổi hướng cộng dồn từ đầu kích tới điểm i.", False),
    ("∑K.x = k × tổng chiều dài cáp từ đầu kích tới điểm i (ma sát do lệch cáp ngoài ý muốn).", False),
    ("∑μ.α = μ × ∑Δ(α+β)i (ma sát do độ cong của cáp).", False),
    ("∑(K.x + μ.α): số mũ ma sát tại điểm i.", False),
    ("PFi = P1 × e^-(∑K.x + ∑μ.α): lực căng cáp tại điểm i (P1 là lực tại đầu kích).", False),
    ("Pitb = (PFi-1 + PFi)/2: lực căng trung bình trong đoạn i.", False),
    ("Δi = Pitb × ΔLi / (Ap × Ep): độ giãn dài đoạn i. ΔL = ∑Δi, cộng riêng cho từng kích A, B.", False),
    ("", False),
    ("2. Quy ước tính", True),
    ("Đầu căng A: cộng dồn từ điểm đầu bảng tọa độ. Đầu căng B: cộng dồn từ điểm cuối. AB: hai kích căng cùng lúc.", False),
    ("Bó căng 2 đầu: lực tại mỗi điểm là giá trị lớn hơn của lực truyền từ hai đầu; chia bó tại điểm cân bằng lực (nơi hai lực bằng nhau).", False),
    ("Có thể chọn chia tại tim chiều dài ở sheet Input để khớp bảng cũ; bó không đối xứng thì lực nhảy tại điểm chia (sheet Kiểm tra cảnh báo).", False),
    ("Góc tại nút: phía kích A không tính góc nằm đúng tại nút đang xét, phía kích B có tính (đúng cách bảng Excel gốc kiểu 2 đang dùng).", False),
    ("Cáp trong kích = P1 × Lk / (Ap × Ep), mỗi kích một lần. Tụt nêm cộng mỗi kích một lần.", False),
    ("Tổng độ giãn dài khi căng = ΔL bó cáp + cáp trong kích + tụt nêm (theo từng kích và cộng cả bó).", False),
    ("Các cột phụ màu xám: Kích căng, chiều dài cộng dồn, ∑K.x và ∑Δ(α+β) từ đầu A / từ đầu B, Δi trên 1 m cáp. Chúng giúp công thức chạy được cho cả bó 1 đầu và 2 đầu.", False),
    ("", False),
    ("3. Cách đọc hai biểu đồ dưới bảng chi tiết", True),
    ("Biểu đồ trên là lực căng PFi theo trục X, biểu đồ dưới là bố trí cáp Yi, Zi theo trục X, hai biểu đồ cùng khung nên thẳng hàng theo X.", False),
    ("Chỗ cáp cong (Y hoặc Z đổi nhiều) thì ma sát lớn nên lực PFi đổi nhiều; đoạn cáp thẳng thì lực gần như phẳng. Lực nhỏ nhất nằm ở điểm cân bằng của bó căng 2 đầu.", False),
    ("", False),
    ("4. Các sheet khác", True),
    ("Input: thông số chung, kích và đồng hồ, cấp lực. Cơ sở tính toán: thông số từng bó (các sheet bó lấy số từ đây). TongHop: kết quả mọi bó.", False),
    ("Kiểm tra: cảnh báo bất thường và ghi chú thực hiện ngoài hiện trường. Bảng tính căng kéo và Bảng tính căng kéo thực tế: số lý thuyết từng cấp lực và so với số đo.", False),
]


def _viet_giai_thich(gt, wb, f) -> None:
    """Sheet Giải thích công thức: nội dung giải thích tách khỏi các sheet bó cáp."""
    nf = lambda **kw: wb.add_format(kw)
    gt.write("A1", "GIẢI THÍCH CÔNG THỨC CÁC SHEET BÓ CÁP", nf(bold=True, font_size=14))
    for j, (tx, dam) in enumerate(GIAI_THICH_DAI):
        gt.write(f"A{3 + j}", tx, nf(bold=True, font_size=12) if dam else nf(text_wrap=False))
    gt.set_column("A:A", 150)
    gt.set_landscape(); gt.set_paper(9); gt.fit_to_pages(1, 0)


GIAI_THICH = [
    "GIẢI THÍCH CÔNG THỨC (đầu căng A: cộng dồn từ điểm đầu bảng; đầu căng B: cộng dồn từ điểm cuối bảng)",
    "Δxi, Δyi, Δzi = hiệu tọa độ điểm i so với điểm i-1;   ΔLi = √(Δxi² + Δyi² + Δzi²)",
    "Δαi = arctan(Δyi/Δxi) - arctan(Δyi-1/Δxi-1): góc đổi hướng trong mặt phẳng XY giữa 2 đoạn kề nhau",
    "Δβi = arctan(Δzi/Δxi) - arctan(Δzi-1/Δxi-1): góc đổi hướng trong mặt phẳng XZ giữa 2 đoạn kề nhau",
    "Δ(α+β)i = √(Δαi² + Δβi²): góc đổi hướng trong không gian",
    "∑Δ(α+β)i = tổng góc đổi hướng cộng dồn từ đầu kích tới điểm i",
    "∑K.x = k × tổng chiều dài cáp từ đầu kích tới điểm i (ma sát do lệch cáp ngoài ý muốn)",
    "∑μ.α = μ × ∑Δ(α+β)i (ma sát do độ cong của cáp)",
    "∑(K.x + μ.α) = số mũ ma sát tại điểm i",
    "PFi = P1 × e^-(∑K.x + ∑μ.α): lực căng cáp tại điểm i (P1 là lực tại đầu kích)",
    "Pitb = (PFi-1 + PFi)/2: lực căng trung bình trong đoạn i",
    "Δi = Pitb × ΔLi / (Ap × Ep): độ giãn dài đoạn i.   ΔL = ∑Δi (cộng theo từng kích A/B)",
]


def xuat_excel(ds: list[dict], ra, don_vi: str = "m", don_vi_bang: str = "mm", cau_hinh: dict | None = None,
               chia_hai_dau: str = "can_bang") -> list[dict]:
    """Ghi file kết quả (ra: đường dẫn hoặc BytesIO). don_vi: đơn vị tọa độ nhập vào;
    don_vi_bang: đơn vị hiển thị trong bảng chi tiết ("mm" như bảng mẫu, hoặc "m").
    cau_hinh: số liệu cho sheet Input (cong_trinh, hang_muc, Ap, Ep, P1, m, k, dung_sai, cap_luc,
    kich=[{ma, loai, dong_ho, mpa=[...]}]); để trống thì lấy trung bình các bó và bỏ trống thông tin kích."""
    if don_vi_bang not in ("mm", "m"):
        raise ValueError('don_vi_bang phải là "mm" hoặc "m".')
    ket_qua = tinh_tat_ca(ds, don_vi, None, chia_hai_dau)
    fu = 1000.0 if don_vi_bang == "mm" else 1.0
    wb = xlsxwriter.Workbook(ra)
    nf = lambda **kw: wb.add_format(kw)
    cn = {"font_name": "Times New Roman"}
    f = dict(
        tieu_de=nf(bold=True, font_size=14, align="center", valign="vcenter"),
        nhan=nf(bold=True),
        nhan_e=nf(bold=True, indent=1),
        so3=nf(num_format="0.000"),
        tong=nf(bold=True, num_format="0.000", bg_color="#FFF2CC", border=1),
        dau=nf(bold=True, bg_color="#D9E1F2", border=1, text_wrap=True, align="center", valign="vcenter"),
        dau_phu=nf(bold=True, bg_color="#EDEDED", border=1, text_wrap=True, align="center", valign="vcenter", font_color="#595959"),
        nhap=nf(font_color="#0000FF"),
        nhap3=nf(font_color="#0000FF", num_format="0.000"),
        nhap4=nf(font_color="#0000FF", num_format="0.0000"),
        giua=nf(align="center"),
        nhan_tk=nf(bold=True, border=1),
        lk=nf(font_color="#008000"), lk1=nf(font_color="#008000", num_format="0.0"),
        lk3=nf(font_color="#008000", num_format="0.000"), lk4=nf(font_color="#008000", num_format="0.0000"),
        lk5=nf(font_color="#008000", num_format="0.00000"),
        ghi_chu=nf(font_size=10),
        ghi_chu_dau=nf(font_size=10, bold=True, font_color="#C00000"),
    )
    ng = {"mm": "0", "m": "0.000"}[don_vi_bang]
    dai = {"mm": "0.0", "m": "0.0000"}[don_vi_bang]
    so = {k: nf(num_format=v) for k, v in dict(
        toa=ng, dai=dai, a3="0.000", a4="0.0000", p2="0.00").items()}
    toa_in = nf(font_color="#0000FF", num_format=ng)
    phu = {k: nf(num_format=v, font_color="#595959") for k, v in dict(a4="0.0000", dai=dai).items()}
    phu_c = nf(font_color="#595959", align="center")
    ch = _cau_hinh(ds, cau_hinh)
    ch["chia_text"] = "Điểm cân bằng lực" if chia_hai_dau == "can_bang" else "Tim chiều dài"
    da_dung: set = set()
    ten_sheets = [_ten_sheet(b["ten"], da_dung) for b in ds]
    wi = wb.add_worksheet(TEN_INPUT)
    cs = wb.add_worksheet(TEN_CS)
    gt_ws = wb.add_worksheet(TEN_GT)
    hdr_tk = f["dau"]
    tong_hop = wb.add_worksheet("TongHop")
    kt = wb.add_worksheet(TEN_KT)
    ck = wb.add_worksheet(TEN_CK)
    ckt = wb.add_worksheet(TEN_CK_TT)
    adr = _viet_input(wi, wb, f, ch)
    _viet_giai_thich(gt_ws, wb, f)
    CS_R0 = 17                                   # hàng đầu tiên của bảng thông số trong sheet cơ sở tính toán
    _viet_co_so(cs, wb, f, len(ds), CS_R0)
    ngoai_m = (lambda v: float(v)) if don_vi == "m" else (lambda v: float(v) / 1000.0)
    fu_s, he_s = str(int(fu)), str(int(1e6 / fu))

    for idx, (b, kqr) in enumerate(zip(ds, ket_qua)):
        kq, t = kqr["kq"], kqr["kq"].bang
        n = len(t)
        ten_sh = ten_sheets[idx]
        kqr["sheet"] = ten_sh
        ws = wb.add_worksheet(ten_sh)
        r0, r1 = 16, 15 + n                       # hàng đầu / hàng cuối của bảng (1-based)
        ng_A, ng_B = ngoai_m(b.get("ngoai_A", 0.0)), ngoai_m(b.get("ngoai_B", 0.0))
        v = _tinh_bang(t, b, fu, ng_A, ng_B)

        ws.merge_range("A1:R1", "BẢNG TÍNH ĐỘ GIÃN DÀI CÁP DỰ ỨNG LỰC DỌC CẦU", f["tieu_de"])
        r_cs = CS_R0 + idx                                     # hàng của bó này trong sheet cơ sở tính toán
        q = lambda col: "=" + _ref(TEN_CS, f"{col}{r_cs}")
        # ghi bảng thông số vào sheet cơ sở tính toán (ô nhập, chữ xanh)
        ct = nf(font_color="#0000FF", border=1, align="center")
        cn = lambda nfm: nf(font_color="#0000FF", border=1, num_format=nfm)
        cs.write(f"A{r_cs}", idx + 1, nf(border=1, align="center"))
        cs.write(f"B{r_cs}", b["ten"], ct); cs.write(f"C{r_cs}", b["loai"], ct); cs.write(f"D{r_cs}", b["dau_cang"], ct)
        lien_ket = nf(font_color="#008000", border=1, num_format="0.000")
        for col, val, fm, kc in (("E", b["Ap"], "0.000", "Ap"), ("F", b["Ep"], "0.000", "Ep"), ("G", b["P1"], "0.000", "P1"),
                                 ("H", b["m"], "0.000", "m"), ("I", b["k"], "0.00000", "k")):
            if abs(val - ch[kc]) <= 1e-9 * max(1.0, abs(val)):          # bằng giá trị chung: liên kết về sheet Input
                cs.write_formula(f"{col}{r_cs}", "=" + _ref(TEN_INPUT, adr[kc]),
                                 nf(font_color="#008000", border=1, num_format=fm), val)
            else:                                                       # khác: giữ số riêng của bó
                cs.write(f"{col}{r_cs}", val, cn(fm))
        for col, val, fm in (("J", b["Lk"], "0.0"), ("K", b["tut_nem"], "0.00"), ("L", ng_A, "0.000"), ("M", ng_B, "0.000")):
            cs.write(f"{col}{r_cs}", val, cn(fm))
        if b.get("ma_kich"):
            cs.write(f"N{r_cs}", b["ma_kich"], ct)
        else:                                                           # để trống = kích số 1 trong sheet Input
            cs.write_formula(f"N{r_cs}", "=" + f'IF({_ref(TEN_INPUT, adr["ma_dau"])}="","",{_ref(TEN_INPUT, adr["ma_dau"])})',
                             nf(font_color="#008000", border=1, align="center"), ch["kich"][0]["ma"])
        cs.write_url(f"O{r_cs}", f"internal:{_ref(ten_sh, 'A1')}", string=ten_sh, cell_format=nf(font_color="#0563C1", underline=1, border=1))
        rng = lambda c: f"{c}{r0}:{c}{r1}"
        hm = _ref(TEN_INPUT, "$E$4")
        do_f = nf(font_color="#FF0000", bold=True, align="center")
        vien = nf(bold=True, border=1)
        vien_p = nf(bold=True, border=1, align="center")

        def o(vung, noi_dung, fmt, cong_thuc=None, gia_tri=None):
            """Ghi một ô hoặc vùng ô gộp; có công thức thì ghi công thức kèm giá trị tính sẵn."""
            dau_o = vung.split(":")[0]
            if ":" in vung and vung.split(":")[0] != vung.split(":")[1]:
                ws.merge_range(vung, "", fmt)
            if cong_thuc:
                ws.write_formula(dau_o, cong_thuc, fmt, gia_tri)
            else:
                ws.write(dau_o, noi_dung, fmt)

        # ---- thông tin chung (giống bảng mẫu)
        o("A3:H3", "", f["nhan"], f'=IF({hm}="","",{hm})', ch["hang_muc"])
        o("A4:C4", "Tên bó cáp:", f["nhan"]); o("D4", "", do_f, q("B"), b["ten"])
        o("A5:C5", "Số đầu căng", f["nhan"]); o("D5", "", do_f, '=IF(D6="AB",2,1)', kqr["so_kich"])
        o("A6:C6", "Đầu căng (A/B/AB)", f["nhan"]); o("D6", "", do_f, q("D"), b["dau_cang"])
        ghi_chu_dau = (f"(căng 2 đầu cùng lúc; nửa B bắt đầu từ điểm {kq.diem_chuyen + 1})" if kq.diem_chuyen is not None
                       else f"(căng từ đầu {b['dau_cang']})")
        o("E6:J6", "", f["ghi_chu"], f'=IF(D6="AB","(căng 2 đầu cùng lúc; nửa B bắt đầu từ điểm "&(COUNTIF({rng("S")},"A")+1)&")",'
                                     '"(căng từ đầu "&D6&")")', ghi_chu_dau)
        # ---- bảng thông số bó cáp
        o("A8:C8", "Loại cáp", hdr_tk); o("D8:E8", "Ap (mm²)", hdr_tk); o("F8:G8", "Ep (N/mm2)", hdr_tk)
        o("H8", "P1 (kN)", hdr_tk); o("I8", "m", hdr_tk); o("J8", "k (1/m)", hdr_tk)
        lkb = lambda fm: nf(font_color="#008000", border=1, align="center", num_format=fm)
        o("A9:C9", "", lkb("@"), q("C"), b["loai"]); o("D9:E9", "", lkb("0.00"), q("E"), b["Ap"])
        o("F9:G9", "", lkb("0"), q("F"), b["Ep"]); o("H9", "", lkb("0"), q("G"), b["P1"])
        o("I9", "", lkb("0.00"), q("H"), b["m"]); o("J9", "", lkb("0.00000"), q("I"), b["k"])
        o("A11:C11", "Cáp trong kích Lk (mm)", hdr_tk); o("D11:E11", "Tụt nêm (mm)", hdr_tk)
        o("F11:G11", "Ngoài BT phía A (m)", hdr_tk); o("H11:I11", "Ngoài BT phía B (m)", hdr_tk)
        o("A12:C12", "", lkb("0.0"), q("J"), b["Lk"]); o("D12:E12", "", lkb("0.00"), q("K"), b["tut_nem"])
        o("F12:G12", "", lkb("0.000"), q("L"), ng_A); o("H12:I12", "", lkb("0.000"), q("M"), ng_B)
        ws.set_row(10, 30); ws.set_row(7, 20)
        # ---- kết quả chính (giống bảng mẫu): L, Δ1, Δ2, ΔL, ΔL/L
        hai = b["dau_cang"] == "AB"
        d1 = kq.dL_B if b["dau_cang"] == "B" else kq.dL_A
        kqs_ = [
            (3, "Tổng chiều dài bó cáp", "L =", f"=SUM({rng('H')})/{fu_s}", kq.chieu_dai / 1000, "(m)", "0.000"),
            (4, "Độ giãn dài khi căng đầu thứ nhất", "Δ1 =", '=IF(D6="B",Q10,P10)', d1, "(mm)", "0.000"),
            (6, "Tổng độ giãn dài tính toán", "ΔL =", "=R10", kq.dL_tong, "(mm)", "0.000"),
            (7, "Tỉ lệ giãn dài", "ΔL/L =", "=R10/(Q3*1000)", kq.dL_tong / kq.chieu_dai, "(mm/mm)", "0.0000"),
        ]
        for rr, nh, ky, fo, gt, dv, fm in kqs_:
            o(f"L{rr}:O{rr}", nh, vien); o(f"P{rr}", ky, vien_p)
            o(f"Q{rr}", "", nf(bold=True, border=1, num_format=fm, align="right"), fo, gt); o(f"R{rr}", dv, vien_p)
        o("L5:O5", "", vien, '=IF(D6="AB","Độ giãn dài khi căng đầu thứ hai","")', "Độ giãn dài khi căng đầu thứ hai" if hai else "")
        o("P5", "", vien_p, '=IF(D6="AB","Δ2 =","")', "Δ2 =" if hai else "")
        o("Q5", "", nf(bold=True, border=1, num_format="0.000", align="right"), '=IF(D6="AB",Q10,"")', kq.dL_B if hai else "")
        o("R5", "", vien_p, '=IF(D6="AB","(mm)","")', "(mm)" if hai else "")
        # ---- độ giãn dài theo từng kích (để in dùng cho thi công)
        coA, coB = b["dau_cang"] in ("A", "AB"), b["dau_cang"] in ("B", "AB")
        cA_f, cB_f = 'OR(D6="A",D6="AB")', 'OR(D6="B",D6="AB")'
        tong_f = nf(bold=True, num_format="0.000", bg_color="#FFF2CC", border=1)
        so_b = nf(border=1, num_format="0.000")
        o("L9:O9", "ĐỘ GIÃN DÀI THEO TỪNG KÍCH (mm)", hdr_tk)
        for col, tx in (("P", "Kích A"), ("Q", "Kích B"), ("R", "Tổng")):
            o(f"{col}9", tx, hdr_tk)
        hang_tk = [
            (10, "ΔL bó cáp trong dầm", f'=SUMIF({rng("S")},"A",{rng("R")})', f'=SUMIF({rng("S")},"B",{rng("R")})', kq.dL_A, kq.dL_B),
            (11, "Cáp trong kích", f"=IF({cA_f},H9*A12/(D9*F9)*1000,0)", f"=IF({cB_f},H9*A12/(D9*F9)*1000,0)",
             kqr["d_kich_1"] if coA else 0.0, kqr["d_kich_1"] if coB else 0.0),
            (12, "Tụt nêm", f"=IF({cA_f},D12,0)", f"=IF({cB_f},D12,0)",
             b["tut_nem"] if coA else 0.0, b["tut_nem"] if coB else 0.0),
        ]
        for rr, nh, fa, fb, va, vb in hang_tk:
            o(f"L{rr}:O{rr}", nh, vien)
            o(f"P{rr}", "", so_b, fa, va); o(f"Q{rr}", "", so_b, fb, vb); o(f"R{rr}", "", so_b, f"=P{rr}+Q{rr}", va + vb)
        o("L13:O13", "TỔNG ĐỘ GIÃN DÀI KHI CĂNG", vien)
        o("P13", "", tong_f, "=P10+P11+P12", kqr["tong_A"]); o("Q13", "", tong_f, "=Q10+Q11+Q12", kqr["tong_B"])
        o("R13", "", tong_f, "=P13+Q13", kqr["tong"])
        o("L14:R14", "Hành trình kích thi công = số của kích đó. Bó căng 2 đầu: mỗi kích có cáp trong kích và tụt nêm riêng. "
                     "Giải thích công thức xem sheet \"Giải thích công thức\".", f["ghi_chu"])

        tieu_de = ["Điểm\nđo", f"Xi\n({don_vi_bang})", f"Yi\n({don_vi_bang})", f"Zi\n({don_vi_bang})",
                   f"Δxi\n({don_vi_bang})", f"Δyi\n({don_vi_bang})", f"Δzi\n({don_vi_bang})",
                   f"ΔLi\n({don_vi_bang})", "Δαi\n(Rad)", "Δβi\n(Rad)", "Δ(α+β)i\n(Rad)",
                   "∑Δ(α+β)i\n(Rad)", "∑K.x", "∑μ.α", "∑(K.x+μ.α)", "PFi\n(kN)", "Pitb\n(kN)", "Δi\n(mm)"]
        phu_td = ["Kích căng\n(cột phụ)", f"Chiều dài\ncộng dồn ({don_vi_bang})\n(cột phụ)",
                  "∑K.x\ntừ đầu A\n(cột phụ)", "∑K.x\ntừ đầu B\n(cột phụ)",
                  "∑Δ(α+β)\ntừ đầu A\n(cột phụ)", "∑Δ(α+β)\ntừ đầu B\n(cột phụ)",
                  "Δi trên 1 m\ncáp (mm/m)\n(cột phụ)"]
        ws.set_row(14, 48)
        for j, tx in enumerate(tieu_de):
            ws.write(14, j, tx, f["dau"])
        for j, tx in enumerate(phu_td):
            ws.write(14, 18 + j, tx, f["dau_phu"])

        for i in range(n):
            R = r0 + i
            ws.write(f"A{R}", i + 1, f["giua"])
            for col, val in zip("BCD", v["p"][i]):
                ws.write(f"{col}{R}", float(val), toa_in)
            if i > 0:
                for col, src, val in zip("EFG", "BCD", v["d"][i]):
                    ws.write_formula(f"{col}{R}", f"={src}{R}-{src}{R-1}", so["dai"], float(val))
                ws.write_formula(f"H{R}", f"=SQRT(E{R}^2+F{R}^2+G{R}^2)", so["dai"], float(v["H"][i]))
                if i == 1:
                    ws.write(f"I{R}", 0, so["a3"]); ws.write(f"J{R}", 0, so["a3"])
                else:
                    ws.write_formula(f"I{R}", f"=ATAN(F{R}/E{R})-ATAN(F{R-1}/E{R-1})", so["a3"], float(v["al"][i]))
                    ws.write_formula(f"J{R}", f"=ATAN(G{R}/E{R})-ATAN(G{R-1}/E{R-1})", so["a3"], float(v["be"][i]))
                ws.write_formula(f"K{R}", f"=SQRT(I{R}^2+J{R}^2)", so["a4"], float(v["K"][i]))
                ws.write_formula(f"Q{R}", f"=(P{R-1}+P{R})/2", so["p2"], float(v["Q"][i]))
                ws.write_formula(f"R{R}", f"=Q{R}*H{R}*{he_s}/($D$9*$F$9)", so["p2"], float(v["R"][i]))
            else:
                ws.write(f"R{R}", 0, so["p2"])
            # --- cột phụ: kích căng và chiều dài cộng dồn
            ws.write_formula(f"S{R}", f'=IF($D$6="A","A",IF($D$6="B","B",IF({_ref(TEN_INPUT, adr["chia"])}="Tim chiều dài",'
                             f'IF(T{R}>$Q$3*{fu_s}*(0.5+0.000001),"B","A"),IF(U{R}+$I$9*W{R}>V{R}+$I$9*X{R},"B","A"))))',
                             phu_c, str(v["kich"][i]))
            ws.write_formula(f"T{R}", "=0" if i == 0 else f"=T{R-1}+H{R}", phu["dai"], float(v["T"][i]))
            # --- cột phụ: cộng dồn từ đầu A (xuống dưới) và từ đầu B (lên trên)
            ws.write_formula(f"U{R}", "=$J$9*$F$12" if i == 0 else f"=U{R-1}+$J$9/{fu_s}*H{R}", phu["a4"], float(v["U"][i]))
            ws.write_formula(f"V{R}", "=$J$9*$H$12" if i == n - 1 else f"=V{R+1}+$J$9/{fu_s}*H{R+1}", phu["a4"], float(v["V"][i]))
            ws.write_formula(f"W{R}", "=0" if i == 0 else f"=W{R-1}+K{R}", phu["a4"], float(v["W"][i]))
            ws.write_formula(f"X{R}", "=0" if i == n - 1 else f"=X{R+1}+K{R+1}", phu["a4"], float(v["X"][i]))
            if i > 0:
                ws.write_formula(f"Y{R}", f'=IF(H{R}>0,R{R}/(H{R}/{fu_s}),"")', phu["a4"], float(v["EPS"][i]))
            # --- các cột chính theo bảng mẫu
            ws.write_formula(f"L{R}", f'=IF(S{R}="A",W{R},X{R})', so["a4"], float(v["L"][i]))
            ws.write_formula(f"M{R}", f'=IF(S{R}="A",U{R},V{R})', so["a4"], float(v["M"][i]))
            ws.write_formula(f"N{R}", f"=$I$9*L{R}", so["a4"], float(v["N"][i]))
            ws.write_formula(f"O{R}", f"=M{R}+N{R}", so["a4"], float(v["O"][i]))
            ws.write_formula(f"P{R}", f"=$H$9*EXP(-O{R})", so["p2"], float(v["P"][i]))
        ws.set_column("A:A", 8); ws.set_column("B:D", 11)
        ws.set_column("E:R", 12); ws.set_column("S:X", 13)
        ws.freeze_panes(15, 1)
        ymin = math.floor(float(v["P"].min()) * 0.98 / 10.0) * 10.0
        luoi = {"visible": True, "line": {"color": "#D9D9D9"}}
        khung = {"layout": {"x": 0.075, "y": 0.13, "width": 0.9, "height": 0.6}}   # cùng khung để hai biểu đồ thẳng hàng theo X
        c1 = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
        c1.add_series({"name": "PFi (kN)", "categories": [ten_sh, r0 - 1, 1, r1 - 1, 1],
                       "values": [ten_sh, r0 - 1, 15, r1 - 1, 15], "marker": {"type": "circle", "size": 4}})
        c1.set_title({"name": f"Lực căng PFi dọc trục X - {b['ten']}", "name_font": {"size": 11}})
        c1.set_x_axis({"name": f"Xi ({don_vi_bang})", "major_gridlines": luoi})
        c1.set_y_axis({"name": "PFi (kN)", "min": ymin, "major_gridlines": luoi})
        c1.set_legend({"none": True}); c1.set_plotarea(khung); c1.set_size({"width": 900, "height": 300})
        ws.insert_chart(f"A{r1 + 3}", c1)
        c2 = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
        c2.add_series({"name": f"Yi ({don_vi_bang})", "categories": [ten_sh, r0 - 1, 1, r1 - 1, 1],
                       "values": [ten_sh, r0 - 1, 2, r1 - 1, 2], "marker": {"type": "circle", "size": 4}})
        c2.add_series({"name": f"Zi ({don_vi_bang})", "categories": [ten_sh, r0 - 1, 1, r1 - 1, 1],
                       "values": [ten_sh, r0 - 1, 3, r1 - 1, 3], "marker": {"type": "diamond", "size": 4}})
        c2.set_title({"name": f"Bố trí cáp theo trục Y, Z dọc trục X - {b['ten']}", "name_font": {"size": 11}})
        c2.set_x_axis({"name": f"Xi ({don_vi_bang})", "major_gridlines": luoi})
        c2.set_y_axis({"name": f"Yi, Zi ({don_vi_bang})", "major_gridlines": luoi})
        c2.set_legend({"position": "bottom"}); c2.set_plotarea(khung); c2.set_size({"width": 900, "height": 300})
        ws.insert_chart(f"A{r1 + 3 + 16}", c2)
        ws.set_landscape(); ws.set_paper(8); ws.fit_to_pages(1, 0); ws.repeat_rows(14)
        ws.set_h_pagebreaks([r1 + 2])                                   # hai biểu đồ in chung một trang   # in A3 ngang, 1 trang rộng

    for b, r in zip(ds, ket_qua):
        r["goi_y"] = goi_y_hien_truong(b, don_vi, ch["cap_luc"][0], ch["cap_luc"])
    _viet_kiem_tra(kt, wb, f, ds, ket_qua, ten_sheets)
    _viet_cang_keo(wb, f, ck, ckt, ds, ket_qua, ten_sheets, ch, adr, CS_R0)

    # ---- sheet tổng hợp (công thức liên kết sang từng sheet bó)
    tieu = ["TT", "Tên bó", "Loại cáp", "Đầu căng", "Chiều dài (m)", "ΔL kích A (mm)",
            "ΔL kích B (mm)", "ΔL bó cáp (mm)", "ΔL cáp trong kích (mm)", "Tụt nêm (mm)",
            "TỔNG ΔL (mm)", "Tổng kích A\n(mm)", "Tổng kích B\n(mm)", "ΔL bó / L (%)", "Kiểm tra"]
    tong_hop.write("A1", "TỔNG HỢP ĐỘ GIÃN DÀI CÁP DỰ ỨNG LỰC", f["tieu_de"])
    tong_hop.set_row(2, 32)
    for j, tx in enumerate(tieu):
        tong_hop.write(2, j, tx, f["dau"])
    for i, (b, kqr) in enumerate(zip(ds, ket_qua)):
        R = 4 + i
        sh, kq = kqr["sheet"], kqr["kq"]
        tong_hop.write(f"A{R}", i + 1)
        tong_hop.write_formula(f"B{R}", "=" + _ref(sh, "D4"), None, b["ten"])
        tong_hop.write_formula(f"C{R}", "=" + _ref(sh, "A9"), None, b["loai"])
        tong_hop.write_formula(f"D{R}", "=" + _ref(sh, "D6"), f["giua"], b["dau_cang"])
        for col, o, val in (("E", "Q3", kq.chieu_dai / 1000), ("F", "P10", kq.dL_A),
                            ("G", "Q10", kq.dL_B), ("H", "R10", kq.dL_tong),
                            ("I", "R11", kqr["d_kich"]), ("J", "R12", kqr["tut_tong"]),
                            ("K", "R13", kqr["tong"]), ("L", "P13", kqr["tong_A"]), ("M", "Q13", kqr["tong_B"]),
                            ("N", "Q7*100", kq.bien_dang)):                  # ΔL/L đổi sang %
            tong_hop.write_formula(f"{col}{R}", "=" + _ref(sh, o),
                                   f["tong"] if col == "K" else f["so3"], val)
        tong_hop.write_url(f"O{R}", f"internal:{_ref(TEN_KT, 'A1')}", string=kqr["trang_thai"],
                           cell_format=wb.add_format({"align": "center", "border": 1}))
    for crit, bg, fc in ((OK, "#C6EFCE", "#006100"), (CANH_BAO, "#FFEB9C", "#9C5700"), (LOI, "#FFC7CE", "#9C0006")):
        tong_hop.conditional_format(f"O4:O{3 + len(ds)}", {"type": "cell", "criteria": "==", "value": f'"{crit}"',
                                                       "format": wb.add_format({"bg_color": bg, "font_color": fc, "bold": True})})
    tong_hop.set_column("A:A", 5); tong_hop.set_column("B:C", 16)
    tong_hop.set_column("D:O", 15)
    tong_hop.freeze_panes(3, 2)
    tong_hop.set_landscape(); tong_hop.set_paper(9); tong_hop.fit_to_pages(1, 0)
    tong_hop.activate()
    wb.close()
    return ket_qua


# ----------------------------------------------------------------- dòng lệnh
def main(argv: list[str]) -> None:
    if len(argv) >= 2 and argv[0] == "--mau":
        tao_template(argv[1])
        print("Đã tạo file mẫu:", argv[1])
        return
    if len(argv) < 2:
        print(__doc__)
        return
    don_vi = "mm" if "--mm" in argv else "m"
    don_vi_bang = "m" if "--bang-m" in argv else "mm"
    ds = doc_nhap_lieu(argv[0])
    kqs = xuat_excel(ds, argv[1], don_vi, don_vi_bang)
    for r in kqs:
        print(f'{r["ten"]:<12} ΔL bó = {r["kq"].dL_tong:9.3f} mm | tổng = {r["tong"]:9.3f} mm')
    print("Đã xuất:", argv[1])


if __name__ == "__main__":
    main(sys.argv[1:])
