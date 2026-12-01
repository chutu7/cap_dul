"""Phần lõi tính độ giãn dài cáp dự ứng lực (hậu căng) có xét ma sát.

Quy ước (giống bảng Excel gốc kiểu 1):
- Tọa độ X là trục dọc cầu, phải tăng dần dọc bó cáp. Y và Z là hai mặt phẳng
  còn lại: góc đổi hướng α tính trong mặt phẳng XY, β trong mặt phẳng XZ,
  góc đổi hướng tại một nút = sqrt(Δα² + Δβ²).
- Lực tại điểm i:  P_i = P1 · exp(-(μ·Σα + k·ΣL)), cộng dồn từ đầu kích.
- Độ giãn dài đoạn j:  ΔL_j = P_tb · L_j / (Ap · Ep), P_tb = trung bình lực hai đầu đoạn.
- dau_cang = "A": căng từ điểm đầu bảng; "B": căng từ điểm cuối bảng;
  "AB": căng 2 đầu cùng lúc. chia_hai_dau="can_bang" (mặc định): chia tại điểm cân bằng lực, nơi lực
  truyền từ hai đầu bằng nhau (đúng khi bó không đối xứng qua tim). chia_hai_dau="tim": chia tại tim
  chiều dài (nút đầu tiên có chiều dài cộng dồn từ A > L/2 thuộc nửa B), như các bảng cũ; với bó
  không đối xứng thì lực bị nhảy tại điểm chia và độ giãn dài từng kích sai lệch nhiều.

quy_uoc_bang_cu=True: phía B cộng dồn lệch 1 hàng như bảng Excel gốc kiểu 1 cũ, chỉ
dùng để đối chiếu số với hồ sơ đã nộp. Mặc định False (lực tại đầu kích = P1).

ngoai_A, ngoai_B: chiều dài đoạn cáp thẳng nằm ngoài bê tông, từ điểm đầu/điểm
cuối của bảng tọa độ (mặt bê tông) đến vị trí kích, cùng đơn vị với tọa độ. Lực P1
đặt tại kích nên lực tại điểm đầu/cuối của bảng nhỏ hơn P1: P = P1·exp(-k·đoạn ngoài).
Độ giãn dài của đoạn ngoài bê tông không tính ở đây (đã nằm trong "cáp trong kích").

he_so_goc_nut: tỉ lệ góc đổi hướng nằm ngay tại nút được tính vào lực của nút đó.
  None (mặc định) = đúng cách các bảng gốc đang tính: căng từ điểm đầu (A) dùng 0 như bảng
  trong ảnh mẫu, căng từ điểm cuối (B) dùng 1 như bảng Excel gốc kiểu 2 (khớp số tới 4 chữ số thập
  phân). Có thể ép số khác, vd 0.5 = cách chính xác nhất theo từng đoạn. Các cách chỉ lệch
  nhau khoảng 0,1% độ giãn dài.

Đơn vị: Ap [mm²], Ep [MPa = N/mm²], P1 [kN], k [1/m], μ không thứ nguyên.
Tọa độ mặc định MÉT (don_vi="mm" nếu nhập mm). Kết quả ΔL tính bằng mm.
"""

from dataclasses import dataclass

import math

import numpy as np
import pandas as pd


@dataclass
class KetQua:
    bang: pd.DataFrame        # bảng chi tiết từng điểm
    dL_A: float               # độ giãn dài kích A (mm); 0 nếu không căng đầu A
    dL_B: float               # độ giãn dài kích B (mm); 0 nếu không căng đầu B
    dL_tong: float            # tổng độ giãn dài bó (mm)
    chieu_dai: float          # chiều dài bó cáp (mm)
    bien_dang: float          # ΔL / L (%)
    diem_chuyen: int | None   # chỉ số nút đầu tiên của nửa B (chỉ khi "AB")
    chia_hai_dau: str | None = None   # "can_bang" hoặc "tim" (chỉ khi "AB")


def _doc_toa_do(toa_do, don_vi: str) -> np.ndarray:
    """Đổi đầu vào (DataFrame có cột X,Y,Z hoặc mảng n×3) sang mảng mm."""
    if isinstance(toa_do, pd.DataFrame):
        toa_do = toa_do[["X", "Y", "Z"]].to_numpy(dtype=float)
    p = np.asarray(toa_do, dtype=float)
    if p.ndim != 2 or p.shape[1] != 3 or p.shape[0] < 2:
        raise ValueError("Tọa độ phải có dạng n×3 (X, Y, Z) với n >= 2 điểm.")
    if don_vi == "m":
        p = p * 1000.0
    elif don_vi != "mm":
        raise ValueError('don_vi phải là "mm" hoặc "m".')
    if np.any(np.diff(p[:, 0]) <= 0):
        raise ValueError("X phải tăng dần dọc bó cáp (có điểm trùng hoặc đi ngược).")
    return p


def tinh_gian_dai(toa_do, Ap, Ep, P1, m, k, dau_cang="A", don_vi="m",
                  quy_uoc_bang_cu=False, ngoai_A=0.0, ngoai_B=0.0,
                  he_so_goc_nut=None, chia_hai_dau="can_bang") -> KetQua:
    if min(Ap, Ep, P1) <= 0 or m < 0 or k < 0:
        raise ValueError("Ap, Ep, P1 phải > 0; m, k phải >= 0.")
    if dau_cang not in ("A", "B", "AB"):
        raise ValueError('dau_cang phải là "A", "B" hoặc "AB".')
    if chia_hai_dau not in ("can_bang", "tim"):
        raise ValueError('chia_hai_dau phải là "can_bang" hoặc "tim".')

    p = _doc_toa_do(toa_do, don_vi)
    n = len(p)
    k_mm = k / 1000.0                                  # 1/m -> 1/mm
    if ngoai_A < 0 or ngoai_B < 0:
        raise ValueError("Đoạn cáp ngoài bê tông phải >= 0.")
    he_so = 1000.0 if don_vi == "m" else 1.0
    ra_A, ra_B = ngoai_A * he_so, ngoai_B * he_so      # mm

    d = np.diff(p, axis=0)                             # d[j-1] = nút j-1 -> j
    H = np.r_[0.0, np.linalg.norm(d, axis=1)]          # H[j]: chiều dài đoạn kết thúc tại nút j
    tan_a = d[:, 1] / d[:, 0]                          # độ dốc mặt phẳng XY
    tan_b = d[:, 2] / d[:, 0]                          # độ dốc mặt phẳng XZ
    # goc[q]: góc đổi hướng tại nút q (q = 1..n-2), 0 ở hai đầu
    goc = np.zeros(n)
    al1 = np.zeros(n)                                  # Δ góc mặt phẳng XY tại nút
    al2 = np.zeros(n)                                  # Δ góc mặt phẳng XZ tại nút
    if n > 2:
        al1[1:-1] = np.diff(np.arctan(tan_a))
        al2[1:-1] = np.diff(np.arctan(tan_b))
        goc[1:-1] = np.hypot(al1[1:-1], al2[1:-1])

    # Số mũ ma sát cộng dồn từ A: các đoạn 1..i và các góc tại nút 1..i-1
    cA = np.cumsum(k_mm * H) + m * np.r_[0.0, np.cumsum(goc)[:-1]]
    cA = cA + k_mm * ra_A      # đoạn thẳng từ kích đến mặt bê tông đầu A
    # Cộng dồn từ B (đối xứng): các đoạn i+1..n-1 và các góc tại nút i+1..n-2
    rk = np.cumsum((k_mm * H)[::-1])[::-1]
    rg = np.cumsum(goc[::-1])[::-1]
    if quy_uoc_bang_cu:
        # Như bảng Excel cũ: phía B cộng dồn lệch 1 hàng (tính cả đoạn và góc
        # nằm "sau lưng" điểm đang xét) nên lực tại đầu kích B < P1.
        cB = rk + m * np.r_[rg[0], rg[:-1]]
    else:
        cB = (rk - k_mm * H) + m * (rg - goc)
    cB = cB + k_mm * ra_B      # đoạn thẳng từ kích đến mặt bê tông đầu B

    s = np.cumsum(H)                                   # chiều dài cộng dồn từ A
    diem_chuyen = None
    if dau_cang == "A":
        c, kich = cA, np.full(n, "A")
    elif dau_cang == "B":
        c, kich = cB, np.full(n, "B")
    else:
        if n < 3:
            raise ValueError("Căng 2 đầu cần ít nhất 3 điểm.")
        if chia_hai_dau == "tim":
            # chia tại tim chiều dài: nút nằm đúng tim bó (sai số 1e-6·L) thuộc nửa A
            diem_chuyen = int(np.argmax(s > s[-1] / 2.0 + 1e-6 * s[-1]))
        else:
            # chia tại điểm cân bằng lực: nơi lực truyền từ đầu A bằng lực truyền từ đầu B (lực nhỏ nhất,
            # "điểm không chuyển vị"). Hai kích căng cùng lúc nên lực mỗi điểm là giá trị lớn hơn của hai phía.
            hA, hB = (0.0, 1.0) if he_so_goc_nut is None else (float(he_so_goc_nut),) * 2
            vuot = np.where(cA + m * hA * goc > cB + m * hB * goc + 1e-12)[0]       # phía A đã mất nhiều hơn phía B
            diem_chuyen = int(vuot[0]) if len(vuot) else n - 1
            diem_chuyen = min(max(diem_chuyen, 1), n - 1)
        la_B = np.arange(n) >= diem_chuyen
        c = np.where(la_B, cB, cA)
        kich = np.where(la_B, "B", "A")

    # phần góc đổi hướng nằm ngay tại nút đang xét được tính vào lực của nút với hệ số he_so_goc_nut
    if he_so_goc_nut is None:                          # tự động: như bảng gốc (căng từ A: 0, từ B: 1)
        he_so = np.where(kich == "B", 1.0, 0.0)
    else:
        he_so = he_so_goc_nut
    c = c + m * he_so * goc
    P = P1 * np.exp(-c)                                # lực tại từng nút (kN)
    P_tb = np.r_[0.0, (P[:-1] + P[1:]) / 2.0]
    dL = P_tb * H / (Ap * Ep) * 1000.0                 # mm, đoạn kết thúc tại nút i

    dL_A = float(dL[kich == "A"].sum())
    dL_B = float(dL[kich == "B"].sum())
    chieu_dai = float(H.sum())
    dL_tong = dL_A + dL_B

    bang = pd.DataFrame({
        "Diem": np.arange(1, n + 1),
        "X": p[:, 0], "Y": p[:, 1], "Z": p[:, 2],
        "dX": np.r_[0.0, d[:, 0]], "dY": np.r_[0.0, d[:, 1]], "dZ": np.r_[0.0, d[:, 2]],
        "L_doan": H, "Alpha1": al1, "Alpha2": al2, "Goc_nut": goc,
        "S": s, "cA": cA, "cB": cB, "So_mu": c,
        "P": P, "P_tb": P_tb, "dL_doan": dL, "Kich": kich,
    })
    return KetQua(bang, dL_A, dL_B, dL_tong, chieu_dai,
                  dL_tong / chieu_dai * 100.0, diem_chuyen, chia_hai_dau if dau_cang == "AB" else None)


def trinh_tu_kich(toa_do, Ap, Ep, P1, m, k, don_vi="m", ngoai_A=0.0, ngoai_B=0.0, f0=0.2,
                  cap_luc=(0.2, 0.4, 0.6, 0.8, 1.0, 1.05), he_so_goc_nut=None, dan_ep=None, cap_ep=None):
    """Độ giãn dài của từng kích khi căng 2 đầu theo các trình tự khác nhau (chỉ phần bó cáp, tính từ
    cấp lực đầu f0·P1 tới P1; chưa cộng cáp trong kích và tụt nêm).

    Tổng hai kích không phụ thuộc trình tự, còn độ giãn dài từng kích thì phụ thuộc. Mô hình: lực đã
    có tại mỗi điểm là F; khi một kích kéo đầu của nó tới lực T thì lực mới là max(F, T·e^-(ma sát từ
    đầu đó)), phần cáp bị kéo trượt về phía kích đó và hành trình kích bằng độ tăng biến dạng của phần
    đó. Điểm xuất phát là cả hai kích đã ở cấp f0 (căng đồng thời).

    Trả về dict: tong, dong_thoi, a_truoc, b_truoc (mỗi cái là (ΔA, ΔB)), dan_truoc ("A"/"B"/None),
    cap_dan_truoc (hệ số của P1 để hai kích bằng nhau), cap_chon (cấp lực chọn trong cap_luc), ket_qua_cap_chon,
    diem_can_bang (số thứ tự điểm đầu nửa B), x_can_bang_m (cách đầu A, m), L_m, ton_hao_can_bang.
    dan_ep và cap_ep (tùy chọn): ép kích dẫn trước và cấp dẫn trước để tính độ nhạy; kết quả ở ket_qua_ep.
    """
    kq = tinh_gian_dai(toa_do, Ap, Ep, P1, m, k, "AB", don_vi, ngoai_A=ngoai_A, ngoai_B=ngoai_B,
                       he_so_goc_nut=he_so_goc_nut, chia_hai_dau="can_bang")
    t = kq.bang
    n = len(t)
    H = t["L_doan"].to_numpy()
    goc = t["Goc_nut"].to_numpy()
    hA, hB = (0.0, 1.0) if he_so_goc_nut is None else (float(he_so_goc_nut),) * 2
    eA = t["cA"].to_numpy() + m * hA * goc
    eB = t["cB"].to_numpy() + m * hB * goc
    heso = 1.0 / (Ap * Ep) * 1000.0

    def tang(F_cu, F_moi):                                   # độ tăng độ giãn dài của kích (mm)
        d = F_moi - F_cu
        return float(((d[:-1] + d[1:]) / 2.0 * H[1:]).sum() * heso)

    def chay(buoc):
        F = f0 * P1 * np.maximum(np.exp(-eA), np.exp(-eB))   # cả hai kích ở cấp f0
        s = {"A": 0.0, "B": 0.0}
        for kich, T in buoc:
            Fc = T * np.exp(-(eA if kich == "A" else eB))
            Fn = np.maximum(F, Fc)
            s[kich] += tang(F, Fn)
            F = Fn
        return s["A"], s["B"]

    f_all = (1.0 - f0)
    dong_thoi = (kq.dL_A * f_all, kq.dL_B * f_all)
    S = t["S"].to_numpy()
    ket = dict(tong=kq.dL_tong * f_all, dong_thoi=dong_thoi, a_truoc=chay([("A", P1), ("B", P1)]),
               b_truoc=chay([("B", P1), ("A", P1)]), diem_can_bang=kq.diem_chuyen + 1,
               x_can_bang_m=float(S[kq.diem_chuyen - 1] / 1000.0), L_m=float(S[-1] / 1000.0),
               ton_hao_can_bang=float(1.0 - math.exp(-eA[kq.diem_chuyen - 1])),
               dan_truoc=None, cap_dan_truoc=None, cap_chon=None, ket_qua_cap_chon=None, ket_qua_ep=None)
    if dan_ep and cap_ep:
        kia_ep = "B" if dan_ep == "A" else "A"
        ket["ket_qua_ep"] = chay([(dan_ep, cap_ep * P1), (kia_ep, P1), (dan_ep, P1)])
    a, b = dong_thoi
    if (a + b) > 0 and abs(a - b) / (a + b) >= 0.05:
        dan, kia = ("A", "B") if a < b else ("B", "A")

        def hieu(c):                                          # kích dẫn trước lên c·P1, kích kia lên P1, kích dẫn lên P1
            r = chay([(dan, c * P1), (kia, P1), (dan, P1)])
            return (r[0] - r[1]) if dan == "A" else (r[1] - r[0])
        lo, hi = f0, 1.0
        for _ in range(60):
            mid = (lo + hi) / 2.0
            if hieu(mid) < 0:
                lo = mid
            else:
                hi = mid
        ket["dan_truoc"], ket["cap_dan_truoc"] = dan, mid
        ung = [c for c in cap_luc if f0 < c < 1.0]
        if ung:
            tot = min(ung, key=lambda c: abs(hieu(c)))
            r = chay([(dan, tot * P1), (kia, P1), (dan, P1)])
            ket["cap_chon"], ket["ket_qua_cap_chon"] = tot, r
    return ket
