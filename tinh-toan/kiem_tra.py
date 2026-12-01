"""Kiểm tra tự động số liệu đầu vào và kết quả tính độ giãn dài, để phát hiện bất thường.

Ba nhóm kiểm tra:
  D  - dữ liệu hình học (tọa độ): nhầm đơn vị, điểm nhảy, thiếu/dư điểm, góc cong và độ dốc bất thường.
  P  - thông số (k, μ, Ep, ứng suất kích, Lk, tụt nêm) ngoài khoảng thường gặp.
  R  - kết quả: lực giảm đều ra xa kích, lực tại kích, tổn hao ma sát, ΔL/L, so với công thức gần đúng
       độc lập (ma sát phân bố đều), độ trơn của độ giãn dài từng đoạn và (căng 2 đầu) độ liên tục
       của lực tại điểm chia.

Các phép kiểm tra chỉ phát hiện số liệu phi lý hoặc kết quả mâu thuẫn nội bộ. Chúng không thay cho
một lần tính độc lập (phần mềm khác hoặc tính tay) và không chứng minh được phương pháp đúng.
Ngưỡng ở NGUONG_MAC_DINH có thể chỉnh theo hồ sơ thiết kế.
"""

import math

import numpy as np

from gian_dai_cap import tinh_gian_dai, trinh_tu_kich

LOI, CANH_BAO, OK = "LỖI", "CẢNH BÁO", "OK"

NGUONG_MAC_DINH = dict(
    L_min_m=1.0, L_max_m=250.0,            # chiều dài bó cáp hợp lý (m)
    so_diem_min=5,
    ti_so_doan_max=3.0, ti_so_doan_min=0.1,  # chiều dài đoạn so với trung vị
    goc_nut_max=0.35,                      # rad, góc đổi hướng tại một nút
    ban_kinh_min_m=3.0,                    # bán kính cong nhỏ nhất (m)
    tong_goc_max=1.5,                      # rad, tổng góc đổi hướng của bó
    do_doc_max=0.5,                        # |Δy/Δx| hoặc |Δz/Δx| lớn nhất
    k_khoang=(0.0001, 0.0150),             # 1/m
    mu_khoang=(0.05, 0.40),
    Ep_khoang=(180000.0, 210000.0),        # N/mm²
    ung_suat_kich_khoang=(700.0, 1500.0),  # MPa = P1/Ap
    Lk_max=2000.0, tut_nem_max=15.0,       # mm
    ton_hao_canh_bao=0.25, ton_hao_loi=0.40,
    bien_dang_khoang=(0.003, 0.0085),      # ΔL/L
    lech_cong_thuc_canh_bao=0.035, lech_cong_thuc_loi=0.07,
    nhay_do_gian_dai=0.05,                 # thay đổi ΔL/ΔLi giữa 2 đoạn kề nhau
    nhay_luc_chia=0.02,                    # lực nhảy tại điểm chia (căng 2 đầu), so với P1
    lech_kich_chia=0.03,                   # ΔL từng kích khác nhau giữa hai cách chia
)


def _hien(c, n=6):
    """Danh sách điểm (1-based) rút gọn để ghi trong thông báo."""
    c = [int(i) for i in c]
    return ", ".join(str(i) for i in c[:n]) + (f"... (+{len(c) - n})" if len(c) > n else "")


def kiem_tra_bo(b: dict, kq, don_vi: str = "m", nguong: dict | None = None):
    """Trả về (danh sách phát hiện, chỉ số đo được).

    phát hiện: dict(muc, ma, noi_dung, gia_tri); chỉ số: dict dùng để lập bảng trong Excel/app.
    """
    ng = dict(NGUONG_MAC_DINH)
    ng.update(nguong or {})
    t = kq.bang
    n = len(t)
    H = t["L_doan"].to_numpy()[1:]                       # mm, chiều dài các đoạn
    goc = t["Goc_nut"].to_numpy()                        # rad tại nút
    P = t["P"].to_numpy()
    dL = t["dL_doan"].to_numpy()[1:]
    kich = t["Kich"].to_numpy()
    dX, dY, dZ = (t[c].to_numpy()[1:] for c in ("dX", "dY", "dZ"))
    L_m = kq.chieu_dai / 1000.0
    m, k, Ap, Ep, P1 = b["m"], b["k"], b["Ap"], b["Ep"], b["P1"]
    ra_A, ra_B = b.get("ngoai_A", 0.0), b.get("ngoai_B", 0.0)
    he = 1.0 if don_vi == "m" else 0.001                 # đổi đoạn ngoài bê tông về mét
    pa, pb = k * ra_A * he, k * ra_B * he
    ph = []
    them = lambda muc, ma, nd, gt="": ph.append(dict(muc=muc, ma=ma, noi_dung=nd, gia_tri=gt))

    # ---------------------------------------------------------------- D: hình học
    if L_m > ng["L_max_m"]:
        them(CANH_BAO, "D01", f"Chiều dài bó {L_m:,.1f} m lớn bất thường. Kiểm tra đơn vị tọa độ "
             "(có thể tọa độ đang là mm nhưng chọn là m).", f"{L_m:,.1f} m")
    elif L_m < ng["L_min_m"]:
        them(CANH_BAO, "D01", f"Chiều dài bó {L_m:.3f} m nhỏ bất thường. Kiểm tra đơn vị tọa độ "
             "(có thể tọa độ đang là m nhưng chọn là mm).", f"{L_m:.3f} m")
    if n < ng["so_diem_min"]:
        them(CANH_BAO, "D02", f"Chỉ có {n} điểm tọa độ, bó cong sẽ tính thô.", str(n))
    med = float(np.median(H))
    dai = np.where(H > ng["ti_so_doan_max"] * med)[0] + 2           # điểm cuối của đoạn, 1-based
    ngan = np.where(H < ng["ti_so_doan_min"] * med)[0] + 2
    if len(dai):
        them(CANH_BAO, "D03", f"Đoạn kết thúc tại điểm {_hien(dai)} dài hơn {ng['ti_so_doan_max']:g} lần "
             "đoạn trung vị: có thể thiếu điểm tọa độ hoặc nhập sai.", _hien(dai))
    if len(ngan):
        them(CANH_BAO, "D03", f"Đoạn kết thúc tại điểm {_hien(ngan)} ngắn hơn {ng['ti_so_doan_min']:g} lần "
             "đoạn trung vị: có thể trùng điểm hoặc nhập sai.", _hien(ngan))
    nut = np.arange(n)
    if n >= 3:
        lon = np.where(goc > ng["goc_nut_max"])[0] + 1
        if len(lon):
            them(CANH_BAO, "D04", f"Góc đổi hướng tại điểm {_hien(lon)} lớn hơn {ng['goc_nut_max']:g} rad "
                 f"(tối đa {goc.max():.3f} rad): kiểm tra tọa độ các điểm này.", f"{goc.max():.3f} rad")
        i = np.arange(1, n - 1)
        with np.errstate(divide="ignore", invalid="ignore"):
            R = np.where(goc[1:-1] > 1e-9, 0.5 * (H[:-1] + H[1:]) / goc[1:-1] / 1000.0, np.inf)
        R_min = float(R.min()) if len(R) else math.inf
        bad = i[R < ng["ban_kinh_min_m"]] + 1
        if len(bad):
            them(CANH_BAO, "D05", f"Bán kính cong tại điểm {_hien(bad)} nhỏ hơn {ng['ban_kinh_min_m']:g} m "
                 f"(nhỏ nhất {R_min:.2f} m): cáp cong gắt bất thường, kiểm tra tọa độ hoặc đơn vị.", f"{R_min:.2f} m")
    else:
        R_min = math.inf
    tong_goc = float(goc.sum())
    if tong_goc > ng["tong_goc_max"]:
        them(CANH_BAO, "D06", f"Tổng góc đổi hướng {tong_goc:.3f} rad lớn bất thường (> {ng['tong_goc_max']:g}).",
             f"{tong_goc:.3f} rad")
    do_doc = float(max(np.abs(dY / dX).max(), np.abs(dZ / dX).max()))
    if do_doc > ng["do_doc_max"]:
        them(CANH_BAO, "D07", f"Độ dốc lớn nhất |Δy/Δx| hoặc |Δz/Δx| = {do_doc:.2f}. Kiểm tra X có đúng là trục dọc "
             "bó cáp không; công thức góc chiếu kém chính xác khi cáp dốc nhiều.", f"{do_doc:.2f}")

    # ---------------------------------------------------------------- P: thông số
    lo, hi = ng["k_khoang"]
    if not lo <= k <= hi:
        them(CANH_BAO, "P01", f"k = {k:g} (1/m) ngoài khoảng thường gặp {lo:g} đến {hi:g}. Kiểm tra đơn vị (1/m).", f"{k:g}")
    lo, hi = ng["mu_khoang"]
    if not lo <= m <= hi:
        them(CANH_BAO, "P02", f"m (μ) = {m:g} ngoài khoảng thường gặp {lo:g} đến {hi:g}.", f"{m:g}")
    lo, hi = ng["Ep_khoang"]
    if not lo <= Ep <= hi:
        them(CANH_BAO, "P03", f"Ep = {Ep:,.0f} N/mm² ngoài khoảng {lo:,.0f} đến {hi:,.0f}. Kiểm tra đơn vị (N/mm²).", f"{Ep:,.0f}")
    sig = P1 * 1000.0 / Ap
    lo, hi = ng["ung_suat_kich_khoang"]
    if not lo <= sig <= hi:
        them(CANH_BAO, "P04", f"Ứng suất tại kích P1/Ap = {sig:,.0f} MPa ngoài khoảng {lo:,.0f} đến {hi:,.0f}. "
             "Kiểm tra P1 (kN), Ap (mm²) và số tao.", f"{sig:,.0f} MPa")
    if b.get("Lk", 0.0) > ng["Lk_max"]:
        them(CANH_BAO, "P05", f"Chiều dài cáp trong kích Lk = {b['Lk']:g} mm lớn bất thường.", f"{b['Lk']:g}")
    if b.get("tut_nem", 0.0) > ng["tut_nem_max"]:
        them(CANH_BAO, "P06", f"Tụt nêm {b['tut_nem']:g} mm lớn bất thường.", f"{b['tut_nem']:g}")

    # ---------------------------------------------------------------- R: kết quả
    tol = 1e-9 * P1
    vi_pham = 0
    for i in range(n):                                   # lực phải giảm dần khi ra xa kích
        if kich[i] == "A" and i > 0 and kich[i - 1] == "A" and P[i] > P[i - 1] + tol:
            vi_pham += 1
        if kich[i] == "B" and i < n - 1 and kich[i + 1] == "B" and P[i] > P[i + 1] + tol:
            vi_pham += 1
    if vi_pham:
        them(LOI, "R01", f"Lực căng tăng khi đi ra xa kích tại {vi_pham} vị trí: kết quả mâu thuẫn, "
             "kiểm tra lại phương pháp tính và dữ liệu.", str(vi_pham))
    can_A = P1 * math.exp(-pa) if "A" in kich else None
    can_B = P1 * math.exp(-pb) if "B" in kich else None
    sai = []
    if can_A is not None and abs(P[0] - can_A) > 1e-6 * P1:
        sai.append(f"đầu A {P[0]:.3f} so với {can_A:.3f}")
    if can_B is not None and abs(P[-1] - can_B) > 1e-6 * P1:
        sai.append(f"đầu B {P[-1]:.3f} so với {can_B:.3f}")
    if sai:
        them(LOI, "R02", "Lực tại điểm đặt kích khác giá trị mong đợi (" + "; ".join(sai) + " kN).", "; ".join(sai))
    ton_hao = float((P1 - P.min()) / P1)
    if ton_hao > ng["ton_hao_loi"]:
        them(LOI, "R03", f"Tổn hao ma sát lớn nhất {ton_hao * 100:.1f}% vượt {ng['ton_hao_loi'] * 100:.0f}%: "
             "gần như chắc chắn sai dữ liệu hoặc tham số.", f"{ton_hao * 100:.1f}%")
    elif ton_hao > ng["ton_hao_canh_bao"]:
        them(CANH_BAO, "R03", f"Tổn hao ma sát lớn nhất {ton_hao * 100:.1f}% vượt {ng['ton_hao_canh_bao'] * 100:.0f}%: "
             "kiểm tra k, μ, hình học cáp.", f"{ton_hao * 100:.1f}%")
    bd = kq.bien_dang / 100.0                            # ΔL/L (tỉ số)
    lo, hi = ng["bien_dang_khoang"]
    if not lo <= bd <= hi:
        them(CANH_BAO, "R04", f"ΔL/L = {bd * 100:.3f}% ngoài khoảng thường gặp {lo * 100:.2f}% đến {hi * 100:.2f}%. "
             "Kiểm tra Ap, Ep, P1 và đơn vị.", f"{bd * 100:.3f}%")
    # so với công thức gần đúng độc lập (ma sát phân bố đều theo chiều dài)
    cf = 0.0
    for ben, pe in (("A", pa), ("B", pb)):
        doan = np.array([kich[j + 1] == ben for j in range(n - 1)])        # đoạn j+1 thuộc kích ben
        if not doan.any():
            continue
        L_s = H[doan].sum() / 1000.0
        goc_s = goc[1:-1][np.array([kich[q] == ben for q in range(1, n - 1)])].sum() if n >= 3 else 0.0
        a = k * L_s + m * goc_s + pe
        P1e = P1 * math.exp(-pe)
        cf += (P1e * 1000.0 * (L_s * 1000.0) * (1 - math.exp(-a)) / (a * Ap * Ep)) if a > 1e-12 else \
            P1e * 1000.0 * L_s * 1000.0 / (Ap * Ep)
    lech = (kq.dL_tong - cf) / cf if cf else 0.0
    if abs(lech) > ng["lech_cong_thuc_loi"]:
        them(LOI, "R05", f"ΔL tính {kq.dL_tong:.2f} mm lệch {lech * 100:+.2f}% so với công thức gần đúng "
             f"{cf:.2f} mm (giới hạn ±{ng['lech_cong_thuc_loi'] * 100:.0f}%): kiểm tra phương pháp tính.", f"{lech * 100:+.2f}%")
    elif abs(lech) > ng["lech_cong_thuc_canh_bao"]:
        them(CANH_BAO, "R05", f"ΔL tính {kq.dL_tong:.2f} mm lệch {lech * 100:+.2f}% so với công thức gần đúng "
             f"{cf:.2f} mm: cáp có góc cong tập trung lớn, kiểm tra lại.", f"{lech * 100:+.2f}%")
    eps = dL / H                                         # độ giãn dài trên đơn vị chiều dài từng đoạn
    nhay = np.abs(eps[1:] / eps[:-1] - 1.0)
    chi = np.where(nhay > ng["nhay_do_gian_dai"])[0] + 3
    if len(chi):
        them(CANH_BAO, "R06", f"Độ giãn dài trên đơn vị chiều dài thay đổi hơn {ng['nhay_do_gian_dai'] * 100:.0f}% "
             f"giữa hai đoạn kề nhau tại điểm {_hien(chi)} (tối đa {nhay.max() * 100:.1f}%): có thể do một điểm sai hoặc góc cong đột ngột.",
             f"{nhay.max() * 100:.1f}%")

    nhay_luc, diem_chia = 0.0, None
    if kq.diem_chuyen is not None:                      # căng 2 đầu: lực phải liên tục tại điểm chia
        sw = kq.diem_chuyen
        nhay_luc, diem_chia = float(abs(P[sw] - P[sw - 1])), sw + 1
        pct = nhay_luc / P1
        if kq.chia_hai_dau == "tim":
            alt = tinh_gian_dai(b["toa_do"], Ap, Ep, P1, m, k, "AB", don_vi, ngoai_A=ra_A, ngoai_B=ra_B,
                                chia_hai_dau="can_bang")
            dA = alt.dL_A / kq.dL_A - 1.0 if kq.dL_A else 0.0
            dB = alt.dL_B / kq.dL_B - 1.0 if kq.dL_B else 0.0
            if pct > ng["nhay_luc_chia"] or max(abs(dA), abs(dB)) > ng["lech_kich_chia"]:
                them(CANH_BAO, "R07", f"Chia tại tim chiều dài làm lực nhảy {nhay_luc:.0f} kN ({pct * 100:.1f}% P1) giữa điểm {sw} "
                     f"và {sw + 1}: bó không đối xứng. Điểm cân bằng lực thật nằm ở điểm {alt.diem_chuyen + 1}; nếu chia tại đó thì "
                     f"ΔL kích A = {alt.dL_A:.1f} mm ({dA * 100:+.0f}%), kích B = {alt.dL_B:.1f} mm ({dB * 100:+.0f}%). "
                     "Nên chọn cách chia tại điểm cân bằng.", f"{nhay_luc:.0f} kN")
        elif pct > ng["nhay_luc_chia"]:
            them(CANH_BAO, "R08", f"Lực vẫn nhảy {nhay_luc:.0f} kN ({pct * 100:.1f}% P1) tại điểm cân bằng (giữa điểm {sw} và {sw + 1}): "
                 "đoạn này cong gắt, nên thêm điểm tọa độ quanh đó.", f"{nhay_luc:.0f} kN")

    chi_so = dict(diem_chia=diem_chia, nhay_luc=nhay_luc, L_m=L_m, so_diem=n, ban_kinh_min_m=R_min, goc_nut_max=float(goc.max()), tong_goc=tong_goc,
                  do_doc_max=do_doc, ung_suat_kich=sig, ton_hao=ton_hao, bien_dang=bd,
                  dL_tinh=kq.dL_tong, dL_cong_thuc=cf, lech_cong_thuc=lech,
                  nhay_max=float(nhay.max()) if len(nhay) else 0.0)
    return ph, chi_so


def trang_thai(ph: list[dict]) -> str:
    if any(p["muc"] == LOI for p in ph):
        return LOI
    if any(p["muc"] == CANH_BAO for p in ph):
        return CANH_BAO
    return OK


def mo_ta_ma(nguong: dict | None = None) -> dict:
    """Mô tả từng mã kiểm tra, ghi theo ngưỡng đang dùng (để in vào Excel cho TVGS đọc)."""
    ng = dict(NGUONG_MAC_DINH)
    ng.update(nguong or {})
    return {
        "D01": f"Chiều dài bó ngoài khoảng {ng['L_min_m']:g} đến {ng['L_max_m']:g} m (thường do nhầm đơn vị m / mm).",
        "D02": f"Số điểm tọa độ ít hơn {ng['so_diem_min']}.",
        "D03": f"Có đoạn dài hơn {ng['ti_so_doan_max']:g} lần hoặc ngắn hơn {ng['ti_so_doan_min']:g} lần đoạn trung vị (thiếu hoặc trùng điểm).",
        "D04": f"Góc đổi hướng tại một nút lớn hơn {ng['goc_nut_max']:g} rad.",
        "D05": f"Bán kính cong nhỏ hơn {ng['ban_kinh_min_m']:g} m.",
        "D06": f"Tổng góc đổi hướng của bó lớn hơn {ng['tong_goc_max']:g} rad.",
        "D07": f"Độ dốc |Δy/Δx| hoặc |Δz/Δx| lớn hơn {ng['do_doc_max']:g} (X có thể không phải trục dọc bó).",
        "P01": f"k ngoài khoảng {ng['k_khoang'][0]:g} đến {ng['k_khoang'][1]:g} (1/m).",
        "P02": f"μ ngoài khoảng {ng['mu_khoang'][0]:g} đến {ng['mu_khoang'][1]:g}.",
        "P03": f"Ep ngoài khoảng {ng['Ep_khoang'][0]:,.0f} đến {ng['Ep_khoang'][1]:,.0f} N/mm².",
        "P04": f"Ứng suất tại kích P1/Ap ngoài khoảng {ng['ung_suat_kich_khoang'][0]:,.0f} đến {ng['ung_suat_kich_khoang'][1]:,.0f} MPa.",
        "P05": f"Lk lớn hơn {ng['Lk_max']:g} mm.",
        "P06": f"Tụt nêm lớn hơn {ng['tut_nem_max']:g} mm.",
        "R01": "Lực căng tăng khi đi ra xa kích (mâu thuẫn nội bộ). Mức LỖI.",
        "R02": "Lực tại điểm đặt kích khác P1·e^(-k·đoạn ngoài bê tông). Mức LỖI.",
        "R03": f"Tổn hao ma sát lớn nhất: trên {ng['ton_hao_canh_bao'] * 100:.0f}% cảnh báo, trên {ng['ton_hao_loi'] * 100:.0f}% lỗi.",
        "R04": f"ΔL/L ngoài khoảng {ng['bien_dang_khoang'][0] * 100:.2f}% đến {ng['bien_dang_khoang'][1] * 100:.2f}%.",
        "R05": f"ΔL lệch so với công thức gần đúng (ma sát phân bố đều): trên {ng['lech_cong_thuc_canh_bao'] * 100:.1f}% cảnh báo, trên {ng['lech_cong_thuc_loi'] * 100:.0f}% lỗi.",
        "R06": f"Độ giãn dài trên đơn vị chiều dài thay đổi hơn {ng['nhay_do_gian_dai'] * 100:.0f}% giữa hai đoạn kề nhau.",
        "R07": f"Căng 2 đầu chia tại tim chiều dài: lực nhảy trên {ng['nhay_luc_chia'] * 100:.0f}% P1 tại điểm chia, hoặc ΔL từng kích khác trên {ng['lech_kich_chia'] * 100:.0f}% so với chia tại điểm cân bằng.",
        "R08": f"Căng 2 đầu chia tại điểm cân bằng nhưng lực vẫn nhảy trên {ng['nhay_luc_chia'] * 100:.0f}% P1 (nên thêm điểm tọa độ).",
    }


def vn(x: float, nd: int = 1) -> str:
    """Số có dấu phẩy thập phân kiểu Việt Nam."""
    return f"{x:.{nd}f}".replace(".", ",")


def dong_trinh_tu(gy: dict) -> list[tuple]:
    """Các dòng (tên trình tự, ΔL kích A, ΔL kích B) để hiện thành bảng."""
    ds = [("Đồng thời hai đầu", *gy["dong_thoi"]), ("A trước (lên 1,0Pk) rồi B", *gy["a_truoc"]),
          ("B trước (lên 1,0Pk) rồi A", *gy["b_truoc"])]
    if gy["dan_truoc"]:
        ds.append((f"Kích {gy['dan_truoc']} dẫn trước lên {vn(gy['cap_chon'])}Pk (khuyến nghị)", *gy["ket_qua_cap_chon"]))
    return ds


def goi_y_hien_truong(b: dict, don_vi: str = "m", f0: float = 0.2,
                      cap_luc=(0.2, 0.4, 0.6, 0.8, 1.0, 1.05)):
    """Gợi ý trình tự căng ngoài hiện trường cho bó căng 2 đầu (None nếu bó căng 1 đầu).

    Trả về dict gồm số liệu thô (xem trinh_tu_kich), độ nhạy theo μ ±20% và đoạn văn khuyến nghị."""
    if b["dau_cang"] != "AB":
        return None
    th = dict(Ap=b["Ap"], Ep=b["Ep"], P1=b["P1"], k=b["k"], don_vi=don_vi, ngoai_A=b.get("ngoai_A", 0.0),
              ngoai_B=b.get("ngoai_B", 0.0), f0=f0, cap_luc=cap_luc)
    r = trinh_tu_kich(b["toa_do"], m=b["m"], **th)
    nhay_dt = nhay_dan = 0.0
    for he in (0.8, 1.2):                                   # μ lệch ±20% so với giả định
        r2 = trinh_tu_kich(b["toa_do"], m=b["m"] * he, dan_ep=r["dan_truoc"], cap_ep=r["cap_chon"], **th)
        for x, y in zip(r2["dong_thoi"], r["dong_thoi"]):
            nhay_dt = max(nhay_dt, abs(x / y - 1.0))
        if r["ket_qua_cap_chon"] and r2["ket_qua_ep"]:
            for x, y in zip(r2["ket_qua_ep"], r["ket_qua_cap_chon"]):
                nhay_dan = max(nhay_dan, abs(x / y - 1.0))
    r["nhay_dong_thoi"], r["nhay_dan"] = nhay_dt, nhay_dan
    a, bb = r["dong_thoi"]
    if r["dan_truoc"] is None:
        r["khuyen_nghi"] = (f"Bó gần đối xứng về ma sát: căng đồng thời hai đầu, số lý thuyết kích A / kích B = "
                            f"{vn(a)} / {vn(bb)} mm.")
    else:
        dan = r["dan_truoc"]
        kia = "B" if dan == "A" else "A"
        ca, cb = r["ket_qua_cap_chon"]
        r["khuyen_nghi"] = (
            f"Căng đồng thời thì kích {dan} chỉ giãn {vn(min(a, bb))} mm còn kích {kia} giãn {vn(max(a, bb))} mm "
            f"(điểm cân bằng cách đầu A {vn(r['x_can_bang_m'])} m trên {vn(r['L_m'])} m). Để hai kích tương đương: "
            f"cả hai lên {vn(f0)}Pk, kích {dan} dẫn trước lên {vn(r['cap_chon'])}Pk, kích {kia} lên 1,0Pk, rồi kích {dan} lên 1,0Pk "
            f"=> kích A / kích B = {vn(ca)} / {vn(cb)} mm (lý tưởng dẫn tới {vn(r['cap_dan_truoc'], 2)}Pk).")
    return r
