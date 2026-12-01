/* Logic thuần của web hiện trường: không đụng tới DOM, chạy được trong trình duyệt và trong Node (để kiểm thử). */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.CapDul = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var DAT = 'ĐẠT', KHONG = 'KHÔNG ĐẠT', CHUA = 'CHƯA ĐỦ SỐ LIỆU';

  function esc(s) {
    return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  /** Đọc số người dùng gõ: chấp nhận dấu phẩy thập phân, bỏ khoảng trắng. Trống hoặc sai thì NaN. */
  function parseSo(s) {
    if (s === null || s === undefined) return NaN;
    var t = String(s).trim().replace(/\s/g, '').replace(',', '.');
    if (t === '') return NaN;
    var v = Number(t);
    return isFinite(v) ? v : NaN;
  }

  function fmt(v, nd) {
    if (typeof v !== 'number' || !isFinite(v)) return '';
    return v.toFixed(nd).replace('.', ',');
  }

  function ketLuan(pct, dungSai) {
    if (typeof pct !== 'number' || !isFinite(pct)) return '';
    return (pct >= 100 - dungSai - 1e-9 && pct <= 100 + dungSai + 1e-9) ? DAT : KHONG;
  }

  function laCap1(cap) { return Math.abs(cap - 1) < 1e-9; }

  /** Kiểm tra gói dữ liệu đọc từ file. Trả về chuỗi lỗi, rỗng nếu hợp lệ. */
  function kiemTraGoi(goi) {
    if (!goi || typeof goi !== 'object') return 'File không phải gói dữ liệu hợp lệ.';
    if (goi.phien_ban !== 1) return 'Gói dữ liệu có phiên bản không hỗ trợ (cần phiên bản 1).';
    if (!Array.isArray(goi.bo) || goi.bo.length === 0) return 'Gói dữ liệu không có bó cáp nào.';
    for (var i = 0; i < goi.bo.length; i++) {
      var b = goi.bo[i];
      if (!b || typeof b.ten !== 'string' || ['A', 'B', 'AB'].indexOf(b.dau_cang) < 0) return 'Bó thứ ' + (i + 1) + ' thiếu tên hoặc đầu căng.';
      if (!Array.isArray(b.cac_cap) || b.cac_cap.length === 0) return 'Bó ' + b.ten + ' thiếu bảng cấp lực.';
      for (var j = 0; j < b.cac_cap.length; j++) {
        var c = b.cac_cap[j];
        if (!c || typeof c.cap !== 'number' || typeof c.luc_kn !== 'number' || typeof c.dl !== 'number') return 'Bó ' + b.ten + ' có cấp lực thiếu số liệu.';
      }
    }
    return '';
  }

  /** So số đo với lý thuyết cho một bó. nhap = {hang: [{A, B, tong, mpa}, ...]} (chuỗi hoặc số). */
  function phanTich(bo, nhap, dungSai) {
    var hai = bo.dau_cang === 'AB';
    var hangNhap = (nhap && nhap.hang) || [];
    var hang = bo.cac_cap.map(function (c, i) {
      var n = hangNhap[i] || {};
      var A = parseSo(n.A), B = parseSo(n.B), T = parseSo(n.tong), mpaTT = parseSo(n.mpa);
      var tong = NaN, thieuKich = false;
      if (hai) {
        if (isFinite(A) && isFinite(B)) tong = A + B;
        else if (isFinite(A) || isFinite(B)) thieuKich = true;
      } else {
        tong = T;
      }
      var coLT = c.dl > 1e-9;
      var pct = coLT && isFinite(tong) ? tong / c.dl * 100 : NaN;
      var pctA = hai && typeof c.dl_a === 'number' && c.dl_a > 1e-9 && isFinite(A) ? A / c.dl_a * 100 : NaN;
      var pctB = hai && typeof c.dl_b === 'number' && c.dl_b > 1e-9 && isFinite(B) ? B / c.dl_b * 100 : NaN;
      return {
        i: i, cap: c.cap, luc: c.luc_kn, mpaLT: typeof c.mpa === 'number' ? c.mpa : NaN, dl: c.dl,
        dlMin: c.dl * (1 - dungSai / 100), dlMax: c.dl * (1 + dungSai / 100),
        dlA: typeof c.dl_a === 'number' ? c.dl_a : NaN, dlB: typeof c.dl_b === 'number' ? c.dl_b : NaN,
        A: A, B: B, tong: tong, mpaTT: mpaTT,
        dMpa: isFinite(mpaTT) && typeof c.mpa === 'number' ? mpaTT - c.mpa : NaN,
        pct: pct, ketLuan: ketLuan(pct, dungSai), pctA: pctA, pctB: pctB,
        lechA: ketLuan(pctA, dungSai) === KHONG, lechB: ketLuan(pctB, dungSai) === KHONG,
        soDay: !coLT, thieuKich: thieuKich
      };
    });
    var idx = -1;
    for (var k = 0; k < hang.length; k++) if (laCap1(hang[k].cap)) idx = k;
    if (idx < 0) for (var j = hang.length - 1; j >= 0; j--) if (!hang[j].soDay) { idx = j; break; }
    var t = idx >= 0 ? hang[idx] : null;
    var tongKet = t && t.ketLuan ? t.ketLuan : CHUA;
    return {
      hang: hang, tai1: t, tongKet: tongKet,
      soDat: hang.filter(function (h) { return h.ketLuan === DAT; }).length,
      soKhongDat: hang.filter(function (h) { return h.ketLuan === KHONG; }).length,
      soChuaNhap: hang.filter(function (h) { return !h.soDay && !h.ketLuan; }).length
    };
  }

  function lopKetLuan(kl) { return kl === DAT ? 'dat' : (kl === KHONG ? 'khong' : ''); }

  /** Chuỗi hiển thị cho một hàng (dùng để cập nhật DOM khi người dùng gõ). */
  function dinhDangHang(h) {
    return {
      tong: fmt(h.tong, 2), pct: fmt(h.pct, 1), ketLuan: h.soDay ? '' : h.ketLuan,
      lop: lopKetLuan(h.ketLuan), pctA: fmt(h.pctA, 1), pctB: fmt(h.pctB, 1),
      dMpa: isFinite(h.dMpa) ? (h.dMpa >= 0 ? '+' : '') + fmt(h.dMpa, 1) : '',
      canhA: h.lechA, canhB: h.lechB,
      ghiChu: h.thieuKich ? 'Nhập đủ cả hai kích' : ''
    };
  }

  function htmlThongTin(goi, bo) {
    var hai = bo.dau_cang === 'AB';
    var dau = hai ? 'căng 2 đầu (A và B)' : 'căng từ đầu ' + bo.dau_cang;
    var h = '<h2>' + esc(bo.ten) + ' <span class="badge ' + (bo.trang_thai === 'OK' ? 'dat' : (bo.trang_thai === 'LỖI' ? 'khong' : 'canh')) +
      '">Kiểm tra: ' + esc(bo.trang_thai) + '</span></h2>';
    h += '<p class="luoi"><span>Loại cáp: <b>' + esc(bo.loai_cap) + '</b></span><span>Đầu căng: <b>' + esc(dau) + '</b></span>' +
      '<span>P1: <b>' + fmt(bo.P1, 0) + ' kN</b></span><span>Chiều dài: <b>' + fmt(bo.chieu_dai_m, 2) + ' m</b></span></p>';
    h += '<p class="luoi"><span>Tổng ΔL lý thuyết: <b>' + fmt(bo.tong, 2) + ' mm</b></span>';
    if (hai) h += '<span>Kích A: <b>' + fmt(bo.tong_a, 2) + '</b></span><span>Kích B: <b>' + fmt(bo.tong_b, 2) + ' mm</b></span>';
    h += '<span>Kích: <b>' + esc(bo.ma_kich || '(chưa chọn)') + '</b> ' + esc(bo.loai_kich) + ' ĐH ' + esc(bo.dong_ho) + '</span></p>';
    if (bo.canh_bao && bo.canh_bao.length) {
      h += '<details class="canh-bao" open><summary>Cảnh báo từ văn phòng (' + bo.canh_bao.length + ')</summary><ul>' +
        bo.canh_bao.map(function (p) { return '<li><b>' + esc(p.ma) + '</b> ' + esc(p.noi_dung) + '</li>'; }).join('') + '</ul></details>';
    }
    if (bo.trinh_tu) {
      var t = bo.trinh_tu;
      h += '<details class="trinh-tu"><summary>Gợi ý trình tự căng (bó căng 2 đầu)</summary><p>' + esc(t.khuyen_nghi) + '</p>' +
        '<table class="nho"><tr><th>Trình tự</th><th>Kích A (mm)</th><th>Kích B (mm)</th></tr>' +
        '<tr><td>Đồng thời</td><td>' + fmt(t.dong_thoi[0], 1) + '</td><td>' + fmt(t.dong_thoi[1], 1) + '</td></tr>' +
        '<tr><td>A trước rồi B</td><td>' + fmt(t.a_truoc[0], 1) + '</td><td>' + fmt(t.a_truoc[1], 1) + '</td></tr>' +
        '<tr><td>B trước rồi A</td><td>' + fmt(t.b_truoc[0], 1) + '</td><td>' + fmt(t.b_truoc[1], 1) + '</td></tr>' +
        (t.dan_truoc ? '<tr><td>Kích ' + esc(t.dan_truoc) + ' dẫn trước ' + fmt(t.cap_chon, 1) + 'Pk</td><td>' + fmt(t.ket_qua_cap_chon[0], 1) +
          '</td><td>' + fmt(t.ket_qua_cap_chon[1], 1) + '</td></tr>' : '') +
        '</table><p class="ghi-chu">Số tính từ cấp lực đầu tới 1,0Pk, phần bó cáp, chưa cộng cáp trong kích và tụt nêm.</p></details>';
    }
    return h;
  }

  function htmlBang(bo, nhap, kq, dungSai) {
    var hai = bo.dau_cang === 'AB';
    var hangNhap = (nhap && nhap.hang) || [];
    var val = function (i, f) { var n = hangNhap[i] || {}; return esc(n[f] === undefined ? '' : n[f]); };
    var h = '<table class="bang"><thead><tr><th>Cấp lực<br>(×Pk)</th><th>Lực kéo<br>(kN)</th><th>ĐH lý thuyết<br>(MPa)</th><th>ĐH thực tế<br>(MPa)</th>' +
      '<th>ΔL lý thuyết<br>(mm)</th><th>Khoảng ±' + fmt(dungSai, 0) + '%<br>(mm)</th>';
    h += hai ? '<th>Kích A<br>đo (mm)</th><th>Kích B<br>đo (mm)</th><th>Tổng đo<br>(mm)</th>' : '<th>ΔL đo<br>(mm)</th>';
    h += '<th>% so với<br>lý thuyết</th><th>Kết luận</th></tr></thead><tbody>';
    kq.hang.forEach(function (r, i) {
      var f = dinhDangHang(r);
      h += '<tr data-hang="' + i + '"><td>' + fmt(r.cap, 2) + '</td><td>' + fmt(r.luc, 0) + '</td><td>' + (isFinite(r.mpaLT) ? fmt(r.mpaLT, 1) : '–') + '</td>';
      h += '<td><input inputmode="decimal" data-i="' + i + '" data-f="mpa" value="' + val(i, 'mpa') + '" aria-label="Đồng hồ thực tế cấp ' + fmt(r.cap, 2) + '">' +
        '<div class="nho" data-out="dMpa-' + i + '"></div></td>';
      if (r.soDay) {
        h += '<td>0 (số dây)</td><td>–</td>' + (hai ? '<td>–</td><td>–</td><td>–</td>' : '<td>–</td>') + '<td>–</td><td></td>';
      } else {
        h += '<td>' + fmt(r.dl, 2) + '</td><td>' + fmt(r.dlMin, 2) + ' – ' + fmt(r.dlMax, 2) + '</td>';
        if (hai) {
          h += '<td><input inputmode="decimal" data-i="' + i + '" data-f="A" value="' + val(i, 'A') + '" aria-label="Kích A cấp ' + fmt(r.cap, 2) + '">' +
            '<div class="nho">lt ' + fmt(r.dlA, 1) + ' <span data-out="pctA-' + i + '"></span></div></td>' +
            '<td><input inputmode="decimal" data-i="' + i + '" data-f="B" value="' + val(i, 'B') + '" aria-label="Kích B cấp ' + fmt(r.cap, 2) + '">' +
            '<div class="nho">lt ' + fmt(r.dlB, 1) + ' <span data-out="pctB-' + i + '"></span></div></td>' +
            '<td data-out="tong-' + i + '"></td>';
        } else {
          h += '<td><input inputmode="decimal" data-i="' + i + '" data-f="tong" value="' + val(i, 'tong') + '" aria-label="ΔL đo cấp ' + fmt(r.cap, 2) + '"></td>';
        }
        h += '<td data-out="pct-' + i + '"></td><td data-out="kl-' + i + '"></td>';
      }
      h += '</tr>';
    });
    return h + '</tbody></table>';
  }

  function htmlTomTat(kq, dungSai, hai) {
    var t = kq.tai1;
    var lop = lopKetLuan(kq.tongKet);
    var h = '<div class="tom-tat ' + lop + '"><div class="to">' + esc(kq.tongKet) + '</div>';
    if (t && t.ketLuan) {
      h += '<div>Tại ' + fmt(t.cap, 2) + 'Pk: đo <b>' + fmt(t.tong, 2) + ' mm</b>, lý thuyết <b>' + fmt(t.dl, 2) + ' mm</b>, đạt <b>' +
        fmt(t.pct, 1) + '%</b> (yêu cầu ' + fmt(100 - dungSai, 0) + '–' + fmt(100 + dungSai, 0) + '%)</div>';
    } else {
      h += '<div>Nhập ΔL đo tại cấp lực cuối (1,0Pk)' + (hai ? ' của cả hai kích' : '') + ' để có kết luận.</div>';
    }
    h += '<div class="nho">Các cấp đã nhập: đạt ' + kq.soDat + ', không đạt ' + kq.soKhongDat + ', chưa nhập ' + kq.soChuaNhap + '.</div></div>';
    return h;
  }

  /** CSV (dấu chấm phẩy, số thập phân dấu phẩy, có BOM) để mở bằng Excel tiếng Việt. */
  function taoCSV(goi, bo, nhap, meta, kq) {
    var hai = bo.dau_cang === 'AB';
    var q = function (s) { s = String(s === undefined || s === null ? '' : s); return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
    var d = function (v, nd) { return fmt(v, nd); };
    var dong = [];
    dong.push(['Dự án', goi.ten_du_an].map(q).join(';'));
    dong.push(['Hạng mục', goi.hang_muc].map(q).join(';'));
    dong.push(['Bó cáp', bo.ten].map(q).join(';'));
    dong.push(['Đầu căng', bo.dau_cang].map(q).join(';'));
    dong.push(['Ngày đo', meta.ngay || ''].map(q).join(';'));
    dong.push(['Người đo', meta.nguoi || ''].map(q).join(';'));
    dong.push(['Ghi chú', meta.ghi_chu || ''].map(q).join(';'));
    dong.push(['Kết luận tại 1,0Pk', kq.tongKet].map(q).join(';'));
    dong.push('');
    var tieu = ['Cấp lực (xPk)', 'Lực kéo (kN)', 'ĐH lý thuyết (MPa)', 'ĐH thực tế (MPa)', 'ΔL lý thuyết (mm)', 'ΔL nhỏ nhất (mm)', 'ΔL lớn nhất (mm)'];
    if (hai) tieu = tieu.concat(['Kích A lý thuyết (mm)', 'Kích A đo (mm)', 'Kích B lý thuyết (mm)', 'Kích B đo (mm)']);
    tieu = tieu.concat(['ΔL đo tổng (mm)', '% so với lý thuyết', 'Kết luận']);
    dong.push(tieu.map(q).join(';'));
    kq.hang.forEach(function (h) {
      var r = [d(h.cap, 2), d(h.luc, 0), d(h.mpaLT, 1), d(h.mpaTT, 1), d(h.dl, 2), d(h.dlMin, 2), d(h.dlMax, 2)];
      if (hai) r = r.concat([d(h.dlA, 2), d(h.A, 2), d(h.dlB, 2), d(h.B, 2)]);
      r = r.concat([d(h.tong, 2), d(h.pct, 1), h.soDay ? 'số dây' : h.ketLuan]);
      dong.push(r.map(q).join(';'));
    });
    return '\uFEFF' + dong.join('\r\n') + '\r\n';
  }

  function khoaLuu(goi, bo) {
    return [goi.ten_du_an || '', goi.ngay_tao || '', bo.ten].join('|');
  }

  return {
    DAT: DAT, KHONG: KHONG, CHUA: CHUA, esc: esc, parseSo: parseSo, fmt: fmt, ketLuan: ketLuan, kiemTraGoi: kiemTraGoi,
    phanTich: phanTich, dinhDangHang: dinhDangHang, htmlThongTin: htmlThongTin, htmlBang: htmlBang, htmlTomTat: htmlTomTat,
    taoCSV: taoCSV, khoaLuu: khoaLuu
  };
});
