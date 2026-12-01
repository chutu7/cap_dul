/* Giao diện web hiện trường: nạp gói dữ liệu, chọn bó, nhập số đo, so với lý thuyết. Logic nằm ở logic.js. */
(function () {
  'use strict';
  var L = window.CapDul;
  var $ = function (id) { return document.getElementById(id); };
  var KHOA_GOI = 'capdul.goi';
  var st = { goi: null, idx: 0, nhap: { hang: [] }, meta: { ngay: '', nguoi: '', ghi_chu: '' } };

  function ghiLS(k, v) { try { localStorage.setItem(k, v); return true; } catch (e) { return false; } }
  function docLS(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
  function xoaLS(k) { try { localStorage.removeItem(k); } catch (e) { /* bỏ qua */ } }
  function parse(s) { try { return JSON.parse(s); } catch (e) { return null; } }
  function homNay() { var d = new Date(); var p = function (n) { return (n < 10 ? '0' : '') + n; }; return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()); }
  function hienLoi(s) { $('loi').textContent = s || ''; }
  function bo() { return st.goi.bo[st.idx]; }
  function khoa(tiento) { return 'capdul.' + tiento + '.' + L.khoaLuu(st.goi, bo()); }

  function napGoi(text) {
    var goi = parse(text);
    if (!goi) { hienLoi('File không đọc được: không phải JSON.'); return false; }
    var loi = L.kiemTraGoi(goi);
    if (loi) { hienLoi(loi); return false; }
    hienLoi('');
    st.goi = goi;
    if (!ghiLS(KHOA_GOI, text)) hienLoi('Không lưu được gói vào máy (bộ nhớ trình duyệt đầy hoặc bị chặn), lần sau phải nạp lại.');
    dungGoi();
    return true;
  }

  function dungGoi() {
    $('trang-thai-goi').textContent = (st.goi.ten_du_an || 'Gói dữ liệu') + ' | ' + (st.goi.hang_muc || '') + ' | tạo ngày ' + (st.goi.ngay_tao || '?') + ' | ' + st.goi.bo.length + ' bó';
    ['chon', 'thong-tin', 'nhap-meta', 'vung-bang', 'tom-tat', 'hanh-dong', 'lich-su'].forEach(function (id) { $(id).hidden = false; });
    $('tim').value = '';
    veDanhSachBo('');
    chonBo(0);
  }

  function veDanhSachBo(loc) {
    var sel = $('chon-bo');
    var l = loc.trim().toLowerCase();
    var h = '';
    st.goi.bo.forEach(function (b, i) {
      if (l && b.ten.toLowerCase().indexOf(l) < 0) return;
      h += '<option value="' + i + '"' + (i === st.idx ? ' selected' : '') + '>' + L.esc(b.ten) + ' (' + L.esc(b.dau_cang) + ')' +
        (b.trang_thai !== 'OK' ? ' ⚠ ' + L.esc(b.trang_thai) : '') + '</option>';
    });
    sel.innerHTML = h || '<option value="">Không có bó khớp</option>';
  }

  function chonBo(i) {
    st.idx = i;
    var luu = parse(docLS(khoa('nhap')) || 'null');
    st.nhap = luu && Array.isArray(luu.hang) ? luu : { hang: [] };
    st.meta = st.nhap.meta || { ngay: homNay(), nguoi: '', ghi_chu: '' };
    veLai();
  }

  function veLai() {
    var b = bo(), ds = st.goi.dung_sai_pct;
    var kq = L.phanTich(b, st.nhap, ds);
    $('thong-tin').innerHTML = L.htmlThongTin(st.goi, b);
    $('vung-bang').innerHTML = L.htmlBang(b, st.nhap, kq, ds);
    $('meta-ngay').value = st.meta.ngay || ''; $('meta-nguoi').value = st.meta.nguoi || ''; $('meta-ghichu').value = st.meta.ghi_chu || '';
    capNhat();
    veLichSu();
  }

  function luuNhap() { st.nhap.meta = st.meta; ghiLS(khoa('nhap'), JSON.stringify(st.nhap)); }

  function capNhat() {
    var b = bo(), ds = st.goi.dung_sai_pct;
    var kq = L.phanTich(b, st.nhap, ds);
    var dat = function (sel, txt, lop) {
      var e = document.querySelector('[data-out="' + sel + '"]');
      if (!e) return;
      e.textContent = txt;
      if (lop !== undefined) e.className = lop;
    };
    kq.hang.forEach(function (h) {
      var f = L.dinhDangHang(h);
      dat('pct-' + h.i, f.pct);
      dat('kl-' + h.i, f.ketLuan, f.lop);
      dat('tong-' + h.i, f.tong);
      dat('dMpa-' + h.i, f.dMpa ? 'chênh ' + f.dMpa + ' MPa' : '');
      dat('pctA-' + h.i, f.pctA ? '(' + f.pctA + '%)' : '', f.canhA ? 'khong' : '');
      dat('pctB-' + h.i, f.pctB ? '(' + f.pctB + '%)' : '', f.canhB ? 'khong' : '');
      var tr = document.querySelector('tr[data-hang="' + h.i + '"]');
      if (tr) { var td = tr.querySelector('[data-out="kl-' + h.i + '"]'); if (td) td.className = f.lop; }
    });
    $('tom-tat').innerHTML = L.htmlTomTat(kq, ds, b.dau_cang === 'AB');
    return kq;
  }

  function veLichSu() {
    var ds = parse(docLS(khoa('ls')) || '[]') || [];
    var ul = $('ds-luu');
    ul.innerHTML = ds.length ? ds.map(function (r, k) {
      return '<li><span>' + L.esc(r.luc) + '</span><span>' + L.esc((r.meta && r.meta.nguoi) || '') + '</span><b class="' + (r.tongKet === L.DAT ? 'dat' : (r.tongKet === L.KHONG ? 'khong' : '')) + '">' +
        L.esc(r.tongKet) + (r.pct ? ' ' + L.esc(r.pct) + '%' : '') + '</span>' +
        '<button type="button" class="nut phu" data-mo="' + k + '">Mở</button><button type="button" class="nut nguy" data-xoa="' + k + '">Xóa</button></li>';
    }).join('') : '<li class="nho">Chưa có kết quả nào được lưu.</li>';
  }

  function taiFile(ten, noiDung, kieu) {
    var blob = new Blob([noiDung], { type: kieu });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = ten;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  function gan() {
    $('file-goi').addEventListener('change', function (e) {
      var f = e.target.files && e.target.files[0];
      if (!f) return;
      var r = new FileReader();
      r.onload = function () { napGoi(String(r.result)); };
      r.onerror = function () { hienLoi('Không đọc được file.'); };
      r.readAsText(f, 'utf-8');
      e.target.value = '';
    });
    $('dung-mau').addEventListener('click', function () {
      fetch('goi-mau.json').then(function (r) { if (!r.ok) throw new Error('http ' + r.status); return r.text(); })
        .then(napGoi).catch(function () { hienLoi('Không mở được gói mẫu (cần mở trang qua web, không mở trực tiếp từ file).'); });
    });
    $('tim').addEventListener('input', function (e) { veDanhSachBo(e.target.value); });
    $('chon-bo').addEventListener('change', function (e) { if (e.target.value !== '') chonBo(Number(e.target.value)); });
    $('vung-bang').addEventListener('input', function (e) {
      var t = e.target;
      if (!t.dataset || t.dataset.i === undefined) return;
      var i = Number(t.dataset.i);
      while (st.nhap.hang.length <= i) st.nhap.hang.push({});
      st.nhap.hang[i][t.dataset.f] = t.value;
      luuNhap(); capNhat();
    });
    [['meta-ngay', 'ngay'], ['meta-nguoi', 'nguoi'], ['meta-ghichu', 'ghi_chu']].forEach(function (p) {
      $(p[0]).addEventListener('input', function (e) { st.meta[p[1]] = e.target.value; luuNhap(); });
    });
    $('luu-ket-qua').addEventListener('click', function () {
      var kq = L.phanTich(bo(), st.nhap, st.goi.dung_sai_pct);
      var ds = parse(docLS(khoa('ls')) || '[]') || [];
      ds.unshift({ luc: new Date().toLocaleString('vi-VN'), meta: JSON.parse(JSON.stringify(st.meta)), nhap: JSON.parse(JSON.stringify(st.nhap)),
        tongKet: kq.tongKet, pct: kq.tai1 && kq.tai1.ketLuan ? L.fmt(kq.tai1.pct, 1) : '' });
      ghiLS(khoa('ls'), JSON.stringify(ds.slice(0, 50)));
      veLichSu();
    });
    $('tai-csv').addEventListener('click', function () {
      var kq = L.phanTich(bo(), st.nhap, st.goi.dung_sai_pct);
      var ten = 'capdul_' + bo().ten.replace(/[^\w\-]+/g, '_') + '_' + (st.meta.ngay || homNay()) + '.csv';
      taiFile(ten, L.taoCSV(st.goi, bo(), st.nhap, st.meta, kq), 'text/csv;charset=utf-8');
    });
    $('in').addEventListener('click', function () { window.print(); });
    $('xoa').addEventListener('click', function () {
      if (!window.confirm('Xóa toàn bộ số đã nhập của bó này (chưa lưu)?')) return;
      xoaLS(khoa('nhap'));
      st.nhap = { hang: [] };
      veLai();
    });
    $('ds-luu').addEventListener('click', function (e) {
      var t = e.target;
      var ds = parse(docLS(khoa('ls')) || '[]') || [];
      if (t.dataset && t.dataset.mo !== undefined) {
        var r = ds[Number(t.dataset.mo)];
        if (r && window.confirm('Mở kết quả đã lưu (thay số đang nhập)?')) { st.nhap = r.nhap; st.meta = r.meta || st.meta; luuNhap(); veLai(); }
      } else if (t.dataset && t.dataset.xoa !== undefined) {
        if (window.confirm('Xóa kết quả đã lưu này?')) { ds.splice(Number(t.dataset.xoa), 1); ghiLS(khoa('ls'), JSON.stringify(ds)); veLichSu(); }
      }
    });
  }

  function batDau() {
    gan();
    var luu = docLS(KHOA_GOI);
    if (luu) napGoi(luu);
    if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) {
      navigator.serviceWorker.register('sw.js').catch(function () { /* không bắt buộc */ });
    }
  }
  batDau();
})();
