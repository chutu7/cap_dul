'use strict';
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const L = require('../logic.js');
const goi = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'goi-mau.json'), 'utf8'));
let soTest = 0;
function test(ten, fn) { fn(); soTest++; console.log('ok  ' + ten); }
const bo1 = goi.bo.find(b => b.dau_cang === 'A');
const boAB = goi.bo.find(b => b.dau_cang === 'AB');
const DS = goi.dung_sai_pct;
const nhapTheoLT = (bo, he) => ({ hang: bo.cac_cap.map(c => ({ tong: String(c.dl * he), A: String((c.dl_a || 0) * he), B: String((c.dl_b || 0) * he) })) });

test('parseSo chấp nhận dấu phẩy, khoảng trắng; sai thì NaN', () => {
  assert.strictEqual(L.parseSo('12,5'), 12.5);
  assert.strictEqual(L.parseSo(' 3 '), 3);
  assert.strictEqual(L.parseSo('1 234,5'), 1234.5);
  assert.ok(Number.isNaN(L.parseSo('')));
  assert.ok(Number.isNaN(L.parseSo('abc')));
  assert.ok(Number.isNaN(L.parseSo('1,2,3')));
  assert.ok(Number.isNaN(L.parseSo(null)));
});

test('ketLuan: biên 95% và 105% tính là ĐẠT', () => {
  assert.strictEqual(L.ketLuan(95, 5), L.DAT);
  assert.strictEqual(L.ketLuan(105, 5), L.DAT);
  assert.strictEqual(L.ketLuan(94.99, 5), L.KHONG);
  assert.strictEqual(L.ketLuan(105.01, 5), L.KHONG);
  assert.strictEqual(L.ketLuan(NaN, 5), '');
});

test('gói mẫu hợp lệ và gói hỏng bị từ chối', () => {
  assert.strictEqual(L.kiemTraGoi(goi), '');
  assert.ok(L.kiemTraGoi(null));
  assert.ok(L.kiemTraGoi({ phien_ban: 2, bo: [] }));
  assert.ok(L.kiemTraGoi({ phien_ban: 1, bo: [] }));
  assert.ok(L.kiemTraGoi({ phien_ban: 1, bo: [{ ten: 'x', dau_cang: 'Z', cac_cap: [] }] }));
  assert.ok(L.kiemTraGoi({ phien_ban: 1, bo: [{ ten: 'x', dau_cang: 'A', cac_cap: [{ cap: 1 }] }] }));
});

test('bó 1 đầu: số đo đúng lý thuyết thì ĐẠT, 100%', () => {
  const kq = L.phanTich(bo1, nhapTheoLT(bo1, 1), DS);
  assert.strictEqual(kq.tongKet, L.DAT);
  assert.ok(Math.abs(kq.tai1.pct - 100) < 1e-9);
  assert.strictEqual(kq.hang[0].soDay, true);              // cấp đầu là số dây, không đánh giá
  assert.strictEqual(kq.hang[0].ketLuan, '');
  assert.strictEqual(kq.soKhongDat, 0);
});

test('bó 1 đầu: lệch 6% tại 1,0Pk thì KHÔNG ĐẠT; lệch 4% thì ĐẠT', () => {
  const n = nhapTheoLT(bo1, 1);
  const i1 = bo1.cac_cap.findIndex(c => Math.abs(c.cap - 1) < 1e-9);
  n.hang[i1].tong = String(bo1.cac_cap[i1].dl * 1.06);
  assert.strictEqual(L.phanTich(bo1, n, DS).tongKet, L.KHONG);
  n.hang[i1].tong = String(bo1.cac_cap[i1].dl * 0.96).replace('.', ',');   // gõ bằng dấu phẩy
  assert.strictEqual(L.phanTich(bo1, n, DS).tongKet, L.DAT);
});

test('chưa nhập số đo: CHƯA ĐỦ SỐ LIỆU', () => {
  const kq = L.phanTich(bo1, { hang: [] }, DS);
  assert.strictEqual(kq.tongKet, L.CHUA);
  assert.strictEqual(kq.soChuaNhap, bo1.cac_cap.length - 1);
});

test('bó 2 đầu: tổng = A + B, thiếu một kích thì chưa kết luận', () => {
  const i1 = boAB.cac_cap.findIndex(c => Math.abs(c.cap - 1) < 1e-9);
  const n = nhapTheoLT(boAB, 1);
  const kq = L.phanTich(boAB, n, DS);
  assert.strictEqual(kq.tongKet, L.DAT);
  assert.ok(Math.abs(kq.hang[i1].tong - (kq.hang[i1].A + kq.hang[i1].B)) < 1e-9);
  n.hang[i1].B = '';
  const k2 = L.phanTich(boAB, n, DS);
  assert.strictEqual(k2.hang[i1].thieuKich, true);
  assert.strictEqual(k2.tongKet, L.CHUA);
});

test('bó 2 đầu: lệch từng kích được đánh dấu nhưng kết luận theo tổng', () => {
  const i1 = boAB.cac_cap.findIndex(c => Math.abs(c.cap - 1) < 1e-9);
  const n = nhapTheoLT(boAB, 1);
  const c = boAB.cac_cap[i1];
  n.hang[i1].A = String(c.dl_a * 1.2);                  // kích A đo nhiều hơn 20%
  n.hang[i1].B = String(c.dl - c.dl_a * 1.2);           // kích B bù lại, tổng không đổi
  const kq = L.phanTich(boAB, n, DS);
  assert.strictEqual(kq.tongKet, L.DAT);
  assert.strictEqual(kq.hang[i1].lechA, true);
});

test('chống chèn mã: tên bó có ký tự đặc biệt được escape', () => {
  const b = JSON.parse(JSON.stringify(bo1));
  b.ten = '<img src=x onerror=alert(1)>'; b.canh_bao = [{ muc: 'CẢNH BÁO', ma: 'D1', noi_dung: '<script>x</script>' }];
  const h = L.htmlThongTin(goi, b);
  assert.ok(h.indexOf('<img') < 0 && h.indexOf('<script') < 0);
  assert.ok(h.indexOf('&lt;img') >= 0);
});

test('bảng HTML có ô nhập đúng số cấp, bó 2 đầu có cột kích A, B', () => {
  const kq = L.phanTich(boAB, { hang: [] }, DS);
  const h = L.htmlBang(boAB, { hang: [] }, kq, DS);
  assert.strictEqual((h.match(/data-f="A"/g) || []).length, boAB.cac_cap.length - 1);
  assert.strictEqual((h.match(/data-f="B"/g) || []).length, boAB.cac_cap.length - 1);
  const h1 = L.htmlBang(bo1, { hang: [] }, L.phanTich(bo1, { hang: [] }, DS), DS);
  assert.strictEqual((h1.match(/data-f="tong"/g) || []).length, bo1.cac_cap.length - 1);
});

test('CSV có BOM, dấu chấm phẩy, số thập phân dấu phẩy, ngoặc kép khi cần', () => {
  const n = nhapTheoLT(bo1, 1);
  const kq = L.phanTich(bo1, n, DS);
  const csv = L.taoCSV(goi, bo1, n, { ngay: '2026-11-18', nguoi: 'Nguyễn "A"; B', ghi_chu: '' }, kq);
  assert.strictEqual(csv.charCodeAt(0), 0xFEFF);
  assert.ok(csv.indexOf('"Nguyễn ""A""; B"') >= 0);
  assert.ok(/\d,\d/.test(csv));
  assert.ok(csv.indexOf('Kết luận tại 1,0Pk;ĐẠT') >= 0);
  assert.strictEqual(csv.trim().split('\r\n').length, 9 + 1 + bo1.cac_cap.length);
});

test('khoaLuu khác nhau theo bó', () => {
  assert.notStrictEqual(L.khoaLuu(goi, goi.bo[0]), L.khoaLuu(goi, goi.bo[1]));
});

console.log('\n' + soTest + ' test đạt');
