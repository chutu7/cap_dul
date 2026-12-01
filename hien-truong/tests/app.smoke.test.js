'use strict';
/* Chạy app.js với DOM giả để bắt lỗi chạy (không thay cho thử trên trình duyệt thật). */
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const goiText = fs.readFileSync(path.join(__dirname, '..', 'goi-mau.json'), 'utf8');
const goi = JSON.parse(goiText);
const L = require('../logic.js');

function phanTu() {
  const e = { innerHTML: '', textContent: '', value: '', hidden: true, className: '', dataset: {}, handlers: {}, children: [],
    addEventListener(t, f) { this.handlers[t] = f; }, click() {}, querySelector() { return null; } };
  return e;
}
const ids = {};
const outs = {};
global.window = { CapDul: L, confirm: () => true, print() {} };
global.document = {
  getElementById(id) { return ids[id] || (ids[id] = phanTu()); },
  querySelector(sel) {
    const m = sel.match(/^\[data-out="(.+)"\]$/);
    if (m) return outs[m[1]] || (outs[m[1]] = phanTu());
    return null;
  },
  createElement() { return phanTu(); },
  body: { appendChild() {}, removeChild() {} }
};
const kho = { 'capdul.goi': goiText };
global.localStorage = { getItem: k => (k in kho ? kho[k] : null), setItem(k, v) { kho[k] = v; }, removeItem(k) { delete kho[k]; } };
const dat = (ten, gt) => Object.defineProperty(global, ten, { value: gt, configurable: true, writable: true });
dat('navigator', {});
dat('location', { protocol: 'file:', hostname: '' });
dat('Blob', function (parts) { this.parts = parts; });
dat('URL', { createObjectURL: () => 'blob:x', revokeObjectURL() {} });
dat('setTimeout', (f) => f());

require('../app.js');
assert.ok(ids['chon-bo'].innerHTML.indexOf('<option') >= 0, 'danh sách bó phải được vẽ');
assert.ok(ids['thong-tin'].innerHTML.indexOf(goi.bo[0].ten) >= 0, 'thông tin bó đầu phải hiện');
assert.ok(ids['vung-bang'].innerHTML.indexOf('<table') >= 0, 'bảng phải được vẽ');
assert.strictEqual(ids['trang-thai-goi'].textContent.indexOf(String(goi.bo.length)) >= 0, true);

// nhập số đo đúng lý thuyết cho bó đầu (bó 1 đầu) -> ĐẠT
const bo = goi.bo[0];
bo.cac_cap.forEach((c, i) => { if (c.dl > 0) ids['vung-bang'].handlers.input({ target: { dataset: { i: String(i), f: 'tong' }, value: String(c.dl) } }); });
assert.ok(ids['tom-tat'].innerHTML.indexOf('ĐẠT') >= 0, 'tóm tắt phải báo ĐẠT: ' + ids['tom-tat'].innerHTML.slice(0, 120));
assert.ok(JSON.parse(kho['capdul.nhap.' + L.khoaLuu(goi, bo)]).hang.length > 0, 'số nhập phải được lưu nháp');
const iCuoi = bo.cac_cap.findIndex(c => Math.abs(c.cap - 1) < 1e-9);
assert.strictEqual(outs['kl-' + iCuoi].textContent, 'ĐẠT');

// sửa lệch 10% -> KHÔNG ĐẠT
ids['vung-bang'].handlers.input({ target: { dataset: { i: String(iCuoi), f: 'tong' }, value: String(bo.cac_cap[iCuoi].dl * 1.1) } });
assert.ok(ids['tom-tat'].innerHTML.indexOf('KHÔNG ĐẠT') >= 0);

// lưu kết quả, đổi sang bó 2 đầu
ids['luu-ket-qua'].handlers.click();
assert.ok(ids['ds-luu'].innerHTML.indexOf('KHÔNG ĐẠT') >= 0, 'lịch sử phải có bản vừa lưu');
const iAB = goi.bo.findIndex(b => b.dau_cang === 'AB');
ids['chon-bo'].handlers.change({ target: { value: String(iAB) } });
assert.ok(ids['vung-bang'].innerHTML.indexOf('data-f="A"') >= 0, 'bó 2 đầu phải có ô kích A');
ids['tai-csv'].handlers.click();
ids['xoa'].handlers.click();
console.log('app.smoke: ok');
