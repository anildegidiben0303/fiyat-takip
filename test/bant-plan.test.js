const test = require('node:test'), assert = require('node:assert');
const B = require('../bant-plan');
const G = B.gunNo, kapaliMi = B.haftaSonu;
const hucre = (bant, metin, tarihler, ek = {}) => tarihler.map(tarih => ({ bant_id: bant, tarih, metin, ...ek }));
const sip = (id, model, ek = {}) => ({ id, urun_aciklamasi: model, miktar: 1000, durum: 'Üretimde', siparis_tarihi: '2026-12-01', termin: '2027-02-01', renk_detay: '[]', ...ek });
const bekle = (s, g) => B.eslestir(s, B.bloklar(g, kapaliMi));

test('hafta sonu işi bölmez, boş iş günü böler', () => {
  const b = B.bloklar(hucre(1, 'A', ['2027-01-07', '2027-01-08', '2027-01-11', '2027-01-13']), kapaliMi);
  assert.deepEqual(b.map(x => [B.gunStr(x.bas), B.gunStr(x.bit), x.isGunu]), [['2027-01-07', '2027-01-11', 3], ['2027-01-13', '2027-01-13', 1]]);
});
test('bant yazısından adet ve termin okunur', () => {
  assert.equal(B.metinAdet('KOALA 6500 ADET 19,02.2027'), 6500); assert.equal(B.metinTermin('KOALA 6500 ADET 19,02.2027'), '2027-02-19');
  assert.equal(B.metinAdet('X 15.000 ADET'), 15000); assert.equal(B.metinTermin('MARTİ 4000 ADET 18.02'), null);
});
test('Excelde adıyla yazan sipariş bantta sayılır, Türkçe harf farkı sorun olmaz', () => {
  assert.equal(bekle([sip(1, 'Dragon', { miktar: 2500 }), sip(2, 'Şimbad')], [...hucre(1, 'DRAGON 2500 ADET 01.02.2027', ['2027-01-04']), ...hucre(1, 'SİMBAD 1000 ADET', ['2027-01-05'])]).length, 0);
  assert.equal(bekle([sip(1, 'LUCA')], hucre(1, 'LUCAS 9000 ADET', ['2027-01-04'])).length, 1);
});
test('bantta olmayan renk listede kalır ve benzer iş gösterilir', () => {
  const s = sip(1, 'E2648A8', { renk_detay: JSON.stringify([{ renk: 'BLACK', adet: 3320 }, { renk: 'PINK', adet: 3010 }, { renk: 'WHITE', adet: 5, yuklendi: '✓' }]) });
  const r = bekle([s], hucre(1, 'E2648A8- BK27 - BLACK 3320 ADET', ['2027-01-04']));
  assert.deepEqual(r.map(x => [x.renk, !!x.benzer]), [['PINK', false]]);
  const r2 = bekle([s], hucre(1, 'E2648A8 9999 ADET', ['2027-01-04']));
  assert.deepEqual(r2.map(x => !!x.benzer), [true, true]);
});
test('tekrar siparişte adet tutan bantta sayılır, diğeri sorulur', () => {
  const r = bekle([sip(1, 'MARCOS', { miktar: 6050 }), sip(2, 'MARCOS', { miktar: 4000 })], hucre(1, 'MARCOS 6050 ADET', ['2027-01-04']));
  assert.deepEqual(r.map(x => [x.siparisId, !!x.benzer]), [[2, true]]);
});
test('tamamlanan sipariş ve geçen yılki aynı model', () => {
  assert.equal(bekle([sip(1, 'X1', { durum: 'Tamamlandı' }), sip(2, 'X2', { durum: 'İptal' })], []).length, 0);
  assert.deepEqual(bekle([sip(1, 'MARCOS')], hucre(1, 'MARCOS 7000 ADET', ['2026-01-05'])).map(x => x.benzer), [null]);
  assert.deepEqual(bekle([sip(1, 'MARCOS')], hucre(1, 'MARCOS 1000 ADET', ['2026-01-05'])).map(x => !!x.benzer), [true]);
  assert.equal(bekle([sip(1, 'MARCOS')], hucre(1, 'MARCOS 1000 ADET 01.02.2027', ['2026-10-05'])).length, 0);
});
test('aynı adetli iki renkten hangisi olduğu belli değilse sorulur', () => {
  const s = sip(1, 'E1', { renk_detay: JSON.stringify([{ renk: 'Siyah', adet: 3000 }, { renk: 'Pembe', adet: 3000 }]) });
  assert.deepEqual(bekle([s], hucre(1, 'E1 BLACK 3000 ADET', ['2027-01-04'])).map(x => !!x.benzer), [true, true]);
});
test('öneri: dolu gün ve durmuş bant önerilmez, iki öneri çakışmaz', () => {
  const hat = [{ id: 1, ad: 'A', gunluk: 500 }, { id: 2, ad: 'B', gunluk: 500 }];
  const bl = B.bloklar([...hucre(1, 'Z', ['2027-01-04', '2027-01-05']), ...hucre(2, 'ESKİ', ['2026-05-04'])], kapaliMi);
  const r = B.oner(B.eslestir([sip(1, 'K1'), sip(2, 'K2', { termin: '2027-01-06' })], bl), hat, bl, G('2027-01-04'), kapaliMi);
  assert.deepEqual(r.map(x => [x.model, x.oneri.bant, x.oneri.baslangic, x.oneri.bitis, x.oneri.termineYetisir]), [['K2', 1, '2027-01-06', '2027-01-07', false], ['K1', 1, '2027-01-08', '2027-01-11', true]]);
});
const harita = o => new Map(Object.entries(o).map(([t, m]) => [G(t), { metin: m }]));
const oku = h => Object.fromEntries([...h].sort((a, b) => a[0] - b[0]).map(([n, x]) => [B.gunStr(n), x.metin]));
test('araya alma: kayma ilk boşlukta durur, hafta sonuna iş yazılmaz', () => {
  const h = harita({ '2027-01-07': 'A', '2027-01-08': 'B', '2027-01-12': 'C' });
  const veri = () => ({ metin: 'YENİ' });
  assert.equal(B.yerlestir(new Map(h), { bas: G('2027-01-07'), gun: 1, veri, kaydir: false }, kapaliMi).dolu.length, 1);
  assert.equal(B.yerlestir(h, { bas: G('2027-01-07'), gun: 1, veri, kaydir: true }, kapaliMi).kayan, 2);
  assert.deepEqual(oku(h), { '2027-01-07': 'YENİ', '2027-01-08': 'A', '2027-01-11': 'B', '2027-01-12': 'C' });
});
test('silip öne çekme sırayı ve boşluğu korur', () => {
  const h = harita({ '2027-01-11': 'B', '2027-01-13': 'C' });
  B.oneCek(h, G('2027-01-08'), 1, kapaliMi);
  assert.deepEqual(oku(h), { '2027-01-08': 'B', '2027-01-12': 'C' });
});
