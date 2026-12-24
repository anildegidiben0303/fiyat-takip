// ============================================
// Bant programı: plan, sipariş eşleştirme, öneri ve Excel alıp verme
// Plan tarihe bağlı tutulur: her bant için her gün bir hücre (bant_gunler).
// ============================================
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const ExcelJS = require('exceljs');

const GUN = 86400000;
const gunNo = s => { const t = /^\d{4}-\d{2}-\d{2}/.test(String(s || '')) ? Date.parse(String(s).slice(0, 10) + 'T00:00:00Z') : NaN; return isNaN(t) ? null : Math.round(t / GUN); };
const gunStr = n => new Date(n * GUN).toISOString().slice(0, 10);
const bugunStr = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/Istanbul', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
const haftaSonu = n => { const g = new Date(n * GUN).getUTCDay(); return g === 0 || g === 6; };
const jsonDizi = v => { if (Array.isArray(v)) return v; try { const d = JSON.parse(v || '[]'); return Array.isArray(d) ? d : []; } catch (e) { return []; } };

// Türkçe harf ve noktalama farkını yok sayar: "ÖZ-Şort" -> "OZ SORT"
const HARF = { 'İ': 'I', 'Ş': 'S', 'Ğ': 'G', 'Ü': 'U', 'Ö': 'O', 'Ç': 'C', 'Â': 'A', 'Î': 'I', 'Û': 'U' };
const sade = s => String(s || '').toLocaleUpperCase('tr-TR').replace(/[İŞĞÜÖÇÂÎÛ]/g, h => HARF[h]).replace(/[^A-Z0-9]+/g, ' ').trim();
const iceriyor = (metin, parca) => !!parca && (' ' + metin + ' ').includes(' ' + parca + ' ');

function metinAdet(metin) {
  const m = String(metin || '').match(/(\d{1,3}(?:[.,]\d{3})+|\d+)\s*AD(?:ET)?\b/i);
  return m ? parseInt(m[1].replace(/[.,]/g, '')) : 0;
}
function metinTermin(metin) {
  const m = String(metin || '').match(/(\d{1,2})[.,/](\d{1,2})[.,/](\d{4})/);
  if (!m) return null;
  const s = m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  const n = gunNo(s);
  return n !== null && gunStr(n) === s ? s : null;
}

// Aynı bantta arka arkaya gelen aynı yazılı günler tek iştir; aradaki kapalı günler işi bölmez.
function bloklar(gunler, kapaliMi) {
  const sirali = [...gunler].sort((a, b) => a.bant_id - b.bant_id || a.tarih.localeCompare(b.tarih));
  const sonuc = [];
  let b = null;
  for (const g of sirali) {
    const n = gunNo(g.tarih);
    let bitisik = b && b.bant === g.bant_id && b.metin === g.metin && b.siparisId === (g.siparis_id || 0) && b.siparisRenk === (g.siparis_renk || '');
    for (let i = b ? b.bit + 1 : n; bitisik && i < n; i++) if (!kapaliMi(i)) bitisik = false;
    if (bitisik) { b.bit = n; b.gunler.push(g); if (!kapaliMi(n)) b.isGunu++; continue; }
    b = { bant: g.bant_id, metin: g.metin, siparisId: g.siparis_id || 0, siparisRenk: g.siparis_renk || '', bas: n, bit: n, isGunu: kapaliMi(n) ? 0 : 1, gunler: [g] };
    sonuc.push(b);
  }
  return sonuc;
}

// Siparişi renk satırlarına ayırır; tamamlanan, iptal edilen ve yüklenenler gelmez.
function siparisKalemleri(s) {
  if (/^(Tamamland|İptal)/.test(String(s.durum || ''))) return [];
  const terminler = [s.termin, ...jsonDizi(s.termin_detay).map(t => t && t.termin)].filter(t => gunNo(t) !== null).sort();
  const termin = terminler[0] || '';
  const ortak = { siparisId: s.id, model: s.urun_aciklamasi || '', musteri: s.musteri_adi || '', gorsel: s.gorsel || '' };
  const renkler = jsonDizi(s.renk_detay).filter(r => r && (r.renk || parseInt(r.adet)));
  if (!renkler.length) return s.yuklendi ? [] : [{ ...ortak, renk: s.renk || '', adet: parseInt(s.miktar) || 0, termin }];
  return renkler.filter(r => !r.yuklendi).map(r => ({ ...ortak, renk: r.renk || '', adet: parseInt(r.adet) || 0, termin: gunNo(r.termin) !== null ? r.termin : termin }));
}
const kalemAnahtari = (id, renk) => id + '|' + sade(renk);

// Hangi kalem bantta, hangisi değil, hangisi belirsiz?
// Belirsiz: aynı model bantta yazıyor ama renk ya da adet tutmuyor. Gizlenmez, kullanıcıya sorulur.
function eslestir(siparisler, blokListesi) {
  const yerlesen = new Set(), kontrol = new Map();
  const adaylar = [];
  for (const s of siparisler) {
    const kalemler = siparisKalemleri(s);
    if (kalemler.length) adaylar.push({ s, kalemler, model: sade(s.urun_aciklamasi), toplam: kalemler.reduce((t, k) => t + k.adet, 0), acilis: gunNo(s.siparis_tarihi || s.created_at) });
  }
  for (const b of blokListesi) {
    if (b.siparisId) {
      const a = adaylar.find(x => x.s.id === b.siparisId);
      if (a) a.kalemler.forEach(k => { if (!b.siparisRenk || sade(b.siparisRenk) === sade(k.renk)) yerlesen.add(kalemAnahtari(k.siparisId, k.renk)); });
      continue;
    }
    const metin = sade(b.metin), adet = metinAdet(b.metin), termin = metinTermin(b.metin);
    const uygun = adaylar.filter(a => iceriyor(metin, a.model)).map(a => {
      let tutan = a.kalemler.filter(k => k.renk && iceriyor(metin, sade(k.renk)));
      if (!tutan.length && adet) { const ayniAdet = a.kalemler.filter(k => k.adet === adet); if (ayniAdet.length === 1) tutan = ayniAdet; }
      if (!tutan.length && (a.kalemler.length === 1 || (adet && adet === a.toplam))) tutan = a.kalemler;
      const adetTutar = !!adet && (adet === a.toplam || a.kalemler.some(k => k.adet === adet)), terminTutar = !!termin && a.kalemler.some(k => k.termin === termin);
      // Sipariş açılmadan çok önce biten iş büyük olasılıkla eski sipariştir: ikisi de tutarsa bantta say, biri tutarsa sor, hiçbiri tutmazsa geç.
      const eski = a.acilis !== null && b.bit < a.acilis - 30;
      if (eski && !adetTutar && !terminTutar) return null;
      if (eski && !(adetTutar && terminTutar)) tutan = [];
      return { a, tutan, puan: (adetTutar ? 4 : 0) + (terminTutar ? 2 : 0) + (tutan.length ? 1 : 0) };
    }).filter(Boolean).sort((x, y) => y.puan - x.puan);
    if (!uygun.length) continue;
    const net = uygun[0].tutan.length && (uygun.length === 1 || uygun[0].puan > uygun[1].puan);
    if (net) uygun[0].tutan.forEach(k => yerlesen.add(kalemAnahtari(k.siparisId, k.renk)));
    uygun.slice(net ? 1 : 0).forEach(u => u.a.kalemler.forEach(k => {
      const an = kalemAnahtari(k.siparisId, k.renk);
      if (!kontrol.has(an)) kontrol.set(an, b);
    }));
  }
  const bekleyen = adaylar.flatMap(a => a.kalemler).filter(k => !yerlesen.has(kalemAnahtari(k.siparisId, k.renk)))
    .map(k => ({ ...k, benzer: kontrol.get(kalemAnahtari(k.siparisId, k.renk)) || null }))
    .sort((a, b) => (a.termin || '9999').localeCompare(b.termin || '9999') || a.siparisId - b.siparisId);
  return bekleyen;
}

// Bantın günlük adedi: elle girildiyse o, yoksa son 6 ay ve sonrasındaki işlerin ortancası.
function gunlukAdet(hat, blokListesi, bugun) {
  if (hat.gunluk_adet > 0) return hat.gunluk_adet;
  const oran = blokListesi.filter(b => b.bant === hat.id && b.bit >= bugun - 180 && b.isGunu >= 2).map(b => metinAdet(b.metin) / b.isGunu).filter(x => x > 0).sort((a, b) => a - b);
  return oran.length >= 3 ? Math.round(oran[Math.floor(oran.length / 2)]) : 0;
}

function ilkBosluk(dolu, sure, bugun, kapaliMi) {
  let bas = null, sayi = 0;
  for (let g = bugun; g < bugun + 1100; g++) {
    if (kapaliMi(g)) continue;
    if (dolu.has(g)) { bas = null; sayi = 0; continue; }
    if (bas === null) bas = g;
    if (++sayi >= sure) return { bas, bit: g };
  }
  return null;
}

// Her öneri sonrakiler için dolu sayılır; iki sipariş aynı güne önerilmez.
function oner(bekleyen, hatlar, blokListesi, bugun, kapaliMi) {
  const aktif = hatlar.filter(h => blokListesi.some(b => b.bant === h.id && b.bit >= bugun - 60));
  const kullan = aktif.length ? aktif : hatlar;
  const dolu = new Map(hatlar.map(h => [h.id, new Set()]));
  blokListesi.forEach(b => b.gunler.forEach(g => dolu.get(b.bant)?.add(gunNo(g.tarih))));
  const sonuc = new Map();
  const sirali = [...bekleyen.filter(k => !k.benzer), ...bekleyen.filter(k => k.benzer)];
  for (const k of sirali) {
    const t = gunNo(k.termin), model = sade(k.model);
    const gec = a => t !== null && a.bit > t ? 1 : 0;
    const adaylar = kullan.map(h => {
      const sureBelli = h.gunluk > 0 && k.adet > 0;
      const sure = sureBelli ? Math.ceil(k.adet / h.gunluk) : 1;
      const ar = ilkBosluk(dolu.get(h.id), sure, bugun, kapaliMi);
      if (!ar) return null;
      const ayni = blokListesi.some(b => b.bant === h.id && b.bit >= bugun - 365 && iceriyor(sade(b.metin), model));
      return { bant: h.id, ...ar, sure, sureBelli, ayniModel: ayni };
    }).filter(Boolean).sort((x, y) => gec(x) - gec(y) || y.ayniModel - x.ayniModel || x.bit - y.bit);
    const s = adaylar[0];
    if (!s) continue;
    for (let g = s.bas; g <= s.bit; g++) dolu.get(s.bant).add(g);
    sonuc.set(k, { bant: s.bant, baslangic: gunStr(s.bas), bitis: s.sureBelli ? gunStr(s.bit) : null, gun: s.sureBelli ? s.sure : null, ayniModel: s.ayniModel,
      termineYetisir: t === null || !s.sureBelli ? null : !gec(s) });
  }
  return bekleyen.map(k => ({ ...k, oneri: sonuc.get(k) || null }));
}

// --- plan değişiklikleri (tek bantın hücreleri: Map gunNo -> hücre) ---
function sonrakiIsGunu(n, kapaliMi) { do { n++; } while (kapaliMi(n)); return n; }

// Hücreleri sırayla yerleştirir; yalnızca yer kalmayanlar ileri gider, aradaki boş günler kaymayı emer.
function iteleyerekYaz(hucreler, sonrakiler, ilkBos, kapaliMi) {
  let imlec = ilkBos, kayan = 0;
  for (const [n, h] of sonrakiler) {
    let hedef = n;
    if (n < imlec) { hedef = imlec; kayan++; }
    hucreler.set(hedef, h);
    if (hedef >= imlec) imlec = sonrakiIsGunu(hedef, kapaliMi);
  }
  return kayan;
}
function yerlestir(hucreler, { bas, gun, veri, kaydir }, kapaliMi) {
  const gunler = [bas];
  while (gunler.length < gun) gunler.push(sonrakiIsGunu(gunler[gunler.length - 1], kapaliMi));
  const dolu = gunler.filter(g => hucreler.has(g));
  if (dolu.length && !kaydir) return { dolu };
  const son = gunler[gunler.length - 1];
  const yeni = gunler.map((g, i) => [g, veri(i)]);
  if (!dolu.length) { yeni.forEach(([g, h]) => hucreler.set(g, h)); return { kayan: 0, son }; }
  const sonrakiler = [...hucreler].filter(([n]) => n >= bas).sort((a, b) => a[0] - b[0]);
  sonrakiler.forEach(([n]) => hucreler.delete(n));
  yeni.forEach(([g, h]) => hucreler.set(g, h));
  return { kayan: iteleyerekYaz(hucreler, sonrakiler, sonrakiIsGunu(son, kapaliMi), kapaliMi), son };
}
// Silinen iş günü kadar sonraki işleri öne çeker; aradaki boşluklar korunur.
function oneCek(hucreler, bas, adet, kapaliMi) {
  const sonrakiler = [...hucreler].filter(([n]) => n >= bas).sort((a, b) => a[0] - b[0]);
  sonrakiler.forEach(([n]) => hucreler.delete(n));
  let enAz = kapaliMi(bas) ? sonrakiIsGunu(bas, kapaliMi) : bas;
  for (const [n, h] of sonrakiler) {
    let hedef = n;
    for (let i = 0; i < adet; i++) { do { hedef--; } while (kapaliMi(hedef)); }
    if (hedef < enAz) hedef = enAz;
    hucreler.set(hedef, h);
    enAz = sonrakiIsGunu(hedef, kapaliMi);
  }
}

// --- Excel renkleri ---
function temaRenkleri(xml) {
  const al = ad => { const m = String(xml || '').match(new RegExp('<a:' + ad + '>[\\s\\S]*?(?:lastClr|srgbClr val)="([0-9A-Fa-f]{6})"')); return m ? m[1].toUpperCase() : null; };
  return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].map(al);
}
function tonla(hex, tint) {
  if (!tint) return hex;
  const [r, g, b] = [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16) / 255);
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn;
  let l = (mx + mn) / 2, h = 0;
  const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
  if (d) h = mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
  l = tint < 0 ? l * (1 + tint) : l + (1 - l) * tint;
  const c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs(h % 2 - 1)), m = l - c / 2;
  const u = [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][Math.floor(h) % 6];
  return u.map(v => Math.round((v + m) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
function dolguRengi(hucre, tema) {
  const f = hucre.fill;
  if (!f || f.type !== 'pattern' || f.pattern !== 'solid' || !f.fgColor) return '';
  if (f.fgColor.argb) return '#' + String(f.fgColor.argb).slice(-6).toUpperCase();
  const t = tema[f.fgColor.theme];
  return t ? '#' + tonla(t, f.fgColor.tint || 0) : '';
}
function hucreMetni(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') {
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    if (v.richText) return v.richText.map(t => t.text).join('');
    if ('result' in v) return hucreMetni(v.result);
    if ('text' in v) return hucreMetni(v.text);
    return '';
  }
  return String(v);
}
const hucreTarihi = v => { if (v && typeof v === 'object' && 'result' in v) v = v.result; return v instanceof Date && !isNaN(v) ? Math.round(v.getTime() / GUN) : gunNo(v); };
const notMetni = n => (!n ? '' : typeof n === 'string' ? n : (n.texts || []).map(t => t.text).join('')).replace(/^\s*Yazar:\s*/i, '').trim();

function resimBoyutu(b) {
  try {
    if (b.readUInt32BE(0) === 0x89504E47) return { en: b.readUInt32BE(16), boy: b.readUInt32BE(20) };
    if (b.readUInt16BE(0) === 0xFFD8) {
      let i = 2;
      while (i < b.length - 9) {
        if (b[i] !== 0xFF) { i++; continue; }
        const m = b[i + 1];
        if (m >= 0xC0 && m <= 0xCF && ![0xC4, 0xC8, 0xCC].includes(m)) return { boy: b.readUInt16BE(i + 5), en: b.readUInt16BE(i + 7) };
        i += 2 + b.readUInt16BE(i + 2);
      }
    }
  } catch (e) { /* bozuk resim */ }
  return null;
}

// Örnek düzen: 1. satır bant adları; her bant için tarih | model | siyah ayraç; her satır bir gün.
// Gün bilgisi A sütunundan okunur (boş duran bantların tarih sütunları kaymış olabiliyor).
async function exceldenOku(dosya) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(dosya);
  const ws = wb.worksheets[0];
  if (!ws) return null;
  const tema = temaRenkleri(wb._themes && wb._themes.theme1);
  const hatlar = [];
  ws.getRow(1).eachCell((c, sutun) => { const ad = hucreMetni(c.value).trim(); if (sutun > 1 && ad) hatlar.push({ ad: hatlar.some(h => h.ad === ad) ? ad + ' (' + sutun + ')' : ad, sutun }); });
  const satirGun = new Map(), gorulen = new Set(), kapali = [];
  for (let r = 2; r <= ws.rowCount; r++) {
    const c = ws.getRow(r).getCell(1), n = hucreTarihi(c.value);
    if (n === null || gorulen.has(n)) continue;
    gorulen.add(n); satirGun.set(r, n);
    if (!haftaSonu(n) && dolguRengi(c, tema) === '#000000') kapali.push(gunStr(n));
  }
  if (!hatlar.length || satirGun.size < 5) return null;
  const hucreler = [];
  for (const [r, n] of satirGun) for (const h of hatlar) {
    const c = ws.getRow(r).getCell(h.sutun), metin = hucreMetni(c.value).trim();
    if (!metin) continue;
    const renk = dolguRengi(c, tema);
    hucreler.push({ satir: r, ad: h.ad, tarih: gunStr(n), metin, renk: renk === '#000000' ? '' : renk, notlar: notMetni(c.note), resimler: [] });
  }
  // resmi, aynı sütunda en çok örtüştüğü işe bağla
  const kapaliSet = new Set(kapali.map(gunNo)), kapaliMi = n => haftaSonu(n) || kapaliSet.has(n);
  const isler = new Map(hatlar.map((h, i) => [h.sutun, bloklar(hucreler.filter(c => c.ad === h.ad).map(c => ({ ...c, bant_id: i, asil: c })), kapaliMi)]));
  let bagsizResim = 0;
  for (const im of ws.getImages()) {
    const media = wb.getImage(im.imageId);
    if (!media || !media.buffer || !/^(png|jpe?g|gif)$/i.test(media.extension)) { bagsizResim++; continue; }
    const tl = im.range.tl, br = im.range.br, sutun = tl.nativeCol + 1;
    const is = isler.get(sutun) || isler.get(sutun - 1) || isler.get(sutun + 1) || [];
    const bas = tl.nativeRow + 1, bit = br ? br.nativeRow + 1 : bas + Math.max(0, Math.round((im.range.ext ? im.range.ext.height : 68) / 13.6) - 1);
    let en = null, enPuan = 0;
    for (const b of is) {
      const ortak = Math.min(bit, b.gunler[b.gunler.length - 1].satir) - Math.max(bas, b.gunler[0].satir) + 1;
      if (ortak > enPuan) { en = b; enPuan = ortak; }
    }
    if (en) en.gunler[0].asil.resimler.push({ buffer: media.buffer, uzanti: media.extension.toLowerCase().replace('jpeg', 'jpg') }); else bagsizResim++;
  }
  return { hatlar: hatlar.map(h => h.ad), kapali, hucreler, bagsizResim };
}

async function exceleYaz({ hatlar, gunler, kapaliMi, resimYolu, bugun }) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Bant');
  const siyah = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF000000' } };
  const gri = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF808080' } };
  const tarihYazi = { name: 'Calibri', size: 8, color: { argb: 'FFC00000' } }, yazi = { name: 'Calibri', size: 8, color: { theme: 1 } };
  const sonSutun = hatlar.length * 3;
  ws.properties.defaultRowHeight = 10.2;
  hatlar.forEach((h, i) => {
    ws.getColumn(i * 3 + 1).width = 5.78; ws.getColumn(i * 3 + 2).width = 50.78;
    ws.getColumn(i * 3 + 3).width = 8.89; ws.getColumn(i * 3 + 3).fill = siyah;
  });
  const r1 = ws.getRow(1); r1.height = 22.2;
  for (let c = 1; c <= sonSutun; c++) { r1.getCell(c).fill = c % 3 === 2 ? gri : siyah; r1.getCell(c).font = { name: 'Calibri', size: 18, bold: true, color: c % 3 === 1 ? { argb: 'FFC00000' } : { theme: 1 } }; r1.getCell(c).border = { bottom: { style: 'medium' } }; }
  hatlar.forEach((h, i) => { r1.getCell(i * 3 + 2).value = h.ad; });
  const nolar = gunler.map(g => gunNo(g.tarih));
  const ilk = Math.min(bugun, ...nolar), son = Math.max(bugun, ...nolar) + 120;
  const satir = n => n - ilk + 2;
  for (let n = ilk; n <= son; n++) {
    const r = ws.getRow(satir(n)), k = kapaliMi(n);
    r.height = 10.2;
    for (let c = 1; c <= sonSutun; c++) {
      if (c % 3 === 1) { const h = r.getCell(c); h.value = new Date(n * GUN); h.numFmt = 'd-mmm'; h.font = tarihYazi; }
      if (k || c % 3 === 0) r.getCell(c).fill = siyah;
    }
  }
  const sutunNo = new Map(hatlar.map((h, i) => [h.id, i * 3 + 2]));
  for (const g of gunler) {
    const c = ws.getRow(satir(gunNo(g.tarih))).getCell(sutunNo.get(g.bant_id));
    c.value = g.metin; c.font = yazi;
    if (g.renk && !kapaliMi(gunNo(g.tarih))) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + g.renk.slice(1).toUpperCase() } };
    if (g.notlar) c.note = g.notlar;
  }
  const kimlik = new Map();
  for (const b of bloklar(gunler, kapaliMi)) {
    const resimler = b.gunler.flatMap(g => jsonDizi(g.gorsel));
    resimler.forEach((ad, i) => {
      if (!kimlik.has(ad)) {
        let kayit = null;
        const yol = resimYolu(ad), uz = path.extname(ad).slice(1).toLowerCase();
        if (/^(png|jpe?g|gif)$/.test(uz) && fs.existsSync(yol)) {
          const boyut = resimBoyutu(fs.readFileSync(yol)) || { en: 1, boy: 1 };
          kayit = { id: wb.addImage({ filename: yol, extension: uz === 'jpg' ? 'jpeg' : uz }), oran: boyut.en / boyut.boy };
        }
        kimlik.set(ad, kayit);
      }
      const k = kimlik.get(ad);
      if (!k) return;
      let boy = Math.max(2, Math.min(5, b.bit - b.bas + 1)) * 13.6, en = boy * k.oran;
      if (en > 80) { boy = boy * 80 / en; en = 80; }
      const solPx = 360 - 85 * (i + 1);
      ws.addImage(k.id, { tl: { nativeCol: sutunNo.get(b.bant) - 1, nativeColOff: Math.round(Math.max(0, solPx) * 9525), nativeRow: satir(b.bas) - 1, nativeRowOff: 0 }, ext: { width: Math.round(en), height: Math.round(boy) }, editAs: 'oneCell' });
    });
  }
  ws.views = [{ state: 'frozen', ySplit: 1, topLeftCell: 'A' + Math.max(2, satir(bugun) - 7), activeCell: 'A' + satir(bugun) }];
  return wb;
}

// Yeni iş için komşularından farklı bir renk
const PALET = ['#F4B183', '#92D050', '#00B0F0', '#FFC000', '#BDD7EE', '#F2B4E3', '#FB7D86', '#A9D18E', '#FFE699', '#9DC3E6', '#FFFF00', '#D6DCE5'];

module.exports = function bantPlaniKur(app, { db, uploadsDir, multer }) {
  db.exec(`
    CREATE TABLE IF NOT EXISTS bant_hatlar (id INTEGER PRIMARY KEY AUTOINCREMENT, ad TEXT NOT NULL, sira INTEGER DEFAULT 0, gunluk_adet INTEGER DEFAULT 0);
    CREATE TABLE IF NOT EXISTS bant_gunler (
      bant_id INTEGER NOT NULL, tarih TEXT NOT NULL, metin TEXT NOT NULL, renk TEXT DEFAULT '', gorsel TEXT DEFAULT '[]', notlar TEXT DEFAULT '',
      siparis_id INTEGER DEFAULT 0, siparis_renk TEXT DEFAULT '', PRIMARY KEY (bant_id, tarih));
    CREATE TABLE IF NOT EXISTS bant_kapali (tarih TEXT PRIMARY KEY);
    CREATE TABLE IF NOT EXISTS bant_haric (siparis_id INTEGER NOT NULL, renk TEXT NOT NULL DEFAULT '', PRIMARY KEY (siparis_id, renk));
    CREATE TABLE IF NOT EXISTS bant_gecmis (id INTEGER PRIMARY KEY AUTOINCREMENT, zaman TEXT DEFAULT (datetime('now','localtime')), aciklama TEXT, veri TEXT);
  `);
  const TABLOLAR = { bant_hatlar: ['id', 'ad', 'sira', 'gunluk_adet'], bant_gunler: ['bant_id', 'tarih', 'metin', 'renk', 'gorsel', 'notlar', 'siparis_id', 'siparis_renk'], bant_kapali: ['tarih'] };
  const yaz = (tablo, k) => db.prepare(`INSERT INTO ${tablo} (${TABLOLAR[tablo].join(',')}) VALUES (${TABLOLAR[tablo].map(s => '@' + s).join(',')})`).run(k);
  const hatlariAl = () => db.prepare('SELECT * FROM bant_hatlar ORDER BY sira, id').all();
  const gunleriAl = () => db.prepare('SELECT * FROM bant_gunler').all();
  const kapaliFn = () => { const s = new Set(db.prepare('SELECT tarih FROM bant_kapali').all().map(x => gunNo(x.tarih))); return n => haftaSonu(n) || s.has(n); };

  class Hata extends Error { constructor(m, ek) { super(m); this.ek = ek; } }
  class Deneme extends Error {}
  const sarmala = f => async (req, res) => {
    try { await f(req, res); } catch (e) {
      if (e instanceof Hata) return res.status(400).json({ hata: e.message, ...e.ek });
      console.error('bant:', e); if (!res.headersSent) res.status(500).json({ hata: 'Bant işlemi yapılamadı: ' + e.message });
    }
  };
  // Her değişiklikten önce planın kopyası saklanır ("Geri al" için son 10 işlem)
  function degistir(aciklama, islem, deneme) {
    let sonuc;
    try {
      db.transaction(() => {
        if (!deneme) {
          const veri = Object.fromEntries(Object.keys(TABLOLAR).map(t => [t, db.prepare(`SELECT * FROM ${t}`).all()]));
          db.prepare('INSERT INTO bant_gecmis (aciklama, veri) VALUES (?, ?)').run(aciklama, JSON.stringify(veri));
          db.prepare('DELETE FROM bant_gecmis WHERE id NOT IN (SELECT id FROM bant_gecmis ORDER BY id DESC LIMIT 10)').run();
        }
        sonuc = islem();
        if (deneme) throw new Deneme();
      })();
    } catch (e) { if (!(e instanceof Deneme)) throw e; }
    return sonuc;
  }
  const bantHucreleri = id => new Map(db.prepare('SELECT * FROM bant_gunler WHERE bant_id = ?').all(id).map(g => [gunNo(g.tarih), g]));
  function bantiYaz(id, hucreler) {
    db.prepare('DELETE FROM bant_gunler WHERE bant_id = ?').run(id);
    hucreler.forEach((h, n) => yaz('bant_gunler', { gorsel: '[]', notlar: '', renk: '', siparis_id: 0, siparis_renk: '', ...h, bant_id: id, tarih: gunStr(n) }));
  }
  // Değişiklik yüzünden termini yeni kaçırılan işler
  function gecKalanlar(kapaliMi) {
    return new Map(bloklar(gunleriAl(), kapaliMi).filter(b => { const t = gunNo(metinTermin(b.metin)); return t !== null && b.bit > t; }).map(b => [b.bant + '|' + b.metin, b]));
  }
  const hatBul = id => { const h = db.prepare('SELECT * FROM bant_hatlar WHERE id = ?').get(parseInt(id) || 0); if (!h) throw new Hata('Bant bulunamadı'); return h; };
  function blokBul(bant, tarih, metin, kapaliMi) {
    const n = gunNo(tarih);
    const b = bloklar([...bantHucreleri(bant).values()], kapaliMi).find(x => n !== null && x.bas <= n && x.bit >= n);
    if (!b || b.metin !== metin) throw new Hata('Bu iş az önce değişmiş. Sayfayı yenileyip tekrar deneyin.');
    return b;
  }
  const kopyaResim = ad => { // sipariş silinince görseli de siliniyor; bant kendi kopyasını tutar
    const kaynak = path.join(uploadsDir, path.basename(ad || ''));
    if (!ad || !/\.(png|jpe?g|gif|webp|bmp)$/i.test(ad) || !fs.existsSync(kaynak)) return '';
    return resimSakla(fs.readFileSync(kaynak), path.extname(ad).slice(1).toLowerCase());
  };
  function resimSakla(buffer, uzanti) {
    const ad = 'bant-' + crypto.createHash('sha1').update(buffer).digest('hex').slice(0, 20) + '.' + uzanti;
    const yol = path.join(uploadsDir, ad);
    if (!fs.existsSync(yol)) fs.writeFileSync(yol, buffer);
    return ad;
  }

  const K = '/api/siparisler/';

  app.get(K + 'bant-json', sarmala((req, res) => {
    const kapaliMi = kapaliFn(), bugun = bugunStr(), b0 = gunNo(bugun);
    const hepsi = gunleriAl(), bl = bloklar(hepsi, kapaliMi);
    const hatlar = hatlariAl().map(h => ({ ...h, gunluk: gunlukAdet(h, bl, b0) }));
    const siparisler = db.prepare('SELECT * FROM siparisler').all();
    const haric = new Set(db.prepare('SELECT * FROM bant_haric').all().map(x => x.siparis_id + '|' + x.renk));
    const tum = eslestir(siparisler, bl);
    const disarida = tum.filter(k => haric.has(kalemAnahtari(k.siparisId, k.renk)));
    const bekleyen = hatlar.length ? oner(tum.filter(k => !haric.has(kalemAnahtari(k.siparisId, k.renk))), hatlar, bl, b0, kapaliMi) : [];
    const sade2 = k => ({ ...k, benzer: k.benzer ? { bant: k.benzer.bant, metin: k.benzer.metin, baslangic: gunStr(k.benzer.bas), bitis: gunStr(k.benzer.bit) } : null });
    const nolar = hepsi.map(g => gunNo(g.tarih));
    const ilk = nolar.length ? Math.min(b0, ...nolar) : b0;
    const bas = req.query.gecmis === '1' ? ilk : Math.max(ilk, b0 - 21);
    const son = Math.max(b0, ...nolar) + 60;
    const geri = db.prepare('SELECT aciklama FROM bant_gecmis ORDER BY id DESC LIMIT 1').get();
    res.json({ bugun, baslangic: gunStr(bas), bitis: gunStr(son), gecmisVar: ilk < b0 - 21, hatlar, bekleyen: bekleyen.map(sade2), haric: disarida.map(sade2), palet: PALET, geriAl: geri ? geri.aciklama : '',
      kapali: db.prepare('SELECT tarih FROM bant_kapali').all().map(x => x.tarih),
      isler: bl.filter(b => b.bit >= bas).map(b => { const t = gunNo(metinTermin(b.metin)); return { bant: b.bant, metin: b.metin, siparisId: b.siparisId, bas: gunStr(b.bas), bit: gunStr(b.bit), isGunu: b.isGunu, gec: t !== null && b.bit > t,
        gunler: b.gunler.map(g => ({ t: g.tarih, r: g.renk, n: g.notlar })), resimler: b.gunler.flatMap(g => jsonDizi(g.gorsel)) }; }) });
  }));

  app.post(K + 'bant-yerlestir', sarmala((req, res) => {
    const { baslangic, metin, renk, notlar, siparis_id, siparis_renk, kaydir, deneme, eski } = req.body;
    const kapaliMi = kapaliFn(), hat = hatBul(req.body.bant), bas = gunNo(baslangic), gun = parseInt(req.body.gun), yazi = String(metin || '').trim();
    if (bas === null) throw new Hata('Başlangıç tarihi seçin');
    if (!(gun >= 1 && gun <= 200)) throw new Hata('Gün sayısı 1 ile 200 arasında olmalı');
    if (!yazi) throw new Hata('Bantta görünecek yazı boş olamaz');
    if (renk && !/^#[0-9a-f]{6}$/i.test(renk)) throw new Hata('Renk geçersiz');
    const sonuc = degistir((eski ? 'Düzenleme: ' : 'Yerleştirme: ') + yazi, () => {
      const once = gecKalanlar(kapaliMi);
      let gorsel = '[]', sid = 0, srenk = '';
      if (eski) {
        const b = blokBul(eski.bant, eski.baslangic, eski.metin, kapaliMi);
        gorsel = JSON.stringify(b.gunler.flatMap(g => jsonDizi(g.gorsel))); sid = b.siparisId; srenk = b.siparisRenk;
        const h = bantHucreleri(b.bant); b.gunler.forEach(g => h.delete(gunNo(g.tarih))); bantiYaz(b.bant, h);
      } else if (siparis_id) {
        const s = db.prepare('SELECT * FROM siparisler WHERE id = ?').get(parseInt(siparis_id));
        if (!s) throw new Hata('Sipariş bulunamadı');
        sid = s.id; srenk = String(siparis_renk || '');
        const r = deneme ? '' : kopyaResim(s.gorsel); if (r) gorsel = JSON.stringify([r]);
      }
      const hucreler = bantHucreleri(hat.id);
      const s = yerlestir(hucreler, { bas, gun, kaydir: !!kaydir, veri: i => ({ metin: yazi, renk: renk || '', gorsel: i ? '[]' : gorsel, notlar: i ? '' : String(notlar || '').trim(), siparis_id: sid, siparis_renk: srenk }) }, kapaliMi);
      if (s.dolu) throw new Hata('Seçilen günlerde başka iş var', { dolu: s.dolu.map(n => ({ tarih: gunStr(n), metin: hucreler.get(n).metin })) });
      bantiYaz(hat.id, hucreler);
      const t = gunNo(metinTermin(yazi));
      return { bitis: gunStr(s.son), kayan: s.kayan, kendisiGec: t !== null && s.son > t,
        yeniGec: [...gecKalanlar(kapaliMi)].filter(([k, b]) => !once.has(k) && b.metin !== yazi).map(([, b]) => ({ metin: b.metin, bitis: gunStr(b.bit) })) };
    }, !!deneme);
    res.json(sonuc);
  }));

  app.post(K + 'bant-sil', sarmala((req, res) => {
    const { bant, baslangic, metin, onecek } = req.body, kapaliMi = kapaliFn();
    degistir('Silme: ' + metin, () => {
      const b = blokBul(hatBul(bant).id, baslangic, metin, kapaliMi), h = bantHucreleri(b.bant);
      b.gunler.forEach(g => h.delete(gunNo(g.tarih)));
      if (onecek) oneCek(h, b.bas, b.isGunu, kapaliMi);
      bantiYaz(b.bant, h);
    });
    res.json({ mesaj: 'ok' });
  }));

  // Tatil günü: kapanan gündeki işler ileri kayar. Açılınca işler yerinde kalır.
  app.post(K + 'bant-tatil', sarmala((req, res) => {
    const n = gunNo(req.body.tarih);
    if (n === null || haftaSonu(n)) throw new Hata('Hafta içi bir gün seçin');
    degistir((req.body.kapali ? 'Tatil: ' : 'Tatil kaldırma: ') + gunStr(n), () => {
      if (!req.body.kapali) return db.prepare('DELETE FROM bant_kapali WHERE tarih = ?').run(gunStr(n));
      db.prepare('INSERT OR IGNORE INTO bant_kapali (tarih) VALUES (?)').run(gunStr(n));
      const kapaliMi = kapaliFn();
      hatlariAl().forEach(hat => {
        const h = bantHucreleri(hat.id); if (!h.has(n)) return;
        const sonra = [...h].filter(([g]) => g >= n).sort((a, b) => a[0] - b[0]); sonra.forEach(([g]) => h.delete(g));
        iteleyerekYaz(h, sonra, sonrakiIsGunu(n, kapaliMi), kapaliMi); bantiYaz(hat.id, h);
      });
    });
    res.json({ mesaj: 'ok' });
  }));

  app.post(K + 'bant-haric', sarmala((req, res) => {
    const id = parseInt(req.body.siparis_id), renk = sade(req.body.renk);
    if (!id) throw new Hata('Sipariş bulunamadı');
    if (req.body.haric) db.prepare('INSERT OR IGNORE INTO bant_haric (siparis_id, renk) VALUES (?, ?)').run(id, renk);
    else db.prepare('DELETE FROM bant_haric WHERE siparis_id = ? AND renk = ?').run(id, renk);
    res.json({ mesaj: 'ok' });
  }));

  app.put(K + 'bant-hat/:id', sarmala((req, res) => {
    const h = hatBul(req.params.id), ad = String(req.body.ad || '').trim(), adet = parseInt(req.body.gunluk_adet) || 0;
    if (!ad) throw new Hata('Bant adı boş olamaz');
    if (adet < 0 || adet > 100000) throw new Hata('Günlük adet geçersiz');
    degistir('Bant ayarı: ' + ad, () => db.prepare('UPDATE bant_hatlar SET ad = ?, gunluk_adet = ? WHERE id = ?').run(ad, adet, h.id));
    res.json({ mesaj: 'ok' });
  }));

  app.post(K + 'bant-geri-al', sarmala((req, res) => {
    const g = db.prepare('SELECT * FROM bant_gecmis ORDER BY id DESC LIMIT 1').get();
    if (!g) throw new Hata('Geri alınacak işlem yok');
    const veri = JSON.parse(g.veri);
    db.transaction(() => {
      Object.keys(TABLOLAR).forEach(t => { db.prepare(`DELETE FROM ${t}`).run(); veri[t].forEach(k => yaz(t, k)); });
      db.prepare('DELETE FROM bant_gecmis WHERE id = ?').run(g.id);
    })();
    res.json({ mesaj: g.aciklama });
  }));

  app.get(K + 'bant-excel', sarmala(async (req, res) => {
    const hatlar = hatlariAl();
    if (!hatlar.length) throw new Hata('Bant planı boş. Önce Excel yükleyin.');
    const bugun = bugunStr();
    const wb = await exceleYaz({ hatlar, gunler: gunleriAl(), kapaliMi: kapaliFn(), bugun: gunNo(bugun), resimYolu: ad => path.join(uploadsDir, path.basename(ad)) });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="BANT-${bugun}.xlsx"`);
    await wb.xlsx.write(res); res.end();
  }));

  // Resimli bant dosyası 20 MB'ı aşıyor; genel Excel sınırı (10 MB) yetmez.
  const yukle = multer({ dest: uploadsDir, limits: { fileSize: 80 * 1024 * 1024 } }).single('excel');
  app.post(K + 'bant-excel', (req, res) => yukle(req, res, sarmala.call(null, async () => {
    if (!req.file) throw new Hata('Dosya alınamadı. En fazla 80 MB .xlsx yükleyin.');
    try {
      if (!/\.xlsx$/i.test(req.file.originalname)) throw new Hata('Yalnızca .xlsx dosyası yüklenebilir. Excel\'de "Farklı Kaydet" ile .xlsx yapın.');
      let okunan;
      try { okunan = await exceldenOku(req.file.path); } catch (e) { console.error('bant excel:', e); throw new Hata('Excel okunamadı, dosya bozuk olabilir. Mevcut plan değişmedi.'); }
      if (!okunan) throw new Hata('Bu dosya bant düzeninde değil: 1. satırda bant adları, A sütununda tarihler olmalı. Mevcut plan değişmedi.');
      degistir('Excel yükleme', () => {
        const eskiHat = new Map(hatlariAl().map(h => [h.ad, h])), idAd = new Map([...eskiHat.values()].map(h => [h.id, h.ad]));
        const bag = new Map(gunleriAl().filter(g => g.siparis_id).map(g => [idAd.get(g.bant_id) + '|' + g.metin, g]));
        Object.keys(TABLOLAR).forEach(t => db.prepare(`DELETE FROM ${t}`).run());
        const yeniId = new Map();
        okunan.hatlar.forEach((ad, i) => { const e = eskiHat.get(ad); yeniId.set(ad, db.prepare('INSERT INTO bant_hatlar (id, ad, sira, gunluk_adet) VALUES (?, ?, ?, ?)').run(e && !yeniId.has(ad) ? e.id : null, ad, i, e ? e.gunluk_adet : 0).lastInsertRowid); });
        okunan.kapali.forEach(t => yaz('bant_kapali', { tarih: t }));
        okunan.hucreler.forEach(h => { const b = bag.get(h.ad + '|' + h.metin); yaz('bant_gunler', { bant_id: yeniId.get(h.ad), tarih: h.tarih, metin: h.metin, renk: h.renk, notlar: h.notlar,
          gorsel: JSON.stringify(h.resimler.map(r => resimSakla(r.buffer, r.uzanti))), siparis_id: b ? b.siparis_id : 0, siparis_renk: b ? b.siparis_renk : '' }); });
      });
      res.json({ mesaj: `${okunan.hatlar.length} bant ve ${okunan.hucreler.length} dolu gün yüklendi`, bagsizResim: okunan.bagsizResim });
    } finally { fs.unlink(req.file.path, () => {}); }
  }).bind(null, req, res)));
};
Object.assign(module.exports, { gunNo, gunStr, haftaSonu, sade, metinAdet, metinTermin, bloklar, eslestir, oner, yerlestir, oneCek, exceldenOku, exceleYaz });
