/* Çıktılar: Poz Etiketi, Paket Kartı (yazdırma), Çeki Listesi (Excel/PDF), Sevkiyat dosyası (zip) */
'use strict';
const Cikti = (() => {
  // ---------- karekod ----------
  // Poz Etiketi karekodu küçük basıldığı için en küçük sürüm (21×21) hedeflenir: harf-rakam kipi, önce M sonra L düzeltme
  const ALNUM = /^[0-9A-Z $%*+\-.\/:]+$/;
  function qrKucukSvg(metin) {
    if (!ALNUM.test(metin)) return qrSvg(metin, 'M');
    for (const ecl of ['M', 'L']) {
      try { const q = qrcode(1, ecl); q.addData(metin, 'Alphanumeric'); q.make(); return q.createSvgTag({ cellSize: 4, margin: 0, scalable: true }); } catch (e) { /* sığmadı */ }
    }
    return qrSvg(metin, 'M');
  }
  function qrSvg(metin, ecl) {
    qrcode.stringToBytes = qrcode.stringToBytesFuncs['UTF-8'];
    const q = qrcode(0, ecl || 'M');
    q.addData(metin, 'Byte');
    q.make();
    return q.createSvgTag({ cellSize: 4, margin: 0, scalable: true });
  }
  function qrDataUrl(metin, px) {
    qrcode.stringToBytes = qrcode.stringToBytesFuncs['UTF-8'];
    const q = qrcode(0, 'M'); q.addData(metin, 'Byte'); q.make();
    const n = q.getModuleCount(), hucre = Math.max(2, Math.floor((px || 400) / (n + 4)));
    const c = document.createElement('canvas'); c.width = c.height = (n + 4) * hucre;
    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.fillStyle = '#000';
    for (let r = 0; r < n; r++) for (let k = 0; k < n; k++) if (q.isDark(r, k)) g.fillRect((k + 2) * hucre, (r + 2) * hucre, hucre, hucre);
    return c.toDataURL('image/png');
  }
  // Poz Etiketi karekodu: U:<proje>:<poz>:<sıra|T> (kısa ve harf-rakam kipinde, küçük karekoda sığsın diye). Okuyunca UCEL|… biçimine çevrilir.
  const pozKod = (projeNo, poz, sira) => {
    const sn = sira == null ? 'T' : sira;
    // Kısa biçim yalnız harf-rakam kipine uyan ve ':' içermeyen poz/proje için; diğerleri (Türkçe harf vb.) uzun UCEL| biçimiyle basılır
    return (!/[:Ş]/.test(projeNo + poz) && ALNUM.test(`U:${projeNo}:${poz}:${sn}`)) ? `U:${projeNo}:${poz}:${sn}` : `UCEL|${projeNo}|${poz}|${sn}`;
  };
  const paketKod = (projeNo, no) => `UCELPK|${projeNo}|${no}`;
  const kapNo = (projeNo, no) => `${projeNo} - P-${String(no).padStart(2, '0')}`;

  let logoUrl = null;
  async function logo() {
    if (logoUrl) return logoUrl;
    const b = await (await fetch('ucel-logo.png')).blob();
    logoUrl = await new Promise(r => { const f = new FileReader(); f.onload = () => r(f.result); f.readAsDataURL(b); });
    return logoUrl;
  }

  // ---------- yazdırma ----------
  // Yazdırma penceresini kullanıcı tıklamasında hemen aç (veri gelene kadar geçen sürede tarayıcı engellemesin)
  function pencereAc(metin) {
    let w = null; try { w = window.open('', '_blank'); } catch (e) { w = null; }
    if (w && w.document) { w.document.open(); w.document.write(`<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8"><title>${esc(metin || 'Hazırlanıyor')}</title></head><body style="font-family:Arial,sans-serif;padding:40px;font-size:18px;color:#0a4d8c">${esc(metin || 'Hazırlanıyor…')}</body></html>`); w.document.close(); }
    return w;
  }
  function yazdir(html, baslik, hazir) {
    const tam = `<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8"><title>${esc(baslik || 'Yazdır')}</title></head><body>${html}
      <script>window.addEventListener('load',function(){var imgs=[].slice.call(document.images);Promise.all(imgs.map(function(i){return i.complete?1:new Promise(function(r){i.onload=i.onerror=r})})).then(function(){setTimeout(function(){window.focus();window.print()},150)})});<\/script></body></html>`;
    const w = (hazir && !hazir.closed) ? hazir : window.open('', '_blank');
    if (w && w.document) { w.document.open(); w.document.write(tam); w.document.close(); return; }
    const f = document.createElement('iframe');
    f.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0';
    document.body.appendChild(f);
    f.contentDocument.open(); f.contentDocument.write(tam); f.contentDocument.close();
    setTimeout(() => f.remove(), 60000);
  }

  // ---------- Poz Etiketi ----------
  // etiketler: [{projeNo, poz, sira (null=toplu), toplam, ad, profil}]
  // Excel kalıbından (ETİKET_KALIP.xlsx, SAY 1 sayfası) ölçülen, 8 Aralık turuncu sayfa baskılarıyla düzeltilen yerleşim (dikey adım 49,5 mm).
  // POZ NO kutusunun sağına büyük poz, "POZ NO:" başlığının altına küçük parça sırası (Habib, 8 Aralık). PROJE "Kazakistan 2026-092", İMAL YERİ "Türkiye / Konya", KONTROL EDEN isim + karekod (Habib, 8 Aralık). *_sol: yazının sola en çok uzanabileceği yer (basılı başlığın bittiği yer): değerler sağa yaslı, x = yazının sağ kenarı
  const EXCEL_KALIP = { hizala: 'sag', yazi: 'Calibri, Carlito, Arial, sans-serif', kenar_ust: 0, kenar_sol: 0, sutun: 3, satir: 6, etiket_w: 70, etiket_h: 49.5, ara_x: 0, ara_y: 0, alan_sol: 30,
    poz_x: 65.6, poz_y: 6.95, poz_boy: 8.5, poz_yuk: 9.2, poz_sol: 46, sira_ayri: true, sira_x: 35.2, sira_y: 10.1, sira_boy: 3.2, sira_w: 10.3, sira_yuk: 5, proje_x: 65.3, proje_y: 18.0, proje_boy: 4.4, proje_sol: 16, proje_bicim: 'ad_no',
    imal_x: 65.3, imal_y: 27.2, imal_boy: 3.6, imal_sol: 23.5, imal_metin: 'Türkiye / Konya',
    kontrol_x: 55.3, kontrol_y: 37.3, kontrol_boy: 3.3, kontrol_sol: 33.5, kontrol_metin: 'Süleyman Solmaz', qr_x: 65.6, qr_y: 35.95, qr_mm: 9.2, qr_bosluk: 0.5, sira_goster: true, kaydir_x: 0, kaydir_y: 0 };
  // ---------- Yeni (matbaa) Poz Etiketi tasarımı, 70 × 49,5 mm, A4'te 3 × 6 (eski stokla aynı kesim) ----------
  // Matbaaya giden zemin (TASARIM) ile programın üstüne bastığı yerler (YENI_ETIKET) aynı ölçülerden çıkar.
  // 8 Aralık: dış turuncu kenar 1,2 mm, kutular arası 0,7 mm (Habib: dış turuncu fazla gelmişti)
  const TASARIM = { w: 70, h: 49.5, turuncu: '#EE7623', lacivert: '#0B4A8B', r: 1.0, kenar: 1.2,
    logo: { x: 1.2, y: 1.2, w: 23.3, h: 12.3 }, poz: { x: 25.2, y: 1.2, w: 43.6, h: 12.3 },
    satirlar: [['PROJE', 14.2], ['İŞVEREN', 22.9], ['İMAL YERİ', 31.6]], satirW: 47.9, satirH: 8.0,
    kontrol: { x: 1.2, y: 40.3, w: 67.6, h: 8.0 }, qr: { x: 49.8, y: 14.2, w: 19, h: 25.4 } };
  function yeniZemin(L, kutuRenk) {
    const T = TASARIM, b = kutuRenk || '#fff';
    const kutu = (x, y, w, h) => `<div style="position:absolute;left:${x}mm;top:${y}mm;width:${w}mm;height:${h}mm;background:${b};border-radius:${T.r}mm"></div>`;
    const baslik = (x, y, h, t) => `<div style="position:absolute;left:${x}mm;top:${y}mm;height:${h}mm;display:flex;align-items:center;font-size:2.1mm;font-weight:700;color:${T.lacivert};letter-spacing:.05mm;white-space:nowrap">${t}</div>`;
    return `<div style="position:absolute;inset:0;background:${T.turuncu}"></div>`
      + kutu(T.logo.x, T.logo.y, T.logo.w, T.logo.h)
      + `<img src="${L}" style="position:absolute;left:${T.logo.x + 1.2}mm;top:${T.logo.y + 1.0}mm;width:${T.logo.w - 2.4}mm">`
      + `<div style="position:absolute;left:${T.logo.x}mm;top:${T.logo.y + 8.9}mm;width:${T.logo.w}mm;text-align:center;font-size:2.35mm;font-weight:700;color:${T.lacivert};white-space:nowrap">www.ucelmetal.net</div>`
      + kutu(T.poz.x, T.poz.y, T.poz.w, T.poz.h)
      + `<div style="position:absolute;left:${T.poz.x + 1}mm;top:${T.poz.y + 0.7}mm;font-size:2.1mm;font-weight:700;color:${T.lacivert};letter-spacing:.05mm">POZ NO</div>`
      + T.satirlar.map(([t, y]) => kutu(T.kenar, y, T.satirW, T.satirH) + baslik(T.kenar + 1, y, T.satirH, t)).join('')
      + kutu(T.qr.x, T.qr.y, T.qr.w, T.qr.h)
      + kutu(T.kontrol.x, T.kontrol.y, T.kontrol.w, T.kontrol.h) + baslik(T.kontrol.x + 1, T.kontrol.y, T.kontrol.h, 'KONTROL EDEN');
  }
  // Yeni etikete basılacak yerler (sağa yaslı, x = sağ kenar; *_yuk kutusunda dikey ortalı)
  const YENI_ETIKET = { tur: 'yeni', hizala: 'sag', yazi: 'Calibri, Carlito, Arial, sans-serif', kenar_ust: 0, kenar_sol: 0, sutun: 3, satir: 6, etiket_w: 70, etiket_h: 49.5, ara_x: 0, ara_y: 0, alan_sol: 30,
    poz_x: 67.0, poz_y: 1.6, poz_boy: 9.2, poz_yuk: 11.5, poz_sol: 37.5, sira_ayri: true, sira_x: 27.2, sira_y: 5.0, sira_boy: 3.0, sira_w: 9.0, sira_yuk: 7.6,
    proje_x: 47.3, proje_y: 14.2, proje_yuk: 8.0, proje_boy: 4.0, proje_sol: 11.3, proje_bicim: 'ad_no',
    isveren_x: 47.3, isveren_y: 22.9, isveren_yuk: 8.0, isveren_boy: 4.0, isveren_sol: 13.4,
    imal_x: 47.3, imal_y: 31.6, imal_yuk: 8.0, imal_boy: 4.0, imal_sol: 15.0, imal_metin: 'Türkiye / Konya',
    kontrol_x: 67.0, kontrol_y: 40.3, kontrol_yuk: 8.0, kontrol_boy: 4.0, kontrol_sol: 19.9, kontrol_metin: 'Süleyman Solmaz',
    qr_x: 68.0, qr_y: 18.2, qr_mm: 17.4, qr_bosluk: 0.9, sira_goster: true, kaydir_x: 0, kaydir_y: 0 };
  const METIN_ALAN = ['imal_metin', 'kontrol_metin', 'sira_goster', 'sira_ayri', 'hizala', 'yazi', 'proje_bicim', 'tur', 'duzelt'];
  // "kazakistan" → "Kazakistan" (Türkçe büyük harf)
  const basBuyuk = t => String(t || '').trim().split(/\s+/).map(k => k ? k.charAt(0).toLocaleUpperCase('tr') + k.slice(1) : k).join(' ');
  async function pozEtiketleri(etiketler, ayar, secenek) {
    const a = Object.assign({ hizala: 'sol', yazi: 'Arial, Helvetica, sans-serif', kenar_ust: 0, kenar_sol: 0, sutun: 3, satir: 6, etiket_w: 70, etiket_h: 49.5, ara_x: 0, ara_y: 0,
      poz_x: 27, poz_y: 15, poz_boy: 6, proje_x: 27, proje_y: 23.5, proje_boy: 3.8, imal_x: 27, imal_y: 31, imal_boy: 3, imal_metin: '',
      kontrol_x: 27, kontrol_y: 39, kontrol_boy: 3, kontrol_metin: '', alan_sol: 0, qr_x: 48, qr_y: 29, qr_mm: 16, qr_bosluk: 1.6, sira_goster: true, kaydir_x: 0, kaydir_y: 0, olcek_x: 100, olcek_y: 100 }, ayar || {});
    for (const k of Object.keys(a)) if (!METIN_ALAN.includes(k)) { const n = Number(a[k]); a[k] = isFinite(n) ? n : 0; }
    a.sutun = Math.max(1, Math.round(a.sutun)); a.satir = Math.max(1, Math.round(a.satir));
    a.qr_bosluk = Math.max(0, Math.min(a.qr_bosluk, a.qr_mm / 4));
    // Ölçek düzeltmesi: yazıcının bu kâğıda bastığı ölçek (%). 97,6 ise içerik 100/97,6 büyütülür, sayfanın ortasına göre (25 Aralık, yeni matbaa etiketinde alt satırlar yukarı kaydı)
    for (const k of ['olcek_x', 'olcek_y']) if (!(a[k] >= 80 && a[k] <= 120)) a[k] = 100;
    const olcekli = a.olcek_x !== 100 || a.olcek_y !== 100;
    const sag = a.hizala === 'sag';
    a.yazi = String(a.yazi || 'Arial, sans-serif').replace(/[^A-Za-z0-9 ,\-]/g, '') || 'Arial, sans-serif';
    const s = Object.assign({ baslangic: 1, mod: 'hazir', deneme: false }, secenek || {});
    const sayfaBasi = a.sutun * a.satir;
    const L = s.mod === 'tam' ? await logo() : null;
    const yerler = new Array(Math.max(0, s.baslangic - 1)).fill(null).concat(etiketler);
    // Sağa yaslıda x yazının sağ kenarıdır; satır kutusu üstten başlar (Excel "üste hizala" gibi)
    // Sağa yaslıda yazı, etiketteki basılı başlıkların üstüne taşmasın diye alan_sol'a kadar sığdırılır (gerekirse küçültülür)
    // yuk verilirse yazı o yükseklikteki kutuda dikey ortalanır (küçülünce de ortada kalır)
    const yazi = (x, y, boy, agirlik, icerik, sol, yuk) => sag
      ? `<div data-sig="${Math.max(5, x - (sol > 0 ? sol : a.alan_sol)).toFixed(2)}" style="position:absolute;right:${(a.etiket_w - x).toFixed(2)}mm;top:${y}mm;${yuk > 0 ? `height:${yuk}mm;display:flex;align-items:center;justify-content:flex-end;` : ''}font-size:${boy}mm;font-weight:${agirlik};line-height:1.22;white-space:nowrap;text-align:right">${icerik}</div>`
      : `<div style="position:absolute;left:${x}mm;top:${y - boy * 0.15}mm;font-size:${boy}mm;font-weight:${agirlik};line-height:1;white-space:nowrap">${icerik}</div>`;
    const qrSol = sag ? a.qr_x - a.qr_mm : a.qr_x;
    // Karekod KONTROL EDEN satırıyla aynı yükseklikteyse isim karekodun soluna yazılır (eski stok); değilse satırın sağına (yeni etiket)
    const kontrolQrYaninda = a.qr_y < a.kontrol_y + (a.kontrol_yuk || a.kontrol_boy * 1.22) && a.qr_y + a.qr_mm > a.kontrol_y;
    let sayfalar = '';
    for (let p = 0; p < yerler.length; p += sayfaBasi) {
      let icerik = '';
      yerler.slice(p, p + sayfaBasi).forEach((e, i) => {
        const r = Math.floor(i / a.sutun), c = i % a.sutun;
        const x = a.kenar_sol + c * (a.etiket_w + a.ara_x) + a.kaydir_x, y = a.kenar_ust + r * (a.etiket_h + a.ara_y) + a.kaydir_y;
        if (!e && !s.deneme) return;
        const kutu = s.deneme || s.mod === 'tam' ? 'outline:0.2mm dashed #999;' : '';
        let ic = '';
        if (s.mod === 'tam' && a.tur === 'yeni') ic += yeniZemin(L, '#fff');
        else if (s.mod === 'tam') {
          ic += `<img src="${L}" style="position:absolute;left:3mm;top:${sag ? 1.5 : 2.5}mm;height:${sag ? 5 : 9}mm">
            <div style="position:absolute;left:3mm;top:${a.poz_y + (sag ? 2 : 0)}mm;font-size:2.6mm;color:#555">POZ NO</div>
            <div style="position:absolute;left:3mm;top:${a.proje_y}mm;font-size:2.6mm;color:#555">PROJE</div>
            <div style="position:absolute;left:3mm;top:${a.imal_y}mm;font-size:2.6mm;color:#555">İMAL YERİ</div>
            ${sag ? `<div style="position:absolute;left:3mm;top:${a.kontrol_y}mm;font-size:2.6mm;color:#555">KONTROL EDEN</div>` : ''}`;
        }
        if (e) {
          const siraYazi = e.sira == null ? `TOPLU · ${e.toplam} AD` : (a.sira_goster ? `${e.sira}/${e.toplam}` : '');
          const ayri = sag && a.sira_ayri === true;
          ic += yazi(a.poz_x, a.poz_y, a.poz_boy, 800, `${esc(e.poz)}${siraYazi && !ayri ? `<span style="font-size:${Math.max(0.48, 2.4 / a.poz_boy).toFixed(3)}em;font-weight:600;margin-left:${sag ? 1.2 : 1.5}mm">${esc(siraYazi)}</span>` : ''}`, a.poz_sol, a.poz_yuk)
            + (ayri && siraYazi ? `<div data-sig="${Math.max(3, a.sira_w).toFixed(2)}" style="position:absolute;left:${a.sira_x}mm;top:${a.sira_y}mm;height:${a.sira_yuk}mm;display:flex;flex-direction:column;justify-content:center;font-size:${a.sira_boy}mm;font-weight:700;line-height:1.05;white-space:nowrap">${e.sira == null ? `<span>TOPLU</span><span>${esc(e.toplam)} AD</span>` : esc(siraYazi)}</div>` : '')
            + yazi(a.proje_x, a.proje_y, a.proje_boy, 700, esc(a.proje_bicim === 'ad_no' && e.projeAd ? (String(e.projeAd).includes(e.projeNo) ? basBuyuk(e.projeAd) : `${basBuyuk(e.projeAd)} ${e.projeNo}`) : e.projeNo), a.proje_sol, a.proje_yuk)
            + (a.isveren_x > 0 && e.projeMusteri ? yazi(a.isveren_x, a.isveren_y, a.isveren_boy, 700, esc(basBuyuk(e.projeMusteri)), a.isveren_sol, a.isveren_yuk) : '')
            + (a.imal_metin ? yazi(a.imal_x, a.imal_y, a.imal_boy, sag ? 700 : 600, esc(a.imal_metin), a.imal_sol, a.imal_yuk) : '')
            + (a.kontrol_metin ? yazi(sag && kontrolQrYaninda ? Math.min(a.kontrol_x, qrSol - 1) : a.kontrol_x, a.kontrol_y, a.kontrol_boy, 700, esc(a.kontrol_metin), a.kontrol_sol, a.kontrol_yuk) : '')
            + `<div style="position:absolute;left:${qrSol}mm;top:${a.qr_y}mm;width:${a.qr_mm}mm;height:${a.qr_mm}mm;background:#fff;padding:${a.qr_bosluk}mm;box-sizing:border-box">${qrKucukSvg(pozKod(e.projeNo, e.poz, e.sira)).replace('<svg ', '<svg style="width:100%;height:100%;display:block" ')}</div>`;
        } else if (s.deneme) {
          ic += yazi(a.poz_x, a.poz_y, 3, 400, '<span style="color:#c00">POZ</span>')
            + `<div style="position:absolute;left:${qrSol}mm;top:${a.qr_y}mm;width:${a.qr_mm}mm;height:${a.qr_mm}mm;outline:0.3mm solid #c00"></div>`;
        }
        icerik += `<div style="position:absolute;left:${x}mm;top:${y}mm;width:${a.etiket_w}mm;height:${a.etiket_h}mm;overflow:hidden;${kutu}">${ic}</div>`;
      });
      sayfalar += `<div class="sayfa"${olcekli ? ' style="height:297mm"' : ''}>${olcekli ? `<div style="position:absolute;left:0;top:0;width:210mm;height:296.5mm;transform-origin:105mm 148.25mm;transform:scale(${(100 / a.olcek_x).toFixed(5)},${(100 / a.olcek_y).toFixed(5)})">${icerik}</div>` : icerik}</div>`;
    }
    const sigdir = `<script>(function(){function s(){var mm=96/25.4;[].forEach.call(document.querySelectorAll('[data-sig]'),function(d){var g=parseFloat(d.getAttribute('data-sig'))*mm,b=parseFloat(d.style.fontSize),n=0;while(d.scrollWidth>g+1&&n<40){b*=0.95;d.style.fontSize=b+'mm';n++;}});}
      if(document.fonts&&document.fonts.ready)document.fonts.ready.then(s);document.addEventListener('DOMContentLoaded',s);window.addEventListener('load',s);})();<\/script>`;
    const css = `<style>@page{size:A4 portrait;margin:0}html,body{margin:0;padding:0}body{font-family:${a.yazi};color:#000;-webkit-print-color-adjust:exact;print-color-adjust:exact}
      .sayfa{position:relative;width:210mm;height:296.5mm;overflow:hidden;page-break-after:always;break-after:page}.sayfa:last-child{page-break-after:auto;break-after:auto}
      @media screen{body{background:#888}.sayfa{background:#fff;margin:10px auto;box-shadow:0 2px 8px rgba(0,0,0,.3)}}</style>`;
    yazdir(css + sigdir + sayfalar, 'Poz Etiketleri');
    return { sayfa: Math.ceil(yerler.length / sayfaBasi) || 1, etiket: etiketler.length };
  }

  // ---------- Paket Kartı ----------
  // v: ps_paket_veri sonucu; firma: ayar
  async function paketKarti(v, firma, sec) {
    const L = await logo();
    const pr = v.proje, pk = v.paket;
    const grup = gruplaIcerik(v.icerik);
    const adet = grup.reduce((a, x) => a + x.adet, 0), kg = grup.reduce((a, x) => a + x.adet * x.birim_kg, 0);
    const kod = paketKod(pr.no, pk.no);
    const satirlar = grup.map((x, i) => `<tr><td>${i + 1}</td><td class="b">${esc(x.poz)}</td><td>${esc(x.ad || '')}</td><td>${esc(x.profil || '')}</td>
      <td class="s b">${x.adet}</td><td class="s">${sayi(x.birim_kg, 1)}</td><td class="s">${sayi(x.adet * x.birim_kg, 1)}</td></tr>`).join('');
    const html = `<style>@page{size:A4 portrait;margin:10mm}body{font-family:Arial,Helvetica,sans-serif;color:#111;margin:0;-webkit-print-color-adjust:exact;print-color-adjust:exact}
      .bas{display:flex;align-items:center;justify-content:space-between;border-bottom:1.2mm solid #f07d1b;padding-bottom:3mm}
      .bas img{height:16mm}.bas .f{text-align:right;font-size:3mm;color:#333;line-height:1.35}
      .ana{display:grid;grid-template-columns:1fr 52mm;gap:6mm;margin-top:5mm;align-items:start}
      .no{font-size:30mm;font-weight:900;color:#0a4d8c;line-height:.95;letter-spacing:-1mm}
      .kap{font-size:7mm;font-weight:800;margin-top:2mm}.prj{font-size:4.6mm;margin-top:2mm}
      .qr{border:0.4mm solid #0a4d8c;border-radius:2mm;padding:3mm;text-align:center}.qr svg{width:44mm;height:44mm;display:block;margin:0 auto}.qr div{font-size:2.6mm;margin-top:1.5mm;color:#444}
      .bilgi{display:grid;grid-template-columns:repeat(4,1fr);gap:0;margin:5mm 0;border:0.3mm solid #bbb;border-radius:2mm;overflow:hidden}
      .bilgi div{padding:2.5mm 3mm;border-right:0.3mm solid #ddd}.bilgi div:last-child{border-right:0}.bilgi small{display:block;font-size:2.7mm;color:#555}.bilgi b{font-size:5.5mm}
      table{width:100%;border-collapse:collapse;font-size:3.5mm}th{background:#0a4d8c;color:#fff;text-align:left;padding:2mm;font-size:3.2mm}td{padding:1.6mm 2mm;border-bottom:0.25mm solid #ccc}
      td.s,th.s{text-align:right}td.b{font-weight:700}tfoot td{font-weight:800;border-top:0.5mm solid #0a4d8c;border-bottom:0;font-size:4mm}thead{display:table-header-group}tr{page-break-inside:avoid}
      .alt{margin-top:6mm;font-size:2.8mm;color:#555;display:flex;justify-content:space-between;border-top:0.3mm solid #ccc;padding-top:2mm}</style>
      <div class="bas"><img src="${L}"><div class="f"><b>${esc(firma.unvan || '')}</b><br>${[firma.web, firma.eposta].filter(Boolean).map(esc).join(' · ')}<br><b style="font-size:4mm;color:#0a4d8c">PAKET TANITIM KARTI</b> <span style="font-size:3.1mm;color:#0a4d8c;letter-spacing:.2mm">· PACKING LIST · УПАКОВОЧНЫЙ ЛИСТ</span></div></div>
      <div class="ana"><div><div class="no">P-${String(pk.no).padStart(2, '0')}</div><div class="kap">KAP NO: ${esc(kapNo(pr.no, pk.no))}</div>
        <div class="prj"><b>Proje:</b> ${esc(pr.no)}${pr.ad ? ' · ' + esc(pr.ad) : ''}${pr.musteri ? '<br><b>Müşteri:</b> ' + esc(pr.musteri) : ''}${pk.aciklama ? '<br><b>Not:</b> ' + esc(pk.aciklama) : ''}</div></div>
        <div class="qr">${qrSvg(kod, 'Q')}<div>${esc(kod)}</div></div></div>
      <div class="bilgi"><div><small>Parça adedi</small><b>${adet}</b></div><div><small>Poz çeşidi</small><b>${grup.length}</b></div>
        <div><small>Net ağırlık</small><b>${sayi(kg, 1)} kg</b></div><div><small>Paketleme</small><b style="font-size:3.6mm">${tarihSaat(pk.kapanis || pk.created_at)}<br>${esc(pk.kapatan || pk.olusturan || '')}</b></div></div>
      <table><thead><tr><th>#</th><th>Poz</th><th>Mal cinsi</th><th>Profil</th><th class="s">Adet</th><th class="s">Birim kg</th><th class="s">Net kg</th></tr></thead>
        <tbody>${satirlar}</tbody><tfoot><tr><td colspan="4">TOPLAM</td><td class="s">${adet}</td><td></td><td class="s">${sayi(kg, 1)}</td></tr></tfoot></table>
      <div class="alt"><span>${esc(firma.unvan || '')}</span><span>Basım: ${tarihSaat(new Date().toISOString())}</span></div>`;
    if (sec && sec.html) return html;
    yazdir(html, `Paket Kartı ${kapNo(pr.no, pk.no)}`);
  }
  // ---------- Matbaa baskılı A4 Paket Kartı (yapışkanlı) ----------
  // Zemin (PK) matbaada basılır; program yalnız verileri beyaz kutulara yazar. Ölçüler mm, sayfanın sol üst köşesinden.
  const PK = { turuncu: '#EE7623', lacivert: '#0B4A8B', r: 1.6,
    ust: { h: 30 }, logo: { x: 8, y: 5, w: 62, h: 20 },
    no: { x: 8, y: 36, w: 112, h: 32 }, kap: { x: 8, y: 71, w: 112, h: 11 }, proje: { x: 8, y: 85, w: 112, h: 11 }, isveren: { x: 8, y: 99, w: 112, h: 11 },
    qr: { x: 126, y: 36, w: 76, h: 74 },
    tablo: { y: 114, bas: 8, satir: 6, satirSayi: 21, sutun: [['#', 8, 17, 'c'], ['POZ', 17, 44, 'l'], ['MAL CİNSİ', 44, 104, 'l'], ['PROFİL', 104, 144, 'l'], ['ADET', 144, 162, 'r'], ['BİRİM KG', 162, 182, 'r'], ['NET KG', 182, 202, 'r']] },
    not: { x: 8, y: 259.5, w: 194, h: 9 }, alt: { y: 271, h: 15 }, serit: { y: 290, h: 7 } };
  PK.tablo.govdeY = PK.tablo.y + PK.tablo.bas; PK.tablo.toplamY = PK.tablo.govdeY + PK.tablo.satir * PK.tablo.satirSayi;
  // Alt şerit simgeleri (vektör, beyaz çizgi): web = dünya, mail = zarf
  const PK_SIMGE = {
    web: '<svg viewBox="0 0 24 24" style="width:3.6mm;height:3.6mm;flex:none" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><path d="M2 12h20"/><path d="M12 2a15 15 0 0 1 4 10 15 15 0 0 1-4 10 15 15 0 0 1-4-10 15 15 0 0 1 4-10z"/></svg>',
    mail: '<svg viewBox="0 0 24 24" style="width:3.8mm;height:3.8mm;flex:none" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="4.5" width="20" height="15" rx="2"/><path d="M2.5 6l9.5 7 9.5-7"/></svg>' };
  function pkZemin(L, firma, renkli) {
    const T = PK, K = renkli === false ? '#fff' : T.turuncu;
    const kutu = (k, ek) => `<div style="position:absolute;left:${k.x}mm;top:${k.y}mm;width:${k.w}mm;height:${k.h}mm;background:#fff;border-radius:${T.r}mm;${ek || ''}"></div>`;
    const bas = (x, y, t, h) => `<div style="position:absolute;left:${x}mm;top:${y}mm;${h ? `height:${h}mm;display:flex;align-items:center;` : ''}font-size:2.9mm;font-weight:700;color:${T.lacivert};letter-spacing:.08mm;white-space:nowrap">${t}</div>`;
    let h = `<div style="position:absolute;inset:0;background:${K}"></div>`
      + kutu(T.logo) + `<img src="${L}" style="position:absolute;left:${T.logo.x + 3}mm;top:${T.logo.y + 2}mm;height:${T.logo.h - 4}mm">`
      + `<div style="position:absolute;right:8mm;top:5mm;text-align:right;color:#fff"><div style="font-size:10.5mm;font-weight:800;letter-spacing:.3mm;line-height:1;white-space:nowrap">PAKET TANITIM KARTI</div>
          <div style="font-size:4.3mm;font-weight:700;letter-spacing:.35mm;margin-top:1.8mm;white-space:nowrap">PACKING LIST · УПАКОВОЧНЫЙ ЛИСТ</div></div>`
      + kutu(T.no) + bas(T.no.x + 2.5, T.no.y + 2, 'PAKET NO')
      + [[T.kap, 'KAP NO'], [T.proje, 'PROJE'], [T.isveren, 'İŞVEREN']].map(([k, t]) => kutu(k) + bas(k.x + 2.5, k.y, t, k.h)).join('')
      + kutu(T.qr)
      + kutu({ x: 8, y: T.tablo.y, w: 194, h: T.tablo.bas + T.tablo.satir * T.tablo.satirSayi + 8 }, 'overflow:hidden')
      + `<div style="position:absolute;left:8mm;top:${T.tablo.y}mm;width:194mm;height:${T.tablo.bas}mm;background:${T.lacivert};border-radius:${T.r}mm ${T.r}mm 0 0"></div>`
      + T.tablo.sutun.map(([t, x1, x2, h]) => `<div style="position:absolute;left:${x1 + 1.5}mm;top:${T.tablo.y}mm;width:${x2 - x1 - 3}mm;height:${T.tablo.bas}mm;display:flex;align-items:center;justify-content:${h === 'r' ? 'flex-end' : h === 'c' ? 'center' : 'flex-start'};color:#fff;font-size:3mm;font-weight:700">${t}</div>`).join('')
      + Array.from({ length: T.tablo.satirSayi }, (_, i) => i % 2 ? `<div style="position:absolute;left:8mm;top:${T.tablo.govdeY + i * T.tablo.satir}mm;width:194mm;height:${T.tablo.satir}mm;background:#F1F4F8"></div>` : '').join('')
      + `<div style="position:absolute;left:8mm;top:${T.tablo.toplamY}mm;width:194mm;height:0.5mm;background:${T.lacivert}"></div>` + bas(10, T.tablo.toplamY + 0.5, 'TOPLAM', 7.5)
      + kutu(T.not) + bas(T.not.x + 2.5, T.not.y, 'NOT', T.not.h)
      + [[8, 'PAKETLEYEN · TARİH'], [107, 'KONTROL EDEN']].map(([x, t]) => kutu({ x, y: T.alt.y, w: 95, h: T.alt.h }) + bas(x + 2.5, T.alt.y + 1.5, t) + bas(x + 70, T.alt.y + 1.5, 'İMZA')).join('')
      + `<div style="position:absolute;left:0;top:${T.serit.y}mm;width:210mm;height:${T.serit.h}mm;background:${T.lacivert};color:#fff;font-size:3mm;letter-spacing:.2mm">`
      + `<div style="position:absolute;inset:0;display:flex;align-items:center;justify-content:center">Bu kart paketten sökülmemelidir</div>`
      + [['left', (firma && firma.web) || '', PK_SIMGE.web], ['right', (firma && firma.eposta) || '', PK_SIMGE.mail]].filter(([, t]) => t).map(([y, t, ik]) => `<div style="position:absolute;${y}:8mm;top:0;height:100%;display:flex;align-items:center;gap:1.4mm;font-weight:700;white-space:nowrap">${ik}${esc(t)}</div>`).join('')
      + `</div>`;
    return h;
  }
  // Matbaa kartına veri basımı. ayar: { kaydir_x, kaydir_y }, sec.deneme: zemini de bas (düz kâğıtta deneme)
  async function paketKartiMatbaa(v, firma, ayar, sec) {
    const L = await logo(); const T = PK, a = Object.assign({ kaydir_x: 0, kaydir_y: 0 }, ayar || {});
    const kx = Number(a.kaydir_x) || 0, ky = Number(a.kaydir_y) || 0;
    const pr = v.proje, pk = v.paket, grup = gruplaIcerik(v.icerik);
    const adet = grup.reduce((s, x) => s + x.adet, 0), kg = grup.reduce((s, x) => s + x.adet * x.birim_kg, 0);
    const kod = paketKod(pr.no, pk.no), sayfaSay = Math.max(1, Math.ceil(grup.length / T.tablo.satirSayi));
    const sag = (k, t, boy, ek) => `<div data-sig="${(k.w - 26).toFixed(1)}" style="position:absolute;right:${210 - k.x - k.w + 3}mm;top:${k.y}mm;height:${k.h}mm;display:flex;align-items:center;justify-content:flex-end;font-size:${boy}mm;font-weight:700;white-space:nowrap;${ek || ''}">${t}</div>`;
    let sayfalar = '';
    for (let sy = 0; sy < sayfaSay; sy++) {
      const parca = grup.slice(sy * T.tablo.satirSayi, (sy + 1) * T.tablo.satirSayi);
      let d = sec && sec.deneme ? pkZemin(L, firma) : '';
      d += `<div style="position:absolute;left:${T.no.x}mm;top:${T.no.y}mm;width:${T.no.w - 4}mm;height:${T.no.h}mm;display:flex;align-items:center;justify-content:flex-end;font-size:24mm;font-weight:900;color:#000;letter-spacing:-.5mm">P-${String(pk.no).padStart(2, '0')}</div>`
        + `<div style="position:absolute;left:${T.no.x + 2.5}mm;top:${T.no.y + T.no.h - 8}mm;font-size:3.4mm;font-weight:700">${sayfaSay > 1 ? `Sayfa ${sy + 1} / ${sayfaSay}` : ''}</div>`
        + sag(T.kap, esc(kapNo(pr.no, pk.no)), 5)
        + sag(T.proje, esc(pr.ad ? `${basBuyuk(pr.ad)} ${String(pr.ad).includes(pr.no) ? '' : pr.no}`.trim() : pr.no), 5)
        + sag(T.isveren, esc(basBuyuk(pr.musteri || '')), 5)
        + `<div style="position:absolute;left:${T.qr.x + (T.qr.w - 62) / 2}mm;top:${T.qr.y + 3}mm;width:62mm;height:62mm">${qrSvg(kod, 'Q').replace('<svg ', '<svg style="width:100%;height:100%;display:block" ')}</div>`
        + `<div style="position:absolute;left:${T.qr.x}mm;top:${T.qr.y + 66.5}mm;width:${T.qr.w}mm;text-align:center;font-size:3mm;font-weight:700">${esc(kod)}</div>`
        + parca.map((x, i) => { const y = T.tablo.govdeY + i * T.tablo.satir, deg = [sy * T.tablo.satirSayi + i + 1, x.poz, x.ad || '', x.profil || '', x.adet, sayi(x.birim_kg, 1), sayi(x.adet * x.birim_kg, 1)];
          return T.tablo.sutun.map(([, x1, x2, h], j) => `<div style="position:absolute;${h === 'r' ? `right:${210 - x2 + 1.5}mm` : `left:${x1 + 1.5}mm`};top:${y}mm;height:${T.tablo.satir}mm;display:flex;align-items:center;${h === 'c' ? `width:${x2 - x1 - 3}mm;justify-content:center;` : ''}font-size:3.8mm;${j === 1 || j === 4 ? 'font-weight:700;' : ''}white-space:nowrap"${h === 'c' ? '' : ` data-sig="${(x2 - x1 - 3).toFixed(1)}"`}>${esc(deg[j])}</div>`).join(''); }).join('')
        + (sy === sayfaSay - 1
          ? `<div style="position:absolute;left:144mm;top:${T.tablo.toplamY + 0.5}mm;width:16.5mm;height:7.5mm;display:flex;align-items:center;justify-content:flex-end;font-size:4mm;font-weight:800">${adet}</div>
             <div style="position:absolute;left:182mm;top:${T.tablo.toplamY + 0.5}mm;width:18.5mm;height:7.5mm;display:flex;align-items:center;justify-content:flex-end;font-size:4mm;font-weight:800">${sayi(kg, 1)}</div>`
          : `<div style="position:absolute;left:40mm;top:${T.tablo.toplamY + 0.5}mm;width:160mm;height:7.5mm;display:flex;align-items:center;justify-content:flex-end;font-size:3.6mm;font-weight:700">Devamı sonraki sayfada →</div>`)
        + `<div data-sig="62" style="position:absolute;left:10.5mm;top:${T.alt.y + 5.5}mm;font-size:4mm;font-weight:700;white-space:nowrap;line-height:1.15">${esc(pk.kapatan || pk.olusturan || '')}<br><span style="font-size:3.4mm;font-weight:600">${esc(tarihSaat(pk.kapanis || pk.created_at))}</span></div>`
        + (pk.aciklama ? `<div data-sig="${T.not.w - 16}" style="position:absolute;left:${T.not.x + 12}mm;top:${T.not.y}mm;height:${T.not.h}mm;display:flex;align-items:center;font-size:4mm;font-weight:700;white-space:nowrap">${esc(pk.aciklama)}</div>` : '');
      sayfalar += `<div class="sayfa"><div style="position:absolute;inset:0;transform:translate(${kx}mm,${ky}mm)">${d}</div></div>`;
    }
    const sigdir = `<script>(function(){function s(){var mm=96/25.4;[].forEach.call(document.querySelectorAll('[data-sig]'),function(d){var g=parseFloat(d.getAttribute('data-sig'))*mm,b=parseFloat(d.style.fontSize),n=0;while(d.scrollWidth>g+1&&n<40){b*=0.95;d.style.fontSize=b+'mm';n++;}});}
      if(document.fonts&&document.fonts.ready)document.fonts.ready.then(s);document.addEventListener('DOMContentLoaded',s);window.addEventListener('load',s);})();<\/script>`;
    const css = `<style>@page{size:A4 portrait;margin:0}html,body{margin:0}body{font-family:Calibri,Carlito,Arial,sans-serif;color:#000;-webkit-print-color-adjust:exact;print-color-adjust:exact}
      .sayfa{position:relative;width:210mm;height:296.5mm;overflow:hidden;page-break-after:always;break-after:page}.sayfa:last-child{page-break-after:auto;break-after:auto}
      @media screen{body{background:#888}.sayfa{background:#fff;margin:10px auto;box-shadow:0 2px 8px rgba(0,0,0,.3)}}</style>`;
    if (sec && sec.html) return { css, sigdir, sayfalar };
    yazdir(css + sigdir + sayfalar, `Paket Kartı ${kapNo(pr.no, pk.no)}`);
  }
  // Birden çok Paket Kartını tek yazdırma penceresinde basar (1.6.0). matbaaAyar verilirse matbaa kartı, yoksa düz A4 kart.
  async function paketKartlari(vs, firma, matbaaAyar, hazir) {
    if (!vs.length) return;
    const ad = vs.length === 1 ? `Paket Kartı ${kapNo(vs[0].proje.no, vs[0].paket.no)}` : `Paket Kartları ${vs[0].proje.no} (${vs.length})`;
    if (matbaaAyar) {
      let css = '', sigdir = '', sayfalar = '';
      for (const v of vs) { const r = await paketKartiMatbaa(v, firma, matbaaAyar, { html: true }); css = r.css; sigdir = r.sigdir; sayfalar += r.sayfalar; }
      return yazdir(css + sigdir + sayfalar, ad, hazir);
    }
    const parcalar = [];
    for (const v of vs) parcalar.push(await paketKarti(v, firma, { html: true }));
    yazdir(parcalar.map((h, i) => `<div style="${i < parcalar.length - 1 ? 'page-break-after:always;break-after:page' : ''}">${h}</div>`).join(''), ad, hazir);
  }
  function gruplaIcerik(icerik) {
    const m = new Map();
    for (const i of icerik) {
      const k = i.poz_id || i.poz;
      if (!m.has(k)) m.set(k, { poz: i.poz, ad: i.ad, profil: i.profil, birim_kg: Number(i.birim_kg) || 0, adet: 0 });
      m.get(k).adet += i.adet;
    }
    return [...m.values()].sort((a, b) => a.poz.localeCompare(b.poz, 'tr', { numeric: true }));
  }

  // ---------- Çeki Listesi ----------
  function cekiVerisi(v) {
    const a = v.arac, pr = v.proje;
    const paketler = v.paketler.map(p => {
      const k = (p.kalemler || []).map(x => ({ poz: x.poz, ad: x.ad || '', profil: x.profil || '', adet: x.adet, birim_kg: Number(x.birim_kg) || 0 }));
      return { no: p.no, kap: kapNo(pr.no, p.no), aciklama: p.aciklama, kalemler: k, adet: k.reduce((s, x) => s + x.adet, 0), kg: k.reduce((s, x) => s + x.adet * x.birim_kg, 0) };
    });
    const adet = paketler.reduce((s, p) => s + p.adet, 0), kg = paketler.reduce((s, p) => s + p.kg, 0);
    const kantar = a.kantar_kg != null ? Number(a.kantar_kg) : null;
    const fark = kantar != null && kg > 0 ? (kantar - kg) / kg * 100 : null;
    return { a, pr, paketler, adet, kg, kantar, fark, tarih: a.kapanis || a.created_at };
  }
  function dosyaAdi(v, ek) {
    const a = v.arac, pr = v.proje;
    return temizAd(`${pr.no} ${a.no}.ARAÇ YÜKLEME ${a.plaka || ''} ${ek}`.replace(/\s+/g, ' ').trim());
  }

  async function cekiExcel(v, firma) {
    await kutuphane('exceljs');
    const d = cekiVerisi(v);
    const wb = new ExcelJS.Workbook(); wb.creator = firma.unvan || 'Üçel'; wb.created = new Date();
    const ws = wb.addWorksheet('Çeki Listesi', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } } });
    ws.columns = [{ width: 20 }, { width: 13 }, { width: 8 }, { width: 22 }, { width: 18 }, { width: 11 }, { width: 13 }];
    const L = await logo();
    const img = wb.addImage({ base64: L, extension: 'png' });
    ws.addImage(img, { tl: { col: 0, row: 0 }, ext: { width: 190, height: 62 } });
    const kenar = { top: { style: 'thin', color: { argb: 'FFB8C2CC' } }, left: { style: 'thin', color: { argb: 'FFB8C2CC' } }, bottom: { style: 'thin', color: { argb: 'FFB8C2CC' } }, right: { style: 'thin', color: { argb: 'FFB8C2CC' } } };
    ws.mergeCells('C1:G1'); ws.getCell('C1').value = firma.unvan || ''; ws.getCell('C1').font = { bold: true, size: 11 }; ws.getCell('C1').alignment = { horizontal: 'right' };
    ws.mergeCells('C2:G2'); ws.getCell('C2').value = [firma.adres, firma.web, firma.eposta].filter(Boolean).join(' · '); ws.getCell('C2').font = { size: 9, color: { argb: 'FF555555' } }; ws.getCell('C2').alignment = { horizontal: 'right' };
    ws.mergeCells('C3:G3'); ws.getCell('C3').value = 'ÇEKİ LİSTESİ'; ws.getCell('C3').font = { bold: true, size: 16, color: { argb: 'FF0A4D8C' } }; ws.getCell('C3').alignment = { horizontal: 'right' };
    ws.getRow(1).height = 18; ws.getRow(2).height = 14; ws.getRow(3).height = 24;
    const bilgi = [
      ['PROJE', `${d.pr.no}${d.pr.ad ? ' · ' + d.pr.ad : ''}`, 'TARİH', d.tarih ? (t => new Date(Date.UTC(t.getFullYear(), t.getMonth(), t.getDate())))(new Date(d.tarih)) : ''],
      ['MÜŞTERİ', d.pr.musteri || '', 'ARAÇ', `${d.a.no}. ARAÇ`],
      ['PLAKA', d.a.plaka || '', 'DORSE PLAKA', d.a.dorse_plaka || ''],
      ['ŞOFÖR', d.a.sofor_ad || '', 'ŞOFÖR TEL', d.a.sofor_tel || ''],
      ['KONTEYNER NO', [d.a.konteyner_no, d.a.konteyner_tipi].filter(Boolean).join(' · '), 'MÜHÜR NO', d.a.muhur_no || ''],
      ['İRSALİYE NO', d.a.irsaliye_no || '', 'KAP ADEDİ', d.paketler.length]
    ];
    let r = 5;
    for (const b of bilgi) {
      const row = ws.getRow(r);
      row.getCell(1).value = b[0]; row.getCell(1).font = { bold: true, size: 9, color: { argb: 'FF555555' } };
      ws.mergeCells(r, 2, r, 4); row.getCell(2).value = b[1]; row.getCell(2).font = { bold: true };
      row.getCell(5).value = b[2]; row.getCell(5).font = { bold: true, size: 9, color: { argb: 'FF555555' } };
      ws.mergeCells(r, 6, r, 7); row.getCell(6).value = b[3]; row.getCell(6).font = { bold: true };
      if (b[3] instanceof Date) row.getCell(6).numFmt = 'dd.mm.yyyy';
      row.getCell(6).alignment = { horizontal: 'left' };
      for (let c = 1; c <= 7; c++) row.getCell(c).border = kenar;
      r++;
    }
    r++;
    const bas = ws.getRow(r);
    ['KAP NO', 'POZ', 'ADET', 'MAL CİNSİ', 'PROFİL', 'BİRİM KG', 'NET KG'].forEach((t, i) => {
      const c = bas.getCell(i + 1); c.value = t; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0A4D8C' } }; c.alignment = { horizontal: i >= 2 && i !== 3 && i !== 4 ? 'right' : 'left', vertical: 'middle' }; c.border = kenar;
    });
    bas.height = 20;
    const ilkVeri = r + 1;
    r++;
    const araToplamlar = [];
    d.paketler.forEach((p, pi) => {
      const bas2 = r;
      p.kalemler.forEach(k => {
        const row = ws.getRow(r);
        row.getCell(1).value = p.kap; row.getCell(2).value = k.poz; row.getCell(3).value = k.adet; row.getCell(4).value = k.ad;
        row.getCell(5).value = k.profil; row.getCell(6).value = k.birim_kg; row.getCell(7).value = { formula: `C${r}*F${r}`, result: Math.round(k.adet * k.birim_kg * 100) / 100 };
        row.getCell(6).numFmt = '#,##0.0'; row.getCell(7).numFmt = '#,##0.0';
        for (let c = 1; c <= 7; c++) { row.getCell(c).border = kenar; if (pi % 2) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF4F7FA' } }; }
        r++;
      });
      if (!p.kalemler.length) { const row0 = ws.getRow(r); row0.getCell(1).value = p.kap; row0.getCell(4).value = '(boş paket)'; for (let c = 1; c <= 7; c++) row0.getCell(c).border = kenar; r++; }
      if (r - 1 > bas2) ws.mergeCells(bas2, 1, r - 1, 1);
      const kc = ws.getCell(bas2, 1); kc.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }; kc.font = { bold: true };
      const row = ws.getRow(r);
      row.getCell(1).value = `P-${String(p.no).padStart(2, '0')} TOPLAM`; ws.mergeCells(r, 1, r, 2);
      row.getCell(3).value = p.kalemler.length ? { formula: `SUM(C${bas2}:C${r - 1})`, result: p.adet } : 0;
      row.getCell(7).value = p.kalemler.length ? { formula: `SUM(G${bas2}:G${r - 1})`, result: Math.round(p.kg * 100) / 100 } : 0; row.getCell(7).numFmt = '#,##0.0';
      for (let c = 1; c <= 7; c++) { row.getCell(c).font = { bold: true, size: 10 }; row.getCell(c).border = kenar; row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDEEDD' } }; }
      araToplamlar.push(r);
      r++;
    });
    r++;
    const t1 = ws.getRow(r);
    t1.getCell(1).value = 'GENEL TOPLAM'; ws.mergeCells(r, 1, r, 2);
    t1.getCell(3).value = { formula: araToplamlar.map(x => `C${x}`).join('+') || '0', result: d.adet };
    t1.getCell(4).value = `${d.paketler.length} KAP`;
    t1.getCell(6).value = 'NET KG'; t1.getCell(7).value = { formula: araToplamlar.map(x => `G${x}`).join('+') || '0', result: Math.round(d.kg * 100) / 100 }; t1.getCell(7).numFmt = '#,##0.0';
    for (let c = 1; c <= 7; c++) { const k = t1.getCell(c); k.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }; k.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0A4D8C' } }; k.border = kenar; }
    if (d.kantar != null) {
      r++;
      const t2 = ws.getRow(r);
      t2.getCell(5).value = 'KANTAR NET KG'; t2.getCell(5).font = { bold: true };
      ws.mergeCells(r, 5, r, 6);
      t2.getCell(7).value = d.kantar; t2.getCell(7).numFmt = '#,##0'; t2.getCell(7).font = { bold: true };
    }
    ws.views = [{ state: 'frozen', ySplit: ilkVeri - 1 }];
    ws.pageSetup.printTitlesRow = `${ilkVeri - 1}:${ilkVeri - 1}`;
    ws.headerFooter.oddFooter = `&L${(firma.unvan || '').replace(/&/g, '&&')}&RSayfa &P / &N`;
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  async function cekiPdf(v, firma) {
    await kutuphane('pdfmake');
    const d = cekiVerisi(v);
    const L = await logo();
    const h = (t, sag) => ({ text: t, bold: true, color: '#ffffff', fillColor: '#0a4d8c', alignment: sag ? 'right' : 'left', fontSize: 8.5 });
    const govde = [[h('KAP NO'), h('POZ'), h('ADET', 1), h('MAL CİNSİ'), h('PROFİL'), h('BİRİM KG', 1), h('NET KG', 1)]];
    d.paketler.forEach((p, pi) => {
      const zemin = pi % 2 ? '#f4f7fa' : null;
      if (!p.kalemler.length) govde.push([{ text: p.kap, bold: true, fillColor: zemin }, { text: '(boş paket)', colSpan: 6, fillColor: zemin }, {}, {}, {}, {}, {}]);
      p.kalemler.forEach((k, ki) => {
        govde.push([
          ki === 0 ? { text: p.kap, bold: true, rowSpan: p.kalemler.length, fillColor: zemin } : {},
          { text: k.poz, bold: true, fillColor: zemin }, { text: String(k.adet), alignment: 'right', fillColor: zemin },
          { text: k.ad, fillColor: zemin }, { text: k.profil, fillColor: zemin },
          { text: sayi(k.birim_kg, 1), alignment: 'right', fillColor: zemin }, { text: sayi(k.adet * k.birim_kg, 1), alignment: 'right', fillColor: zemin }]);
      });
      govde.push([{ text: `P-${String(p.no).padStart(2, '0')} TOPLAM`, colSpan: 2, bold: true, fillColor: '#fdeedd' }, {},
        { text: String(p.adet), bold: true, alignment: 'right', fillColor: '#fdeedd' }, { text: '', colSpan: 3, fillColor: '#fdeedd' }, {}, {},
        { text: sayi(p.kg, 1), bold: true, alignment: 'right', fillColor: '#fdeedd' }]);
    });
    govde.push([{ text: 'GENEL TOPLAM', colSpan: 2, bold: true, color: '#fff', fillColor: '#0a4d8c' }, {},
      { text: String(d.adet), bold: true, alignment: 'right', color: '#fff', fillColor: '#0a4d8c' },
      { text: `${d.paketler.length} KAP`, bold: true, color: '#fff', fillColor: '#0a4d8c' }, { text: '', fillColor: '#0a4d8c' },
      { text: 'NET KG', bold: true, alignment: 'right', color: '#fff', fillColor: '#0a4d8c' },
      { text: sayi(d.kg, 1), bold: true, alignment: 'right', color: '#fff', fillColor: '#0a4d8c' }]);
    const bh = (a, b) => [{ text: a, fontSize: 7.5, color: '#555', bold: true }, { text: b || '', bold: true, fontSize: 9 }];
    const dd = {
      pageSize: 'A4', pageMargins: [28, 28, 28, 36], defaultStyle: { font: 'Roboto', fontSize: 8.5 },
      footer: (c, t) => ({ columns: [{ text: firma.unvan || '', fontSize: 7, color: '#666' }, { text: `Sayfa ${c} / ${t}`, alignment: 'right', fontSize: 7, color: '#666' }], margin: [28, 10] }),
      content: [
        { columns: [{ image: L, width: 150 }, { stack: [{ text: firma.unvan || '', bold: true, fontSize: 9, alignment: 'right' },
          { text: [firma.adres, firma.web, firma.eposta].filter(Boolean).join(' · '), fontSize: 7.5, color: '#555', alignment: 'right' },
          { text: 'ÇEKİ LİSTESİ', bold: true, fontSize: 18, color: '#0a4d8c', alignment: 'right', margin: [0, 6, 0, 0] }] }] },
        { canvas: [{ type: 'rect', x: 0, y: 6, w: 539, h: 3, color: '#f07d1b' }] },
        { margin: [0, 10, 0, 10], table: { widths: [70, '*', 70, '*'], body: [
          [...bh('PROJE', `${d.pr.no}${d.pr.ad ? ' · ' + d.pr.ad : ''}`), ...bh('TARİH', d.tarih ? tarih(d.tarih) : '')],
          [...bh('MÜŞTERİ', d.pr.musteri), ...bh('ARAÇ', `${d.a.no}. ARAÇ`)],
          [...bh('PLAKA', d.a.plaka), ...bh('DORSE PLAKA', d.a.dorse_plaka)],
          [...bh('ŞOFÖR', d.a.sofor_ad), ...bh('ŞOFÖR TEL', d.a.sofor_tel)],
          [...bh('KONTEYNER NO', [d.a.konteyner_no, d.a.konteyner_tipi].filter(Boolean).join(' · ')), ...bh('MÜHÜR NO', d.a.muhur_no)],
          [...bh('İRSALİYE NO', d.a.irsaliye_no), ...bh('KAP ADEDİ', String(d.paketler.length))]] },
          layout: { hLineColor: '#cfd6de', vLineColor: '#cfd6de' } },
        { table: { headerRows: 1, widths: [82, 58, 32, '*', 78, 48, 56], body: govde }, layout: { hLineColor: '#d5dbe2', vLineColor: '#d5dbe2', paddingTop: () => 3, paddingBottom: () => 3 } },
        d.kantar != null ? { margin: [0, 8, 0, 0], alignment: 'right', text: [{ text: 'KANTAR NET KG: ', bold: true }, sayi(d.kantar, 0)] } : ''
      ]
    };
    return await pdfMake.createPdf(dd).getBlob();
  }

  // ---------- Sevkiyat dosyası (zip) ----------
  async function sevkiyatZip(v, firma, ilerleme) {
    await kutuphane('jszip');
    const zip = new JSZip();
    const klasor = zip.folder(dosyaAdi(v, ''));
    ilerleme && ilerleme('Çeki listesi hazırlanıyor…');
    klasor.file(dosyaAdi(v, 'ÇEKİ LİSTESİ') + '.xlsx', await cekiExcel(v, firma));
    klasor.file(dosyaAdi(v, 'ÇEKİ LİSTESİ') + '.pdf', await cekiPdf(v, firma));
    const sayac = { foto: 0, kantar: 0, irsaliye: 0, diger: 0 };
    const adlar = { foto: 'FOTO', kantar: 'KANTAR FİŞİ', irsaliye: 'İRSALİYE', diger: 'BELGE' };
    const eksik = [];
    for (let i = 0; i < v.belgeler.length; i++) {
      const b = v.belgeler[i];
      ilerleme && ilerleme(`Dosyalar indiriliyor ${i + 1}/${v.belgeler.length}…`);
      let blob;
      try { blob = await Api.dosyaAl(b.yol); } catch (e) { eksik.push(`${adlar[b.tur]} · ${b.ad || b.yol} · ${e.message}`); continue; }
      sayac[b.tur]++;
      const uzanti = (b.yol.match(/\.([a-z0-9]{2,5})$/i) || [, 'bin'])[1].toLowerCase();
      const ek = (b.tur === 'foto' || sayac[b.tur] > 1) ? ' ' + String(sayac[b.tur]).padStart(2, '0') : '';
      klasor.file(dosyaAdi(v, adlar[b.tur] + ek) + '.' + uzanti, blob);
    }
    if (eksik.length) klasor.file('EKSİK DOSYALAR.txt', 'Aşağıdaki dosyalar sunucudan alınamadı:\r\n' + eksik.join('\r\n'));
    ilerleme && ilerleme('Paketleniyor…');
    return zip.generateAsync({ type: 'blob', compression: 'STORE' });
  }

  return { EXCEL_KALIP, YENI_ETIKET, TASARIM, yeniZemin, PK, pkZemin, paketKartiMatbaa, paketKartlari, pencereAc, logo, qrSvg, qrDataUrl, pozKod, paketKod, kapNo, pozEtiketleri, paketKarti, cekiExcel, cekiPdf, cekiVerisi, sevkiyatZip, dosyaAdi, gruplaIcerik };
})();
