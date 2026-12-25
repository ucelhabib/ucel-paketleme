/* Üçel Paketleme ve Sevkiyat — arayüz */
'use strict';
const SURUM = '1.6.3';

// ================= genel yardımcılar =================
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const sayi = (n, d = 0) => (n == null || isNaN(n)) ? '—' : Number(n).toLocaleString('tr-TR', { minimumFractionDigits: d, maximumFractionDigits: d });
const kg = n => sayi(n, n != null && Math.abs(n) < 100 ? 1 : 0) + ' kg';
const ton = n => sayi((Number(n) || 0) / 1000, 2) + ' t';
const tarih = s => s ? new Date(s).toLocaleDateString('tr-TR', { day: '2-digit', month: '2-digit', year: 'numeric' }) : '—';
const tarihSaat = s => s ? new Date(s).toLocaleString('tr-TR', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '—';
const pNo = n => n == null ? 'Açık paket' : 'P-' + String(n).padStart(2, '0');
const temizAd = s => String(s).replace(/[\\/:*?"<>|#&']+/g, '-').replace(/\s+/g, ' ').trim();
const $ = (s, k) => (k || document).querySelector(s);
const $$ = (s, k) => Array.from((k || document).querySelectorAll(s));
const ROL_AD = { yonetici: 'Yönetici', sevkiyat: 'Sevkiyat', muhasebe: 'Muhasebe' };

const KUTUPHANE = { xlsx: 'vendor/xlsx.full.min.js', exceljs: 'vendor/exceljs.min.js', pdfmake: ['vendor/pdfmake.min.js', 'vendor/vfs_fonts.js'], jszip: 'vendor/jszip.min.js', jsqr: 'vendor/jsQR.js' };
const _yuklenen = {};
function kutuphane(ad) {
  if (_yuklenen[ad]) return _yuklenen[ad];
  const liste = [].concat(KUTUPHANE[ad]);
  _yuklenen[ad] = liste.reduce((p, src) => p.then(() => new Promise((ok, red) => {
    const s = document.createElement('script'); s.src = src; s.onload = ok;
    s.onerror = () => { delete _yuklenen[ad]; red(new Error('Kütüphane yüklenemedi: ' + src)); };
    document.head.appendChild(s);
  })), Promise.resolve());
  return _yuklenen[ad];
}
let _toastZ = 0;
function toast(metin, tur, sure) {
  const t = document.createElement('div');
  t.className = 'toast ' + (tur || ''); t.textContent = metin;
  document.body.appendChild(t);
  clearTimeout(_toastZ);
  $$('.toast').forEach(x => { if (x !== t) x.remove(); });
  _toastZ = setTimeout(() => t.remove(), sure || (tur === 'hata' ? 5000 : 2600));
}
function indir(blob, ad) {
  const u = URL.createObjectURL(blob);
  const a = document.createElement('a'); a.href = u; a.download = ad; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(u); a.remove(); }, 4000);
}
// Pencere (modal). icerik: html; dugmeler: [{metin, tur, deger, kapatma:false}]
function pencere(baslik, icerik, dugmeler, kur) {
  return new Promise(cozum => {
    const p = document.createElement('div'); p.className = 'perde'; p.style.zIndex = 80;
    p.innerHTML = `<div class="pencere" role="dialog"><h2>${esc(baslik)}</h2><div class="icerik">${icerik || ''}</div><div class="dugmeler"></div></div>`;
    const kap = $('.dugmeler', p);
    const bitir = d => { p.remove(); document.removeEventListener('keydown', tus); cozum(d); };
    (dugmeler || [{ metin: 'Tamam', deger: true }]).forEach(d => {
      const b = document.createElement('button'); b.className = 'btn ' + (d.tur || ''); b.textContent = d.metin;
      b.onclick = async () => {
        if (b.disabled) return;
        if (d.dogrula) { b.disabled = true; let ok = false; try { ok = await d.dogrula(p); } finally { b.disabled = false; } if (!ok) return; }
        bitir(typeof d.deger === 'function' ? d.deger(p) : d.deger);
      };
      kap.appendChild(b);
    });
    const tus = e => { if (e.key === 'Escape') bitir(null); };
    document.addEventListener('keydown', tus);
    document.body.appendChild(p);
    if (kur) kur(p, bitir);
    const ilk = $('input,select,textarea', p); if (ilk) { try { ilk.focus({ preventScroll: true }); } catch (e) {} }
  });
}
const onayla = (baslik, metin, evet, tur) => pencere(baslik, `<p>${metin}</p>`, [{ metin: 'Vazgeç', tur: 'ikincil', deger: false }, { metin: evet || 'Evet', tur: tur || '', deger: true }]);
async function is(fn, hataMetni) {
  try { return await fn(); }
  catch (e) {
    console.error(e);
    if (e.oturum) { await Api.cikis(); return baslat(); }
    if (e.cihaz) return baslat();
    toast((hataMetni ? hataMetni + ': ' : '') + e.message, 'hata', 6000);
    if (e.onizleme) return;
    throw e;
  }
}
// Önizleme: yönetici bir kullanıcının ekranını onun rolüyle görür; yalnız okuma yapılır, sunucuya hiçbir değişiklik gitmez
const OKUMA_RPC = new Set(['ps_ben', 'ps_ana_ozet', 'ps_arac_veri', 'ps_araclar_liste', 'ps_ayarlar_oku', 'ps_cihaz_liste', 'ps_kayit_liste', 'ps_kullanicilar', 'ps_paket_veri', 'ps_proje_parcalar', 'ps_proje_veri', 'ps_projeler_liste', 'ps_yedek_durum', 'ps_plan_liste']);
const ONIZLEME_UYARI = 'Önizlemede değişiklik yapılmaz. Üstteki "Önizlemeden çık" ile kendi ekranınıza dönün.';
const rpc = (ad, arg) => S.onizleme && !OKUMA_RPC.has(ad) ? Promise.reject(Object.assign(new Error(ONIZLEME_UYARI), { onizleme: true })) : Api.rpc(ad, arg);
function onizlemeBasla(u) {
  if (S.onizleme || !S.ben || S.ben.rol !== 'yonetici') return;
  Okuyucu.kapat();
  S.onizleme = { gercek: S.ben };
  S.ben = Object.assign({}, S.ben, { ad: u.ad, rol: u.rol });
  Api.saltAyarla(true);
  if ((location.hash || '#') === '#') yonlendir(); else location.hash = '#';
}
function onizlemeBitir() {
  if (!S.onizleme) return;
  Okuyucu.kapat();
  S.ben = S.onizleme.gercek; S.onizleme = null;
  Api.saltAyarla(false);
  if (location.hash === '#yonetim/kullanici') yonlendir(); else location.hash = '#yonetim/kullanici';
}
// Sayfa verisi: beklerken başka sayfaya geçildiyse eski sayfa çizilmez
async function sayfaVeri(fn) { const tk = S.tok; const r = await is(fn); if (tk !== S.tok) throw Object.assign(new Error('eski sayfa'), { eski: true }); return r; }

// Paket Kartı: ayara göre düz kâğıda tam baskı ya da matbaa baskılı A4 sayfaya yalnız veri
function paketKartiBas(v) {
  const pk = S.ayar.paket_karti || {};
  return pk.tur === 'matbaa' ? Cikti.paketKartiMatbaa(v, S.ayar.firma || {}, pk) : Cikti.paketKarti(v, S.ayar.firma || {});
}
// Şifre kutularına "Göster / Gizle" düğmesi
function sifreDugmeleri(kap) {
  $$('input[type=password]', kap).forEach(i => {
    if (i.dataset.goz) return; i.dataset.goz = '1';
    const s = document.createElement('div'); s.className = 'sifre-kap';
    i.parentNode.insertBefore(s, i); s.appendChild(i);
    const b = document.createElement('button'); b.type = 'button'; b.className = 'sifre-goz'; b.textContent = 'Göster'; b.setAttribute('aria-label', 'Şifreyi göster');
    b.onclick = () => { const g = i.type === 'password'; i.type = g ? 'text' : 'password'; b.textContent = g ? 'Gizle' : 'Göster'; i.focus(); };
    s.appendChild(b);
  });
}

// ================= durum =================
const S = { ben: null, ayar: null, cihaz: null, onizleme: null };
const kok = () => $('#uygulama');

function cihazId() {
  let id = null; try { id = localStorage.getItem('ucel_pk_cihaz_id'); } catch (e) {}
  if (!id || !/^[0-9a-f-]{36}$/.test(id)) {
    id = (crypto.randomUUID && crypto.randomUUID()) || 'xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx'.replace(/x/g, () => (Math.random() * 16 | 0).toString(16));
    try { localStorage.setItem('ucel_pk_cihaz_id', id); } catch (e) {}
  }
  return id;
}
function cihazAd() {
  const ua = navigator.userAgent || '';
  const os = /iPhone/.test(ua) ? 'iPhone' : /iPad/.test(ua) ? 'iPad' : /Android/.test(ua) ? (/Mobile/.test(ua) ? 'Android telefon' : 'Android tablet') : /Windows/.test(ua) ? 'Windows' : /Mac OS X/.test(ua) ? 'Mac' : 'Cihaz';
  const br = /Edg\//.test(ua) ? 'Edge' : /CriOS|Chrome\//.test(ua) ? 'Chrome' : /FxiOS|Firefox\//.test(ua) ? 'Firefox' : /Safari\//.test(ua) ? 'Safari' : 'Tarayıcı';
  let app = ''; try { if (matchMedia('(display-mode: standalone)').matches) app = ' · uygulama'; } catch (e) {}
  return os + ' · ' + br + app;
}

// ================= başlangıç =================
// ================= İNTERNETSİZ OKUTMA KUYRUĞU =================
// Bağlantı yokken okutulan parça / paket tablette sıraya alınır; bağlantı gelince aynı sırayla, kimliğiyle gönderilir.
// Sunucu aynı kimliği ikinci kez işlemez (ps_okut_tek / ps_arac_paket_tek).
const yeniKimlik = () => (crypto.randomUUID && crypto.randomUUID()) || 'xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx'.replace(/x/g, () => (Math.random() * 16 | 0).toString(16));
function kodEtiket(kod, adet) {
  const p = String(kod).split('|');
  if (/^UCELPK$/i.test(p[0])) return 'P-' + String(p[2] || '?').padStart(2, '0');
  if (p[3] === 'T' || p[3] == null) return `${p[2] || kod}${adet ? ' · ' + adet + ' adet' : ''}`;
  return `${p[2]} (${p[3]})`;
}
const Kuyruk = (() => {
  const A = 'ucel_pk_kuyruk';
  const dinleyen = new Set();
  let calisan = null;
  const oku = () => { try { return JSON.parse(localStorage.getItem(A) || '[]'); } catch (e) { return []; } };
  const yaz = l => { let ok = true; try { localStorage.setItem(A, JSON.stringify(l)); } catch (e) { ok = false; } haber(); return ok; };
  // Kuyruktaki okutma yalnız onu okutan kullanıcının oturumuyla gönderilir
  const oturumBenim = () => S.ben && Api.girisVar() && String(Api.eposta() || '').toLowerCase() === String(S.ben.eposta || '').toLowerCase();
  const benim = x => S.ben && x.kullanici === S.ben.user_id;
  function haber() { rozet(); dinleyen.forEach(f => { try { f(); } catch (e) {} }); }
  function rozet() {
    const r = document.getElementById('kuyrukRozet'); if (!r) return;
    const l = oku().filter(benim), bek = l.filter(x => !x.sorun).length, sor = l.filter(x => x.sorun).length;
    r.hidden = !bek && !sor;
    r.className = 'kuyruk-rozet ' + (sor ? 'sorun' : '');
    r.textContent = sor ? `⚠ ${sor} okutma gönderilemedi` : `⏳ ${bek} okutma sırada`;
  }
  // Kaydedilemezse null döner: okutma tabletin hafızasına yazılamadı
  function ekle(o) {
    if (S.onizleme) return null;
    const l = oku();
    const x = Object.assign({ id: yeniKimlik(), zaman: Date.now(), kullanici: S.ben && S.ben.user_id }, o);
    l.push(x); return yaz(l) ? x : null;
  }
  function kaldir(id) { if (S.onizleme) return; yaz(oku().filter(x => x.id !== id)); }
  function temizle(f) { const l = oku(); const k = l.filter(x => !(benim(x) && f(x))); if (k.length !== l.length) yaz(k); }
  function tekrar(id) { if (S.onizleme) return Promise.resolve(0); const l = oku(), x = l.find(k => k.id === id); if (x) { delete x.sorun; yaz(l); } return gonder(); }
  function liste(f) { return oku().filter(x => benim(x) && (!f || f(x))); }
  // Çalışan gönderim varsa aynısını bekler
  function gonder() {
    if (calisan) return calisan;
    if (S.onizleme || !oturumBenim() || !navigator.onLine) return Promise.resolve(0);
    calisan = (async () => {
      await null; // gövde, calisan atandıktan sonra çalışsın (yoksa boş kuyrukta finally önce çalışır ve calisan takılı kalır)
      let gonderilen = 0;
      try {
        for (;;) {
          if (!oturumBenim()) break;
          const x = oku().find(k => benim(k) && !k.sorun);
          if (!x) break;
          let r;
          try {
            r = x.tur === 'okut'
              ? await rpc(x.elle ? 'ps_okut_elle' : 'ps_okut_tek', { p_istek: x.id, p_paket: x.paket, p_kod: x.kod, p_adet: x.adet || null })
              : await rpc(x.elle ? 'ps_arac_paket_elle' : 'ps_arac_paket_tek', { p_istek: x.id, p_arac: x.arac, p_kod: x.kod });
          } catch (e) {
            if (e.ag || e.oturum || e.cihaz) break;        // bağlantı yok ya da yeniden giriş gerekli: sonra tekrar denenir
            r = { durum: 'hata', mesaj: e.message };
          }
          const l = oku(), i = l.findIndex(k => k.id === x.id);
          if (i < 0) continue;
          if (r && (r.durum === 'ok' || (r.durum === 'tekrar' && r.ayni))) { l.splice(i, 1); gonderilen++; }
          else l[i].sorun = r && r.durum === 'adet_gerekli' ? `${r.poz || ''} artık toplu poz; tekrar okutup adet girin.` : ((r && r.mesaj) || 'Gönderilemedi');
          yaz(l);
        }
      } finally { calisan = null; }
      if (gonderilen) toast(`Sıradaki ${gonderilen} okutma gönderildi.`, 'ok');
      return gonderilen;
    })();
    return calisan;
  }
  // Sayfaya bağlı dinleyici: sayfa değişince düşer; art arda gelen haberler tek yenilemeye iner
  function dinle(f) {
    dinleyen.forEach(g => { if (g.tk !== S.tok) dinleyen.delete(g); });
    let zaman = null;
    const g = () => { if (g.tk !== S.tok) { dinleyen.delete(g); return; } clearTimeout(zaman); zaman = setTimeout(f, 250); };
    g.tk = S.tok; dinleyen.add(g);
  }
  function sorunlarPenceresi() {
    const l = liste(x => x.sorun);
    if (!l.length) return gonder();
    pencere('Gönderilemeyen okutmalar', `<p>Bunlar sunucuya gönderildi ama kabul edilmedi. Parçanın/paketin nerede olduğunu kontrol edin: geçici bir sorunsa <b>Tekrar dene</b>, yanlış okutmaysa <b>Kaldır</b>.</p>
      ${l.map(x => `<div class="pkart"><div class="grow"><b>${esc(kodEtiket(x.kod, x.adet))}</b><div class="soluk kucuk">${esc(x.yer || '')} · ${tarihSaat(new Date(x.zaman).toISOString())}</div><div class="kucuk" style="color:var(--kirmizi)">${esc(x.sorun)}</div></div>
        <button class="btn kucuk ikincil" data-kt="${x.id}">Tekrar dene</button><button class="btn kucuk kirmizi" data-kk="${x.id}">Kaldır</button></div>`).join('')}`,
      [{ metin: 'Kapat', tur: 'ikincil', deger: null }],
      (pp, bitir) => {
        $$('[data-kk]', pp).forEach(b => b.onclick = () => { kaldir(b.dataset.kk); b.closest('.pkart').remove(); if (!liste(x => x.sorun).length) bitir(null); });
        $$('[data-kt]', pp).forEach(b => b.onclick = async () => { b.disabled = true; await tekrar(b.dataset.kt); bitir(null); if (liste(x => x.sorun).length) sorunlarPenceresi(); });
      });
  }
  window.addEventListener('online', () => { if (!S.ben || S.cevrimdisiBasladi) baslat(); else gonder(); });
  setInterval(() => { if (navigator.onLine && liste(x => !x.sorun).length) gonder(); }, 20000);
  return { ekle, kaldir, temizle, tekrar, liste, gonder, dinle, rozet, sorunlarPenceresi };
})();
// Son açılan sayfa verisi tablette saklanır; internet yokken sayfa yeniden açılırsa onunla devam edilir
const Onbellek = {
  anahtar: (ad, arg) => 'ucel_pk_on:' + ad + ':' + JSON.stringify(arg || {}),
  yaz(ad, arg, v) {
    try {
      const k = this.anahtar(ad, arg), liste = JSON.parse(localStorage.getItem('ucel_pk_on_liste') || '[]').filter(x => x !== k);
      liste.push(k);
      while (liste.length > 6) localStorage.removeItem(liste.shift());
      localStorage.setItem(k, JSON.stringify(v)); localStorage.setItem('ucel_pk_on_liste', JSON.stringify(liste));
    } catch (e) {}
  },
  oku(ad, arg) { try { return JSON.parse(localStorage.getItem(this.anahtar(ad, arg)) || 'null'); } catch (e) { return null; } },
  sil() { try { Object.keys(localStorage).filter(k => k.startsWith('ucel_pk_on')).forEach(k => localStorage.removeItem(k)); } catch (e) {} }
};
async function rpcSakli(ad, arg) {
  try { const v = await rpc(ad, arg); Onbellek.yaz(ad, arg, v); return v; }
  catch (e) {
    if (!e.ag) throw e;
    const v = Onbellek.oku(ad, arg);
    if (!v) throw e;
    toast('İnternet yok; son kaydedilen bilgilerle açıldı.', 'uyar', 4000);
    return v;
  }
}

async function baslat() {
  Okuyucu.kapat();
  if (S.onizleme) { S.ben = S.onizleme.gercek; S.onizleme = null; }
  Api.saltAyarla(false);
  if (!Api.girisVar()) return girisEkrani();
  kok().innerHTML = '<div class="yukleniyor">Bağlanıyor…</div>';
  let durum;
  try { durum = await rpc('ps_cihaz_bildir', { p_cihaz: cihazId(), p_ad: cihazAd(), p_ua: (navigator.userAgent || '').slice(0, 400) }); }
  catch (e) {
    if (e.oturum) return girisEkrani();
    // İnternet yok: bu tablette daha önce açılmış oturumla kayıtlı bilgilerle devam (okutmalar sıraya girer)
    let sakli = null; try { sakli = JSON.parse(localStorage.getItem('ucel_pk_ben') || 'null'); } catch (er) {}
    if (e.ag && sakli && sakli.ben && String(sakli.ben.eposta || '').toLowerCase() === String(Api.eposta() || '').toLowerCase()) {
      S.ben = sakli.ben; S.ayar = sakli.ayar; S.cevrimdisiBasladi = true;
      window.onhashchange = yonlendir; yonlendir();
      toast('İnternet yok. Okutmalar sıraya alınır, bağlantı gelince gönderilir.', 'uyar', 6000);
      return;
    }
    kok().innerHTML = `<div class="giris-kap"><div class="giris-kart"><img src="ucel-logo.png" alt="Üçel"><div class="uyari kirmizi">${esc(e.message)}</div>
      <button class="btn tam" onclick="baslat()">Tekrar dene</button></div></div>`;
    return;
  }
  S.cihaz = durum;
  if (durum === 'yok') { await Api.cikis(); return girisEkrani('Oturum kapanmış. Tekrar giriş yapın.'); }
  if (durum === 'pasif') { await Api.cikis(); return girisEkrani('Bu hesabın programa erişimi yok. Yöneticiyle görüşün.'); }
  if (durum !== 'onayli') return cihazEkrani(durum);
  try {
    S.ben = await rpc('ps_ben');
    S.ayar = await rpc('ps_ayarlar_oku');
  } catch (e) { if (e.oturum) return girisEkrani(); toast(e.message, 'hata'); return; }
  if (!S.ben) { await Api.cikis(); return girisEkrani('Bu hesabın programa erişimi yok.'); }
  S.cevrimdisiBasladi = false;
  try { localStorage.setItem('ucel_pk_ben', JSON.stringify({ ben: S.ben, ayar: S.ayar })); } catch (e) {}
  if (S.ben.sifre_degismeli) return sifreEkrani(true);
  window.onhashchange = yonlendir;
  yonlendir();
  Kuyruk.gonder();
}

// Şifresiz giriş (25 Aralık): onaylı cihazında "şifresiz" işaretli kullanıcı şifre yazmadan girer. Sayfa başına bir kez kendiliğinden denenir;
// elle çıkış yapıldıysa denenmez (aynı bilgisayarda başka kullanıcı girebilsin), giriş ekranındaki düğmeyle istenirse denenir.
let sifresizDenendi = false;
const kayitliCihaz = () => { try { return localStorage.getItem('ucel_pk_cihaz_id'); } catch (e) { return null; } };
// Elle çıkış kalıcıdır: sayfa yeniden açılsa da kendiliğinden girilmez; şifreyle ya da "şifresiz gir" düğmesiyle girilince kalkar
const elleCikis = v => { try { if (v === undefined) return localStorage.getItem('ucel_pk_elle_cikis') === '1'; v ? localStorage.setItem('ucel_pk_elle_cikis', '1') : localStorage.removeItem('ucel_pk_elle_cikis'); } catch (e) { return false; } };
function girisEkrani(mesaj, elle) {
  if (elle) { sifresizDenendi = true; elleCikis(true); }
  S.ben = null; S.onizleme = null; Api.saltAyarla(false); S.cevrimdisiBasladi = false;
  try { localStorage.removeItem('ucel_pk_ben'); } catch (e) {}
  Onbellek.sil();
  window.onhashchange = null;
  kok().innerHTML = `<div class="giris-kap"><form class="giris-kart" autocomplete="on">
    <img src="ucel-logo.png" alt="Üçel">
    <div class="alt-yazi"><b>Paketleme ve Sevkiyat</b></div>
    ${mesaj ? `<div class="uyari sari">${esc(mesaj)}</div>` : ''}
    <label class="alan"><span>Kullanıcı adı</span><input type="text" name="eposta" autocomplete="username" autocapitalize="none" required placeholder="ör. Süleyman"></label>
    <label class="alan"><span>Şifre</span><input type="password" name="sifre" autocomplete="current-password" required></label>
    <div class="hata"></div>
    <button class="btn tam buyuk" type="submit">Giriş</button>
    ${kayitliCihaz() ? '<button class="btn duz tam" type="button" id="sifresiz" style="margin-top:8px">Bu bilgisayarla şifresiz gir</button>' : ''}
    <p class="soluk kucuk" style="text-align:center;margin-bottom:0">Şifrenizi unuttuysanız yöneticiye başvurun.<br>v${SURUM}</p>
  </form></div>`;
  const f = $('form', kok());
  sifreDugmeleri(f);
  f.onsubmit = async e => {
    e.preventDefault();
    const b = $('button', f); b.disabled = true; b.textContent = 'Giriş yapılıyor…';
    try { await Api.giris(f.eposta.value, f.sifre.value); elleCikis(false); baslat(); }
    catch (err) { $('.hata', f).innerHTML = `<div class="uyari kirmizi">${esc(err.message)}</div>`; b.disabled = false; b.textContent = 'Giriş'; }
  };
  const sd = $('#sifresiz', f);
  const sifresizDene = async elleIstendi => {
    if (sd) { sd.disabled = true; sd.textContent = 'Giriş yapılıyor…'; }
    let ok = null; try { ok = await Api.sifresizGiris(kayitliCihaz()); } catch (e) { ok = null; }
    if (ok) { elleCikis(false); return baslat(); }
    if (sd) { sd.disabled = false; sd.textContent = 'Bu bilgisayarla şifresiz gir'; }
    if (elleIstendi) $('.hata', f).innerHTML = '<div class="uyari kirmizi">Bu bilgisayarda şifresiz giriş açık değil. Kullanıcı adı ve şifrenizle girin.</div>';
  };
  if (sd) sd.onclick = () => sifresizDene(true);
  if (!sifresizDenendi && !elleCikis() && kayitliCihaz() && navigator.onLine) { sifresizDenendi = true; sifresizDene(false); }
}

function cihazEkrani(durum) {
  const metin = {
    bekliyor: ['Cihaz onayı bekleniyor', 'Bu cihaz ilk kez giriş yapıyor. Yönetici onayladıktan sonra program açılır. Onaylandığında "Yenile"ye basın.', 'sari'],
    engelli: ['Bu cihaz engellendi', 'Bu cihazdan programa giriş kapatıldı. Yöneticiyle görüşün.', 'kirmizi'],
    cok: ['Çok sayıda bekleyen cihaz', 'Bu hesap için onay bekleyen 3 cihaz var. Yöneticinin önce bekleyen eski cihazları onaylaması ya da kaldırması gerekiyor.', 'sari'],
    disarida: ['Şirket dışındasınız', 'Bu cihaz yalnız şirket ağında çalışacak şekilde onaylı. Şirkete dönünce tekrar deneyin ya da yöneticiden sınırsız izin isteyin.', 'sari']
  }[durum] || ['Erişim yok', 'Bu cihazdan erişim şu an açık değil.', 'kirmizi'];
  kok().innerHTML = `<div class="giris-kap"><div class="giris-kart"><img src="ucel-logo.png" alt="Üçel">
    <h2 style="text-align:center">${metin[0]}</h2><div class="uyari ${metin[2]}">${metin[1]}</div>
    <p class="kucuk soluk">Cihaz: <b>${esc(cihazAd())}</b><br>Kullanıcı: ${esc(Api.eposta() || '')}</p>
    <div class="satir"><button class="btn" id="yenile" style="flex:1">Yenile</button><button class="btn ikincil" id="cikis">Çıkış</button></div></div></div>`;
  $('#yenile').onclick = baslat;
  $('#cikis').onclick = async () => { await Api.cikis(); girisEkrani('', true); };
}

function sifreEkrani(zorunlu) {
  if (S.onizleme) { toast(ONIZLEME_UYARI, 'hata', 6000); return Promise.resolve(null); }
  const icerik = `${zorunlu ? '<div class="uyari mavi">İlk girişiniz. Devam etmek için kendinize yeni bir şifre belirleyin.</div>' : ''}
    <label class="alan"><span>Yeni şifre (en az 8 karakter)</span><input type="password" name="s1" autocomplete="new-password"></label>
    <label class="alan"><span>Yeni şifre (tekrar)</span><input type="password" name="s2" autocomplete="new-password"></label><div class="hata"></div>`;
  return pencere('Şifre belirle', icerik, [
    ...(zorunlu ? [{ metin: 'Çıkış', tur: 'ikincil', deger: 'cikis' }] : [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }]),
    { metin: 'Kaydet', deger: 'ok', dogrula: async p => {
      const s1 = $('[name=s1]', p).value, s2 = $('[name=s2]', p).value, h = $('.hata', p);
      if (s1.length < 8) { h.innerHTML = '<div class="uyari kirmizi">Şifre en az 8 karakter olmalı.</div>'; return false; }
      if (s1 !== s2) { h.innerHTML = '<div class="uyari kirmizi">İki şifre aynı değil.</div>'; return false; }
      try { await Api.sifreDegistir(s1); return true; } catch (e) { h.innerHTML = `<div class="uyari kirmizi">${esc(e.message)}</div>`; return false; }
    } }
  ], p => sifreDugmeleri(p)).then(async r => {
    if (r === 'cikis') { await Api.cikis(); return girisEkrani('', true); }
    if (r === 'ok') { toast('Şifre kaydedildi.', 'ok'); if (zorunlu) baslat(); }
  });
}

// ================= çerçeve =================
function cerceve(baslik, altBaslik, sekmeler, aktif) {
  const b = S.ben;
  kok().innerHTML = `<header class="ust${S.onizleme ? ' onz' : ''}"><div class="logo" onclick="location.hash='#'"><img src="ucel-logo.png" alt="Üçel"></div>
    <div class="baslik">${esc(baslik)}<small>${esc(altBaslik || 'Paketleme ve Sevkiyat')} · v${SURUM}</small></div><div class="bosluk"></div>
    <nav class="ust-git">${(() => { const hs = (location.hash || '#').split('/')[0] || '#'; return [['#', '🏠', 'Ana sayfa'], ...(b.rol === 'sevkiyat' ? [] : [['#araclar', '🚚', 'Sevkiyatlar']]), ...(b.rol === 'yonetici' ? [['#yonetim', '⚙️', 'Yönetim']] : [])]
      .map(([h, i, t]) => `<a href="${h}" class="${(hs === h || (h === '#' && hs === '')) ? 'aktif' : ''}"><span>${i}</span><b>${t}</b></a>`).join(''); })()}</nav>
    <button class="kuyruk-rozet" id="kuyrukRozet" hidden></button>
    <div class="saat" id="saat"></div>
    <div class="kisi">${esc(b.ad)}<br><small>${ROL_AD[b.rol] || b.rol}</small></div>
    <button class="ikon" id="menuBtn" title="Menü">☰</button></header>
    ${S.onizleme ? `<div class="onizleme-serit"><span>👁 <b>${esc(b.ad)}</b> (${ROL_AD[b.rol] || b.rol}) ekranını görüyorsunuz · önizleme, değişiklik yapılmaz</span><button class="btn kucuk" id="onzCik">Önizlemeden çık</button></div>` : ''}
    ${sekmeler ? `<nav class="sekmeler">${sekmeler.map(s => `<a href="${s[0]}" class="${s[0] === aktif ? 'aktif' : ''}">${esc(s[1])}</a>`).join('')}</nav>` : ''}
    <main id="icerik"><div class="yukleniyor">Yükleniyor…</div></main>`;
  $('#menuBtn').onclick = menu;
  if (S.onizleme) $('#onzCik').onclick = onizlemeBitir;
  $('#kuyrukRozet').onclick = () => Kuyruk.sorunlarPenceresi();
  Kuyruk.rozet();
  saatYaz();
  return $('#icerik');
}
function menu() {
  pencere(S.ben.ad, `<p class="soluk">${esc(String(S.ben.eposta || '').replace(/@ucel\.com$/, ''))} · ${ROL_AD[S.ben.rol]}<br>Cihaz: ${esc(cihazAd())}<br>Sürüm ${SURUM}</p>
    <div style="display:grid;gap:8px">
      ${S.ben.rol !== 'muhasebe' ? `<button class="btn ikincil" data-k="soz">${Ses.sozAcik() ? '🔊 Sesli uyarı: AÇIK' : '🔇 Sesli uyarı: KAPALI'}</button>${Ses.turkceSesVar() ? '' : '<div class="soluk kucuk">Bu cihazda Türkçe konuşma sesi bulunamadı; yalnız bip sesleri çalar.</div>'}` : ''}
      <button class="btn ikincil" data-k="guncel">🔄 Güncellemeyi denetle</button>
      <button class="btn ikincil" data-k="sifre">Şifremi değiştir</button>
      <button class="btn kirmizi" data-k="cikis">Çıkış yap</button></div>`, [{ metin: 'Kapat', tur: 'ikincil', deger: null }], (p, bitir) => {
    $$('[data-g]', p).forEach(b => b.onclick = () => { bitir(null); location.hash = b.dataset.g; });
    $('[data-k=sifre]', p).onclick = () => { bitir(null); sifreEkrani(false); };
    $('[data-k=guncel]', p).onclick = () => { bitir(null); elleDenetle(); };
    const sz = $('[data-k=soz]', p); if (sz) sz.onclick = () => { const a = !Ses.sozAcik(); Ses.sozDegistir(a); sz.textContent = a ? '🔊 Sesli uyarı: AÇIK' : '🔇 Sesli uyarı: KAPALI'; if (a) Ses.soyle('Sesli uyarı açık'); };
    $('[data-k=cikis]', p).onclick = async () => { bitir(null); await Api.cikis(); girisEkrani('', true); };
  });
}

// ================= yönlendirme =================
function yonlendir() {
  Okuyucu.kapat();
  S.tok = (S.tok || 0) + 1;
  $$('.perde').forEach(x => x.remove());
  for (const p of _onizleme.values()) p.then(u => URL.revokeObjectURL(u)).catch(() => {});
  _onizleme.clear();
  const h = (location.hash || '#').slice(1).split('/');
  const r = S.ben.rol;
  try {
    switch (h[0]) {
      case '': return anaSayfa();
      // Muhasebe yalnız sevkiyat (araç) ekranlarını görür; Poz Etiketi basımı yalnız yöneticide
      case 'proje': return r === 'muhasebe' ? (h[1] ? muhasebeProje(h[1]) : anaSayfa()) : projeSayfa(h[1], h[2] || 'ozet');
      case 'paketle': return r === 'muhasebe' ? araclarSayfa() : paketlemeSayfa(h[1], h[2]);
      case 'yukle': return r === 'muhasebe' ? araclarSayfa() : yuklemeSayfa(h[1], h[2]);
      case 'paket': return r === 'muhasebe' ? araclarSayfa() : paketSayfa(h[1]);
      case 'arac': return aracSayfa(h[1]);
      case 'araclar': return araclarSayfa(h[1]);
      case 'etiket': return r === 'yonetici' ? etiketSayfa(h[1]) : anaSayfa();
      case 'paketkart': return r === 'muhasebe' ? araclarSayfa() : paketKartSayfa(h[1]);
      case 'liste': return r === 'yonetici' ? listeSayfa(h[1]) : anaSayfa();
      case 'yonetim': return r === 'yonetici' ? yonetimSayfa(h[1] || 'kullanici') : anaSayfa();
      default: return anaSayfa();
    }
  } catch (e) { console.error(e); toast(e.message, 'hata'); }
}

// ================= ana sayfa =================
function ilerlemeCubugu(p) {
  const t = Number(p.toplam_kg) || 0, sevk = Number(p.sevk_kg) || 0, pak = Math.max(0, (Number(p.paket_kg) || 0) - sevk), acik = Number(p.acik_kg) || 0;
  const y = x => t > 0 ? Math.min(100, x / t * 100) : 0;
  return `<div class="ilerleme" title="Sevk: ${kg(sevk)} · Pakette: ${kg(pak)}"><i class="sevk" style="width:${y(sevk)}%"></i><i class="paket" style="width:${y(pak)}%"></i><i class="acik" style="width:${y(acik)}%"></i></div>`;
}
function projeOzetSayilar(p) {
  const t = Number(p.toplam_kg) || 0, pak = Number(p.paket_kg) || 0, sevk = Number(p.sevk_kg) || 0;
  return `<div class="sayilar">
    <div><small>Proje toplamı</small><b>${ton(t)}</b></div>
    <div><small>Paketlenen</small><b>${ton(pak)}</b><small>%${sayi(t ? pak / t * 100 : 0, 1)}</small></div>
    <div><small>Sevk edilen</small><b>${ton(sevk)}</b><small>%${sayi(t ? sevk / t * 100 : 0, 1)}</small></div>
    <div><small>Kalan (paketlenmemiş)</small><b>${ton(Math.max(0, t - pak))}</b><small>${sayi(p.toplam_adet - p.paket_adet)} parça</small></div></div>`;
}
function selam() { const h = new Date().getHours(); return h < 11 ? 'Günaydın' : h < 18 ? 'İyi günler' : 'İyi akşamlar'; }
function belgeEksik(a) { const b = a.belge || {}; return a.durum === 'kapali' && (!b.kantar || !b.irsaliye || a.kantar_kg == null); }
function kantarFark(a) { return a.durum === 'kapali' && a.kantar_kg != null && a.kg > 0 ? (a.kantar_kg - a.kg) / a.kg * 100 : null; }
async function anaSayfa() {
  const r = S.ben.rol, yon = r === 'yonetici', muh = r === 'muhasebe';
  const m = cerceve('Paketleme ve Sevkiyat', 'Üçel Yapısal Çelik');
  const [projeler, araclar, oz, cihaz, yedek, planV] = await sayfaVeri(() => Promise.all([
    rpc('ps_projeler_liste'), rpc('ps_araclar_liste'), rpc('ps_ana_ozet'),
    yon ? rpc('ps_cihaz_liste').catch(() => null) : null, yon ? rpc('ps_yedek_durum').catch(() => null) : null,
    rpc('ps_plan_liste', { p_proje: null }).catch(() => null)]));
  const planlar = (planV && planV.araclar) || [];
  const planSay = id => planlar.filter(x => x.proje_id === id).length;
  const aktif = projeler.filter(p => p.durum === 'aktif'), kapali = projeler.filter(p => p.durum !== 'aktif');
  const tol = Number(S.ayar.kantar_tolerans) || 3;
  const adP = String(S.ben.ad || '').trim().split(/\s+/), ilkAd = adP.length > 1 ? adP.slice(0, -1).join(' ') : adP[0];
  const selamMetin = ilkAd ? `${selam()}, ${esc(ilkAd)}` : selam();

  // --- dikkat gereken işler (rolüne göre) ---
  const isler = [];
  const bekleyen = cihaz ? cihaz.cihazlar.filter(d => d.durum === 'bekliyor').length : 0;
  if (bekleyen) isler.push(['sari', `<b>${bekleyen} cihaz onay bekliyor.</b>`, '#yonetim/cihaz', 'Cihazlara git']);
  if (!muh) oz.acik_paketler.forEach(k => isler.push(['mavi', `<b>${esc(k.proje_no)}</b> · açık paket, ${sayi(k.adet)} parça okutuldu${k.olusturan ? ' · ' + esc(k.olusturan) : ''}`, `#paketle/${k.proje_id}/${k.id}`, 'Devam et']));
  if (!muh) araclar.filter(a => a.durum === 'yukleniyor').forEach(a => isler.push(['turuncu', `<b>${esc(a.proje_no)}</b> · ${a.no}. ${aracAd(a)} yükleniyor ${esc(a.plaka || '')} · ${a.paket_sayisi} paket, ${kg(a.kg)}`, `#yukle/${a.proje_id}/${a.id}`, 'Devam et']));
  if (r !== 'sevkiyat') {
    const aktifId = new Set(aktif.map(p => p.id));
    const eksikler = araclar.filter(a => aktifId.has(a.proje_id) && belgeEksik(a));
    if (eksikler.length > 3) isler.push(['sari', `<b>${eksikler.length} sevk edilmiş araçta</b> kantar veya irsaliye eksik.`, '#araclar/eksik', muh ? 'Listeye git' : 'Araçlara git']);
    else eksikler.forEach(a => {
      const b = a.belge || {}, eks = [a.kantar_kg == null ? 'kantar kg' : '', !b.kantar ? 'kantar fişi' : '', !b.irsaliye ? 'irsaliye' : ''].filter(Boolean).join(', ');
      isler.push(['sari', `<b>${esc(a.proje_no)}</b> · ${a.no}. ${aracAd(a)} ${esc(a.plaka || '')} sevk edildi, eksik: ${eks}`, `#arac/${a.id}`, muh ? 'Tamamla' : 'Araca git']);
    });
    araclar.filter(a => { const f = kantarFark(a); return aktifId.has(a.proje_id) && f != null && Math.abs(f) > tol; }).slice(0, 5).forEach(a =>
      isler.push(['kirmizi', `<b>${esc(a.proje_no)}</b> · ${a.no}. ${aracAd(a)} kantar farkı %${sayi(kantarFark(a), 1)} (sınır %${sayi(tol, 0)})`, `#arac/${a.id}`, 'İncele']));
  }
  const biten = new Set(oz.biten_projeler || []);
  if (yon) aktif.filter(p => biten.has(p.id)).forEach(p =>
    isler.push(['yesil', `<b>${esc(p.no)}</b> · bütün parçalar sevk edildi. Proje kapatılabilir.`, `#proje/${p.id}/ayar`, 'Projeyi kapat']));
  const isHtml = isler.length ? `<div class="isler">${isler.map(([t, metin, h, d]) => `<a class="is ${t}" href="${h}"><span>${metin}</span><b>${d} →</b></a>`).join('')}</div>`
    : `<div class="isler"><div class="is yesil bos"><span>Bekleyen iş yok.</span></div></div>`;

  // --- toplam sayılar (aktif projeler) ---
  const T = k => aktif.reduce((x, p) => x + (Number(p[k]) || 0), 0);
  const tTop = T('toplam_kg'), tPak = T('paket_kg'), tSevk = T('sevk_kg');
  const fabrikada = Math.max(0, tPak - tSevk);
  const kutu = (et, deger, alt, renk) => `<div class="gosterge ${renk || ''}"><small>${et}</small><b>${deger}</b><span>${alt || '&nbsp;'}</span></div>`;
  const gosterge = `<div class="gostergeler">
    ${kutu('Aktif projeler', ton(tTop), `${aktif.length} proje`)}
    ${kutu('Paketlenmedi', ton(Math.max(0, tTop - tPak)), tTop ? '%' + sayi((tTop - tPak) / tTop * 100, 0) + ' kaldı' : '', 'turuncu')}
    ${kutu('Pakette, fabrikada', ton(fabrikada), 'sevk bekliyor', 'mavi')}
    ${kutu('Sevk edildi', ton(tSevk), tTop ? '%' + sayi(tSevk / tTop * 100, 0) : '', 'yesil')}
    ${kutu('Bugün paketlenen', ton(oz.bugun_paket_kg), `${oz.bugun_paket} paket`)}
    ${kutu('Bu hafta sevk', ton(oz.hafta_sevk_kg), `${oz.hafta_arac} araç`)}</div>`;

  // --- proje satırları ---
  const satirlar = liste => liste.map(p => {
    const t = Number(p.toplam_kg) || 0, yuz = x => t ? '%' + sayi(x / t * 100, 0) : '—';
    if (muh) {
      const pa = araclar.filter(a => a.proje_id === p.id && a.durum === 'kapali');
      const eks = pa.filter(belgeEksik).length, fark = pa.filter(a => { const f = kantarFark(a); return f != null && Math.abs(f) > tol; }).length;
      const yk = araclar.filter(a => a.proje_id === p.id && a.durum === 'yukleniyor').length;
      return `<div class="psatir" data-p="${p.id}">
      <div class="pbas"><div class="pno">${esc(p.no)}</div><div class="pad"><b>${esc(p.ad || '')}</b><span>${esc(p.musteri || '')}</span></div></div>
      <div class="pdurum"><div>${pa.length ? `<b>${pa.length}</b> sevkiyat · ${ton(pa.reduce((x, a) => x + (Number(a.kg) || 0), 0))}` : '<span class="soluk">Henüz sevkiyat yok</span>'}${yk ? ` · <span class="rozet turuncu">${yk} yükleniyor</span>` : ''}</div>
        <div style="margin-top:4px">${planSay(p.id) ? `<span class="rozet mavi">🚛 ${planSay(p.id)} araç bekleniyor</span> ` : ''}${eks ? `<span class="rozet turuncu">${eks} sevkiyatta belge eksik</span> ` : pa.length ? '<span class="rozet yesil">Belgeler tamam</span> ' : ''}${fark ? `<span class="rozet kirmizi">${fark} kantar farkı</span>` : ''}</div></div>
      <div class="pdug"><button class="btn ${eks ? 'turuncu' : 'ikincil'} kucukb" data-g="#proje/${p.id}">Aç</button></div></div>`;
    }
    return `<div class="psatir" data-p="${p.id}">
      <div class="pbas"><div class="pno">${esc(p.no)}</div><div class="pad"><b>${esc(p.ad || '')}</b><span>${esc(p.musteri || '')}</span></div></div>
      <div class="pdurum">${ilerlemeCubugu(p)}<div class="kucuk soluk">${planSay(p.id) ? `<span class="rozet mavi">🚛 ${planSay(p.id)} araç bekleniyor</span> ` : ''}Paket ${yuz(p.paket_kg)} · Sevk ${yuz(p.sevk_kg)} · Kalan ${ton(Math.max(0, t - p.paket_kg))} · ${p.paket_sayisi} paket, ${p.arac_sayisi} araç</div></div>
      <div class="pdug"><button class="btn ikincil kucukb" data-g="#proje/${p.id}">Aç</button></div></div>`;
  }).join('');
  // Ana sayfa yalnız projeler (8 Aralık): ayrıntılar projenin içinde; devam eden / kapanmış / tümü seçimi
  let secim = 'aktif'; try { secim = localStorage.getItem('ucel_pk_proje_secim') || 'aktif'; } catch (e) {}
  const lejant = `<div class="lejant"><span><b style="background:var(--yesil)"></b>Sevk edildi</span><span><b style="background:var(--lacivert)"></b>Pakette, fabrikada</span><span><b style="background:#8fb3d9"></b>Açık pakette</span><span><b style="background:#e8edf2"></b>Paketlenmedi</span></div>`;
  const projeKart = `<div class="kart"><div class="satir ara bolum-bas"><h2>Projeler</h2><div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;justify-content:flex-end">
      <select id="projeSecim" style="width:auto;min-width:220px"><option value="aktif">Devam eden projeler (${aktif.length})</option><option value="kapali">Kapanmış projeler (${kapali.length})</option><option value="hepsi">Tüm projeler (${projeler.length})</option></select>
      ${yon ? `<button class="btn turuncu kucukb" data-g="#liste">+ Yeni proje</button>` : ''}</div></div>
    <div id="projeListe"></div></div>`;

  // --- son paketler / son sevkiyatlar ---
  const sonPaket = `<div class="kart"><div class="bolum-bas"><h2>Son paketler</h2></div>${oz.son_paketler.length ? `<div class="tablo-sade-kap"><table class="tablo sade"><tbody>
    ${oz.son_paketler.map(k => `<tr class="tik" data-g="#paket/${k.id}"><td class="kalin">${esc(k.proje_no)} · ${pNo(k.no)}</td><td class="sayi">${sayi(k.adet)} parça</td><td class="sayi">${kg(k.kg)}</td>
      <td>${k.arac_no ? `<span class="rozet ${k.arac_durum === 'kapali' ? 'yesil' : 'turuncu'}">${k.arac_no}. araç</span>` : '<span class="rozet">Fabrikada</span>'}</td><td class="kucuk soluk">${tarihSaat(k.kapanis)}</td></tr>`).join('')}
    </tbody></table></div>` : '<p class="soluk">Henüz paket yok.</p>'}</div>`;
  const sonArac = araclar.slice(0, 5), sevkOnly = r === 'sevkiyat';
  const sonSevk = `<div class="kart"><div class="satir ara bolum-bas"><h2>Son sevkiyatlar</h2>${araclar.length ? `<a href="#araclar" class="kucuk">Tümü (${araclar.length}) →</a>` : ''}</div>${sonArac.length ? `<div class="tablo-sade-kap"><table class="tablo sade"><tbody>
    ${sonArac.map(a => { const f = kantarFark(a); return `<tr class="tik" data-g="#arac/${a.id}"><td class="kalin">${esc(a.proje_no)} · ${a.no}. ${aracAd(a)}</td><td>${esc(a.plaka || '—')}</td><td class="sayi">${kg(a.kg)}</td>
      <td>${a.durum === 'kapali' ? (f != null && !sevkOnly ? `<span class="rozet ${Math.abs(f) > tol ? 'kirmizi' : 'yesil'}">Kantar %${sayi(f, 1)}</span>` : '<span class="rozet yesil">Sevk edildi</span>') : '<span class="rozet turuncu">Yükleniyor</span>'}</td>
      <td class="kucuk soluk">${tarihSaat(a.durum === 'kapali' ? a.kapanis : a.created_at)}</td></tr>`; }).join('')}</tbody></table></div>` : '<p class="soluk">Henüz araç yok.</p>'}</div>`;

  // --- hiç proje yoksa: başlangıç adımları ---
  const baslangic = `<div class="kart"><h2 style="margin-top:0">Nasıl çalışır?</h2><ol class="adimlar">
      <li><b>Proje aç</b><span>Tekla assembly listesini yükle. Her proje ayrı tutulur.</span>${yon ? `<button class="btn turuncu kucukb" data-g="#liste">+ Assembly listesi yükle</button>` : ''}</li>
      <li><b>Poz Etiketlerini bas</b><span>Turuncu A4 etiket sayfasına; her parçaya bir etiket.</span></li>
      <li><b>Paketle</b><span>Sevkiyat sorumlusu tabletle etiketleri okutur, "Paket bitti" der, Paket Kartı basılır. Parçalar listeden düşer.</span></li>
      <li><b>Araca yükle</b><span>Paket Kartları araca okutulur, araç kapanır. Muhasebe kantar, irsaliye ve çeki listesini alır.</span></li></ol>
      ${yon ? '' : '<p class="soluk">Yönetici proje açınca burada görünür.</p>'}</div>`;

  // Muhasebe: yalnız sevkiyat göstergeleri ve araç listesi
  const kapaliAraclar = araclar.filter(a => a.durum === 'kapali');
  const muhGosterge = `<div class="gostergeler" style="grid-template-columns:repeat(4,1fr)">
    ${kutu('Sevk edilen araç', sayi(kapaliAraclar.length), ton(kapaliAraclar.reduce((x, a) => x + (Number(a.kg) || 0), 0)), 'yesil')}
    ${kutu('Bu hafta sevk', ton(oz.hafta_sevk_kg), `${oz.hafta_arac} araç`)}
    ${kutu('Belgesi eksik araç', sayi(kapaliAraclar.filter(belgeEksik).length), 'kantar / irsaliye', 'turuncu')}
    ${kutu('Kantar farkı sınır dışı', sayi(kapaliAraclar.filter(a => { const f = kantarFark(a); return f != null && Math.abs(f) > tol; }).length), `sınır %${sayi(tol, 0)}`, 'mavi')}</div>`;
  const muhListe = `<div class="kart"><div class="satir ara bolum-bas"><h2>Sevkiyatlar</h2><a href="#araclar" class="kucuk">Tümü ve süzgeç →</a></div>${araclar.length ? `<div class="tablo-sade-kap"><table class="tablo sade"><tbody>
    ${araclar.slice(0, 12).map(a => { const f = kantarFark(a), b = a.belge || {}; return `<tr class="tik" data-g="#arac/${a.id}"><td class="kalin">${esc(a.proje_no)} · ${a.no}. ${aracAd(a)}</td><td>${esc(a.plaka || '—')}</td><td class="sayi">${kg(a.kg)}</td>
      <td>${a.durum !== 'kapali' ? '<span class="rozet turuncu">Yükleniyor</span>' : belgeEksik(a) ? '<span class="rozet turuncu">Belge eksik</span>' : f != null && Math.abs(f) > tol ? `<span class="rozet kirmizi">Kantar %${sayi(f, 1)}</span>` : '<span class="rozet yesil">Tamam</span>'}</td>
      <td class="kucuk soluk">${tarihSaat(a.durum === 'kapali' ? a.kapanis : a.created_at)}</td></tr>`; }).join('')}</tbody></table></div>` : '<p class="soluk">Henüz sevkiyat yok. Araç yüklenip kapanınca burada görünür.</p>'}</div>`;
  // Yönetici ve sevkiyat ana sayfasında yalnız cihaz onayı uyarısı kalır (yoksa cihaz bekler); diğer işler projenin içinde
  const yg = yedek && projeler.length ? yedekGun(yedek.son_indirme) : -1, yedekLazim = yg == null || yg >= 7, dbDolu = yedek && yedek.db_boyut > 350 * 1048576;
  const cihazUyari = (bekleyen || yedekLazim || dbDolu) ? `<div class="isler">${dbDolu ? `<a class="is kirmizi" href="#yonetim/yedek"><span><b>Veritabanı ${sayi(yedek.db_boyut / 1048576, 0)} MB</b> (sınır 500 MB). Claude'a haber verin.</span><b>Yedek →</b></a>` : ''}${bekleyen ? `<a class="is sari" href="#yonetim/cihaz"><span><b>${bekleyen} cihaz onay bekliyor.</b></span><b>Cihazlara git →</b></a>` : ''}${yedekLazim ? `<a class="is sari" href="#yonetim/yedek"><span>${yg == null ? '<b>Bilgisayara hiç yedek alınmadı.</b>' : `<b>Son yedek ${yg} gün önce alındı.</b> Haftalık yedeği indirin.`}</span><b>Yedeğe git →</b></a>` : ''}</div>` : '';
  // Sevkiyat (Süleyman): sade ekran. Yarım kalan iş en üstte, her proje için iki büyük düğme.
  if (r === 'sevkiyat') {
    const yuk = araclar.filter(a => a.durum === 'yukleniyor');
    m.innerHTML = `<div class="selam"><h1>${selamMetin}</h1></div>
      ${oz.acik_paketler.map(k => `<a class="devam pk" href="#paketle/${k.proje_id}/${k.id}"><span><b>Yarım kalan paket · ${esc(k.proje_no)}</b><br>${sayi(k.adet)} parça okutuldu. Devam etmek için dokun.</span><span class="ok">▶</span></a>`).join('')}
      ${yuk.map(a => `<a class="devam yk" href="#yukle/${a.proje_id}/${a.id}"><span><b>Yüklenen araç · ${esc(a.proje_no)} · ${a.no}. ${aracAd(a)}</b><br>${esc(a.plaka || '')} · ${a.paket_sayisi} paket. Devam etmek için dokun.</span><span class="ok">▶</span></a>`).join('')}
      ${aktif.length ? aktif.map(p => `<div class="sade-proje"><div class="bas"><b>${esc(p.no)}</b><span>${esc(p.ad || '')}</span>${planSay(p.id) ? `<span class="rozet mavi">🚛 ${planSay(p.id)} araç bekleniyor</span>` : ''}</div>
        <div class="sade-dug"><button class="pk" data-g="#paketle/${p.id}">📦 PAKETLE</button><button class="yk" data-g="#yukle/${p.id}">🚚 YÜKLE</button></div></div>`).join('')
        : '<div class="kart"><p style="font-size:19px">Şu an devam eden proje yok. Yönetici proje açınca burada görünür.</p></div>'}`;
    $$('[data-g]', m).forEach(b => b.onclick = () => location.hash = b.dataset.g);
    return;
  }
  m.innerHTML = `<div class="selam"><h1>${selamMetin}</h1></div>
    ${muh ? (projeler.length ? projeKart : '<div class="kart"><p class="soluk">Henüz proje yok.</p></div>') : cihazUyari + (projeler.length ? projeKart : baslangic)}`;
  const ps = $('#projeSecim');
  if (ps) {
    const ciz = () => {
      const l = ps.value === 'kapali' ? kapali : ps.value === 'hepsi' ? projeler : aktif;
      $('#projeListe').innerHTML = l.length ? satirlar(l) + (muh ? '' : lejant) : `<p class="soluk">${ps.value === 'kapali' ? 'Kapanmış proje yok.' : 'Devam eden proje yok.'}</p>`;
      $$('#projeListe [data-g]').forEach(e => e.onclick = ev => { ev.stopPropagation(); location.hash = e.dataset.g; });
      $$('#projeListe [data-p]').forEach(k => k.onclick = () => location.hash = '#proje/' + k.dataset.p);
    };
    ps.value = ['aktif', 'kapali', 'hepsi'].includes(secim) ? secim : 'aktif';
    ps.onchange = () => { try { localStorage.setItem('ucel_pk_proje_secim', ps.value); } catch (e) {} ciz(); };
    ciz();
  }
  $$('[data-g]', m).forEach(e => e.onclick = ev => { ev.stopPropagation(); location.hash = e.dataset.g; });
  $$('[data-p]', m).forEach(k => k.onclick = () => location.hash = '#proje/' + k.dataset.p);
}

// ================= Araç ön kaydı (1.6.0, 11 Aralık) =================
// Muhasebe (ve yönetici) gelecek aracı önceden girer; sevkiyat yükleme ekranında plakadan seçip yüklemeye başlar.
const gunYaz = d => d ? String(d).slice(0, 10).split('-').reverse().join('.') : '';
const planKimlik = x => (x.tasima === 'konteyner' && x.konteyner_no ? x.konteyner_no + ' · ' : '') + [x.plaka, x.dorse_plaka].filter(Boolean).join(' / ');
const planAlt = x => [x.sofor_ad ? x.sofor_ad + (x.sofor_tel ? ' ' + x.sofor_tel : '') : '', x.kapasite_kg ? 'kapasite ' + kg(x.kapasite_kg) : '',
  x.tasima === 'konteyner' && x.konteyner_tipi ? konteynerTipAd(x.konteyner_tipi) : '', x.muhur_no ? 'mühür ' + x.muhur_no : '',
  x.beklenen_tarih ? 'geliş ' + gunYaz(x.beklenen_tarih) : ''].filter(Boolean).join(' · ');
async function planFormu(projeId, sevkTuru, plan) {
  const ek = `<div class="iki"><label class="alan"><span>Beklenen geliş günü</span><input type="date" name="beklenen_tarih" value="${esc(plan && plan.beklenen_tarih ? String(plan.beklenen_tarih).slice(0, 10) : '')}"></label>
    <label class="alan"><span>Not (Süleyman görür)</span><input type="text" name="aciklama" maxlength="300" value="${esc(plan && plan.aciklama || '')}"></label></div>`;
  const bilgi = await pencere(plan ? 'Araç bilgilerini düzelt' : 'Gelecek aracı gir', aracFormu(plan || {}, sevkTuru) + ek + '<div class="hata"></div>',
    [{ metin: 'Vazgeç', tur: 'ikincil', deger: null },
     { metin: 'Kaydet', tur: 'turuncu', deger: true, dogrula: async pp => {
        if (!aracFormuDogrula(pp)) return false;
        const bilgi = Object.assign(aracFormuOku(pp), { beklenen_tarih: $('[name=beklenen_tarih]', pp).value, aciklama: $('[name=aciklama]', pp).value });
        try { await rpc('ps_plan_kaydet', { p_id: plan ? plan.id : null, p_proje: projeId, p_bilgi: bilgi }); return true; }
        catch (e) {
          if (e.oturum || e.cihaz) { setTimeout(baslat, 0); return true; }
          $('.hata', pp).innerHTML = `<div class="uyari kirmizi">${esc(e.message)}</div>`; return false;
        } } }],
    aracFormuKur);
  if (!bilgi) return false;
  toast(plan ? 'Araç bilgileri düzeltildi' : 'Araç kaydedildi. Süleyman yükleme ekranında görecek.', 'ok', 4000);
  return true;
}
// Bekleyen araçlar kartı (muhasebe ve yönetici); yenile: kaydetme/silme sonrası sayfayı yeniden çizer
function planKarti(projeId, sevkTuru, planlar, aktif, yenile) {
  const html = `<div class="kart"><div class="satir ara bolum-bas"><h2>Beklenen araçlar</h2>${aktif ? '<button class="btn turuncu kucukb" id="planEkle">+ Araç ekle</button>' : ''}</div>
    ${planlar.length ? `<div class="tablo-sade-kap"><table class="tablo sade"><tbody>${planlar.map(x => `<tr><td class="kalin">${x.tasima === 'konteyner' ? '🚢' : '🚛'} ${esc(planKimlik(x))}</td>
      <td class="kucuk">${esc(planAlt(x))}${x.aciklama ? `<br><span class="soluk">Not: ${esc(x.aciklama)}</span>` : ''}</td>
      <td style="text-align:right;white-space:nowrap">${aktif ? `<button class="btn ikincil kucukb" data-pd="${x.id}">Düzelt</button> <button class="btn duz kucukb" data-ps="${x.id}">Sil</button>` : ''}</td></tr>`).join('')}</tbody></table></div>`
      : `<p class="soluk">Bekleyen araç yok.${aktif ? ' Araç bilgisi gelince <b>+ Araç ekle</b> ile girin; Süleyman yükleme ekranında plakadan seçip yüklemeye başlar.' : ''}</p>`}</div>`;
  const bagla = kap => {
    const pe = $('#planEkle', kap); if (pe) pe.onclick = async () => { if (await planFormu(projeId, sevkTuru, null)) yenile(); };
    $$('[data-pd]', kap).forEach(b => b.onclick = async () => { const x = planlar.find(y => y.id === b.dataset.pd); if (await planFormu(projeId, sevkTuru, x)) yenile(); });
    $$('[data-ps]', kap).forEach(b => b.onclick = async () => {
      const x = planlar.find(y => y.id === b.dataset.ps);
      if (await onayla('Araç kaydı silinsin mi?', `<b>${esc(planKimlik(x))}</b> bekleyen araçlardan çıkarılacak.`, 'Sil', 'kirmizi'))
        is(async () => { await rpc('ps_plan_sil', { p_id: x.id }); toast('Araç kaydı silindi', 'ok'); yenile(); }).catch(() => yenile());
    });
  };
  return { html, bagla };
}
// Paket Kartını yeniden basma (1.6.0): paketleri seç, kartlarını tek seferde bas
async function paketKartSayfa(projeId) {
  const v = await sayfaVeri(() => rpc('ps_proje_veri', { p_id: projeId }));
  const p = v.proje, kapali = v.paketler.filter(x => x.durum === 'kapali').sort((a, b) => a.no - b.no);
  const m = cerceve('Paket Kartı bas · ' + p.no, p.ad || '', null);
  m.innerHTML = `<div class="satir ara"><h2 style="margin:0">Paket Kartı bas</h2><button class="btn ikincil" onclick="location.hash='#proje/${projeId}'">◀ Proje</button></div>
    <p class="soluk kucuk">Yıpranan ya da kaybolan kartlar için. Basılacak paketleri işaretleyin; hepsi tek yazdırma penceresinde açılır. Kart türü (düz A4 ya da matbaa kartı) Yönetim › Etiket ayarı'ndaki seçime göredir.</p>
    ${kapali.length ? `<div class="satir" style="margin:8px 0"><select id="pkSuz" style="max-width:240px"><option value="">Hepsi (${kapali.length})</option><option value="fabrika">Fabrikada (${kapali.filter(x => !x.arac_id).length})</option><option value="arac">Araçta / sevk edildi (${kapali.filter(x => x.arac_id).length})</option></select>
      <button class="btn ikincil kucukb" id="pkHepsi">Görünenleri seç</button><button class="btn duz kucukb" id="pkHicbiri">Seçimi temizle</button><span class="soluk kucuk" id="pkSay"></span></div>
      <div class="tablo-kap"><table class="tablo"><thead><tr><th></th><th>Paket</th><th class="sayi">Parça</th><th class="sayi">kg</th><th>Durum</th><th>Tarih</th></tr></thead><tbody id="pkGovde"></tbody></table></div>
      <div class="alt-cubuk"><button class="btn ikincil" onclick="location.hash='#proje/${projeId}'">◀ Proje</button><button class="btn turuncu buyuk" id="pkBas" disabled>🖨️ Seçilenleri bas</button></div>`
      : '<div class="kart soluk">Bu projede kapanmış paket yok.</div>'}`;
  if (!kapali.length) return;
  const secili = new Set();
  const gorunen = () => { const s = $('#pkSuz').value; return kapali.filter(x => !s || (s === 'fabrika' ? !x.arac_id : !!x.arac_id)); };
  const say = () => { $('#pkSay').textContent = secili.size ? secili.size + ' paket seçili' : ''; $('#pkBas').disabled = !secili.size; $('#pkBas').textContent = secili.size ? `🖨️ ${secili.size} kartı bas` : '🖨️ Seçilenleri bas'; };
  const ciz = () => {
    $('#pkGovde').innerHTML = gorunen().map(x => `<tr><td><input type="checkbox" data-pk="${x.id}" ${secili.has(x.id) ? 'checked' : ''}></td><td class="kalin">${pNo(x.no)}</td><td class="sayi">${sayi(x.adet)}</td><td class="sayi">${kg(x.kg)}</td>
      <td>${x.arac_id ? `<span class="rozet ${x.arac_durum === 'kapali' ? 'yesil' : 'turuncu'}">${x.arac_no}. ${x.arac_durum === 'kapali' ? 'araçla sevk edildi' : 'araçta'}</span>` : '<span class="rozet">Fabrikada</span>'}</td><td class="kucuk soluk">${tarihSaat(x.kapanis)}</td></tr>`).join('');
    $$('[data-pk]', m).forEach(c => c.onchange = () => { c.checked ? secili.add(c.dataset.pk) : secili.delete(c.dataset.pk); say(); });
    say();
  };
  $('#pkSuz').onchange = ciz;
  $('#pkHepsi').onclick = () => { gorunen().forEach(x => secili.add(x.id)); ciz(); };
  $('#pkHicbiri').onclick = () => { secili.clear(); ciz(); };
  $('#pkBas').onclick = () => is(async () => {
    const ids = kapali.filter(x => secili.has(x.id)).map(x => x.id);
    if (ids.length > 40 && !(await onayla('Çok sayıda kart', `${ids.length} Paket Kartı basılacak. Devam edilsin mi?`))) return;
    const b = $('#pkBas'); b.disabled = true; b.textContent = 'Hazırlanıyor…';
    const w = Cikti.pencereAc('Paket Kartları hazırlanıyor…');
    try {
      const vs = await Promise.all(ids.map(id => rpc('ps_paket_veri', { p_id: id })));
      const pk = S.ayar.paket_karti || {};
      await Cikti.paketKartlari(vs, S.ayar.firma || {}, pk.tur === 'matbaa' ? pk : null, w);
    } catch (e) { if (w) try { w.close(); } catch (er) {} throw e; } finally { say(); }
  }, 'Kartlar hazırlanamadı');
  ciz();
}

// ================= proje sayfası =================
async function projeSayfa(id, sekme) {
  const v = await sayfaVeri(() => rpc('ps_proje_veri', { p_id: id }));
  const p = v.proje, r = S.ben.rol;
  const sek = [['#proje/' + id + '/ozet', 'Özet'], ['#proje/' + id + '/pozlar', 'Pozlar'], ['#proje/' + id + '/paketler', 'Paketler (' + v.paketler.filter(x => x.durum === 'kapali').length + ')'], ['#proje/' + id + '/araclar', 'Araçlar (' + v.araclar.length + ')']];
  if (r === 'yonetici') sek.push(['#proje/' + id + '/ayar', 'Proje ayarı']);
  const m = cerceve(p.no + (p.ad ? ' · ' + p.ad : ''), p.musteri || 'Proje', sek, '#proje/' + id + '/' + sekme);
  const toplamKg = v.pozlar.reduce((a, o) => a + o.adet * o.birim_kg, 0);
  const pakKg = v.pozlar.reduce((a, o) => a + o.paketli * o.birim_kg, 0), sevkKg = v.pozlar.reduce((a, o) => a + o.sevk * o.birim_kg, 0), acikKg = v.pozlar.reduce((a, o) => a + o.acikta * o.birim_kg, 0);
  const ozet = { toplam_kg: toplamKg, paket_kg: pakKg, sevk_kg: sevkKg, acik_kg: acikKg, toplam_adet: v.pozlar.reduce((a, o) => a + o.adet, 0), paket_adet: v.pozlar.reduce((a, o) => a + o.paketli, 0) };
  const aktif = p.durum === 'aktif';

  if (sekme === 'ozet') {
    const eksik = v.pozlar.filter(o => o.paketli < o.adet);
    const acikPaket = v.paketler.filter(x => x.durum === 'acik');
    const yuklenen = v.araclar.filter(a => a.durum === 'yukleniyor');
    m.innerHTML = `${aktif ? '' : '<div class="uyari sari">Bu proje kapalı. Paketleme ve yükleme yapılamaz.</div>'}
      ${r !== 'muhasebe' && aktif ? `<div class="karo">
        <button class="turuncu" onclick="location.hash='#paketle/${id}'"><b>📦 Paketleme</b><span>Poz Etiketlerini okut, paketi bitir, Paket Kartını bas</span></button>
        <button onclick="location.hash='#yukle/${id}'"><b>🚚 Yükleme</b><span>Paket Kartlarını araca okut, aracı kapat</span></button>
        ${r === 'yonetici' ? `<button onclick="location.hash='#etiket/${id}'"><b>🏷️ Poz Etiketi bas</b><span>A4 etiket sayfasına yazdır</span></button>` : ''}
        <button onclick="location.hash='#paketkart/${id}'"><b>🖨️ Paket Kartı bas</b><span>Paketleri seç, kartlarını yeniden yazdır</span></button></div>` : ''}
      <div class="kart"><h3 style="margin-top:0">Tonaj durumu</h3>${projeOzetSayilar(ozet)}${ilerlemeCubugu(ozet)}
        <div class="lejant"><span><b style="background:var(--yesil)"></b>Sevk edildi</span><span><b style="background:var(--lacivert)"></b>Pakette</span><span><b style="background:#8fb3d9"></b>Açık pakette</span><span><b style="background:#e8edf2"></b>Kalan</span></div></div>
      ${acikPaket.length ? `<div class="uyari mavi"><b>${acikPaket.length} açık paket var.</b> İçindeki ${sayi(acikPaket.reduce((a, x) => a + x.adet, 0))} parça henüz listeden düşmedi. ${r !== 'muhasebe' ? `<a href="#paketle/${id}">Paketlemeye git</a>` : ''}</div>` : ''}
      ${yuklenen.length ? `<div class="uyari sari"><b>${yuklenen.length} araç yükleniyor:</b> ${yuklenen.map(a => `<a href="#yukle/${id}/${a.id}">${a.no}. ${aracAd(a)} ${esc(a.plaka || '')}</a>`).join(', ')}</div>` : ''}
      ${r === 'yonetici' && aktif && v.pozlar.length && v.pozlar.every(o => o.sevk >= o.adet) ? `<div class="uyari yesil"><b>Bütün parçalar sevk edildi.</b> Proje kapatılabilir: <a href="#proje/${id}/ayar">Proje ayarı → Projeyi kapat</a></div>` : ''}
      ${r === 'yonetici' && v.araclar.some(a => { const f = kantarFark(a); return f != null && Math.abs(f) > (Number(S.ayar.kantar_tolerans) || 3); }) ? `<div class="uyari kirmizi"><b>Kantar farkı sınırı aşan araç:</b> ${v.araclar.filter(a => { const f = kantarFark(a); return f != null && Math.abs(f) > (Number(S.ayar.kantar_tolerans) || 3); }).map(a => `<a href="#arac/${a.id}">${a.no}. ${aracAd(a)} ${esc(a.plaka || '')} (%${sayi(kantarFark(a), 1)})</a>`).join(', ')}</div>` : ''}
      ${r === 'yonetici' && v.pozlar.some(o => !(Number(o.birim_kg) > 0)) ? `<div class="uyari kirmizi"><b>${v.pozlar.filter(o => !(Number(o.birim_kg) > 0)).length} pozun ağırlığı yok</b> (${esc(v.pozlar.filter(o => !(Number(o.birim_kg) > 0)).slice(0, 6).map(o => o.poz).join(', '))}${v.pozlar.filter(o => !(Number(o.birim_kg) > 0)).length > 6 ? '…' : ''}); paket ve araç ağırlıkları eksik çıkar. Ağırlıklı listeyi yükleyin: <a href="#liste/${id}">Revize assembly listesi yükle</a></div>` : ''}
      ${r === 'yonetici' && v.araclar.some(belgeEksik) ? `<div class="uyari sari"><b>Kantar veya irsaliyesi eksik araç:</b> ${v.araclar.filter(belgeEksik).map(a => `<a href="#arac/${a.id}">${a.no}. ${aracAd(a)} ${esc(a.plaka || '')}</a>`).join(', ')}</div>` : ''}
      <div class="kart"><h3 style="margin-top:0">Son hareketler</h3><div class="iki-kolon" style="gap:10px">
        <div><div class="kalin kucuk soluk" style="margin-bottom:4px">Son paketler</div>${v.paketler.filter(x => x.durum === 'kapali').sort((a, b) => b.no - a.no).slice(0, 5).map(x => `<div class="satir ara kucuk" style="padding:5px 0;border-bottom:1px solid #eef1f4;cursor:pointer" onclick="location.hash='#paket/${x.id}'"><b>${pNo(x.no)}</b><span>${x.adet} parça · ${kg(x.kg)}</span><span class="soluk">${tarihSaat(x.kapanis)}</span></div>`).join('') || '<p class="soluk kucuk">Henüz paket yok.</p>'}</div>
        <div><div class="kalin kucuk soluk" style="margin-bottom:4px">Son sevkiyatlar</div>${v.araclar.slice().reverse().slice(0, 5).map(a => `<div class="satir ara kucuk" style="padding:5px 0;border-bottom:1px solid #eef1f4;cursor:pointer" onclick="location.hash='#arac/${a.id}'"><b>${a.no}. ${aracAd(a)} ${esc(a.plaka || '')}</b><span>${kg(a.kg)}</span><span class="soluk">${a.durum === 'kapali' ? tarihSaat(a.kapanis) : 'Yükleniyor'}</span></div>`).join('') || '<p class="soluk kucuk">Henüz araç yok.</p>'}</div></div></div>
      <div class="kart"><div class="satir ara"><h3 style="margin:0">Paketlenmeyen parçalar</h3><span class="rozet ${!eksik.length ? 'yesil' : !ozet.paket_adet ? '' : sevkKg > 0 ? 'kirmizi' : 'turuncu'}">${!eksik.length ? 'Tüm pozlar paketlendi' : !ozet.paket_adet ? 'Paketleme başlamadı · ' + eksik.length + ' poz' : eksik.length + ' poz paketlenmedi'}</span></div>
        ${eksik.length ? `<p class="soluk kucuk">Listede olup henüz pakete girmemiş parçalar; paketlendikçe buradan düşer. Son araç yüklenmeden önce bu liste boşalmalı, kalan olursa eksik gidiyor demektir.</p><div class="tablo-kap"><table class="tablo"><thead><tr><th>Poz</th><th>Mal cinsi</th><th>Profil</th><th class="sayi">Liste</th><th class="sayi">Paketli</th><th class="sayi">Eksik</th><th class="sayi">Eksik kg</th></tr></thead><tbody>
          ${eksik.map(o => `<tr><td class="kalin">${esc(o.poz)}${o.toplu ? ' <span class="rozet turuncu">toplu</span>' : ''}</td><td>${esc(o.ad || '')}</td><td>${esc(o.profil || '')}</td><td class="sayi">${o.adet}</td><td class="sayi">${o.paketli}${o.acikta ? ` <span class="rozet mavi">+${o.acikta} açık</span>` : ''}</td><td class="sayi kalin">${o.adet - o.paketli}</td><td class="sayi">${sayi((o.adet - o.paketli) * o.birim_kg, 1)}</td></tr>`).join('')}
          </tbody></table></div>` : '<p class="soluk">Listedeki bütün parçalar paketlendi.</p>'}</div>`;
    return;
  }
  if (sekme === 'pozlar') {
    m.innerHTML = `<div class="satir ara"><div class="satir"><input type="text" id="ara" placeholder="Poz, mal cinsi veya profil ara" style="max-width:280px">
        <select id="suz" style="max-width:200px"><option value="">Hepsi (${v.pozlar.length})</option><option value="eksik">Eksik olanlar</option><option value="tamam">Tamamlananlar</option><option value="toplu">Toplu pozlar</option></select></div>
        <div class="satir">${r === 'yonetici' ? `<button class="btn ikincil" onclick="location.hash='#etiket/${id}'">🏷️ Poz Etiketi bas</button>` : ''}</div></div>
      <p class="soluk kucuk"><b>Toplu</b> işaretlenen poza tek Poz Etiketi basılır, okutunca adet sorulur. Hangi parçaların toplu gideceğine siz karar verirsiniz: tek tek kutudan, mal cinsine göre ya da aramayla süzüp topluca. Paketlenmeye başlanmış pozun ayarı değişmez.</p>
      ${r === 'yonetici' && aktif ? `<details class="kart" id="topluPanel" style="padding:10px 14px"><summary class="kalin" style="cursor:pointer">Toplu ayarı: mal cinsine göre / görünenlere</summary><div id="topluGrup" style="margin-top:10px"></div>
        <div class="satir" style="margin-top:10px"><span class="soluk kucuk">Arama ve süzgece uyan <b id="gorunenSay">0</b> poz:</span><button class="btn ikincil kucukb" id="gorTop">Görünenleri toplu yap</button><button class="btn ikincil kucukb" id="gorTek">Görünenleri tekil yap</button></div></details>` : ''}
      <div class="tablo-kap"><table class="tablo"><thead><tr><th>Poz</th><th>Mal cinsi</th><th>Profil</th><th class="sayi">Boy</th><th class="sayi">Birim kg</th><th class="sayi">Adet</th><th class="sayi">Paketli</th><th class="sayi">Sevk</th><th>Paketler</th><th>Toplu</th></tr></thead><tbody id="pozGovde"></tbody></table></div>`;
    const gorunenler = () => {
      const q = $('#ara').value.trim().toLocaleUpperCase('tr'), s = $('#suz').value;
      return v.pozlar.filter(o => (!q || [o.poz, o.ad, o.profil].join(' ').toLocaleUpperCase('tr').includes(q)) &&
        (!s || (s === 'eksik' && o.paketli < o.adet) || (s === 'tamam' && o.paketli >= o.adet) || (s === 'toplu' && o.toplu)));
    };
    const degisebilir = o => !o.paketli && !o.acikta;
    const topluUygula = async (liste, deger, ad) => {
      const ids = liste.filter(o => !!o.toplu !== deger && degisebilir(o)).map(o => o.id);
      if (!ids.length) return toast('Değişecek poz yok.', 'ok');
      if (!(await onayla(deger ? 'Toplu yapılsın mı?' : 'Tekil yapılsın mı?', `${esc(ad)}: <b>${ids.length} poz</b> ${deger ? 'toplu' : 'tekil'} yapılacak.${deger ? ' Her birine tek Poz Etiketi basılır, okutunca adet sorulur.' : ' Her parçaya ayrı Poz Etiketi basılır.'}`, deger ? 'Toplu yap' : 'Tekil yap'))) return;
      is(async () => {
        const r2 = await rpc('ps_toplu_coklu', { p_proje: id, p_pozlar: ids, p_toplu: deger });
        const atl = new Set(r2.atlanan || []);
        v.pozlar.forEach(o => { if (ids.includes(o.id) && !atl.has(o.poz)) o.toplu = deger; });
        toast(`${r2.degisen} poz ${deger ? 'toplu' : 'tekil'} yapıldı${atl.size ? ` · ${atl.size} poz paketlenmeye başlandığı için atlandı` : ''}`, 'ok', 5000);
        ciz();
      });
    };
    const grupCiz = () => {
      const kap = $('#topluGrup'); if (!kap) return;
      const g = new Map(); v.pozlar.forEach(o => { const k = o.ad || '(adsız)'; if (!g.has(k)) g.set(k, []); g.get(k).push(o); });
      const gl = [...g.entries()].sort((a, b) => b[1].length - a[1].length);
      kap.innerHTML = `<div class="tablo-kap" style="max-height:340px"><table class="tablo"><thead><tr><th>Mal cinsi</th><th class="sayi">Poz</th><th class="sayi">Parça</th><th class="sayi">Toplu</th><th></th></tr></thead><tbody>
        ${gl.map(([k, l], i) => { const t = l.filter(o => o.toplu).length, dt = l.some(o => !o.toplu && degisebilir(o)), dk = l.some(o => o.toplu && degisebilir(o)); return `<tr><td class="kalin">${esc(k)}</td><td class="sayi">${l.length}</td><td class="sayi">${sayi(l.reduce((a, o) => a + o.adet, 0))}</td>
          <td class="sayi">${t ? `<span class="rozet turuncu">${t}</span>` : '<span class="soluk">0</span>'}</td>
          <td style="text-align:right;white-space:nowrap"><button class="btn ikincil kucukb" data-gt="${i}" ${dt ? '' : 'disabled'}>Toplu yap</button> <button class="btn duz kucukb" data-gk="${i}" ${dk ? '' : 'disabled'}>Tekil yap</button></td></tr>`; }).join('')}</tbody></table></div>`;
      $$('[data-gt]', kap).forEach(b => b.onclick = () => topluUygula(gl[+b.dataset.gt][1], true, gl[+b.dataset.gt][0]));
      $$('[data-gk]', kap).forEach(b => b.onclick = () => topluUygula(gl[+b.dataset.gk][1], false, gl[+b.dataset.gk][0]));
    };
    const ciz = () => {
      const gor = gorunenler();
      if ($('#gorunenSay')) $('#gorunenSay').textContent = gor.length;
      grupCiz();
      $('#pozGovde').innerHTML = gor
        .map(o => `<tr><td class="kalin">${esc(o.poz)}</td><td>${esc(o.ad || '')}</td><td>${esc(o.profil || '')}</td><td class="sayi">${o.boy ? sayi(o.boy) : ''}</td>
          <td class="sayi">${sayi(o.birim_kg, 1)}</td><td class="sayi">${o.adet}</td>
          <td class="sayi"><span class="rozet ${o.paketli >= o.adet ? 'yesil' : o.paketli ? 'sari' : ''}">${o.paketli}</span>${o.acikta ? ` <span class="rozet mavi">+${o.acikta}</span>` : ''}</td>
          <td class="sayi">${o.sevk || ''}</td><td class="kucuk">${(o.paketler || []).sort((a, b) => a - b).map(n => pNo(n)).join(', ')}</td>
          <td><input type="checkbox" data-t="${o.id}" ${o.toplu ? 'checked' : ''} ${(r !== 'yonetici' || o.paketli || o.acikta || !aktif) ? 'disabled' : ''}></td></tr>`).join('') || '<tr><td colspan="10" class="soluk">Kayıt yok</td></tr>';
      $$('[data-t]').forEach(c => c.onchange = async () => {
        try { await rpc('ps_toplu', { p_poz_id: c.dataset.t, p_toplu: c.checked }); const o = v.pozlar.find(x => x.id === c.dataset.t); o.toplu = c.checked; toast(o.poz + (c.checked ? ' toplu yapıldı' : ' tekil yapıldı'), 'ok'); grupCiz(); }
        catch (e) { c.checked = !c.checked; toast(e.message, 'hata'); }
      });
    };
    $('#ara').oninput = ciz; $('#suz').onchange = ciz; ciz();
    if ($('#gorTop')) { $('#gorTop').onclick = () => topluUygula(gorunenler(), true, 'Görünen pozlar'); $('#gorTek').onclick = () => topluUygula(gorunenler(), false, 'Görünen pozlar'); }
    return;
  }
  if (sekme === 'paketler') {
    const kapali = v.paketler.filter(x => x.durum === 'kapali').sort((a, b) => b.no - a.no), acik = v.paketler.filter(x => x.durum === 'acik');
    m.innerHTML = `<div class="satir ara"><h2 style="margin:0">Paketler</h2>${r !== 'muhasebe' && aktif ? `<button class="btn turuncu" onclick="location.hash='#paketle/${id}'">📦 Paketlemeye git</button>` : ''}</div>
      ${acik.length ? `<h3>Açık paketler</h3>${acik.map(x => `<div class="pkart" data-a="${x.id}"><div class="no">Açık</div><div class="grow"><b>${x.adet} parça · ${kg(x.kg)}</b><div class="soluk kucuk">${esc(x.olusturan || '')} · ${tarihSaat(x.created_at)}</div></div><span class="rozet mavi">Devam et</span></div>`).join('')}` : ''}
      <h3>Kapanmış paketler</h3>${kapali.length ? kapali.map(x => `<div class="pkart" data-k="${x.id}"><div class="no">${pNo(x.no)}</div>
        <div class="grow"><b>${x.adet} parça · ${x.kalem} poz · ${kg(x.kg)}</b><div class="soluk kucuk">${tarihSaat(x.kapanis)} · ${esc(x.olusturan || '')}${x.aciklama ? ' · ' + esc(x.aciklama) : ''}</div></div>
        ${x.arac_id ? `<span class="rozet ${x.arac_durum === 'kapali' ? 'yesil' : 'turuncu'}">${x.arac_no}. araç ${esc(x.plaka || '')}</span>` : '<span class="rozet">Fabrikada</span>'}</div>`).join('') : '<p class="soluk">Henüz paket yok.</p>'}`;
    $$('[data-k]', m).forEach(e => e.onclick = () => location.hash = '#paket/' + e.dataset.k);
    $$('[data-a]', m).forEach(e => e.onclick = () => location.hash = r === 'muhasebe' ? '#paket/' + e.dataset.a : '#paketle/' + id + '/' + e.dataset.a);
    return;
  }
  if (sekme === 'araclar') {
    const tk = S.tok, planV = r === 'yonetici' ? await rpc('ps_plan_liste', { p_proje: id }).catch(() => null) : null;
    if (tk !== S.tok) return;
    const pk = planV ? planKarti(id, p.sevk_turu, planV.araclar || [], aktif, () => projeSayfa(id, 'araclar')) : null;
    m.innerHTML = `<div class="satir ara"><h2 style="margin:0">Araçlar</h2>${r !== 'muhasebe' && aktif ? `<button class="btn turuncu" onclick="location.hash='#yukle/${id}'">🚚 Yüklemeye git</button>` : ''}</div>
      ${pk ? pk.html : ''}
      ${aracTablosu(v.araclar.map(a => Object.assign({ proje_no: p.no }, a)).sort((a, b) => b.no - a.no), false)}`;
    if (pk) pk.bagla(m);
    $$('[data-arac]', m).forEach(e => e.onclick = () => location.hash = '#arac/' + e.dataset.arac);
    return;
  }
  if (sekme === 'ayar' && r === 'yonetici') {
    m.innerHTML = `<div class="kart"><h3 style="margin-top:0">Proje bilgileri</h3><div class="iki">
        <label class="alan"><span>Proje no (değiştirilemez, etiketlerde yazılı)</span><input type="text" id="pno" value="${esc(p.no)}" readonly></label>
        <label class="alan"><span>Proje adı</span><input type="text" id="pad" value="${esc(p.ad || '')}"></label></div>
        <label class="alan"><span>Müşteri (ihracatçı firma)</span><input type="text" id="pmus" value="${esc(p.musteri || '')}"></label>
        <p class="soluk kucuk">Son yüklenen liste: ${esc(p.liste_adi || '—')} · ${tarihSaat(p.updated_at)}</p>
        <div class="satir"><button class="btn" id="kaydet">Bilgileri kaydet</button><button class="btn ikincil" onclick="location.hash='#liste/${id}'">Revize assembly listesi yükle</button></div></div>
      <div class="kart"><h3 style="margin-top:0">Sevkiyat türü</h3><p class="soluk kucuk" style="margin-top:0">Yükleme ekranındaki araç formu buna göre açılır. Gerekirse her yüklemede ayrıca değiştirilebilir.</p>
        <div class="tasima-sec" id="sevkTur"><button type="button" data-st="tir" class="${p.sevk_turu !== 'konteyner' ? 'secili' : ''}">🚛 TIR</button><button type="button" data-st="konteyner" class="${p.sevk_turu === 'konteyner' ? 'secili' : ''}">🚢 Konteyner</button></div></div>
      <div class="kart"><h3 style="margin-top:0">Proje durumu</h3><p>Durum: <b>${aktif ? 'Aktif' : 'Kapalı'}</b>. Kapalı projede paketleme ve yükleme yapılamaz; kayıtlar silinmez.</p>
        <div class="satir"><button class="btn ${aktif ? 'ikincil' : 'yesil'}" id="durum">${aktif ? 'Projeyi kapat' : 'Projeyi yeniden aç'}</button>
        <button class="btn kirmizi" id="sil" ${v.paketler.length || v.araclar.length ? 'disabled title="Paketi olan proje silinemez"' : ''}>Projeyi sil</button></div></div>`;
    $('#kaydet').onclick = () => is(async () => {
      await rpc('ps_proje_bilgi', { p_id: id, p_ad: $('#pad').value, p_musteri: $('#pmus').value });
      toast('Kaydedildi', 'ok'); projeSayfa(id, 'ayar');
    });
    $$('[data-st]', m).forEach(b => b.onclick = () => { if (b.classList.contains('secili')) return; is(async () => { await rpc('ps_proje_sevk_turu', { p_id: id, p_tur: b.dataset.st }); toast(`Sevkiyat türü: ${b.dataset.st === 'konteyner' ? 'konteyner' : 'TIR'}`, 'ok'); projeSayfa(id, 'ayar'); }); });
    $('#durum').onclick = () => is(async () => { await rpc('ps_proje_durum', { p_id: id, p_durum: aktif ? 'kapali' : 'aktif' }); projeSayfa(id, 'ayar'); });
    $('#sil').onclick = async () => { if (await onayla('Proje silinsin mi?', `<b>${esc(p.no)}</b> ve assembly listesi silinecek. Bu geri alınamaz.`, 'Sil', 'kirmizi')) is(async () => { await rpc('ps_proje_sil', { p_id: id }); location.hash = '#'; }); };
    return;
  }
  projeSayfa(id, 'ozet');
}

function aracTablosu(araclar, projeGoster) {
  if (!araclar.length) return '<div class="kart soluk">Henüz araç yok.</div>';
  return `<div class="tablo-kap"><table class="tablo"><thead><tr>${projeGoster ? '<th>Proje</th>' : ''}<th>Araç</th><th>Plaka</th><th>Durum</th><th class="sayi">Paket</th><th class="sayi">Hesaplanan</th>${S.ben.rol === 'sevkiyat' ? '' : '<th class="sayi">Kantar</th>'}<th>Belgeler</th><th>Tarih</th></tr></thead><tbody>
    ${araclar.map(a => {
      const b = a.belge || {};
      const fark = a.kantar_kg != null && a.kg > 0 ? (a.kantar_kg - a.kg) / a.kg * 100 : null;
      const tol = Number(S.ayar.kantar_tolerans) || 3;
      return `<tr class="tik" data-arac="${a.id}">${projeGoster ? `<td class="kalin">${esc(a.proje_no)}</td>` : ''}<td class="kalin">${a.no}. ${aracAd(a)}</td><td>${a.tasima === 'konteyner' && a.konteyner_no ? `<b>${esc(a.konteyner_no)}</b><br>` : ''}${esc(a.plaka || '—')}${a.dorse_plaka ? '<br><span class="soluk kucuk">' + esc(a.dorse_plaka) + '</span>' : ''}</td>
        <td>${a.durum === 'kapali' ? '<span class="rozet yesil">Sevk edildi</span>' : '<span class="rozet turuncu">Yükleniyor</span>'}</td>
        <td class="sayi">${a.paket_sayisi}</td><td class="sayi">${kg(a.kg)}</td>
        ${S.ben.rol === 'sevkiyat' ? '' : `<td class="sayi">${a.kantar_kg != null ? kg(a.kantar_kg) + `<br><span class="rozet ${Math.abs(fark) > tol ? 'kirmizi' : 'yesil'}">%${sayi(fark, 1)}</span>` : '<span class="soluk">—</span>'}</td>`}
        <td class="kucuk">${b.foto ? '📷 ' + b.foto : ''} ${S.ben.rol === 'sevkiyat' ? '' : `${b.kantar ? '⚖️' : '<span class="soluk">kantar yok</span>'} ${b.irsaliye ? '📄' : '<span class="soluk">irsaliye yok</span>'}`}</td>
        <td class="kucuk">${tarihSaat(a.durum === 'kapali' ? a.kapanis : a.created_at)}</td></tr>`;
    }).join('')}</tbody></table></div>`;
}

// Muhasebe: projenin sevkiyatları; belgesi eksik olanlar üstte (11 Aralık: "önce projeleri görsün sonra içinden devam etsin")
async function muhasebeProje(id) {
  let m = cerceve('Sevkiyatlar', '');
  const [projeler, araclar, planV] = await sayfaVeri(() => Promise.all([rpc('ps_projeler_liste'), rpc('ps_araclar_liste'), rpc('ps_plan_liste', { p_proje: id }).catch(() => ({ sevk_turu: null, araclar: [], hata: true }))]));
  const p = projeler.find(x => x.id === id);
  if (!p) { m.innerHTML = '<div class="uyari kirmizi">Proje bulunamadı.</div><button class="btn ikincil" onclick="location.hash=\'#\'">◀ Projeler</button>'; return; }
  m = cerceve(`${p.no} · Sevkiyatlar`, p.ad || '');
  const tol = Number(S.ayar.kantar_tolerans) || 3;
  const l = araclar.filter(a => a.proje_id === id);
  const kapali = l.filter(a => a.durum === 'kapali'), eksik = kapali.filter(belgeEksik), yuk = l.filter(a => a.durum === 'yukleniyor');
  const kimlik = a => (a.tasima === 'konteyner' && a.konteyner_no ? esc(a.konteyner_no) + ' · ' : '') + esc(a.plaka || '');
  const eksKart = a => { const b = a.belge || {}, eks = [a.kantar_kg == null ? 'kantar kg' : '', !b.kantar ? 'kantar fişi' : '', !b.irsaliye ? 'irsaliye' : ''].filter(Boolean).join(', ');
    return `<a class="is sari" href="#arac/${a.id}"><span><b>${a.no}. ${aracAd(a)}</b> · ${kimlik(a)} · ${kg(a.kg)} · ${tarihSaat(a.kapanis)}<br>Eksik: ${eks}</span><b>Tamamla →</b></a>`; };
  const satir = a => { const f = kantarFark(a); return `<tr class="tik" data-g="#arac/${a.id}"><td class="kalin">${a.no}. ${aracAd(a)}</td><td>${kimlik(a) || '—'}</td><td class="sayi">${a.paket_sayisi} paket</td><td class="sayi">${kg(a.kg)}</td>
      <td>${a.durum !== 'kapali' ? '<span class="rozet turuncu">Yükleniyor</span>' : belgeEksik(a) ? '<span class="rozet turuncu">Belge eksik</span>' : f != null && Math.abs(f) > tol ? `<span class="rozet kirmizi">Kantar %${sayi(f, 1)}</span>` : '<span class="rozet yesil">Tamam</span>'}</td>
      <td class="kucuk soluk">${tarihSaat(a.durum === 'kapali' ? a.kapanis : a.created_at)}</td></tr>`; };
  const pk = planKarti(id, planV.sevk_turu, planV.araclar || [], p.durum === 'aktif', () => muhasebeProje(id));
  m.innerHTML = `<div class="satir ara"><div><h1 style="margin:0">${esc(p.no)}</h1><div class="soluk">${esc(p.ad || '')}${p.musteri ? ' · ' + esc(p.musteri) : ''}</div></div><button class="btn ikincil" onclick="location.hash='#'">◀ Projeler</button></div>
    ${pk.html}
    ${eksik.length ? `<h2>Belgesi eksik sevkiyatlar</h2><div class="isler">${eksik.map(eksKart).join('')}</div>` : kapali.length ? '<div class="isler"><div class="is yesil bos"><span>Bu projenin bütün sevkiyatlarında kantar ve irsaliye tamam.</span></div></div>' : ''}
    <div class="kart"><div class="bolum-bas"><h2>Sevkiyatlar</h2></div>${l.length ? `<div class="tablo-sade-kap"><table class="tablo sade"><tbody>${l.map(satir).join('')}</tbody></table></div>`
      : '<p class="soluk">Bu projede henüz sevkiyat yok. Araç yüklenip kapanınca burada görünür.</p>'}${yuk.length ? `<p class="soluk kucuk">${yuk.length} araç şu an yükleniyor; kapanınca belgeleri girilebilir.</p>` : ''}</div>`;
  pk.bagla(m);
  $$('[data-g]', m).forEach(e => e.onclick = () => location.hash = e.dataset.g);
}

async function araclarSayfa(ilkSuz) {
  const m = cerceve('Araçlar ve sevkiyatlar', 'Tüm projeler');
  const l = await sayfaVeri(() => rpc('ps_araclar_liste'));
  m.innerHTML = `<div class="satir ara"><h1>Araçlar</h1><select id="suz" style="max-width:240px"><option value="">Hepsi (${l.length})</option>${S.ben.rol === 'sevkiyat' ? '' : '<option value="eksik">Kantar veya irsaliyesi eksik</option>'}<option value="yukleniyor">Yükleniyor</option><option value="kapali">Sevk edildi</option></select></div><div id="tbl"></div>`;
  const ciz = () => {
    const s = $('#suz').value;
    $('#tbl').innerHTML = aracTablosu(l.filter(a => !s || (s === 'eksik' && a.durum === 'kapali' && (!(a.belge || {}).kantar || !(a.belge || {}).irsaliye || a.kantar_kg == null)) || a.durum === s), true);
    $$('[data-arac]').forEach(e => e.onclick = () => location.hash = '#arac/' + e.dataset.arac);
  };
  $('#suz').onchange = ciz;
  if (ilkSuz === 'eksik') $('#suz').value = 'eksik';
  else if (S.ben.rol === 'muhasebe' && l.some(a => a.durum === 'kapali' && (!(a.belge || {}).kantar || !(a.belge || {}).irsaliye))) $('#suz').value = 'eksik';
  ciz();
}

// ================= okutma alanı (el okuyucu + kamera + elle) =================
// Okutma sonucuna göre tablet kısa ve net bir söz söyler (gürültüde ekrana bakmadan anlaşılsın)
function sozBul(tur, metin) {
  const m = String(metin || '').toLocaleLowerCase('tr');
  if (tur === 'ok') return /araca eklendi/.test(m) ? 'Yüklendi' : 'Tamam';
  if (/tanınmadı|okunamadı/.test(m)) return 'Okunamadı';   // yabancı karekodun metni başka kelimelere takılmasın
  if (/karekodu değil/.test(m)) return /paket kart/.test(m) ? 'Paket kartı değil' : 'Etiket değil';
  if (/sıraya alındı/.test(m)) return 'Sıraya alındı';
  if (/çıkarıldı/.test(m)) return 'Çıkarıldı';
  if (/zaten bu (pakette|araçta)/.test(m)) return 'Zaten var';
  if (/başka bir pakete|başka bir pakette|paketinde/.test(m)) return 'Başka pakette';
  if (/başka araca|\d+\. araçta/.test(m)) return 'Başka araçta';
  if (/proje/.test(m) && /(ait|etiket|paket)/.test(m) && /(projesine|projesinin)/.test(m)) return 'Başka proje';
  if (/paket kartı karekodu/.test(m)) return 'Bu paket kartı';
  if (/poz etiketi/.test(m) && /paket kart/.test(m)) return 'Bu poz etiketi';
  if (/kapanmamış|bitmemiş/.test(m)) return 'Paket bitmemiş';
  if (/hepsi paketlenmiş|en fazla/.test(m)) return 'Fazla parça';
  if (/listesinde yok|projede yok|parçası yok|liste değişmiş/.test(m)) return 'Listede yok';
  if (/internet|bağlan|ulaşılamadı/.test(m)) return 'İnternet yok';
  return tur === 'hata' ? 'Hata' : 'Dikkat';
}
function okutmaAlani(kap, secenek) {
  kap.innerHTML = `<div class="okut-ust"><input type="text" class="okut-giris" id="okutGiris" placeholder="${esc(secenek.yerTutucu)}" autocomplete="off" autocapitalize="characters" spellcheck="false">
    <button class="btn buyuk turuncu" id="kameraBtn" title="Kamerayla okut">📷 Kamera</button></div>
    <div class="sonuc bos" id="sonuc">${esc(secenek.bosMetin)}</div>`;
  const g = $('#okutGiris', kap), sonuc = $('#sonuc', kap);
  let mesgul = false;
  const isle = async (kod, ek) => {
    kod = String(kod || '').trim();
    if (!kod) return;
    if (mesgul) { if (ek) toast('Önceki okutma bitiyor, bir saniye sonra tekrar seçin.', 'uyar'); return; }
    mesgul = true;
    try { await secenek.okut(kod, ek); } finally { mesgul = false; }
  };
  g.onkeydown = e => {
    if (e.key !== 'Enter') return;
    e.preventDefault(); const k = g.value.trim(); g.value = ''; if (!k) return;
    const d = secenek.donustur ? secenek.donustur(k) : k;
    if (d && typeof d === 'object') { api.goster('hata', d.hata); return; }
    isle(d);
  };
  $('#kameraBtn', kap).onclick = () => Okuyucu.ac(secenek.kameraBaslik, kod => isle(kod));
  window.__okutGiris = g;
  if (matchMedia('(pointer:fine)').matches) setTimeout(() => g.focus(), 100);
  const api = {
    isle,
    goster(tur, baslik, alt) {
      sonuc.className = 'sonuc ' + tur;
      sonuc.innerHTML = `<div>${esc(baslik)}${alt ? `<small>${esc(alt)}</small>` : ''}</div>`;
      const soz = sozBul(tur, baslik + ' ' + (alt || ''));
      if (tur === 'ok') { Ses.ok(soz); Okuyucu.flas('#1a8a4a'); } else if (tur === 'hata') { Ses.hata(soz); Okuyucu.flas('#c62828'); } else { Ses.uyar(soz); Okuyucu.flas('#e08a00'); }
      if (Okuyucu.acik()) Okuyucu.bilgi(baslik);
    }
  };
  return api;
}
document.addEventListener('click', () => setTimeout(() => {
  const g = window.__okutGiris;
  if (!g || !document.body.contains(g) || Okuyucu.acik() || $('.perde')) return;
  const a = document.activeElement && document.activeElement.tagName;
  if (a === 'INPUT' || a === 'TEXTAREA' || a === 'SELECT') return;
  if (matchMedia('(pointer:fine)').matches) g.focus({ preventScroll: true });
}, 0));
// Kısa Poz Etiketi karekodu (U:2026-092:CP/49:3) → sunucunun beklediği UCEL|2026-092|CP/49|3
function kisaKodCoz(s) {
  const m = String(s).trim().match(/^(?:U|UCEL)[:Ş](.+)$/i);
  return m ? 'UCEL|' + m[1].replace(/[:Ş]/g, '|') : null;
}
// Elle giriş yardımcısı: "CP/49 3" → kod
function elleKodPoz(projeNo, girdi, pozlar) {
  const s = String(girdi).trim();
  const kisa = kisaKodCoz(s); if (kisa) return kisa;
  if (/^UCEL(PK)?\|/i.test(s)) return s;
  const m = s.match(/^(.+?)[\s#]+(\d+)$/);
  if (m) return `UCEL|${projeNo}|${m[1].trim().toUpperCase()}|${m[2]}`;
  const poz = s.toLocaleUpperCase('tr').replace(/İ/g, 'I');
  const o = (pozlar || []).find(x => x.poz === poz || x.poz === s.toUpperCase());
  if (o && o.toplu) return `UCEL|${projeNo}|${o.poz}|T`;
  if (o) return { hata: `${o.poz} tekil poz: parça numarasını da yazın (ör. ${o.poz} 3)` };
  return { hata: `${s.toUpperCase()} pozu bu projede yok. Etiketi okutun ya da "poz parça-no" yazın.` };
}
function elleKodPaket(projeNo, girdi) {
  const s = String(girdi).trim();
  const kisa = kisaKodCoz(s); if (kisa) return kisa;
  if (/^UCEL(PK)?\|/i.test(s)) return s;
  // "CP/49 4" gibi yazılan poz numarası paket no sanılmasın: sunucu "Bu bir Poz Etiketi" der
  if (s.includes('/')) return `UCEL|${projeNo}|${s.replace(/\s+/g, '|')}`;
  const m = s.match(/(\d+)\s*$/);
  return m ? `UCELPK|${projeNo}|${parseInt(m[1], 10)}` : s;
}

// Bağlantı yokken okutulan kodu sunucuya sormadan, sayfa açılırken alınan listeyle denetler
function pozKodDenetle(kod, projeNo, pozlar) {
  const k = kisaKodCoz(kod) || String(kod).trim();
  const p = k.split('|');
  if (!/^UCEL$/i.test(p[0]) || p.length < 4) return { hata: 'Bu bir Poz Etiketi karekodu değil.' };
  if (p[1] !== projeNo) return { hata: `Bu etiket ${p[1]} projesinin; bu paket ${projeNo}.` };
  const poz = p[2].toLocaleUpperCase('tr').replace(/İ/g, 'I');
  const o = (pozlar || []).find(x => x.poz === p[2] || x.poz === poz);
  if (!o) return { hata: `${p[2]} pozu bu projede yok.` };
  if (o.toplu) return { kod: `UCEL|${projeNo}|${o.poz}|T`, o, toplu: true };
  const sira = parseInt(p[3], 10);
  if (!(sira >= 1 && sira <= o.adet)) return { hata: `${o.poz} pozunun ${p[3]}. parçası yok (toplam ${o.adet}).` };
  return { kod: `UCEL|${projeNo}|${o.poz}|${sira}`, o };
}
function paketKodDenetle(kod, projeNo, paketler) {
  const k = String(kod).trim(), p = k.split('|');
  if (/^UCEL$/i.test(p[0]) || kisaKodCoz(k)) return { hata: 'Bu bir Poz Etiketi. Paketin üstündeki Paket Kartını okutun.' };
  if (!/^UCELPK$/i.test(p[0]) || p.length < 3) return { hata: 'Bu bir Paket Kartı karekodu değil.' };
  if (p[1] !== projeNo) return { hata: `Bu paket ${p[1]} projesinin; araç ${projeNo}.` };
  const no = parseInt(p[2], 10), pk = (paketler || []).find(x => x.no === no);
  if (!(no > 0)) return { hata: 'Paket numarası okunamadı.' };
  if (pk && pk.durum !== 'kapali') return { hata: `${pNo(no)} kapanmamış.` };
  // Sayfa açıldıktan sonra kapanan paket listede olmayabilir: sunucu denetler
  return { kod: `UCELPK|${projeNo}|${no}`, no, pk: pk || null };
}
const sirayaUyari = 'İnternet yok, sıraya alındı';

// ================= PAKETLEME =================
async function paketlemeSayfa(projeId, paketId) {
  if (S.ben.rol === 'muhasebe') return projeSayfa(projeId, 'paketler');
  const v = await sayfaVeri(() => rpcSakli('ps_proje_veri', { p_id: projeId }));
  const p = v.proje;
  if (!paketId) {
    const m = cerceve('Paketleme · ' + p.no, p.ad || '', null);
    const acik = v.paketler.filter(x => x.durum === 'acik');
    const son = v.paketler.filter(x => x.durum === 'kapali').sort((a, b) => b.no - a.no).slice(0, 5);
    m.innerHTML = `<div class="satir ara"><div><div class="dev">${esc(p.no)}</div><div class="soluk">${esc(p.ad || '')}</div></div>
        <button class="btn ikincil" onclick="location.hash='${S.ben.rol === 'sevkiyat' ? '#' : '#proje/' + projeId}'">◀ ${S.ben.rol === 'sevkiyat' ? 'Ana sayfa' : 'Proje'}</button></div>
      ${p.durum !== 'aktif' ? '<div class="uyari kirmizi">Proje kapalı.</div>' : `<button class="dev-dug pk tam" id="yeni" style="width:100%;margin:16px 0">📦 YENİ PAKET BAŞLAT</button>`}
      ${acik.length ? `<h2>Yarım kalan paketler</h2>${acik.map(x => `<div class="pkart" data-a="${x.id}"><div class="no" style="font-size:16px">Açık</div><div class="grow"><b>${x.adet} parça · ${kg(x.kg)}</b><div class="soluk kucuk">${esc(x.olusturan || '')} · ${tarihSaat(x.created_at)}</div></div><span class="btn">Devam et ▶</span></div>`).join('')}` : ''}
      ${son.length ? `<div class="satir ara"><h2>Son kapanan paketler</h2><a href="#proje/${projeId}/paketler">Tüm paketler →</a></div>${son.map(x => `<div class="pkart" data-k="${x.id}"><div class="no">${pNo(x.no)}</div><div class="grow"><b>${x.adet} parça · ${kg(x.kg)}</b><div class="soluk kucuk">${tarihSaat(x.kapanis)}</div></div><span class="btn kucuk ikincil">Paket Kartı</span></div>`).join('')}` : ''}`;
    const y = $('#yeni'); if (y) y.onclick = () => { if (y.disabled) return; y.disabled = true; is(async () => { const pid = await rpc('ps_paket_ac', { p_proje: projeId }); location.hash = '#paketle/' + projeId + '/' + pid; }).catch(() => {}).finally(() => { y.disabled = false; }); };
    $$('[data-a]', m).forEach(e => e.onclick = () => location.hash = '#paketle/' + projeId + '/' + e.dataset.a);
    $$('[data-k]', m).forEach(e => e.onclick = () => location.hash = '#paket/' + e.dataset.k);
    return;
  }
  let pv = await sayfaVeri(() => rpcSakli('ps_paket_veri', { p_id: paketId }));
  if (pv.paket.durum !== 'acik') { location.hash = '#paket/' + paketId; return; }
  const m = cerceve('Paketleme · ' + p.no, 'Açık paket', null);
  m.innerHTML = `<div class="satir ara"><div><div class="dev">${esc(p.no)}</div><div class="soluk">${pv.paket.no ? 'Yeniden açılan ' + pNo(pv.paket.no) : 'Yeni paket'} · ${esc(p.ad || '')}</div></div>
      <div style="text-align:right"><div class="dev" id="sayac">0</div><div class="soluk" id="sayacKg">parça</div></div></div>
    <div id="okut" style="margin-top:12px"></div>
    <button class="elle-btn" id="elle">✋ Etiket okunmuyor? Parçayı listeden seç</button>
    <h3>Paketteki parçalar</h3><div id="liste"></div>
    <div class="kart" id="fotoKart"><h3 style="margin:0 0 6px">Paket fotoğrafı</h3>
      <p class="soluk kucuk" style="margin:0 0 8px">Paket bağlanınca, paketin tamamı görünecek şekilde aşağıdaki <b>📷 Fotoğraf</b> düğmesiyle çekin. Fotoğrafsız paket kapanmaz.</p><div class="foto-izgara" id="pfotolar"></div></div>
    <div class="alt-cubuk"><button class="btn ikincil" id="geri">◀ Geri</button>${S.ben.rol === 'yonetici' ? '<button class="btn duz kucuk" id="tumSil">Paketi sil</button>' : ''}<label class="btn buyuk foto-alt" id="fotoDug"><span>📷 Fotoğraf</span><input type="file" accept="image/*" capture="environment" multiple id="pfoto" hidden></label><button class="btn yesil buyuk" id="bitir">✓ Paket bitti</button></div>`;
  const ciz = () => {
    const adet = pv.icerik.reduce((a, x) => a + x.adet, 0), top = pv.icerik.reduce((a, x) => a + x.adet * x.birim_kg, 0);
    const sira = Kuyruk.liste(x => x.tur === 'okut' && x.paket === paketId);
    const bekl = sira.filter(x => !x.sorun), sirada = bekl.reduce((a, x) => a + (x.adet || 1), 0);
    const siraKg = bekl.reduce((a, x) => { const o = v.pozlar.find(z => z.poz === String(x.kod).split('|')[2]); return a + (o ? (x.adet || 1) * o.birim_kg : 0); }, 0);
    $('#sayac').textContent = adet + sirada; $('#sayacKg').textContent = 'parça · ' + kg(top + siraKg) + (sirada ? ` · ${sirada} sırada` : '');
    $('#liste').innerHTML = (pv.icerik.length || sira.length) ? `<div class="tablo-kap" style="max-height:none"><table class="tablo"><thead><tr><th>Poz</th><th>Parça</th><th>Mal cinsi / profil</th><th class="sayi">kg</th><th></th></tr></thead><tbody>
      ${sira.slice().reverse().map(x => `<tr class="${x.sorun ? 'sorunlu' : 'sirada'}"><td class="kalin">${esc(kodEtiket(x.kod, x.adet))}</td><td colspan="3" class="kucuk">${x.sorun ? '⚠ Gönderilemedi: ' + esc(x.sorun) : '⏳ Sırada, bağlantı gelince gönderilecek'}</td>
        <td style="text-align:right;white-space:nowrap">${x.sorun ? `<button class="btn kucuk ikincil" data-kt="${x.id}">Tekrar dene</button> ` : ''}<button class="btn kucuk kirmizi" data-ks="${x.id}">Kaldır</button></td></tr>`).join('')}
      ${pv.icerik.map(x => `<tr><td class="kalin">${esc(x.poz)}</td><td>${x.sira ? x.sira + '/' + x.toplam : `<span class="rozet turuncu">${x.adet} adet</span>`}</td><td class="kucuk">${esc(x.ad || '')} ${esc(x.profil || '')}</td>
        <td class="sayi">${sayi(x.adet * x.birim_kg, 1)}</td><td style="text-align:right"><button class="btn kucuk kirmizi" data-sil="${x.id}">Çıkar</button></td></tr>`).join('')}</tbody></table></div>` : '<p class="soluk">Henüz parça okutulmadı.</p>';
    const fd = $('#fotoDug'); if (fd) { const n = (pv.fotolar || []).length; fd.classList.toggle('tamam', n > 0); $('span', fd).textContent = n ? `✓ Fotoğraf (${n})` : '📷 Fotoğraf'; }
    $$('[data-ks]').forEach(b => b.onclick = () => { Kuyruk.kaldir(b.dataset.ks); ciz(); });
    $$('[data-kt]').forEach(b => b.onclick = async () => { b.disabled = true; await Kuyruk.tekrar(b.dataset.kt); ciz(); });
    paketFotoCiz($('#pfotolar'), pv, () => yenile());
    $$('[data-sil]').forEach(b => b.onclick = () => is(async () => {
      const x = pv.icerik.find(i => i.id === b.dataset.sil);
      await rpc('ps_icerik_sil', { p_id: b.dataset.sil });
      pv.icerik = pv.icerik.filter(i => i.id !== b.dataset.sil); ciz();
      alan.goster('uyar', `${x.poz}${x.sira ? ' (' + x.sira + '/' + x.toplam + ')' : ' · ' + x.adet + ' adet'} paketten çıkarıldı`);
    }));
  };
  const yenile = async () => { pv = await rpc('ps_paket_veri', { p_id: paketId }); ciz(); };
  const alan = okutmaAlani($('#okut'), {
    yerTutucu: 'Poz Etiketini okutun veya yazın', bosMetin: 'Okutmaya hazır', kameraBaslik: 'Poz Etiketini çerçeveye tutun',
    donustur: k => elleKodPoz(p.no, k, v.pozlar),
    okut: async (kod, elle) => {
      if (S.onizleme) { alan.goster('uyar', 'Önizlemede okutma yapılmaz'); return; }
      const fn = elle ? 'ps_okut_elle' : 'ps_okut_tek', elleAdet = (elle && elle.adet) || null;
      const sirayaAl = async kimlik => {
        const d = pozKodDenetle(kod, p.no, v.pozlar);
        if (d.hata) { alan.goster('hata', d.hata); return; }
        if (Kuyruk.liste(x => x.tur === 'okut' && x.paket === paketId && x.kod === d.kod && !d.toplu).length || pv.icerik.some(x => !d.toplu && x.poz === d.o.poz && `UCEL|${p.no}|${x.poz}|${x.sira}` === d.kod)) { alan.goster('uyar', `${kodEtiket(d.kod)} zaten bu pakette`); return; }
        let adet = elleAdet;
        if (d.toplu && !adet) {
          Ses.uyar('Adet yazın');
          adet = await pencere(`${d.o.poz} · toplu poz`, `<div class="uyari sari">İnternet yok; adet sunucuya gidince denetlenecek.</div><p>${esc(d.o.ad || '')} ${esc(d.o.profil || '')}<br>Listede <b>${d.o.adet}</b> adet, sayfa açıldığında paketlenmemiş <b>${Math.max(0, d.o.adet - (d.o.paketli || 0) - (d.o.acikta || 0))}</b> adet.</p>
            <label class="alan"><span>Bu pakete kaç adet giriyor?</span><input type="number" inputmode="numeric" min="1" max="${Math.max(1, d.o.adet - (d.o.paketli || 0) - (d.o.acikta || 0))}" id="tAdet" style="font-size:22px"></label>`,
            [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Sıraya al', tur: 'yesil', deger: pp => parseInt($('#tAdet', pp).value, 10) }],
            (pp, bitir) => { const g = $('#tAdet', pp); g.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); if (parseInt(g.value, 10) > 0) bitir(parseInt(g.value, 10)); } }; g.focus(); });
          if (!(adet > 0)) { alan.goster('uyar', 'Toplu poz eklenmedi'); return; }
        }
        if (!Kuyruk.ekle({ ...(kimlik ? { id: kimlik } : {}), tur: 'okut', paket: paketId, kod: d.kod, adet, elle: !!elle, yer: `${p.no} · paketleme` })) { alan.goster('hata', 'Tabletin hafızasına yazılamadı. Okutma kaydedilmedi; tekrar deneyin.'); return; }
        alan.goster('uyar', sirayaUyari, `${kodEtiket(d.kod, adet)} · bağlantı gelince gönderilecek`);
        ciz();
      };
      // Sırada bekleyen varsa sıra bozulmasın; bağlantı yoksa doğrudan sıraya
      if (!navigator.onLine || Kuyruk.liste(x => x.tur === 'okut' && x.paket === paketId && !x.sorun).length) { await Kuyruk.gonder(); if (!navigator.onLine || Kuyruk.liste(x => x.tur === 'okut' && x.paket === paketId && !x.sorun).length) return sirayaAl(); }
      let r; const kimlik0 = yeniKimlik();
      try { r = await rpc(fn, { p_istek: kimlik0, p_paket: paketId, p_kod: kod, p_adet: elleAdet }); }
      catch (e) { if (e.ag) return sirayaAl(kimlik0); alan.goster('hata', e.message); if (e.oturum || e.cihaz) baslat(); return; }
      if (r.durum === 'adet_gerekli') {
        Ses.uyar('Adet yazın');
        const adet = await pencere(`${r.poz} · toplu poz`, `<p>${esc(r.ad || '')} ${esc(r.profil || '')}<br>Listede <b>${r.toplam}</b> adet, paketlenmemiş <b>${r.kalan}</b> adet.</p>
          <label class="alan"><span>Bu pakete kaç adet giriyor?</span><input type="number" inputmode="numeric" min="1" max="${r.kalan}" id="tAdet" style="font-size:22px" placeholder="adet yazın"></label>`,
          [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Ekle', tur: 'yesil', deger: pp => parseInt($('#tAdet', pp).value, 10) }],
          (pp, bitir) => { const g = $('#tAdet', pp); g.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); if (!(parseInt(g.value, 10) > 0)) return; bitir(parseInt(g.value, 10)); } }; g.focus(); });
        if (!adet) { alan.goster('uyar', 'Toplu poz eklenmedi'); return; }
        const kimlik = yeniKimlik();
        try { r = await rpc(fn, { p_istek: kimlik, p_paket: paketId, p_kod: kod, p_adet: adet }); }
        catch (e) {
          if (e.ag) { if (!Kuyruk.ekle({ id: kimlik, tur: 'okut', paket: paketId, kod: `UCEL|${p.no}|${r.poz}|T`, adet, elle: !!elle, yer: `${p.no} · paketleme` })) { alan.goster('hata', 'Tabletin hafızasına yazılamadı; tekrar deneyin.'); return; } alan.goster('uyar', sirayaUyari, `${r.poz} · ${adet} adet`); ciz(); return; }
          alan.goster('hata', e.message); return;
        }
      }
      if (r.durum === 'ok') { alan.goster('ok', r.mesaj, `${r.ad || ''} ${r.profil || ''} · kalan ${r.kalan}`); await yenile(); }
      else if (r.durum === 'tekrar') alan.goster(/zaten bu (pakette|araçta)/i.test(r.mesaj) ? 'uyar' : 'hata', r.mesaj);
      else alan.goster('hata', r.mesaj);
    }
  });
  ciz();
  Kuyruk.dinle(() => { if (navigator.onLine) yenile().catch(() => ciz()); else ciz(); });
  $('#pfoto').onchange = async e => { await paketFotoYukle(paketId, [...e.target.files]); e.target.value = ''; yenile().catch(() => {}); };
  $('#elle').onclick = async () => {
    // Paketlenmiş tekil parçalar: sunucudan (internet varsa) + bu paket + sıradakiler
    // Güncel durum: internet varsa poz listesi ve paketlenmiş parçalar sunucudan; yoksa son kaydedilen
    const dolu = new Set(), siraT = {};
    try { if (navigator.onLine) v.pozlar = (await rpc('ps_proje_veri', { p_id: projeId })).pozlar; } catch (e) {}
    try { (await rpcSakli('ps_proje_parcalar', { p_id: projeId })).forEach(([pid, sr]) => dolu.add(pid + ':' + sr)); } catch (e) {}
    pv.icerik.forEach(x => { if (x.sira) dolu.add(x.poz_id + ':' + x.sira); });
    Kuyruk.liste(x => x.tur === 'okut' && !x.sorun).forEach(x => {
      const k = String(x.kod).split('|'); if (k[1] !== p.no) return;
      const o = v.pozlar.find(z => z.poz === k[2]); if (!o) return;
      if (k[3] === 'T') siraT[o.id] = (siraT[o.id] || 0) + (x.adet || 0); else dolu.add(o.id + ':' + k[3]);
    });
    const bosSira = o => { const l = []; for (let i = 1; i <= o.adet; i++) if (!dolu.has(o.id + ':' + i)) l.push(i); return l; };
    const kalan = o => o.toplu ? Math.max(0, o.adet - (o.paketli || 0) - (o.acikta || 0) - (siraT[o.id] || 0)) : bosSira(o).length;
    const o = await pencere('Etiket okunmuyor', `<p style="font-size:18px">Parçanın <b>poz numarasını</b> yazın ya da listeden seçin.</p>
      <input type="text" id="eAra" placeholder="Poz yazın (ör. KR/10)" autocomplete="off" autocapitalize="characters" style="font-size:22px">
      <div class="secim-liste" id="eListe"></div>`, [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }], (pp, bitir) => {
      const g = $('#eAra', pp), l = $('#eListe', pp);
      const ciz2 = () => {
        const q = g.value.trim().toLocaleUpperCase('tr').replace(/İ/g, 'I').replace(/\s+/g, '');
        const bul = v.pozlar.filter(x => !q || x.poz.toUpperCase().replace(/\s+/g, '').includes(q)).map(x => ({ x, k: kalan(x) })).filter(y => y.k > 0).slice(0, 40);
        l.innerHTML = bul.length ? bul.map(y => `<button data-i="${y.x.id}"><b>${esc(y.x.poz)}</b><span>${esc(y.x.ad || '')} ${esc(y.x.profil || '')} · ${y.k} ${y.x.toplu ? 'adet' : 'parça'} kaldı</span></button>`).join('')
          : '<p class="soluk" style="font-size:18px">Bu numarada paketlenmemiş parça yok.</p>';
        $$('[data-i]', l).forEach(b => b.onclick = () => bitir(v.pozlar.find(x => x.id === b.dataset.i)));
      };
      g.oninput = ciz2; ciz2(); setTimeout(() => g.focus(), 50);
      g.onkeydown = e => { if (e.key !== 'Enter') return; e.preventDefault(); const t = $$('[data-i]', l); if (t.length === 1) t[0].click(); };
    });
    if (!o) return;
    if (o.toplu) {
      const k = kalan(o);
      const adet = await pencere(`${o.poz} · kaç adet?`, `<p style="font-size:18px">${esc(o.ad || '')} ${esc(o.profil || '')}<br>Paketlenmemiş <b>${k}</b> adet var.</p>
        <input type="number" inputmode="numeric" min="1" max="${k}" id="eAdet" style="font-size:28px" placeholder="adet">`,
        [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Pakete ekle', tur: 'yesil', deger: pp => parseInt($('#eAdet', pp).value, 10) }],
        (pp, bitir) => { const g = $('#eAdet', pp); g.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); const n = parseInt(g.value, 10); if (n > 0) bitir(n); } }; setTimeout(() => g.focus(), 50); });
      if (!(adet > 0)) return;
      return alan.isle(`UCEL|${p.no}|${o.poz}|T`, { adet });
    }
    const bos = bosSira(o);
    const sr = await pencere(`${o.poz} · hangi parça?`, `<p style="font-size:18px">Etiketteki parça numarasını seçin (ör. <b>3</b>/${o.adet}). Etiketten okunmuyorsa ilk numarayı seçin.</p>
      <div class="sira-izgara">${bos.map(i => `<button data-s="${i}">${i}</button>`).join('')}</div>`,
      [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }], (pp, bitir) => $$('[data-s]', pp).forEach(b => b.onclick = () => bitir(+b.dataset.s)));
    if (!sr) return;
    alan.isle(`UCEL|${p.no}|${o.poz}|${sr}`, { elle: true });
  };
  $('#geri').onclick = () => { location.hash = '#paketle/' + projeId; };
  const ts = $('#tumSil'); if (ts) ts.onclick = async () => {
    const n = pv.icerik.reduce((a, x) => a + x.adet, 0);
    if (await onayla('Paket silinsin mi?', `Bu paket ${n ? `ve içine okutulan <b>${n} parça</b> ` : ''}silinecek; parçalar paketlenmemiş listeye döner. İşlem kayda geçer.`, 'Sil', 'kirmizi')) is(async () => { await paketSilTam(paketId, pv.fotolar); location.hash = '#paketle/' + projeId; });
  };
  $('#bitir').onclick = async () => {
    if (Kuyruk.liste(x => x.tur === 'okut' && x.paket === paketId).length) {
      await Kuyruk.gonder();
      const kalan = Kuyruk.liste(x => x.tur === 'okut' && x.paket === paketId);
      if (kalan.some(x => x.sorun)) return toast('Gönderilemeyen okutma var. Listede kırmızı satırları kontrol edip kaldırın.', 'hata', 6000);
      if (kalan.length) return toast(`${kalan.length} okutma henüz gönderilmedi. İnternet gelince paketi kapatın.`, 'hata', 6000);
    }
    try { await is(yenile); } catch (e) { return; }
    const adet = pv.icerik.reduce((a, x) => a + x.adet, 0);
    if (!adet) {
      if (await onayla('Paket boş', 'Bu pakete hiç parça okutulmadı. Boş paket silinsin mi?', 'Sil', 'kirmizi')) is(async () => { await paketSilTam(paketId, pv.fotolar); location.hash = '#paketle/' + projeId; });
      return;
    }
    if (!pv.fotolar || !pv.fotolar.length) {
      Ses.hata('Fotoğraf çekin');
      $('#fotoKart').scrollIntoView({ behavior: 'smooth', block: 'center' }); ['#fotoKart', '#fotoDug'].forEach(q => { const k = $(q); if (k) { k.classList.add('vurgu'); setTimeout(() => k.classList.remove('vurgu'), 2500); } });
      return toast('Paketi kapatmadan önce paketin fotoğrafını çekin.', 'hata', 6000);
    }
    const grup = Cikti.gruplaIcerik(pv.icerik);
    const sonuc = await pencere('Paketi kontrol et', `<div class="uyari sari" style="font-size:17px"><b>Bu pakette ${adet} parça okuttun.</b><br>Paketteki parçaları say ve saydığın sayıyı yaz.</div>
      <div class="tablo-kap" style="max-height:220px;margin-bottom:10px"><table class="tablo"><thead><tr><th>Poz</th><th class="sayi">Adet</th></tr></thead><tbody>${grup.map(x => `<tr><td>${esc(x.poz)}</td><td class="sayi">${x.adet}</td></tr>`).join('')}</tbody></table></div>
      <label class="alan"><span>Saydığın parça adedi</span><input type="number" inputmode="numeric" id="sayim" style="font-size:24px"></label>
      <label class="alan"><span>Not (isteğe bağlı, Paket Kartına yazılır)</span><input type="text" id="not" maxlength="80"></label><div class="hata"></div>`,
      [{ metin: 'Geri dön', tur: 'ikincil', deger: null }, { metin: 'Onayla, Paket Kartını bas', tur: 'yesil', deger: pp => ({ sayim: parseInt($('#sayim', pp).value, 10), not: $('#not', pp).value }),
        dogrula: pp => { const s = parseInt($('#sayim', pp).value, 10); if (s !== adet) { $('.hata', pp).innerHTML = `<div class="uyari kirmizi">${isNaN(s) ? 'Saydığın adedi yaz.' : `Saydığın ${s}, okutulan ${adet}. Eksik ya da fazla okutulan parça var; listeyi kontrol et.`}</div>`; Ses.hata(isNaN(s) ? 'Sayıyı yazın' : 'Sayı tutmuyor'); return false; } return true; } }]);
    if (!sonuc) return;
    await is(async () => {
      const no = await rpc('ps_paket_kapat', { p_paket: paketId, p_onay: sonuc.sayim, p_aciklama: sonuc.not || null });
      Ses.ok();
      toast(`${Cikti.kapNo(p.no, no)} kapandı. Paket Kartı açılıyor…`, 'ok', 4000);
      const son = await rpc('ps_paket_veri', { p_id: paketId });
      await paketKartiBas(son);
      location.hash = '#paket/' + paketId;
    });
  };
}

// ================= PAKET DETAY =================
async function paketSayfa(id) {
  const v = await sayfaVeri(() => rpc('ps_paket_veri', { p_id: id }));
  const pk = v.paket, pr = v.proje, r = S.ben.rol;
  if (pk.durum === 'acik' && r !== 'muhasebe') { location.hash = '#paketle/' + pr.id + '/' + id; return; }
  const m = cerceve(pk.no ? Cikti.kapNo(pr.no, pk.no) : 'Açık paket', pr.ad || 'Paket', null);
  const grup = Cikti.gruplaIcerik(v.icerik);
  const adet = grup.reduce((a, x) => a + x.adet, 0), top = grup.reduce((a, x) => a + x.adet * x.birim_kg, 0);
  const sevk = r === 'sevkiyat';
  m.innerHTML = `<div class="satir ara"><button class="btn ikincil" onclick="location.hash='${sevk ? '#paketle/' + pr.id : '#proje/' + pr.id + '/paketler'}'">${sevk ? '◀ Paketleme' : '← Paketler'}</button>
      ${pk.no ? `<button class="btn turuncu" id="kart">🖨️ Paket Kartını yazdır</button>` : ''}</div>
    ${sevk && pr.durum === 'aktif' ? `<button class="dev-dug pk tam" id="yeniPaket" style="width:100%;margin:12px 0 0">📦 YENİ PAKET BAŞLAT</button>` : ''}
    <div class="kart" style="margin-top:12px"><div class="satir ara"><div><div class="dev">${pNo(pk.no)}</div><div class="kalin">${esc(pr.no)} ${esc(pr.ad || '')}</div></div>
      <div>${pk.no ? Cikti.qrSvg(Cikti.paketKod(pr.no, pk.no)).replace('<svg ', '<svg style="width:96px;height:96px" ') : ''}</div></div>
      <div class="sayilar"><div><small>Parça</small><b>${adet}</b></div><div><small>Poz çeşidi</small><b>${grup.length}</b></div><div><small>Net ağırlık</small><b>${kg(top)}</b></div>
      <div><small>Durum</small><b style="font-size:15px">${pk.arac ? `${pk.arac.no}. araç ${esc(pk.arac.plaka || '')} (${pk.arac.durum === 'kapali' ? 'sevk edildi' : 'yükleniyor'})` : pk.durum === 'kapali' ? 'Fabrikada' : 'Açık'}</b></div></div>
      <p class="soluk kucuk">Paketleyen: ${esc(pk.kapatan || pk.olusturan || '')} · ${tarihSaat(pk.kapanis || pk.created_at)}${pk.aciklama ? ' · Not: ' + esc(pk.aciklama) : ''}</p></div>
    <div class="tablo-kap"><table class="tablo"><thead><tr><th>Poz</th><th>Mal cinsi</th><th>Profil</th><th class="sayi">Adet</th><th class="sayi">Birim kg</th><th class="sayi">Net kg</th></tr></thead><tbody>
      ${grup.map(x => `<tr><td class="kalin">${esc(x.poz)}</td><td>${esc(x.ad || '')}</td><td>${esc(x.profil || '')}</td><td class="sayi">${x.adet}</td><td class="sayi">${sayi(x.birim_kg, 1)}</td><td class="sayi">${sayi(x.adet * x.birim_kg, 1)}</td></tr>`).join('')}
    </tbody></table></div>
    <div class="kart" style="margin-top:14px"><h3 style="margin-top:0">Paket fotoğrafı</h3><div class="foto-izgara" id="pfotolar"></div></div>
    ${r === 'yonetici' && pk.durum === 'kapali' ? `<div class="kart" style="margin-top:14px"><h3 style="margin-top:0">Yönetici düzeltmesi</h3>
      <p class="soluk kucuk">Paketi yeniden açarsanız parça ekleyip çıkarabilirsiniz; numarası aynı kalır. Değişiklikler kayda geçer.</p>
      ${pk.arac_id ? `<div class="uyari sari">Bu paket araçta. Düzeltmek ya da silmek için önce araçtan çıkarın. <button class="btn ikincil kucuk" id="pcik">Araçtan çıkar</button></div>` : ''}
      <div class="satir"><button class="btn ikincil" id="yac" ${pk.arac_id ? 'disabled title="Paket araçta"' : ''}>Paketi yeniden aç</button>
      <button class="btn kirmizi" id="psil" ${pk.arac_id ? 'disabled title="Paket araçta"' : ''}>Paketi sil (parçalar listeye döner)</button></div></div>` : ''}`;
  paketFotoCiz($('#pfotolar'), v, () => paketSayfa(id), r !== 'yonetici');
  const yp = $('#yeniPaket'); if (yp) yp.onclick = () => { if (yp.disabled) return; yp.disabled = true; is(async () => { const pid = await rpc('ps_paket_ac', { p_proje: pr.id }); location.hash = '#paketle/' + pr.id + '/' + pid; }).catch(() => {}).finally(() => { yp.disabled = false; }); };
  const kb = $('#kart'); if (kb) kb.onclick = () => is(() => paketKartiBas(v));
  const pc = $('#pcik'); if (pc) pc.onclick = async () => { if (await onayla('Paket araçtan çıkarılsın mı?', `${Cikti.kapNo(pr.no, pk.no)} araçtan çıkarılacak, fabrikada bekleyen paketlere döner. Aracın çeki listesi ve ağırlığı değişir; kayda geçer.`, 'Çıkar')) is(async () => { await rpc('ps_arac_paket_cikar', { p_arac: pk.arac_id, p_paket: id }); paketSayfa(id); }); };
  const y = $('#yac'); if (y) y.onclick = async () => { if (await onayla('Paket yeniden açılsın mı?', `${Cikti.kapNo(pr.no, pk.no)} yeniden açılacak. Düzeltmeden sonra tekrar kapatıp Paket Kartını yeniden basın.`)) is(async () => { await rpc('ps_paket_yeniden_ac', { p_paket: id }); location.hash = '#paketle/' + pr.id + '/' + id; }); };
  const s = $('#psil'); if (s) s.onclick = async () => { if (await onayla('Paket silinsin mi?', `${Cikti.kapNo(pr.no, pk.no)} silinecek, içindeki ${adet} parça paketlenmemiş listeye döner. Paketin üzerindeki kart geçersiz olur.`, 'Sil', 'kirmizi')) is(async () => { await paketSilTam(id, v.fotolar); location.hash = '#proje/' + pr.id + '/paketler'; }); };
}

// ================= YÜKLEME =================
// Araç formu: TIR ya da konteyner (10 Aralık). Tür projeden gelir, formda değiştirilebilir; alanlar türe göre görünür.
const KONTEYNER_TIPI = [['20DC', "20' standart (DC)"], ['40DC', "40' standart (DC)"], ['40HC', "40' yüksek (HC)"], ['20OT', "20' üstü açık (OT)"], ['40OT', "40' üstü açık (OT)"], ['20FR', "20' flat rack (FR)"], ['40FR', "40' flat rack (FR)"]];
const tasimaAd = t => t === 'konteyner' ? 'konteyner' : 'TIR';
const aracAd = a => (a && a.tasima === 'konteyner') ? 'konteyner' : 'araç';
const konteynerTipAd = t => (KONTEYNER_TIPI.find(x => x[0] === t) || [null, t || ''])[1];
// ISO 6346 konteyner numarası: 4 harf + 6 rakam + kontrol hanesi
function konteynerNoDenetle(no) {
  const k = String(no || '').toUpperCase().replace(/\s/g, '');
  if (!k) return null;
  if (!/^[A-Z]{4}\d{7}$/.test(k)) return 'Konteyner no 4 harf + 7 rakam olmalı (ör. MSKU 123456 5).';
  if (!/^[A-Z]{3}[UJZ]/.test(k)) return 'Konteyner no\'nun 4. harfi U, J ya da Z olmalı (ör. MSKU).';
  const deger = c => { if (/\d/.test(c)) return +c; let v = 10; for (let x = 65; x < c.charCodeAt(0); x++) { v++; if (v % 11 === 0) v++; } return v; };
  let t = 0; for (let i = 0; i < 10; i++) t += deger(k[i]) * Math.pow(2, i);
  return (t % 11) % 10 === +k[10] ? null : 'Konteyner no kontrol hanesi tutmuyor; numarayı tekrar okuyun.';
}
function aracFormu(a, tur) {
  a = a || {}; tur = a.tasima || tur || 'tir';
  return `<input type="hidden" name="tasima" value="${tur === 'konteyner' ? 'konteyner' : 'tir'}">
    <div class="tasima-sec"><button type="button" data-tas="tir">🚛 TIR</button><button type="button" data-tas="konteyner">🚢 Konteyner</button></div>
    <div class="iki tas-konteyner"><label class="alan"><span>Konteyner no *</span><input type="text" name="konteyner_no" value="${esc(a.konteyner_no || '')}" autocapitalize="characters" placeholder="MSKU 123456 5"><small class="kn-uyari"></small></label>
      <label class="alan"><span>Konteyner tipi</span><select name="konteyner_tipi"><option value="">Seçin</option>${KONTEYNER_TIPI.map(([k, ad]) => `<option value="${k}" ${a.konteyner_tipi === k ? 'selected' : ''}>${ad}</option>`).join('')}</select></label></div>
    <div class="iki"><label class="alan"><span>Çekici plakası *</span><input type="text" name="plaka" value="${esc(a.plaka || '')}" autocapitalize="characters" placeholder="42 ABC 123"></label>
    <label class="alan"><span class="tas-tir">Dorse plakası</span><span class="tas-konteyner">Dorse / şasi plakası</span><input type="text" name="dorse_plaka" value="${esc(a.dorse_plaka || '')}" autocapitalize="characters"></label>
    <label class="alan"><span>Şoför adı</span><input type="text" name="sofor_ad" value="${esc(a.sofor_ad || '')}"></label>
    <label class="alan"><span>Şoför telefonu</span><input type="tel" name="sofor_tel" value="${esc(a.sofor_tel || '')}" inputmode="tel"></label>
    <label class="alan"><span>Taşıma kapasitesi (kg)</span><input type="number" name="kapasite_kg" value="${a.kapasite_kg ?? ''}" inputmode="numeric" placeholder="ör. 24000"></label>
    <label class="alan"><span>Mühür no</span><input type="text" name="muhur_no" value="${esc(a.muhur_no || '')}"></label></div>`;
}
function aracFormuKur(pp) {
  const gizli = $('[name=tasima]', pp);
  const goster = () => {
    const kon = gizli.value === 'konteyner';
    $$('[data-tas]', pp).forEach(b => b.classList.toggle('secili', b.dataset.tas === gizli.value));
    $$('.tas-konteyner', pp).forEach(e => { e.style.display = kon ? '' : 'none'; });
    $$('.tas-tir', pp).forEach(e => { e.style.display = kon ? 'none' : ''; });
    const kap = $('[name=kapasite_kg]', pp); if (kap) kap.placeholder = kon ? "ör. 20' ≈ 28000, 40' ≈ 26500" : 'ör. 24000';
  };
  $$('[data-tas]', pp).forEach(b => b.onclick = () => { gizli.value = b.dataset.tas; goster(); const ilk = $(gizli.value === 'konteyner' ? '[name=konteyner_no]' : '[name=plaka]', pp); if (ilk) ilk.focus(); });
  pp.addEventListener('input', () => { const h = $('.hata', pp); if (h) h.innerHTML = ''; });
  const kn = $('[name=konteyner_no]', pp), ku = $('.kn-uyari', pp);
  if (kn) kn.oninput = () => { const h = konteynerNoDenetle(kn.value); ku.textContent = h || ''; ku.className = 'kn-uyari' + (h ? ' dolu' : ''); };
  if (kn && kn.value) kn.oninput();
  goster();
}
function aracFormuDogrula(pp) {
  const h = m => { $('.hata', pp).innerHTML = `<div class="uyari kirmizi">${m}</div>`; return false; };
  if ($('[name=tasima]', pp).value === 'konteyner' && !$('[name=konteyner_no]', pp).value.trim()) return h('Konteyner numarasını yazın.');
  if (!$('[name=plaka]', pp).value.trim()) return h('Çekici plakasını yazın.');
  return true;
}
// TIR seçiliyken konteyner alanları boş gider (gizli alanda eski değer kalmasın)
const aracFormuOku = pp => { const o = formOku(pp, ARAC_ALAN); if (o.tasima !== 'konteyner') { o.konteyner_no = ''; o.konteyner_tipi = ''; } return o; };
const formOku = (p, alanlar) => Object.fromEntries(alanlar.map(k => [k, ($(`[name=${k}]`, p) || {}).value ?? '']));
const ARAC_ALAN = ['tasima', 'konteyner_tipi', 'plaka', 'dorse_plaka', 'sofor_ad', 'sofor_tel', 'kapasite_kg', 'muhur_no', 'konteyner_no'];

async function yuklemeSayfa(projeId, aracId) {
  if (S.ben.rol === 'muhasebe') return aracId ? aracSayfa(aracId) : projeSayfa(projeId, 'araclar');
  const [v, planV] = await sayfaVeri(() => Promise.all([rpcSakli('ps_proje_veri', { p_id: projeId }), aracId ? null : rpcSakli('ps_plan_liste', { p_proje: projeId }).catch(() => null)]));
  const p = v.proje;
  if (!aracId) {
    const planlar = (planV && planV.araclar) || [];
    const m = cerceve('Yükleme · ' + p.no, p.ad || '', null);
    const acik = v.araclar.filter(a => a.durum === 'yukleniyor');
    const bekleyen = v.paketler.filter(x => x.durum === 'kapali' && !x.arac_id);
    m.innerHTML = `<div class="satir ara"><div><div class="dev">${esc(p.no)}</div><div class="soluk">${esc(p.ad || '')}</div></div><button class="btn ikincil" onclick="location.hash='${S.ben.rol === 'sevkiyat' ? '#' : '#proje/' + projeId}'">◀ ${S.ben.rol === 'sevkiyat' ? 'Ana sayfa' : 'Proje'}</button></div>
      <div class="uyari mavi">Fabrikada yüklenmeyi bekleyen <b>${bekleyen.length} paket</b> var, toplam <b>${kg(bekleyen.reduce((a, x) => a + x.kg, 0))}</b>.</div>
      ${p.durum !== 'aktif' ? '<div class="uyari kirmizi">Proje kapalı.</div>' : `<h2>Gelen aracı seçin</h2>
        ${planlar.length ? planlar.map(x => `<button class="dev-dug yk plan-sec" data-plan="${x.id}" style="width:100%;margin:6px 0;text-align:left;display:block">
            <span style="display:block;font-size:26px">${x.tasima === 'konteyner' ? '🚢' : '🚛'} ${esc(planKimlik(x))}</span>
            <span style="display:block;font-size:15px;font-weight:600;opacity:.9">${esc(planAlt(x)) || '&nbsp;'}</span>${x.aciklama ? `<span style="display:block;font-size:14px;font-weight:600;opacity:.85">Not: ${esc(x.aciklama)}</span>` : ''}</button>`).join('')
          : `<div class="uyari sari" style="font-size:17px">Yüklenecek araç kaydı yok. Araç gelince Ali Osman programa girer; sonra burada plakasıyla görünür.</div>`}
        ${S.ben.rol === 'yonetici' ? `<button class="btn ikincil" id="yeni" style="margin:6px 0 16px">${planlar.length ? 'Listede olmayan aracı elle gir' : (p.sevk_turu === 'konteyner' ? '🚢 Konteyneri elle gir' : '🚛 Aracı elle gir')}</button>` : '<div style="height:10px"></div>'}`}
      ${acik.length ? `<h2>Yüklenen araçlar</h2>${acik.map(a => `<div class="pkart" data-a="${a.id}"><div class="no">${a.no}.</div><div class="grow"><b>${a.tasima === 'konteyner' ? '🚢 ' + esc(a.konteyner_no || '') + ' · ' : ''}${esc(a.plaka || 'Plaka girilmedi')}</b><div class="soluk kucuk">${a.paket_sayisi} paket · ${kg(a.kg)}</div></div><span class="btn">Devam et ▶</span></div>`).join('')}` : ''}
      ${v.araclar.some(a => a.durum === 'kapali') ? `<h2>Son sevk edilen araçlar</h2>${v.araclar.filter(a => a.durum === 'kapali').sort((a, b) => b.no - a.no).slice(0, 5).map(a => `<div class="pkart" data-k="${a.id}"><div class="no">${a.no}.</div><div class="grow"><b>${a.tasima === 'konteyner' ? '🚢 ' + esc(a.konteyner_no || '') + ' · ' : ''}${esc(a.plaka || '')}</b><div class="soluk kucuk">${a.paket_sayisi} paket · ${kg(a.kg)} · ${tarihSaat(a.kapanis)}</div></div><span class="btn kucuk ikincil">Aç</span></div>`).join('')}` : ''}
      <h2>Bekleyen paketler</h2>${bekleyen.length ? `<div class="tablo-kap"><table class="tablo"><thead><tr><th>Paket</th><th class="sayi">Parça</th><th class="sayi">kg</th><th>Tarih</th></tr></thead><tbody>${bekleyen.sort((a, b) => a.no - b.no).map(x => `<tr><td class="kalin">${pNo(x.no)}</td><td class="sayi">${x.adet}</td><td class="sayi">${sayi(x.kg, 1)}</td><td class="kucuk">${tarihSaat(x.kapanis)}</td></tr>`).join('')}</tbody></table></div>` : '<p class="soluk">Bekleyen paket yok.</p>'}`;
    $$('[data-a]', m).forEach(e => e.onclick = () => location.hash = '#yukle/' + projeId + '/' + e.dataset.a);
    $$('[data-k]', m).forEach(e => e.onclick = () => location.hash = '#arac/' + e.dataset.k);
    $$('[data-plan]', m).forEach(b => b.onclick = async () => {
      const x = planlar.find(y => y.id === b.dataset.plan); if (!x || b.disabled) return;
      if (!(await onayla('Yükleme başlasın mı?', `<span style="font-size:20px"><b>${esc(planKimlik(x))}</b></span>${planAlt(x) ? '<br>' + esc(planAlt(x)) : ''}<br><br>Araç bu mu? Plakayı kontrol edin.`, 'Yüklemeyi başlat', 'turuncu'))) return;
      b.disabled = true;
      is(async () => { const r = await rpc('ps_plan_baslat', { p_plan: x.id }); location.hash = '#yukle/' + projeId + '/' + r.id; }).catch(e => { const tk = S.tok, h0 = location.hash; if (!e.ag && !e.onizleme) setTimeout(() => { if (S.tok === tk && location.hash === h0) yuklemeSayfa(projeId); }, 1200); }).finally(() => { b.disabled = false; });
    });
    const y = $('#yeni');
    if (y) y.onclick = async () => {
      const bilgi = await pencere(`${p.no} · ${v.araclar.length + 1}. yükleme`, aracFormu({}, p.sevk_turu) + '<div class="hata"></div>', [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Yüklemeyi başlat', tur: 'turuncu', deger: pp => aracFormuOku(pp),
        dogrula: aracFormuDogrula }], aracFormuKur);
      if (!bilgi) return;
      is(async () => { const r = await rpc('ps_arac_ac', { p_proje: projeId, p_bilgi: bilgi }); location.hash = '#yukle/' + projeId + '/' + r.id; });
    };
    return;
  }
  let av = await sayfaVeri(() => rpcSakli('ps_arac_veri', { p_id: aracId }));
  if (av.arac.durum !== 'yukleniyor') { location.hash = '#arac/' + aracId; return; }
  const m = cerceve(`Yükleme · ${p.no} · ${av.arac.no}. ${aracAd(av.arac)}`, av.arac.plaka || '', null);
  m.innerHTML = `<div class="satir ara"><div><div class="dev">${av.arac.no}. ${aracAd(av.arac).toLocaleUpperCase('tr')}</div><div class="kalin" id="plaka"></div></div>
      <div style="text-align:right"><div class="dev" id="topKg">0</div><div class="soluk" id="topAlt"></div></div></div>
    <div id="kapasite" style="margin:8px 0"></div>
    <div id="okut"></div>
    <button class="elle-btn" id="elle">✋ Paket Kartı okunmuyor? Paketi listeden seç</button>
    <h3>Araçtaki paketler</h3><div id="liste"></div>
    <div class="kart"><div class="satir ara"><h3 style="margin:0">Fotoğraflar</h3><label class="btn ikincil">📷 Fotoğraf ekle<input type="file" accept="image/*" capture="environment" multiple id="foto" hidden></label></div>
      <p class="soluk kucuk">Plaka, mühür, aracın önü, arkası, içi boş ve dolu… Gerekenleri ekleyin.</p><div class="foto-izgara" id="fotolar"></div></div>
    <div class="satir"><button class="btn ikincil" id="bilgi">${av.arac.tasima === 'konteyner' ? 'Konteyner' : 'Araç'} bilgilerini düzenle</button><button class="btn duz kucuk" id="aracSil">${av.arac.tasima === 'konteyner' ? 'Konteyneri' : 'Aracı'} sil</button></div>
    <div class="alt-cubuk"><button class="btn ikincil" id="geri">Yükleme listesine dön</button><button class="btn yesil buyuk" id="kapat">✓ ${av.arac.tasima === 'konteyner' ? 'Konteyneri' : 'Aracı'} kapat</button></div>`;
  const ciz = () => {
    const a = av.arac;
    const top = av.paketler.reduce((s, x) => s + (x.kalemler || []).reduce((t, k) => t + k.adet * k.birim_kg, 0), 0);
    $('#plaka').textContent = (a.tasima === 'konteyner' ? [a.konteyner_no, konteynerTipAd(a.konteyner_tipi)].filter(Boolean).join(' · ') + ' · ' : '') + [a.plaka, a.dorse_plaka].filter(Boolean).join(' / ') + (a.sofor_ad ? ' · ' + a.sofor_ad : '');
    $('#topKg').textContent = sayi(top, 0) + ' kg';
    const kap = Number(a.kapasite_kg) || 0;
    $('#kapasite').innerHTML = kap ? `<div class="ilerleme" style="height:18px"><i class="${top > kap ? 'sevk' : 'paket'}" style="width:${Math.min(100, top / kap * 100)}%;${top > kap ? 'background:var(--kirmizi)' : ''}"></i></div>
      <div class="lejant"><span>Kapasite ${kg(kap)}</span><span class="kalin" style="color:${top > kap ? 'var(--kirmizi)' : 'var(--yesil)'}">${top > kap ? 'Kapasite aşıldı: ' + kg(top - kap) : 'Kalan: ' + kg(kap - top)}</span></div>` : '';
    const sira = Kuyruk.liste(x => x.tur === 'arac' && x.arac === aracId);
    const siraHtml = sira.map(x => `<div class="pkart ${x.sorun ? 'sorunlu' : 'sirada'}"><div class="no">${esc(kodEtiket(x.kod))}</div><div class="grow"><b>${x.sorun ? '⚠ Gönderilemedi' : '⏳ Sırada'}</b><div class="soluk kucuk">${x.sorun ? esc(x.sorun) : 'Bağlantı gelince araca eklenecek'}</div></div>
        ${x.sorun ? `<button class="btn kucuk ikincil" data-kt="${x.id}">Tekrar dene</button>` : ''}<button class="btn kucuk kirmizi" data-ks="${x.id}">Kaldır</button></div>`).join('');
    $('#topAlt').textContent = av.paketler.length + ' paket' + (sira.filter(x => !x.sorun).length ? ` · ${sira.filter(x => !x.sorun).length} sırada` : '');
    $('#liste').innerHTML = siraHtml + (av.paketler.length ? av.paketler.map(x => {
      const pk = (x.kalemler || []).reduce((t, k) => t + k.adet * k.birim_kg, 0), ad = (x.kalemler || []).reduce((t, k) => t + k.adet, 0);
      return `<div class="pkart"><div class="no">${pNo(x.no)}</div><div class="grow"><b>${ad} parça · ${kg(pk)}</b><div class="soluk kucuk">${(x.kalemler || []).map(k => esc(k.poz)).slice(0, 8).join(', ')}${(x.kalemler || []).length > 8 ? '…' : ''}</div></div>
        <button class="btn kucuk kirmizi" data-cik="${x.id}">Çıkar</button></div>`;
    }).join('') : (sira.length ? '' : '<p class="soluk">Araçta henüz paket yok.</p>'));
    $$('[data-ks]').forEach(b => b.onclick = () => { Kuyruk.kaldir(b.dataset.ks); ciz(); });
    $$('[data-kt]').forEach(b => b.onclick = async () => { b.disabled = true; await Kuyruk.tekrar(b.dataset.kt); ciz(); });
    $$('[data-cik]').forEach(b => b.onclick = () => is(async () => {
      const x = av.paketler.find(k => k.id === b.dataset.cik);
      await rpc('ps_arac_paket_cikar', { p_arac: aracId, p_paket: b.dataset.cik });
      av = await rpc('ps_arac_veri', { p_id: aracId }); ciz();
      alan.goster('uyar', `${pNo(x.no)} araçtan çıkarıldı`);
    }));
    fotolariCiz($('#fotolar'), av, () => yenile());
  };
  const yenile = async () => { av = await rpc('ps_arac_veri', { p_id: aracId }); ciz(); };
  const alan = okutmaAlani($('#okut'), {
    yerTutucu: 'Paket Kartını okutun veya paket no yazın', bosMetin: 'Okutmaya hazır', kameraBaslik: 'Paket Kartındaki karekodu tutun',
    donustur: k => elleKodPaket(p.no, k),
    okut: async (kod, elle) => {
      if (S.onizleme) { alan.goster('uyar', 'Önizlemede okutma yapılmaz'); return; }
      { const kk = kisaKodCoz(kod); if (kk) kod = kk; } // kamerayla okunan kısa Poz Etiketi kodu: "Bu bir Poz Etiketi" uyarısı çıksın
      const fn = elle ? 'ps_arac_paket_elle' : 'ps_arac_paket_tek';
      const sirayaAl = kimlik => {
        const d = paketKodDenetle(kod, p.no, v.paketler);
        if (d.hata) { alan.goster('hata', d.hata); return; }
        if (av.paketler.some(x => x.no === d.no) || Kuyruk.liste(x => x.tur === 'arac' && x.arac === aracId && x.kod === d.kod).length) { alan.goster('uyar', `${pNo(d.no)} zaten bu araçta`); return; }
        if (d.pk && d.pk.arac_id && d.pk.arac_id !== aracId) { alan.goster('hata', `${pNo(d.no)} ${d.pk.arac_no ? d.pk.arac_no + '. araçta.' : 'başka araçta.'}`); return; }
        if (!Kuyruk.ekle({ ...(kimlik ? { id: kimlik } : {}), tur: 'arac', arac: aracId, kod: d.kod, elle: !!elle, yer: `${p.no} · ${av.arac.no}. ${aracAd(av.arac)}` })) { alan.goster('hata', 'Tabletin hafızasına yazılamadı. Okutma kaydedilmedi; tekrar deneyin.'); return; }
        alan.goster('uyar', sirayaUyari, `${pNo(d.no)}${d.pk ? ' · ' + kg(d.pk.kg) : ''} · bağlantı gelince araca eklenecek`);
        ciz();
      };
      if (!navigator.onLine || Kuyruk.liste(x => x.tur === 'arac' && x.arac === aracId && !x.sorun).length) { await Kuyruk.gonder(); if (!navigator.onLine || Kuyruk.liste(x => x.tur === 'arac' && x.arac === aracId && !x.sorun).length) return sirayaAl(); }
      let r; const kimlik0 = yeniKimlik();
      try { r = await rpc(fn, { p_istek: kimlik0, p_arac: aracId, p_kod: kod }); }
      catch (e) { if (e.ag) return sirayaAl(kimlik0); alan.goster('hata', e.message); return; }
      if (r.durum === 'ok') { await yenile(); alan.goster('ok', r.mesaj, kg(r.kg)); }
      else if (r.durum === 'tekrar') alan.goster(/zaten bu (pakette|araçta)/i.test(r.mesaj) ? 'uyar' : 'hata', r.mesaj);
      else alan.goster('hata', r.mesaj);
    }
  });
  ciz();
  Kuyruk.dinle(() => { if (navigator.onLine) yenile().catch(() => ciz()); else ciz(); });
  $('#elle').onclick = async () => {
    let paketler = v.paketler;
    try { if (navigator.onLine) paketler = (await rpc('ps_proje_veri', { p_id: projeId })).paketler; } catch (e) {}
    const sirada = new Set(Kuyruk.liste(x => x.tur === 'arac' && String(x.kod).split('|')[1] === p.no).map(x => +String(x.kod).split('|')[2]));
    const bek = paketler.filter(x => x.durum === 'kapali' && !x.arac_id && !sirada.has(x.no)).sort((a, b) => a.no - b.no);
    const sec = await pencere('Paket Kartı okunmuyor', bek.length ? `<p style="font-size:18px">Araca konan paketi seçin. Paket numarası kartın üstünde büyük yazar (ör. <b>P-07</b>).</p>
      <div class="secim-liste">${bek.map(x => `<button data-n="${x.no}"><b>${pNo(x.no)}</b><span>${x.adet} parça · ${kg(x.kg)}${x.aciklama ? ' · ' + esc(x.aciklama) : ''}</span></button>`).join('')}</div>`
      : '<p style="font-size:18px">Fabrikada yüklenmeyi bekleyen paket yok.</p>', [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }],
      (pp, bitir) => $$('[data-n]', pp).forEach(b => b.onclick = () => bitir(+b.dataset.n)));
    if (!sec) return;
    alan.isle(`UCELPK|${p.no}|${sec}`, { elle: true });
  };
  $('#foto').onchange = async e => { await fotoYukle(aracId, 'foto', [...e.target.files]); e.target.value = ''; yenile(); };
  $('#geri').onclick = () => location.hash = '#yukle/' + projeId;
  $('#bilgi').onclick = async () => {
    const bilgi = await pencere(av.arac.tasima === 'konteyner' ? 'Konteyner bilgileri' : 'Araç bilgileri', aracFormu(av.arac) + '<div class="hata"></div>', [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Kaydet', deger: pp => aracFormuOku(pp), dogrula: aracFormuDogrula }], aracFormuKur);
    if (bilgi) is(async () => { await rpc('ps_arac_bilgi', { p_arac: aracId, p_bilgi: bilgi }); await yenile(); toast('Kaydedildi', 'ok'); });
  };
  $('#aracSil').onclick = async () => {
    if (av.paketler.length && S.ben.rol !== 'yonetici') return toast('Önce paketleri araçtan çıkarın.', 'hata');
    if (await aracSilOnay(av)) is(async () => { await aracTamSil(av); location.hash = '#yukle/' + projeId; });
  };
  $('#kapat').onclick = async () => {
    const kb = $('#kapat'); if (kb.disabled) return; kb.disabled = true;
    try { await aracKapatAkis(); } finally { kb.disabled = false; }
  };
  const aracKapatAkis = async () => {
    if (Kuyruk.liste(x => x.tur === 'arac' && x.arac === aracId).length) {
      await Kuyruk.gonder();
      const kalan = Kuyruk.liste(x => x.tur === 'arac' && x.arac === aracId);
      if (kalan.some(x => x.sorun)) return toast('Gönderilemeyen okutma var. Listede kırmızı satırları kontrol edip kaldırın.', 'hata', 6000);
      if (kalan.length) return toast(`${kalan.length} paket okutması henüz gönderilmedi. İnternet gelince aracı kapatın.`, 'hata', 6000);
    }
    try { await is(yenile); } catch (e) { return; }
    if (!av.paketler.length) return toast('Araçta paket yok.', 'hata');
    if (!av.arac.plaka) return toast('Önce plakayı girin (Araç bilgilerini düzenle).', 'hata');
    const top = av.paketler.reduce((s, x) => s + (x.kalemler || []).reduce((t, k) => t + k.adet * k.birim_kg, 0), 0);
    const fotoSay = av.belgeler.filter(b => b.tur === 'foto').length;
    const agirliksiz = [...new Set(av.paketler.flatMap(x => (x.kalemler || []).filter(k => !(Number(k.birim_kg) > 0)).map(k => k.poz)))];
    // Okutulmadan araca konmuş paket olmasın: projede fabrikada bekleyen (kapalı, araçsız) ve açık paketler hatırlatılır
    let bekleyen = [], acikSay = 0;
    try { const pv2 = await rpc('ps_proje_veri', { p_id: projeId }); bekleyen = pv2.paketler.filter(x => x.durum === 'kapali' && !x.arac_id).sort((a, b) => a.no - b.no); acikSay = pv2.paketler.filter(x => x.durum === 'acik' && Number(x.adet) > 0).length; } catch (e) {}
    const bekleyenUyari = bekleyen.length ? `<div class="uyari turuncu" id="fabrikaUyari"><b>Fabrikada bekleyen ${bekleyen.length} paket var:</b> ${bekleyen.slice(0, 12).map(x => pNo(x.no)).join(', ')}${bekleyen.length > 12 ? ' …' : ''} (${kg(bekleyen.reduce((t, x) => t + (Number(x.kg) || 0), 0))}).<br>Bunlardan bu araca konan varsa önce okutun; okutulmayan paket çeki listesine ve irsaliyeye girmez.</div>` : '';
    const ok = await pencere(av.arac.tasima === 'konteyner' ? 'Konteyner kapatılsın mı?' : 'Araç kapatılsın mı?', `<p><b>${av.arac.no}. ${aracAd(av.arac)} · ${esc(av.arac.plaka)}</b><br>${av.paketler.length} paket · ${kg(top)}<br>Paketler: ${av.paketler.map(x => pNo(x.no)).join(', ')}</p>
      ${bekleyenUyari}${acikSay ? `<div class="uyari sari">Projede kapanmamış ${acikSay} açık paket var; içindeki parçalar bu araca giremez.</div>` : ''}
      ${agirliksiz.length ? `<div class="uyari kirmizi"><b>Ağırlığı olmayan poz var:</b> ${agirliksiz.slice(0, 10).map(esc).join(', ')}${agirliksiz.length > 10 ? ' …' : ''}. Çeki listesinde ve kantar karşılaştırmasında 0 kg sayılır; yöneticiye haber verin.</div>` : ''}
      ${fotoSay ? '' : '<div class="uyari sari">Hiç fotoğraf eklenmedi.</div>'}${av.arac.muhur_no ? '' : av.arac.tasima === 'konteyner' ? '<div class="uyari kirmizi">Konteyner mühür (seal) no girilmedi. Mühürü takıp numarasını "bilgileri düzenle"den yazın.</div>' : '<div class="uyari sari">Mühür no girilmedi.</div>'}
      <p class="soluk kucuk">Kapattıktan sonra çeki listesi hazırlanır; kantar fişi ve irsaliyeyi muhasebe ekler.</p>`,
      [{ metin: 'Geri dön', tur: 'ikincil', deger: false }, { metin: 'Aracı kapat', tur: 'yesil', deger: true }]);
    if (ok) await is(async () => { await rpc('ps_arac_kapat', { p_arac: aracId }); Ses.ok(); toast('Araç kapandı. Çeki listesi hazır.', 'ok'); location.hash = '#arac/' + aracId; }).catch(() => {});
  };
}

// ================= belgeler / fotoğraflar =================
async function resmiKucult(dosya, enBuyuk, kalite) {
  if (!/^image\/(jpeg|png|webp|heic|heif)/i.test(dosya.type) || dosya.type === 'image/heic') return dosya;
  try {
    const bmp = await createImageBitmap(dosya, { imageOrientation: 'from-image' });
    const o = Math.min(1, (enBuyuk || 1800) / Math.max(bmp.width, bmp.height));
    const c = document.createElement('canvas'); c.width = Math.round(bmp.width * o); c.height = Math.round(bmp.height * o);
    c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height);
    const b = await new Promise(r => c.toBlob(r, 'image/jpeg', kalite || 0.82));
    return b && b.size < dosya.size ? new File([b], (dosya.name || 'foto').replace(/\.\w+$/, '') + '.jpg', { type: 'image/jpeg' }) : dosya;
  } catch (e) { return dosya; }
}
async function fotoYukle(aracId, tur, dosyalar) {
  if (!dosyalar.length) return;
  if (S.onizleme) return toast(ONIZLEME_UYARI, 'hata', 6000);
  let n = 0;
  for (const d0 of dosyalar) {
    toast(`Yükleniyor ${++n}/${dosyalar.length}…`, '', 20000);
    const d = await resmiKucult(d0);
    const uz = (d.name.match(/\.([a-z0-9]{2,5})$/i) || [, d.type === 'application/pdf' ? 'pdf' : 'jpg'])[1].toLowerCase();
    const yol = `arac/${aracId}/${tur}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}.${uz}`;
    try {
      await Api.dosyaYukle(yol, d, d.type || 'application/octet-stream');
      await rpc('ps_belge_ekle', { p_arac: aracId, p_tur: tur, p_yol: yol, p_ad: d0.name || tur, p_boyut: d.size, p_mime: d.type || '' });
    } catch (e) { toast(e.message, 'hata', 6000); return; }
  }
  toast('Yüklendi', 'ok');
}
async function paketSilTam(paketId, fotolar) {
  await rpc('ps_paket_sil', { p_paket: paketId });
  Kuyruk.temizle(x => x.tur === 'okut' && x.paket === paketId);
  for (const f of fotolar || []) { try { await Api.dosyaSil(f.yol); } catch (e) {} }
}
async function paketFotoYukle(paketId, dosyalar) {
  if (!dosyalar.length) return;
  if (S.onizleme) return toast(ONIZLEME_UYARI, 'hata', 6000);
  let n = 0;
  for (const d0 of dosyalar) {
    toast(`Fotoğraf yükleniyor ${++n}/${dosyalar.length}…`, '', 20000);
    const d = await resmiKucult(d0);
    const uz = (d.name.match(/\.([a-z0-9]{2,5})$/i) || [, 'jpg'])[1].toLowerCase();
    const yol = `paket/${paketId}/foto-${Date.now()}-${Math.random().toString(36).slice(2, 7)}.${uz}`;
    try {
      await Api.dosyaYukle(yol, d, d.type || 'image/jpeg');
      try { await rpc('ps_paket_foto_ekle', { p_paket: paketId, p_yol: yol, p_boyut: d.size, p_mime: d.type || '' }); }
      catch (e) { try { await Api.dosyaSil(yol); } catch (er) {} throw e; }
    } catch (e) { toast(e.ag ? 'İnternet yok; fotoğraf yüklenemedi. Bağlantı gelince tekrar çekin.' : e.message, 'hata', 6000); return; }
  }
  toast('Fotoğraf yüklendi', 'ok');
}
function paketFotoCiz(kap, pv, yenile, salt) {
  if (!kap) return;
  const liste = pv.fotolar || [];
  if (!liste.length) { kap.innerHTML = '<p class="soluk kucuk" style="grid-column:1/-1">Henüz fotoğraf yok.</p>'; return; }
  kap.innerHTML = liste.map(b => `<figure data-y="${esc(b.yol)}"><img alt=""><figcaption>${esc(b.yukleyen || '')} · ${tarihSaat(b.created_at)}</figcaption>
    ${!salt && (S.ben.rol === 'yonetici' || b.benim) ? `<button class="btn kucuk kirmizi sil" data-pf="${b.id}" title="Sil">✕</button>` : ''}</figure>`).join('');
  $$('figure', kap).forEach(async f => {
    const yol = f.dataset.y, img = $('img', f);
    img.onclick = async () => { try { window.open(await onizlemeUrl(yol), '_blank'); } catch (e) { toast(e.message, 'hata'); } };
    try { img.src = await onizlemeUrl(yol); } catch (e) {}
  });
  $$('[data-pf]', kap).forEach(b => b.onclick = async e => {
    e.stopPropagation();
    if (!await onayla('Fotoğraf silinsin mi?', 'Bu fotoğraf silinecek.', 'Sil', 'kirmizi')) return;
    is(async () => { const yol = await rpc('ps_paket_foto_sil', { p_id: b.dataset.pf }); if (yol) { try { await Api.dosyaSil(yol); } catch (er) {} } yenile(); });
  });
}
const _onizleme = new Map();
async function onizlemeUrl(yol) {
  if (_onizleme.has(yol)) return _onizleme.get(yol);
  const p = Api.dosyaAl(yol).then(b => URL.createObjectURL(b));
  _onizleme.set(yol, p);
  p.catch(() => _onizleme.delete(yol));
  return p;
}
function fotolariCiz(kap, av, yenile, turler) {
  const liste = av.belgeler.filter(b => (turler || ['foto']).includes(b.tur));
  if (!liste.length) { kap.innerHTML = '<p class="soluk kucuk">Henüz yok.</p>'; return; }
  kap.innerHTML = liste.map(b => `<figure data-y="${esc(b.yol)}">${/^image\//.test(b.mime || '') || /\.(jpe?g|png|webp)$/i.test(b.yol) ? '<img alt="">' : '<div style="display:flex;align-items:center;justify-content:center;height:100%;font-size:34px;cursor:pointer" class="dosya">📄</div>'}
    <figcaption>${esc(b.yukleyen || '')} · ${tarihSaat(b.created_at)}</figcaption>
    ${(S.ben.rol === 'yonetici' || b.benim) ? `<button class="btn kucuk kirmizi sil" data-b="${b.id}" title="Sil">✕</button>` : ''}</figure>`).join('');
  $$('figure', kap).forEach(async f => {
    const yol = f.dataset.y, img = $('img', f);
    const ac = async () => { try { const u = await onizlemeUrl(yol); window.open(u, '_blank'); } catch (e) { toast(e.message, 'hata'); } };
    if (img) { img.onclick = ac; try { img.src = await onizlemeUrl(yol); } catch (e) {} }
    const dd = $('.dosya', f); if (dd) dd.onclick = ac;
  });
  $$('[data-b]', kap).forEach(b => b.onclick = async e => {
    e.stopPropagation();
    if (!await onayla('Silinsin mi?', 'Bu dosya silinecek.', 'Sil', 'kirmizi')) return;
    is(async () => { const yol = await rpc('ps_belge_sil', { p_id: b.dataset.b }); if (yol) { try { await Api.dosyaSil(yol); } catch (er) {} } yenile(); });
  });
}

// Yönetici: araçtaki paketleri çıkarıp (paketler silinmez, fabrikada bekler) aracı, fotoğraf ve belgeleriyle siler
function aracSilOnay(av) {
  const n = av.paketler.length, b = S.ben.rol === 'sevkiyat' ? 0 : (av.belgeler || []).length;
  return onayla('Araç silinsin mi?', `${esc(av.proje.no)} · ${av.arac.no}. ${aracAd(av.arac)} ${esc(av.arac.plaka || '')} silinecek.${n ? ` İçindeki <b>${n} paket</b> araçtan çıkarılır; paketler silinmez, fabrikada bekleyenlere döner.` : ''}${b ? ` ${b} fotoğraf/belge de silinir.` : ''} İşlem kayda geçer.`, 'Sil', 'kirmizi');
}
async function aracTamSil(av) {
  let yollar;
  if (S.ben.rol === 'yonetici') {
    try { yollar = await rpc('ps_arac_tam_sil', { p_arac: av.arac.id }); }
    catch (e) {
      // Sunucu güncellemesi henüz uygulanmadıysa eski yol: paketleri tek tek çıkar, sonra sil
      if (!/ps_arac_tam_sil|could not find|404|PGRST202/i.test(String(e && (e.message || e)))) throw e;
      for (const p of av.paketler) await rpc('ps_arac_paket_cikar', { p_arac: av.arac.id, p_paket: p.id });
      yollar = await rpc('ps_arac_sil', { p_arac: av.arac.id });
    }
  } else yollar = await rpc('ps_arac_sil', { p_arac: av.arac.id });
  Kuyruk.temizle(x => x.tur === 'arac' && x.arac === av.arac.id);
  for (const y of yollar || []) { try { await Api.dosyaSil(y); } catch (e) {} }
}

// ================= ARAÇ DETAY (çeki listesi, kantar, irsaliye) =================
async function aracSayfa(id) {
  let av = await sayfaVeri(() => rpc('ps_arac_veri', { p_id: id }));
  const r = S.ben.rol;
  if (av.arac.durum === 'yukleniyor' && r !== 'muhasebe') { location.hash = '#yukle/' + av.proje.id + '/' + id; return; }
  const m = cerceve(`${av.proje.no} · ${av.arac.no}. ${aracAd(av.arac)}`, av.arac.plaka || '', null);
  const ciz = () => {
    const a = av.arac, d = Cikti.cekiVerisi(av), tol = Number(av.tolerans ?? S.ayar.kantar_tolerans) || 3;
    const kantarB = av.belgeler.filter(b => b.tur === 'kantar'), irsB = av.belgeler.filter(b => b.tur === 'irsaliye');
    const muh = r !== 'sevkiyat';
    m.innerHTML = `<div class="satir ara"><button class="btn ikincil" onclick="history.length>1?history.back():location.hash='#araclar'">← Geri</button>
        <span class="rozet ${a.durum === 'kapali' ? 'yesil' : 'turuncu'}">${a.durum === 'kapali' ? 'Sevk edildi ' + tarihSaat(a.kapanis) : 'Yükleniyor'}</span></div>
      <div class="kart" style="margin-top:12px"><div class="satir ara"><div><div class="dev">${a.no}. ${aracAd(a).toLocaleUpperCase('tr')}</div><div class="kalin">${esc(av.proje.no)} ${esc(av.proje.ad || '')}</div><div class="soluk kucuk">${esc(av.proje.musteri || '')}</div></div>
        ${muh ? `<div class="satir"><button class="btn" id="xls">⬇ Çeki listesi (Excel)</button><button class="btn ikincil" id="pdf">⬇ PDF</button><button class="btn turuncu" id="zip">⬇ Sevkiyat dosyası (hepsi)</button></div>` : ''}</div>
        <div class="sayilar"><div><small>Plaka / dorse</small><b style="font-size:16px">${esc(a.plaka || '—')}${a.dorse_plaka ? ' / ' + esc(a.dorse_plaka) : ''}</b></div>
          <div><small>Şoför</small><b style="font-size:16px">${esc(a.sofor_ad || '—')}</b><small>${esc(a.sofor_tel || '')}</small></div>
          <div><small>${a.tasima === 'konteyner' ? 'Konteyner / mühür' : 'Mühür / konteyner'}</small><b style="font-size:16px">${a.tasima === 'konteyner' ? esc(a.konteyner_no || '—') : esc(a.muhur_no || '—')}</b><small>${a.tasima === 'konteyner' ? esc([konteynerTipAd(a.konteyner_tipi), a.muhur_no ? 'mühür ' + a.muhur_no : 'mühür yok'].filter(Boolean).join(' · ')) : esc(a.konteyner_no || '')}</small></div>
          <div><small>Kap / parça</small><b>${d.paketler.length} / ${d.adet}</b></div>
          <div><small>Hesaplanan net</small><b>${kg(d.kg)}</b></div></div>
        ${r === 'yonetici' ? `<div class="satir"><button class="btn ikincil kucuk" id="duzenle">Araç bilgilerini düzenle</button>${a.durum === 'kapali' ? '<button class="btn ikincil kucuk" id="yac">Aracı yeniden aç</button>' : ''}<button class="btn duz kucuk" id="asil">Aracı sil</button></div>` : ''}</div>
      ${muh ? `<div class="kart"><h3 style="margin-top:0">Kantar ve irsaliye</h3>
        ${d.kantar != null ? `<div class="uyari ${Math.abs(d.fark) > tol ? 'kirmizi' : 'yesil'}" style="font-size:16px">Kantar net: <b>${kg(d.kantar)}</b> · Hesaplanan: <b>${kg(d.kg)}</b> · Fark: <b>${d.kantar - d.kg >= 0 ? '+' : ''}${kg(d.kantar - d.kg)} (%${sayi(d.fark, 1)})</b>
          ${Math.abs(d.fark) > tol ? `<br>Fark %${tol} sınırını aşıyor. Eksik/fazla paket, okutulmayan parça ya da liste ağırlığını kontrol edin.` : '<br>Fark sınırın içinde.'}</div>` : '<div class="uyari sari">Kantar ağırlığı girilmedi.</div>'}
        ${muh && (a.durum === 'kapali' || r === 'yonetici') ? `<div class="iki"><label class="alan"><span>Kantar net yük (kg) — fişteki net</span><input type="number" id="kantar" inputmode="decimal" value="${a.kantar_kg ?? ''}"></label>
          <label class="alan"><span>İrsaliye no</span><input type="text" id="irs" value="${esc(a.irsaliye_no || '')}"></label></div>
          <div class="satir"><button class="btn" id="kKaydet">Kaydet</button>
          <label class="btn ikincil">⚖️ Kantar fişi yükle<input type="file" accept="image/*,application/pdf" id="kDosya" hidden></label>
          <label class="btn ikincil">📄 İrsaliye yükle<input type="file" accept="application/pdf,image/*" id="iDosya" hidden></label></div>` : a.durum !== 'kapali' ? '<div class="uyari mavi">Araç henüz yükleniyor. Kantar ve irsaliye araç kapanınca girilir.</div>' : `<p class="soluk">İrsaliye no: ${esc(a.irsaliye_no || '—')}</p>`}
        <h4>Kantar fişi</h4><div class="foto-izgara" id="kantarlar"></div><h4>İrsaliye</h4><div class="foto-izgara" id="irsaliyeler"></div></div>` : ''}
      <div class="kart"><div class="satir ara"><h3 style="margin:0">Yükleme fotoğrafları</h3>${r !== 'muhasebe' ? '<label class="btn ikincil kucuk">📷 Ekle<input type="file" accept="image/*" multiple id="foto" hidden></label>' : ''}</div><div class="foto-izgara" id="fotolar" style="margin-top:10px"></div></div>
      <h3>${muh ? 'Çeki listesi önizleme' : 'Araçtaki paketler'}</h3><div class="tablo-kap" style="max-height:none"><table class="tablo"><thead><tr><th>Kap no</th><th>Poz</th><th class="sayi">Adet</th><th>Mal cinsi</th><th>Profil</th><th class="sayi">Birim kg</th><th class="sayi">Net kg</th></tr></thead><tbody>
        ${d.paketler.map(p => p.kalemler.map((k, i) => `<tr>${i === 0 ? `<td rowspan="${p.kalemler.length}" class="kalin" style="vertical-align:top">${esc(p.kap)}</td>` : ''}<td>${esc(k.poz)}</td><td class="sayi">${k.adet}</td><td>${esc(k.ad)}</td><td>${esc(k.profil)}</td><td class="sayi">${sayi(k.birim_kg, 1)}</td><td class="sayi">${sayi(k.adet * k.birim_kg, 1)}</td></tr>`).join('')
          + `<tr style="background:#fdeedd"><td colspan="2" class="kalin">${pNo(p.no)} toplam</td><td class="sayi kalin">${p.adet}</td><td colspan="3"></td><td class="sayi kalin">${sayi(p.kg, 1)}</td></tr>`).join('')}
        <tr style="background:var(--lacivert);color:#fff"><td colspan="2" class="kalin">GENEL TOPLAM · ${d.paketler.length} KAP</td><td class="sayi kalin">${d.adet}</td><td colspan="3"></td><td class="sayi kalin">${sayi(d.kg, 1)}</td></tr></tbody></table></div>`;
    if (muh) { fotolariCiz($('#kantarlar'), av, yenile, ['kantar']); fotolariCiz($('#irsaliyeler'), av, yenile, ['irsaliye']); }
    fotolariCiz($('#fotolar'), av, yenile, ['foto', 'diger']);
    const ad = ek => Cikti.dosyaAdi(av, ek);
    if (muh) $('#xls').onclick = () => is(async () => indir(await Cikti.cekiExcel(av, S.ayar.firma || {}), ad('ÇEKİ LİSTESİ') + '.xlsx'), 'Excel hazırlanamadı');
    if (muh) $('#pdf').onclick = () => is(async () => indir(await Cikti.cekiPdf(av, S.ayar.firma || {}), ad('ÇEKİ LİSTESİ') + '.pdf'), 'PDF hazırlanamadı');
    if (muh) $('#zip').onclick = () => is(async () => indir(await Cikti.sevkiyatZip(av, S.ayar.firma || {}, t => toast(t, '', 30000)), ad('') + '.zip'), 'Dosya hazırlanamadı').then(() => toast('İndirildi', 'ok')).catch(() => {});
    if (muh && $('#kKaydet')) {
      $('#kKaydet').onclick = () => is(async () => { await rpc('ps_arac_bilgi', { p_arac: id, p_bilgi: { kantar_kg: $('#kantar').value, irsaliye_no: $('#irs').value } }); await yenile(); toast('Kaydedildi', 'ok'); });
      $('#kDosya').onchange = async e => { await fotoYukle(id, 'kantar', [...e.target.files]); yenile(); };
      $('#iDosya').onchange = async e => { await fotoYukle(id, 'irsaliye', [...e.target.files]); yenile(); };
    }
    const f = $('#foto'); if (f) f.onchange = async e => { await fotoYukle(id, 'foto', [...e.target.files]); yenile(); };
    const du = $('#duzenle'); if (du) du.onclick = async () => {
      const bilgi = await pencere(av.arac.tasima === 'konteyner' ? 'Konteyner bilgileri' : 'Araç bilgileri', aracFormu(av.arac) + '<div class="hata"></div>', [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Kaydet', deger: pp => aracFormuOku(pp), dogrula: aracFormuDogrula }], aracFormuKur);
      if (bilgi) is(async () => { await rpc('ps_arac_bilgi', { p_arac: id, p_bilgi: bilgi }); await yenile(); });
    };
    const as = $('#asil'); if (as) as.onclick = async () => { if (await aracSilOnay(av)) is(async () => { await aracTamSil(av); toast('Araç silindi', 'ok'); location.hash = '#araclar'; }); };
    const ya = $('#yac'); if (ya) ya.onclick = async () => { if (await onayla('Araç yeniden açılsın mı?', 'Araç yükleme durumuna döner; paket ekleyip çıkarabilirsiniz. Çeki listesi değişebilir. Girilmiş kantar ağırlığı silinir; araç tekrar kapanınca muhasebe kantarı yeniden girer.')) is(async () => { await rpc('ps_arac_yeniden_ac', { p_arac: id }); location.hash = '#yukle/' + av.proje.id + '/' + id; }); };
  };
  const yenile = async () => { av = await rpc('ps_arac_veri', { p_id: id }); ciz(); };
  ciz();
}

// ================= POZ ETİKETİ =================
async function etiketSayfa(projeId) {
  if (S.ben.rol !== 'yonetici') return anaSayfa();
  const v = await sayfaVeri(() => rpc('ps_proje_veri', { p_id: projeId }));
  const p = v.proje;
  const m = cerceve('Poz Etiketi · ' + p.no, p.ad || '', null);
  const a = S.ayar.etiket || {};
  const sayfaBasi = (a.sutun || 3) * (a.satir || 6);
  m.innerHTML = `<div class="satir ara"><button class="btn ikincil" onclick="location.hash='#proje/${projeId}'">← Proje</button></div>
    <div class="kart" style="margin-top:12px"><h3 style="margin-top:0">Hangi etiketler basılsın?</h3>
      <div class="iki"><label class="alan"><span>Seçim</span><select id="kapsam"><option value="eksik">Paketlenmemiş parçalar (önerilen)</option><option value="hepsi">Listedeki tüm parçalar</option><option value="secili">Aşağıda işaretlediklerim</option></select></label>
      <label class="alan"><span>Sayfada başlanacak etiket (kullanılmış sayfa için)</span><select id="bas">${Array.from({ length: sayfaBasi }, (_, i) => `<option value="${i + 1}">${i + 1}. etiket (${Math.floor(i / (a.sutun || 3)) + 1}. satır, ${i % (a.sutun || 3) + 1}. sütun)</option>`).join('')}</select></label>
      <label class="alan"><span>Hangi etiket kâğıdı?</span><select id="mod"><option value="eski">Eski turuncu etiket (elimdeki stok)</option><option value="yeni">Yeni matbaa etiketi (İŞVEREN alanlı)</option><option value="beyaz">Düz beyaz etiket kâğıdı (tasarımın tamamı basılır)</option></select></label></div>
      <div class="uyari mavi" id="ozet"></div>
      <div class="satir"><button class="btn turuncu buyuk" id="bas1">🖨️ Etiketleri yazdır</button><button class="btn ikincil" id="dene">Hizalama deneme sayfası</button></div>
      <p class="soluk kucuk">Yazdırırken ölçek <b>%100 / Gerçek boyut</b> olmalı, "Sayfaya sığdır" kapalı olmalı.</p></div>
    <div class="tablo-kap"><table class="tablo"><thead><tr><th><input type="checkbox" id="hepsiSec"></th><th>Poz</th><th>Mal cinsi</th><th>Profil</th><th class="sayi">Adet</th><th class="sayi">Paketli</th><th>Tür</th></tr></thead><tbody>
      ${v.pozlar.map(o => `<tr class="sec-satir"><td><input type="checkbox" data-s="${o.id}"></td><td class="kalin">${esc(o.poz)}</td><td>${esc(o.ad || '')}</td><td>${esc(o.profil || '')}</td><td class="sayi">${o.adet}</td><td class="sayi">${o.paketli + o.acikta}</td><td>${o.toplu ? '<span class="rozet turuncu">Toplu · 1 etiket</span>' : ''}</td></tr>`).join('')}
    </tbody></table></div>`;
  // Etiket kâğıdı baskı anında seçilir: eski turuncu stok bitene kadar iki tasarım birlikte kullanılır.
  // Kayıtlı (kalibre edilmiş) ayar hangi tasarımsa o aynen kullanılır; diğeri hazır yerleşimle, metinler ve kaydırma kayıtlıdan alınarak basılır.
  const kayitli = (S.ayar.etiket && Object.keys(S.ayar.etiket).length) ? S.ayar.etiket : Cikti.EXCEL_KALIP, kayitliYeni = kayitli.tur === 'yeni';
  const ortak = {}; for (const k of ['imal_metin', 'kontrol_metin', 'proje_bicim', 'sira_goster', 'kaydir_x', 'kaydir_y']) if (kayitli[k] != null) ortak[k] = kayitli[k];
  // Kâğıda özel ölçek/kayma düzeltmesi (etiket.duzelt[eski|yeni|beyaz]): yazıcının o kâğıda bastığı ölçek % ve ek kaydırma mm
  const duzen = sec => {
    const b = Object.assign({}, sec === 'eski' ? (kayitliYeni ? Object.assign({}, Cikti.EXCEL_KALIP, ortak) : kayitli) : (kayitliYeni ? kayitli : Object.assign({}, Cikti.YENI_ETIKET, ortak)));
    const d = (kayitli.duzelt || {})[sec];
    if (d) { b.olcek_x = Number(d.olcek_x) || 100; b.olcek_y = Number(d.olcek_y) || 100; b.kaydir_x = (Number(b.kaydir_x) || 0) + (Number(d.ek_x) || 0); b.kaydir_y = (Number(b.kaydir_y) || 0) + (Number(d.ek_y) || 0); }
    return b;
  };
  const kagit = () => { const sec = $('#mod').value; return { ayar: duzen(sec), mod: sec === 'beyaz' ? 'tam' : 'hazir' }; };
  try { const k = localStorage.getItem('ucel_pk_etiket_kagit'); if (k && $(`#mod option[value="${k}"]`)) $('#mod').value = k; } catch (e) {}
  $('#mod').addEventListener('change', () => { try { localStorage.setItem('ucel_pk_etiket_kagit', $('#mod').value); } catch (e) {} });
  const etiketleriTopla = async () => {
    const kapsam = $('#kapsam').value, secili = new Set($$('[data-s]:checked').map(c => c.dataset.s));
    const pozlar = v.pozlar.filter(o => kapsam !== 'secili' || secili.has(o.id));
    const dolu = new Map();
    if (kapsam === 'eksik') {
      for (const [pozId, sira] of await rpc('ps_proje_parcalar', { p_id: projeId })) { if (!dolu.has(pozId)) dolu.set(pozId, new Set()); dolu.get(pozId).add(sira); }
    }
    const e = [];
    for (const o of pozlar) {
      if (o.toplu) { if (kapsam !== 'eksik' || o.paketli + o.acikta < o.adet) e.push({ projeNo: p.no, projeAd: p.ad, projeMusteri: p.musteri, poz: o.poz, sira: null, toplam: o.adet }); continue; }
      for (let s = 1; s <= o.adet; s++) if (!(dolu.get(o.id) && dolu.get(o.id).has(s))) e.push({ projeNo: p.no, projeAd: p.ad, projeMusteri: p.musteri, poz: o.poz, sira: s, toplam: o.adet });
    }
    return e;
  };
  const ozetYaz = async () => {
    const kapsam = $('#kapsam').value;
    if (kapsam === 'eksik') {
      const n = v.pozlar.reduce((t, o) => t + (o.toplu ? (o.paketli + o.acikta < o.adet ? 1 : 0) : o.adet - o.paketli - o.acikta), 0);
      $('#ozet').textContent = `Yaklaşık ${n} etiket · ${Math.ceil((n + +$('#bas').value - 1) / sayfaBasi)} sayfa`;
    } else {
      const sec = new Set($$('[data-s]:checked').map(c => c.dataset.s));
      const n = v.pozlar.filter(o => kapsam === 'hepsi' || sec.has(o.id)).reduce((t, o) => t + (o.toplu ? 1 : o.adet), 0);
      $('#ozet').textContent = `${n} etiket · ${Math.ceil((n + +$('#bas').value - 1) / sayfaBasi) || 0} sayfa`;
    }
  };
  $('#kapsam').onchange = ozetYaz; $('#bas').onchange = ozetYaz;
  $$('[data-s]').forEach(c => c.onchange = () => { $('#kapsam').value = 'secili'; ozetYaz(); });
  $('#hepsiSec').onchange = e => { $$('[data-s]').forEach(c => c.checked = e.target.checked); $('#kapsam').value = 'secili'; ozetYaz(); };
  ozetYaz();
  $('#bas1').onclick = () => is(async () => {
    const e = await etiketleriTopla();
    if (!e.length) return toast('Basılacak etiket yok.', 'hata');
    if (e.length > 900 && !await onayla('Çok sayıda etiket', `${e.length} etiket basılacak. Devam edilsin mi?`)) return;
    const kg = kagit();
    const r = await Cikti.pozEtiketleri(e, kg.ayar, { baslangic: +$('#bas').value, mod: kg.mod });
    toast(`${r.etiket} etiket · ${r.sayfa} sayfa yazdırmaya gönderildi`, 'ok');
  });
  $('#dene').onclick = () => is(async () => {
    const ornek = v.pozlar.slice(0, 3).map((o, i) => ({ projeNo: p.no, projeAd: p.ad, projeMusteri: p.musteri, poz: o.poz, sira: o.toplu ? null : 1, toplam: o.adet }));
    const kg = kagit();
    await Cikti.pozEtiketleri(ornek, kg.ayar, { baslangic: 1, mod: kg.mod, deneme: true });
  });
}

// ================= ASSEMBLY LİSTESİ YÜKLE =================
async function listeSayfa(projeId) {
  let mevcut = null;
  if (projeId) mevcut = await sayfaVeri(() => rpc('ps_proje_veri', { p_id: projeId }));
  const m = cerceve(mevcut ? 'Revize liste · ' + mevcut.proje.no : 'Yeni proje', 'Tekla assembly listesi', null);
  m.innerHTML = `<div class="satir ara"><button class="btn ikincil" onclick="location.hash='${mevcut ? '#proje/' + projeId + '/ayar' : '#'}'">← Geri</button></div>
    <div class="kart" style="margin-top:12px"><h3 style="margin-top:0">1. Assembly listesini seçin</h3>
      <p class="soluk kucuk">Tekla'dan alınan assembly listesi: Excel (.xlsx/.xls), Tekla rapor dosyası (.xsr), CSV ya da TXT. Poz, adet ve ağırlık sütunları otomatik bulunur.</p>
      <label class="btn turuncu">📂 Dosya seç<input type="file" id="dosya" accept=".xlsx,.xls,.xlsm,.csv,.txt,.xsr,.rpt" hidden></label> <span id="dAd" class="soluk"></span><div id="uyar"></div></div>
    <div id="onizle"></div>`;
  $('#dosya').onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    $('#dAd').textContent = f.name;
    let r;
    try { r = await listeDosyaOku(f); } catch (er) { $('#uyar').innerHTML = `<div class="uyari kirmizi">Dosya okunamadı: ${esc(er.message)}</div>`; return; }
    if (!r.satirlar.length) { $('#uyar').innerHTML = `<div class="uyari kirmizi">Listede poz bulunamadı. ${esc(r.uyarilar.join(' '))}</div>`; $('#onizle').innerHTML = ''; return; }
    const tekrar = r.satirlar.map(s => s.poz).filter((x, i, a) => a.indexOf(x) !== i);
    const kgsiz = r.satirlar.filter(s => !(s.birim_kg > 0));
    const kgUyari = kgsiz.length ? `<div class="uyari kirmizi"><b>${kgsiz.length === r.satirlar.length ? 'Listede hiç ağırlık yok' : kgsiz.length + ' pozda ağırlık yok'}.</b> Bu pozlar 0 kg sayılır: paket ağırlığı, çeki listesi, irsaliye ve kantar karşılaştırması yanlış çıkar. Tekla'dan <b>ağırlık sütunu olan</b> assembly listesini alıp onu yükleyin.</div>` : '';
    $('#uyar').innerHTML = kgUyari + (r.uyarilar.filter(u => !/ağırlık yok/.test(u)).length ? `<div class="uyari sari">${r.uyarilar.filter(u => !/ağırlık yok/.test(u)).map(esc).join('<br>')}</div>` : '') + (tekrar.length ? `<div class="uyari kirmizi">Aynı poz birden fazla satırda: ${esc([...new Set(tekrar)].join(', '))}</div>` : '');
    const eski = new Map((mevcut ? mevcut.pozlar : []).map(o => [o.poz, o]));
    const fark = mevcut ? (() => {
      const yeni = new Set(r.satirlar.map(s => s.poz));
      return { eklenen: r.satirlar.filter(s => !eski.has(s.poz)).length, cikan: [...eski.keys()].filter(k => !yeni.has(k)), degisen: r.satirlar.filter(s => eski.has(s.poz) && eski.get(s.poz).adet !== s.adet).map(s => `${s.poz}: ${eski.get(s.poz).adet} → ${s.adet}`) };
    })() : null;
    $('#onizle').innerHTML = `<div class="kart"><h3 style="margin-top:0">2. Proje bilgileri</h3><div class="iki">
        <label class="alan"><span>Proje no * (etiketlerde ve karekodda kullanılır)</span><input type="text" id="pno" value="${esc(mevcut ? mevcut.proje.no : ((f.name.match(/\d{4}\s*-\s*\d{2,4}/) || [''])[0].replace(/\s/g, '')))}" placeholder="2026-125" ${mevcut ? 'readonly' : ''}></label>
        <label class="alan"><span>Proje adı</span><input type="text" id="pad" value="${esc(mevcut ? mevcut.proje.ad || '' : '')}" placeholder="ör. Genç Değirmen 5 katlı bina"></label></div>
        <label class="alan"><span>Müşteri (ihracatçı firma)</span><input type="text" id="pmus" value="${esc(mevcut ? mevcut.proje.musteri || '' : '')}"></label>
        ${mevcut ? '' : `<label class="alan"><span>Sevkiyat türü</span><select id="psevk"><option value="tir">🚛 TIR</option><option value="konteyner">🚢 Konteyner</option></select></label>`}</div>
      <div class="kart"><h3 style="margin-top:0">3. Liste kontrolü</h3>
        <div class="sayilar"><div><small>Poz</small><b>${r.satirlar.length}</b></div><div><small>Parça</small><b>${sayi(r.satirlar.reduce((a, s) => a + s.adet, 0))}</b></div><div><small>Toplam ağırlık</small><b>${ton(r.toplamKg)}</b></div></div>
        ${fark ? `<div class="uyari mavi">Revizyon: ${fark.eklenen} yeni poz${fark.cikan.length ? ` · listeden çıkan: ${esc(fark.cikan.join(', '))}` : ''}${fark.degisen.length ? ` · adedi değişen: ${esc(fark.degisen.slice(0, 15).join('; '))}` : ''}</div>` : ''}
        <p class="soluk kucuk"><b>Toplu</b>: tek Poz Etiketi basılır, okutunca adet sorulur. Program kendiliğinden seçmez; isterseniz şimdi mal cinsine göre ya da tek tek işaretleyin, isterseniz sonra Pozlar sekmesinden yapın.</p>
        ${mevcut ? '' : `<div class="satir" id="grupSec" style="flex-wrap:wrap;gap:6px;margin-bottom:8px">${[...new Set(r.satirlar.map(s => s.ad || '(adsız)'))].map(k => `<label class="rozet" style="cursor:pointer;padding:6px 10px"><input type="checkbox" data-grup="${esc(k)}" style="width:auto;min-height:0;margin-right:6px">${esc(k)} (${r.satirlar.filter(s => (s.ad || '(adsız)') === k).length})</label>`).join('')}</div>`}
        <div class="tablo-kap"><table class="tablo"><thead><tr><th>Poz</th><th>Mal cinsi</th><th>Profil</th><th class="sayi">Boy</th><th class="sayi">Birim kg</th><th class="sayi">Adet</th><th class="sayi">Toplam kg</th><th>Toplu</th></tr></thead><tbody>
          ${r.satirlar.map((s, i) => `<tr><td class="kalin">${esc(s.poz)}</td><td>${esc(s.ad)}</td><td>${esc(s.profil)}</td><td class="sayi">${s.boy ? sayi(s.boy) : ''}</td><td class="sayi">${sayi(s.birim_kg, 2)}</td><td class="sayi">${s.adet}</td><td class="sayi">${sayi(s.adet * s.birim_kg, 1)}</td>
            <td>${mevcut && eski.has(s.poz) ? (eski.get(s.poz).toplu ? '<span class="rozet turuncu">toplu</span>' : '') : `<input type="checkbox" data-i="${i}" data-ad="${esc(s.ad || '(adsız)')}">`}</td></tr>`).join('')}
        </tbody></table></div>
        <div class="satir" style="margin-top:12px"><button class="btn yesil buyuk" id="kaydet" ${tekrar.length ? 'disabled' : ''}>${mevcut ? 'Revize listeyi kaydet' : 'Projeyi oluştur'}</button></div><div id="sonucK"></div></div>`;
    const cipGuncelle = () => $$('[data-grup]').forEach(g => { const l = $$('[data-ad]').filter(c => c.dataset.ad === g.dataset.grup); g.checked = l.length > 0 && l.every(c => c.checked); g.indeterminate = !g.checked && l.some(c => c.checked); });
    $$('[data-grup]').forEach(g => g.onchange = () => { $$('[data-ad]').filter(c => c.dataset.ad === g.dataset.grup).forEach(c => { c.checked = g.checked; }); cipGuncelle(); });
    $$('[data-ad]').forEach(c => c.addEventListener('change', cipGuncelle));
    $('#kaydet').onclick = async () => {
      const no = $('#pno').value.trim();
      if (!no) return toast('Proje no yazın.', 'hata');
      if (kgsiz.length && !await onayla('Ağırlıksız liste', `${kgsiz.length} pozun ağırlığı yok (${esc(kgsiz.slice(0, 6).map(s => s.poz).join(', '))}${kgsiz.length > 6 ? '…' : ''}). Bu pozlar 0 kg sayılacak; çeki listesi ve kantar karşılaştırması yanlış çıkar. Yine de kaydedilsin mi?`, 'Yine de kaydet', 'kirmizi')) return;
      const pozlar = r.satirlar.map((s, i) => { const c = $(`[data-i="${i}"]`); return Object.assign({}, s, { toplu: c ? c.checked : undefined }); });
      $('#kaydet').disabled = true;
      try {
        const sonuc = await rpc('ps_proje_kaydet', { p_id: mevcut ? projeId : null, p_no: no, p_ad: $('#pad').value, p_musteri: $('#pmus').value, p_liste_adi: f.name, p_pozlar: pozlar });
        const sv = $('#psevk'); if (sv && sv.value === 'konteyner') { try { await rpc('ps_proje_sevk_turu', { p_id: sonuc.id, p_tur: 'konteyner' }); } catch (e2) { toast('Sevkiyat türü kaydedilemedi; proje ayarından seçin.', 'hata', 6000); } }
        toast(`Kaydedildi: ${sonuc.eklenen} yeni, ${sonuc.guncellenen} güncellenen, ${sonuc.silinen} silinen poz`, 'ok', 5000);
        location.hash = '#proje/' + sonuc.id;
      } catch (er) { $('#sonucK').innerHTML = `<div class="uyari kirmizi">${esc(er.message)}</div>`; $('#kaydet').disabled = false; }
    };
  };
}

// ================= YÖNETİM =================
const yedekGun = z => z ? Math.floor((Date.now() - new Date(z).getTime()) / 86400000) : null;
async function yedekIndir() {
  return is(async () => {
    toast('Yedek hazırlanıyor…', '', 60000);
    const v = await rpc('ps_yedek_al');
    await kutuphane('jszip');
    const zip = new JSZip();
    const tarih = new Date().toLocaleDateString('sv-SE');
    zip.file('veri.json', JSON.stringify(v, null, 1));
    const eksik = [];
    let n = 0;
    for (const d of v.dosyalar || []) {
      toast(`Dosyalar indiriliyor ${++n}/${v.dosyalar.length}…`, '', 60000);
      try { zip.file('dosyalar/' + d.yol, await Api.dosyaAl(d.yol)); } catch (e) { eksik.push(d.yol + ' · ' + e.message); }
    }
    if (eksik.length) zip.file('ALINAMAYAN DOSYALAR.txt', eksik.join('\r\n'));
    zip.file('OKU.txt', 'Üçel Paketleme ve Sevkiyat yedeği · ' + tarihSaat(v.zaman) + '\r\nveri.json: bütün tablolar (şifreler hariç). dosyalar/: fotoğraf, kantar fişi, irsaliye.\r\nGerekirse veriler bu dosyadan geri yüklenir; kullanıcılara yeni şifre verilir, cihazlar yeniden onaylanır.');
    toast('Paketleniyor…', '', 60000);
    indir(await zip.generateAsync({ type: 'blob', compression: 'STORE' }), `ÜÇEL Paketleme yedek ${tarih}.zip`);
    await rpc('ps_yedek_indirildi', { p_dosya_sayisi: (v.dosyalar || []).length - eksik.length, p_eksik: eksik.length });
    toast(eksik.length ? `Yedek indirildi; ${eksik.length} dosya alınamadı.` : 'Yedek indirildi.', eksik.length ? 'hata' : 'ok', 6000);
  });
}
async function yonetimSayfa(sekme) {
  const sek = [['#yonetim/kullanici', 'Kullanıcılar'], ['#yonetim/cihaz', 'Cihazlar'], ['#yonetim/etiket', 'Etiket ayarı'], ['#yonetim/ayar', 'Genel ayarlar'], ['#yonetim/yedek', 'Yedek'], ['#yonetim/kayit', 'İşlem kaydı']];
  const m = cerceve('Yönetim', 'Paketleme ve Sevkiyat', sek, '#yonetim/' + sekme);
  if (sekme === 'kullanici') {
    const l = await sayfaVeri(() => rpc('ps_kullanicilar'));
    m.innerHTML = `<div class="satir ara"><h2 style="margin:0">Kullanıcılar</h2><button class="btn turuncu" id="ekle">+ Kullanıcı ekle</button></div>
      <p class="soluk kucuk">Bu programın kullanıcıları İşleyiş'ten ayrıdır. Şifreyi siz belirlersiniz; kişi ilk girişte kendi şifresini koyar.</p>
      <div class="tablo-kap"><table class="tablo"><thead><tr><th>Ad</th><th>Kullanıcı adı</th><th>Rol</th><th>Durum</th><th>Son giriş</th><th></th></tr></thead><tbody>
      ${l.map(u => `<tr><td class="kalin">${esc(u.ad)}</td><td>${esc(u.eposta.replace(/@ucel\.com$/, ''))}</td><td>${ROL_AD[u.rol]}</td>
        <td>${u.aktif ? '<span class="rozet yesil">Aktif</span>' : '<span class="rozet">Pasif</span>'}${u.sifre_degismeli ? ' <span class="rozet sari">ilk şifre</span>' : ''}</td><td class="kucuk">${tarihSaat(u.son_giris)}</td>
        <td style="text-align:right;white-space:nowrap">${u.rol !== 'yonetici' && u.aktif ? `<button class="btn kucuk" data-o="${u.user_id}" title="Programı bu kişinin gördüğü gibi açar; değişiklik yapılmaz">👁 Ekranını gör</button> ` : ''}<button class="btn kucuk ikincil" data-d="${u.user_id}">Düzenle</button> <button class="btn kucuk ikincil" data-s="${u.user_id}">Şifre ver</button></td></tr>`).join('')}</tbody></table></div>
      <div class="uyari mavi" style="margin-top:14px"><b>Roller:</b> Yönetici her şeyi yapar. Sevkiyat paketler, Paket Kartı basar, araç yükler (Poz Etiketi yalnız yöneticide). Muhasebe araçları görür, kantar ve irsaliye ekler, çeki listesini indirir.</div>`;
    $$('[data-o]', m).forEach(b => b.onclick = () => { const u = l.find(x => x.user_id === b.dataset.o); if (u) onizlemeBasla(u); });
    const rolSec = v => `<select name="rol">${Object.entries(ROL_AD).map(([k, a]) => `<option value="${k}" ${k === v ? 'selected' : ''}>${a}</option>`).join('')}</select>`;
    $('#ekle').onclick = async () => {
      const b = await pencere('Kullanıcı ekle', `<label class="alan"><span>Ad soyad</span><input type="text" name="ad"></label>
        <label class="alan"><span>Kullanıcı adı (girişte yazılır)</span><input type="text" name="kad" autocapitalize="none" placeholder="ör. mehmet"></label>
        <label class="alan"><span>Rol</span>${rolSec('sevkiyat')}</label><label class="alan"><span>İlk şifre (en az 8 karakter)</span><input type="text" name="sifre" value="Ucel-${Math.random().toString(36).slice(2, 6)}-${Math.random().toString(36).slice(2, 6)}"></label><div class="hata"></div>`,
        [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Ekle', deger: p => formOku(p, ['ad', 'kad', 'rol', 'sifre']), dogrula: async p => {
          const f = formOku(p, ['ad', 'kad', 'rol', 'sifre']);
          const e = f.kad.includes('@') ? Api.sadeAd(f.kad).replace(/\s+/g, '') : Api.sadeAd(f.kad).replace(/[^a-z0-9._-]/g, '') + '@ucel.com';
          try { await rpc('ps_kullanici_ekle', { p_eposta: e, p_ad: f.ad, p_rol: f.rol, p_sifre: f.sifre }); return true; } catch (er) { $('.hata', p).innerHTML = `<div class="uyari kirmizi">${esc(er.message)}</div>`; return false; }
        } }]);
      if (b) { await pencere('Kullanıcı eklendi', `<p><b>${esc(b.ad)}</b> eklendi.</p><p>Kullanıcı adı: <b>${esc(b.kad)}</b><br>İlk şifre: <b>${esc(b.sifre)}</b></p><p class="soluk kucuk">Bu bilgileri kişiye iletin. İlk girişte kendi şifresini belirleyecek. Yeni cihazı Cihazlar sekmesinden onaylamanız gerekecek.</p>`); yonetimSayfa('kullanici'); }
    };
    $$('[data-d]', m).forEach(btn => btn.onclick = async () => {
      const u = l.find(x => x.user_id === btn.dataset.d);
      const b = await pencere('Kullanıcıyı düzenle', `<label class="alan"><span>Ad soyad</span><input type="text" name="ad" value="${esc(u.ad)}"></label><label class="alan"><span>Rol</span>${rolSec(u.rol)}</label>
        <label class="alan"><span>Durum</span><select name="aktif"><option value="1" ${u.aktif ? 'selected' : ''}>Aktif</option><option value="0" ${u.aktif ? '' : 'selected'}>Pasif (giriş yapamaz)</option></select></label>`,
        [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Kaydet', deger: p => formOku(p, ['ad', 'rol', 'aktif']) }]);
      if (b) is(async () => { await rpc('ps_kullanici_guncelle', { p_user: u.user_id, p_ad: b.ad, p_rol: b.rol, p_aktif: b.aktif === '1' }); yonetimSayfa('kullanici'); });
    });
    $$('[data-s]', m).forEach(btn => btn.onclick = async () => {
      const u = l.find(x => x.user_id === btn.dataset.s);
      const b = await pencere(u.ad + ' · yeni şifre', `<label class="alan"><span>Yeni şifre (en az 8 karakter)</span><input type="text" name="sifre" value="Ucel-${Math.random().toString(36).slice(2, 6)}-${Math.random().toString(36).slice(2, 6)}"></label>
        <p class="soluk kucuk">Kişinin açık oturumları kapanır; ilk girişte kendi şifresini belirler.</p>`, [{ metin: 'Vazgeç', tur: 'ikincil', deger: null }, { metin: 'Şifreyi ver', deger: p => formOku(p, ['sifre']) }]);
      if (b) is(async () => { await rpc('ps_sifre_ayarla', { p_user: u.user_id, p_sifre: b.sifre }); pencere('Şifre verildi', `<p>${esc(u.ad)} için yeni şifre: <b>${esc(b.sifre)}</b></p>`); });
    });
    return;
  }
  if (sekme === 'cihaz') {
    const c = await sayfaVeri(() => rpc('ps_cihaz_liste'));
    const DUR = { bekliyor: ['Onay bekliyor', 'sari'], onayli: ['Onaylı', 'yesil'], engelli: ['Engelli', 'kirmizi'] };
    m.innerHTML = `<div class="kart"><div class="satir ara"><div><h3 style="margin:0">Cihaz kilidi: ${c.kilit ? '<span class="rozet yesil">Açık</span>' : '<span class="rozet kirmizi">Kapalı</span>'}</h3>
        <p class="soluk kucuk" style="margin:4px 0 0">Açıkken her yeni cihaz sizin onayınızı bekler. <b>Sınırlı</b> cihaz yalnız şirket ağında, <b>sınırsız</b> cihaz her yerde çalışır.</p></div>
        <button class="btn ${c.kilit ? 'ikincil' : 'yesil'}" id="kilit">${c.kilit ? 'Kilidi kapat' : 'Kilidi aç'}</button></div>
        <p class="kucuk">Şirket ağı: <b>${esc((c.sirket_ipleri || []).join(', ') || 'tanımlı değil')}</b> · Şu anki adresiniz: ${esc(c.benim_ip || '?')} ${c.benim_ip_sirkette ? '<span class="rozet yesil">şirkette</span>' : '<span class="rozet">şirket dışı</span>'}
        <button class="btn kucuk ikincil" id="ag">Bu ağı şirket ağı yap</button> <button class="btn kucuk duz" id="agSil">Listeyi temizle</button></p></div>
      <div class="tablo-kap"><table class="tablo"><thead><tr><th>Kişi</th><th>Cihaz</th><th>Durum</th><th>İzin</th><th>Son görülme</th><th></th></tr></thead><tbody>
      ${c.cihazlar.map(d => `<tr><td class="kalin">${esc(d.kisi || '?')}<br><span class="soluk kucuk">${ROL_AD[d.rol] || ''}</span></td><td>${esc(d.ad || '')}${d.bu_cihaz ? ' <span class="rozet mavi">bu cihaz</span>' : ''}<br><span class="soluk kucuk">${esc(d.ip || '')} · ilk: ${tarih(d.ilk)}</span></td>
        <td><span class="rozet ${DUR[d.durum][1]}">${DUR[d.durum][0]}</span></td><td>${d.kapsam === 'sinirsiz' ? 'Her yerde' : 'Şirket ağında'}</td><td class="kucuk">${tarihSaat(d.son)}</td>
        <td style="text-align:right;white-space:nowrap">${d.bu_cihaz ? '' : `
          ${d.durum !== 'onayli' || d.kapsam !== 'sinirli' ? `<button class="btn kucuk yesil" data-k="onayli|sinirli" data-c="${d.id}" data-u="${d.user_id}">Onayla (şirket)</button>` : ''}
          ${d.durum !== 'onayli' || d.kapsam !== 'sinirsiz' ? `<button class="btn kucuk ikincil" data-k="onayli|sinirsiz" data-c="${d.id}" data-u="${d.user_id}">Her yerde</button>` : ''}
          ${d.durum !== 'engelli' ? `<button class="btn kucuk kirmizi" data-k="engelli|sinirli" data-c="${d.id}" data-u="${d.user_id}">Engelle</button>` : ''}
          <button class="btn kucuk duz" data-sil="${d.id}" data-u="${d.user_id}">Kaldır</button>`}</td></tr>`).join('') || '<tr><td colspan="6" class="soluk">Cihaz yok</td></tr>'}</tbody></table></div>`;
    clearTimeout(window.__cihazYenile);
    const imza = JSON.stringify(c.cihazlar.map(d => [d.id, d.durum, d.kapsam]));
    const bekle = async () => {
      if (location.hash !== '#yonetim/cihaz' || $('.perde')) { if (location.hash === '#yonetim/cihaz') window.__cihazYenile = setTimeout(bekle, 10000); return; }
      try { const y = await rpc('ps_cihaz_liste'); if (JSON.stringify(y.cihazlar.map(d => [d.id, d.durum, d.kapsam])) !== imza) return yonetimSayfa('cihaz'); } catch (e) {}
      window.__cihazYenile = setTimeout(bekle, 10000);
    };
    window.__cihazYenile = setTimeout(bekle, 10000);
    $('#kilit').onclick = async () => { if (!c.kilit || await onayla('Cihaz kilidi kapatılsın mı?', 'Kapalıyken şifresini bilen herkes herhangi bir cihazdan girebilir.', 'Kapat', 'kirmizi')) is(async () => { await rpc('ps_kilit_ayarla', { p_acik: !c.kilit }); yonetimSayfa('cihaz'); }); };
    $('#ag').onclick = () => is(async () => { await rpc('ps_sirket_agi', { p_islem: 'ekle' }); toast('Bu ağ şirket ağına eklendi', 'ok'); yonetimSayfa('cihaz'); });
    $('#agSil').onclick = async () => { if (await onayla('Şirket ağı listesi temizlensin mi?', 'Sınırlı cihazlar tekrar ağ eklenene kadar çalışmaz.', 'Temizle', 'kirmizi')) is(async () => { await rpc('ps_sirket_agi', { p_islem: 'temizle' }); yonetimSayfa('cihaz'); }); };
    $$('[data-k]', m).forEach(b => b.onclick = () => is(async () => { const [d, k] = b.dataset.k.split('|'); await rpc('ps_cihaz_karar', { p_cihaz: b.dataset.c, p_user: b.dataset.u, p_durum: d, p_kapsam: k }); yonetimSayfa('cihaz'); }));
    $$('[data-sil]', m).forEach(b => b.onclick = async () => { if (await onayla('Cihaz kaldırılsın mı?', 'Cihazın oturumu kapanır. Tekrar girerse yeniden onay ister.', 'Kaldır', 'kirmizi')) is(async () => { await rpc('ps_cihaz_sil', { p_cihaz: b.dataset.sil, p_user: b.dataset.u }); yonetimSayfa('cihaz'); }); });
    return;
  }
  if (sekme === 'etiket') {
    const a = Object.assign({}, S.ayar.etiket);
    const DUZELT_KAGIT = [['yeni', 'Yeni matbaa etiketi'], ['eski', 'Eski turuncu etiket'], ['beyaz', 'Düz beyaz etiket kâğıdı']];
    const duzeltOku = () => { const o = {}; $$('[data-dz]', m).forEach(i => { const [k, f] = i.dataset.dz.split('|'); const n = parseFloat(i.value); (o[k] = o[k] || {})[f] = isFinite(n) ? n : (f.startsWith('olcek') ? 100 : 0); });
      for (const k of Object.keys(o)) { const d = o[k]; for (const f of ['olcek_x', 'olcek_y']) if (!(d[f] >= 80 && d[f] <= 120)) d[f] = 100; if (d.olcek_x === 100 && d.olcek_y === 100 && !d.ek_x && !d.ek_y) delete o[k]; }
      return o; };
    const sag = a.hizala === 'sag', kenar = sag ? 'sağ kenar' : 'sol';
    const alanlar = [['Sayfa düzeni', [['sutun', 'Sütun sayısı'], ['satir', 'Satır sayısı'], ['etiket_w', 'Etiket eni / yatay adım (mm)'], ['etiket_h', 'Etiket boyu / dikey adım (mm)'], ['kenar_ust', 'Üst boşluk (mm)'], ['kenar_sol', 'Sol boşluk (mm)'], ['ara_x', 'Etiketler arası yatay (mm)'], ['ara_y', 'Etiketler arası dikey (mm)']]],
      [`Etiket içi yerleşim (etiketin sol üst köşesinden, mm${sag ? '; yazılar sağa yaslı' : ''})`, [['poz_x', `POZ NO · ${kenar}`], ['poz_y', 'POZ NO · üst'], ['poz_boy', 'POZ NO yazı boyu'], ...(sag ? [['poz_yuk', 'POZ NO kutu yüksekliği'], ['poz_sol', 'POZ NO · sola en çok'], ['sira_x', 'Parça sırası (2/3) · sol'], ['sira_y', 'Parça sırası · üst'], ['sira_boy', 'Parça sırası yazı boyu'], ['sira_w', 'Parça sırası · en geniş'], ['sira_yuk', 'Parça sırası kutu yüksekliği']] : []), ['proje_x', `PROJE · ${kenar}`], ['proje_y', 'PROJE · üst'], ['proje_boy', 'PROJE yazı boyu'], ...(sag ? [['proje_sol', 'PROJE · sola en çok']] : []), ...(a.tur === 'yeni' ? [['isveren_x', `İŞVEREN · ${kenar}`], ['isveren_y', 'İŞVEREN · üst'], ['isveren_boy', 'İŞVEREN yazı boyu'], ['isveren_sol', 'İŞVEREN · sola en çok']] : []), ['imal_x', `İMAL YERİ · ${kenar}`], ['imal_y', 'İMAL YERİ · üst'], ['imal_boy', 'İMAL YERİ yazı boyu'], ...(sag ? [['imal_sol', 'İMAL YERİ · sola en çok']] : []),
        ['kontrol_x', `KONTROL EDEN · ${kenar}`], ['kontrol_y', 'KONTROL EDEN · üst'], ['kontrol_boy', 'KONTROL EDEN yazı boyu'], ...(sag ? [['kontrol_sol', 'KONTROL EDEN · sola en çok']] : []), ['qr_x', `Karekod · ${kenar}`], ['qr_y', 'Karekod · üst'], ['qr_mm', 'Karekod boyu (mm)'], ['qr_bosluk', 'Karekod kenar boşluğu (mm)']]],
      ['Yazıcı kayması düzeltmesi', [['kaydir_x', 'Sağa kaydır (mm, eksi sola)'], ['kaydir_y', 'Aşağı kaydır (mm, eksi yukarı)']]]];
    m.innerHTML = `<div class="uyari mavi">${a.tur === 'yeni' ? 'Matbaada basılan yeni Poz Etiketi (İŞVEREN alanlı, karekod sağdaki beyaz karede) yerleşimi. Önce "Deneme sayfası (düz kâğıt, çerçeveli)" basıp yeni etiket sayfasının üstüne koyup ışığa tutun; kayma varsa en alttaki düzeltmeyi girin.' : `Hazır baskılı turuncu etiket sayfasının yerleşimi. Excel kalıbınız (ETİKET_KALIP) ve turuncu sayfa deneme baskılarıyla ayarlandı; karekod KONTROL EDEN satırına basılır. "Sola en çok": yazının etiketteki basılı başlığa (PROJE :, İMAL YERİ: …) değmeden uzanabileceği en sol nokta, sığmazsa yazı küçülür.
        Önce "Deneme sayfası (düz kâğıt)" basın, turuncu etiket sayfasının üstüne koyup ışığa tutun; kayma varsa en alttaki düzeltmeyi girin.`}</div>
      <div class="kart"><div class="satir ara"><div><b>Etiket:</b> ${a.tur === 'yeni' ? 'Yeni matbaa etiketi (İŞVEREN alanlı)' : sag ? 'Eski turuncu stok' : 'Serbest yerleşim'}</div><div class="satir"><button class="btn ikincil" id="excel">Eski turuncu stok</button><button class="btn ikincil" id="yeni">Yeni matbaa etiketi</button></div></div>
        <p class="soluk kucuk" style="margin:6px 0 0">Elinizdeki eski turuncu etiketler bitip matbaadan yenileri gelince "Yeni matbaa etiketi"ne geçin. Düğme yalnız yerleşimi değiştirir, yazıcı kayması düzeltmesi korunur.</p></div>
      ${alanlar.map(([b, l]) => `<div class="kart"><h3 style="margin-top:0">${b}</h3><div class="iki">${l.map(([k, t]) => `<label class="alan"><span>${t}</span><input type="number" step="0.1" name="${k}" value="${a[k] ?? ''}"></label>`).join('')}</div></div>`).join('')}
      <div class="kart"><div class="iki"><label class="alan"><span>İMAL YERİ alanına yazılacak metin</span><input type="text" name="imal_metin" value="${esc(a.imal_metin || '')}" placeholder="ör. TURKEY/KONYA"></label>
        <label class="alan"><span>KONTROL EDEN alanına yazılacak isim (boş: yalnız karekod)</span><input type="text" name="kontrol_metin" value="${esc(a.kontrol_metin || '')}" placeholder="boş bırakılabilir"></label></div>
        <label class="alan"><span>PROJE alanına</span><select name="proje_bicim"><option value="ad_no" ${a.proje_bicim === 'ad_no' ? 'selected' : ''}>Proje adı + numarası (Kazakistan 2026-092)</option><option value="no" ${a.proje_bicim !== 'ad_no' ? 'selected' : ''}>Yalnız proje numarası (2026-092)</option></select></label>
        <label class="alan"><span>Poz numarasının yanında parça sırasını göster (3/10)</span><select name="sira_goster"><option value="1" ${a.sira_goster !== false ? 'selected' : ''}>Evet</option><option value="0" ${a.sira_goster === false ? 'selected' : ''}>Hayır</option></select></label></div>
      <div class="kart"><h3 style="margin-top:0">Kâğıda göre ölçek düzeltmesi</h3>
        <p class="soluk kucuk" style="margin-top:0">Alt satırlara doğru yazılar kutulardan kayıyorsa yazıcı o kâğıda küçültüp basıyordur. Ölçek: yazıcının bastığı oran (% 100 = düzeltme yok). Deneme sayfaları da bu düzeltmeyle basar.</p>
        ${DUZELT_KAGIT.map(([k, t]) => { const d = (a.duzelt || {})[k] || {}; return `<div class="iki" style="margin-bottom:6px"><b style="grid-column:1/-1">${t}</b>${[['olcek_x', 'Yatay ölçek (%)', 100], ['olcek_y', 'Dikey ölçek (%)', 100], ['ek_x', 'Ek sağa kaydır (mm)', 0], ['ek_y', 'Ek aşağı kaydır (mm)', 0]].map(([f, l, v]) => `<label class="alan"><span>${l}</span><input type="number" step="0.1" data-dz="${k}|${f}" value="${Number.isFinite(parseFloat(d[f])) ? parseFloat(d[f]) : v}"></label>`).join('')}</div>`; }).join('')}</div>
      <div class="satir"><button class="btn" id="kaydet">Kaydet</button><button class="btn ikincil" id="dene2">Deneme sayfası (düz kâğıt, çerçeveli)</button><button class="btn ikincil" id="dene">Deneme sayfası (${a.tur === 'yeni' ? 'yeni etikete' : 'turuncu etikete'})</button></div>
      <div class="kart" style="margin-top:16px"><h3 style="margin-top:0">Paket Kartı (A4)</h3>
        <div class="iki"><label class="alan"><span>Basılacak kâğıt</span><select id="pkTur"><option value="duz" ${(S.ayar.paket_karti || {}).tur !== 'matbaa' ? 'selected' : ''}>Düz A4 kâğıt (kartın tamamı basılır)</option><option value="matbaa" ${(S.ayar.paket_karti || {}).tur === 'matbaa' ? 'selected' : ''}>Matbaa baskılı A4 Paket Kartı (yalnız bilgiler basılır)</option></select></label>
        <label class="alan"><span>Sağa kaydır (mm)</span><input type="number" step="0.1" id="pkX" value="${(S.ayar.paket_karti || {}).kaydir_x || 0}"></label><label class="alan"><span>Aşağı kaydır (mm)</span><input type="number" step="0.1" id="pkY" value="${(S.ayar.paket_karti || {}).kaydir_y || 0}"></label></div>
        <div class="satir"><button class="btn" id="pkKaydet">Kaydet</button><button class="btn ikincil" id="pkDene">Deneme: matbaa kartı (düz kâğıda, zeminli)</button><button class="btn ikincil" id="pkDene2">Deneme: matbaa kartına yalnız bilgiler</button></div></div>`;
    const pkOrnek = { proje: { no: '2026-125', ad: 'Kazakistan', musteri: 'Genç Değirmen' }, paket: { no: 7, kapanis: new Date().toISOString(), kapatan: 'Süleyman Solmaz' },
      icerik: [['KL/21', 'KOLON', 'HEA260', 2, 826], ['KR/146', 'KIRIS', 'IPE300', 6, 312.4], ['CP/49', 'CAPRAZ', 'L80*8', 12, 38.6], ['BR/1', 'Birleşim Plaka', 'PL5*2790', 40, 12]].map(([poz, ad, profil, adet, birim_kg]) => ({ poz, ad, profil, adet, birim_kg })) };
    const pkOku = () => ({ tur: $('#pkTur').value, kaydir_x: parseFloat($('#pkX').value) || 0, kaydir_y: parseFloat($('#pkY').value) || 0 });
    $('#pkKaydet').onclick = () => is(async () => { const o = pkOku(); await rpc('ps_ayar_kaydet', { p_key: 'paket_karti', p_value: o }); S.ayar.paket_karti = o; toast('Paket Kartı ayarı kaydedildi', 'ok'); });
    $('#pkDene').onclick = () => is(() => Cikti.paketKartiMatbaa(pkOrnek, S.ayar.firma || {}, pkOku(), { deneme: true }));
    $('#pkDene2').onclick = () => is(() => Cikti.paketKartiMatbaa(pkOrnek, S.ayar.firma || {}, pkOku()));
    const oku = () => { const o = Object.assign({}, a); $$('input[type=number]', m).forEach(i => { if (i.name && i.value !== '') o[i.name] = parseFloat(i.value); }); o.duzelt = duzeltOku(); o.imal_metin = $('[name=imal_metin]').value; o.kontrol_metin = $('[name=kontrol_metin]').value; o.sira_goster = $('[name=sira_goster]').value === '1'; o.proje_bicim = $('[name=proje_bicim]').value; return o; };
    const ornek = () => Array.from({ length: (a.sutun || 3) * (a.satir || 6) }, (_, i) => ({ projeNo: '2026-125', projeAd: 'Kazakistan', projeMusteri: 'Genç Değirmen', poz: ['CP/49', 'KL/21', 'KR/146'][i % 3], sira: (i % 7) + 1, toplam: 12 }));
    $('#kaydet').onclick = () => is(async () => { const o = oku(); await rpc('ps_ayar_kaydet', { p_key: 'etiket', p_value: o }); S.ayar.etiket = o; toast('Etiket ayarı kaydedildi', 'ok'); yonetimSayfa('etiket'); });
    const kalipYukle = async (kalip, baslik, metin) => { if (await onayla(baslik, metin, 'Geç')) is(async () => {
      const o = Object.assign({}, kalip, { kaydir_x: Number(a.kaydir_x) || 0, kaydir_y: Number(a.kaydir_y) || 0 }); if (a.duzelt) o.duzelt = a.duzelt;
      await rpc('ps_ayar_kaydet', { p_key: 'etiket', p_value: o }); S.ayar.etiket = o; toast('Etiket yerleşimi değişti', 'ok'); yonetimSayfa('etiket'); }); };
    $('#excel').onclick = () => kalipYukle(Cikti.EXCEL_KALIP, 'Eski turuncu stok ölçülerine geçilsin mi?', 'Etiketler elinizdeki eski turuncu stoğa göre basılır.');
    $('#yeni').onclick = () => kalipYukle(Cikti.YENI_ETIKET, 'Yeni matbaa etiketine geçilsin mi?', 'Etiketler matbaada basılan yeni tasarıma (İŞVEREN alanlı) göre basılır. Eski turuncu stoğa basarsanız yazılar yerine oturmaz.');
    // Deneme sayfaları, bu yerleşimin kâğıdına (yeni/eski) girilen ölçek düzeltmesiyle basılır
    const denemeAyar = () => { const o = oku(), d = (o.duzelt || {})[o.tur === 'yeni' ? 'yeni' : 'eski']; if (d) { o.olcek_x = d.olcek_x; o.olcek_y = d.olcek_y; o.kaydir_x = (Number(o.kaydir_x) || 0) + (Number(d.ek_x) || 0); o.kaydir_y = (Number(o.kaydir_y) || 0) + (Number(d.ek_y) || 0); } return o; };
    $('#dene').onclick = () => is(() => Cikti.pozEtiketleri(ornek(), denemeAyar(), { mod: 'hazir' }));
    $('#dene2').onclick = () => is(() => Cikti.pozEtiketleri(ornek(), denemeAyar(), { mod: 'tam', deneme: true }));
    return;
  }
  if (sekme === 'ayar') {
    const f = S.ayar.firma || {};
    m.innerHTML = `<div class="kart"><h3 style="margin-top:0">Firma bilgileri (Paket Kartı ve çeki listesinde yazar)</h3>
      <label class="alan"><span>Resmi unvan</span><input type="text" name="unvan" value="${esc(f.unvan || '')}"></label>
      <div class="iki"><label class="alan"><span>Adres</span><input type="text" name="adres" value="${esc(f.adres || '')}"></label>
      <label class="alan"><span>Web</span><input type="text" name="web" value="${esc(f.web || '')}"></label>
      <label class="alan"><span>E-posta</span><input type="text" name="eposta" value="${esc(f.eposta || '')}"></label></div>
      <button class="btn" id="fk">Kaydet</button></div>
      <div class="kart"><h3 style="margin-top:0">Kantar farkı uyarı sınırı</h3><label class="alan" style="max-width:220px"><span>Yüzde (%)</span><input type="number" step="0.5" id="tol" value="${esc(S.ayar.kantar_tolerans ?? 3)}"></label>
      <p class="soluk kucuk">Kantar net yükü ile paketlerden hesaplanan ağırlık arasındaki fark bu yüzdeyi aşarsa kırmızı uyarı verilir. Ambalaj (takoz, şerit) ve boya payı nedeniyle küçük fark normaldir.</p><button class="btn" id="tk">Kaydet</button></div>`;
    $('#fk').onclick = () => is(async () => { const o = formOku(m, ['unvan', 'adres', 'web', 'eposta']); await rpc('ps_ayar_kaydet', { p_key: 'firma', p_value: o }); S.ayar.firma = o; toast('Kaydedildi', 'ok'); });
    $('#tk').onclick = () => is(async () => { const t = parseFloat($('#tol').value); if (!(t > 0)) return toast('Geçerli bir yüzde girin.', 'hata'); await rpc('ps_ayar_kaydet', { p_key: 'kantar_tolerans', p_value: t }); S.ayar.kantar_tolerans = t; toast('Kaydedildi', 'ok'); });
    return;
  }
  if (sekme === 'yedek') {
    const d = await sayfaVeri(() => rpc('ps_yedek_durum'));
    const TUR = { gunluk: 'Günlük', haftalik: 'Haftalık', elle: 'İndirmede' };
    const gun = yedekGun(d.son_indirme);
    m.innerHTML = `<div class="kart"><h3 style="margin-top:0">Bilgisayara yedek</h3>
      <p>Bütün veriler (projeler, pozlar, paketler, araçlar, işlem kaydı) ve fotoğraf, kantar fişi, irsaliye dosyaları tek zip olarak indirilir. Haftada bir indirip <b>ÜÇEL CLAUDE › Yedek</b> klasörüne koyun.</p>
      <p>Son indirme: <b>${d.son_indirme ? tarihSaat(d.son_indirme) + ' · ' + esc(d.son_indiren || '') : 'hiç indirilmedi'}</b>${gun != null && gun >= 7 ? ` <span class="rozet sari">${gun} gün önce</span>` : ''}</p>
      <button class="btn turuncu buyuk" id="yedekIndir">⬇ Yedeği indir</button>
      <p class="soluk kucuk" style="margin-bottom:0">Fotoğraflar çoğaldıkça dosya büyür; indirmeyi tabletten değil bilgisayardan yapın.</p></div>
      ${d.db_boyut > 350 * 1048576 ? `<div class="uyari kirmizi">Veritabanı ${sayi(d.db_boyut / 1048576, 0)} MB (ücretsiz sınır 500 MB). Claude'a haber verin.</div>` : ''}
      <div class="kart"><h3 style="margin-top:0">Sunucudaki otomatik yedekler</h3>
      <p class="soluk kucuk">Her gece 23:30'da alınır: son 7 gün ve cuma günleri son 8 hafta saklanır. Yanlış silme olursa bu yedeklerden geri dönülebilir (dosyalar hariç, yalnız veriler).</p>
      ${d.otomatik.length ? `<div class="tablo-kap"><table class="tablo"><thead><tr><th>Zaman</th><th>Tür</th><th class="sayi">Boyut</th></tr></thead><tbody>
      ${d.otomatik.map(y => `<tr><td>${tarihSaat(y.zaman)}</td><td>${TUR[y.tur] || esc(y.tur)}</td><td class="sayi">${sayi((y.boyut || 0) / 1024, 0)} KB</td></tr>`).join('')}</tbody></table></div>` : '<p class="soluk">Henüz otomatik yedek yok; ilki bu gece alınacak.</p>'}</div>`;
    $('#yedekIndir').onclick = async () => { const b = $('#yedekIndir'); b.disabled = true; const h0 = location.hash; try { await yedekIndir(); if (location.hash === h0) yonetimSayfa('yedek').catch(() => {}); } catch (e) {} finally { b.disabled = false; } };
    return;
  }
  if (sekme === 'kayit') {
    const l = await sayfaVeri(() => rpc('ps_kayit_liste', { p_limit: 300 }));
    const AD = { proje_sevk_turu: 'Projenin sevkiyat türü değişti', elle_okut: 'Etiket okunmadı, parça listeden seçildi', elle_yukle: 'Paket Kartı okunmadı, paket listeden seçildi', yedek_indir: 'Yedek indirildi', proje_olustur: 'Proje oluşturuldu', liste_revize: 'Liste revize edildi', proje_durum: 'Proje durumu', proje_sil: 'Proje silindi', kapali_paketten_cikar: 'Kapalı paketten parça çıkarıldı', paket_sil: 'Paket silindi', paket_yeniden_ac: 'Paket yeniden açıldı', kapali_aractan_cikar: 'Kapalı araçtan paket çıkarıldı', arac_yeniden_ac: 'Araç yeniden açıldı', arac_sil: 'Araç silindi', kullanici_ekle: 'Kullanıcı eklendi', kullanici_guncelle: 'Kullanıcı güncellendi', sifre_ayarla: 'Şifre verildi', cihaz_karar: 'Cihaz kararı', cihaz_sil: 'Cihaz kaldırıldı', cihaz_kilidi: 'Cihaz kilidi', sirket_agi: 'Şirket ağı', toplu: 'Toplu ayarı', arac_plan_ekle: 'Gelecek araç girildi', arac_plan_duzelt: 'Gelecek aracın bilgisi düzeltildi', arac_plan_sil: 'Gelecek araç kaydı silindi', arac_plan_baslat: 'Kayıtlı araçla yükleme başladı', kantar_silindi: 'Kantar ağırlığı silindi (araç değişti)', kapali_arac_bilgi: 'Sevk edilmiş aracın bilgisi değişti', arac_tekrar_kapat: 'Araç tekrar kapatıldı' };
    m.innerHTML = `<p class="soluk">Düzeltmeler ve yönetim işlemleri burada kayıtlıdır (son 300).</p><div class="tablo-kap" style="max-height:none"><table class="tablo"><thead><tr><th>Zaman</th><th>Kişi</th><th>İşlem</th><th>Ayrıntı</th></tr></thead><tbody>
      ${l.map(k => `<tr><td class="kucuk">${tarihSaat(k.zaman)}</td><td>${esc(k.kisi || '')}</td><td>${esc(AD[k.islem] || k.islem)}</td><td class="kucuk">${esc(Object.entries(k.detay || {}).filter(([, v]) => v != null && typeof v !== 'object').map(([a, v]) => a + ': ' + v).join(' · '))}</td></tr>`).join('') || '<tr><td colspan="4" class="soluk">Kayıt yok</td></tr>'}</tbody></table></div>`;
    return;
  }
  yonetimSayfa('kullanici');
}

// ================= tarih ve saat (üst şeritte) =================
function saatYaz() {
  const e = $('#saat'); if (!e) return;
  const d = new Date();
  e.innerHTML = `<b>${d.toLocaleTimeString('tr-TR', { hour: '2-digit', minute: '2-digit' })}</b><small>${d.toLocaleDateString('tr-TR', { day: '2-digit', month: 'long', year: 'numeric', weekday: 'short' })}</small>`;
}
setInterval(saatYaz, 15000);

// ================= sürüm denetimi: yeni sürüm yayınlanınca köşede uyarı =================
let _yeniSurum = null;
function surumKarsilastir(a, b) { const x = String(a).split('.').map(Number), y = String(b).split('.').map(Number); for (let i = 0; i < 3; i++) { if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) - (y[i] || 0); } return 0; }
async function surumDenetle() {
  try {
    const r = await fetch('surum.json?t=' + Date.now(), { cache: 'no-store' });
    if (!r.ok) return;
    const j = await r.json();
    if (j && j.surum && surumKarsilastir(j.surum, SURUM) > 0) { _yeniSurum = j; surumUyarisi(); }
  } catch (e) {}
}
function surumUyarisi() {
  if (!_yeniSurum || $('#surumUyari')) return;
  const d = document.createElement('div');
  d.id = 'surumUyari';
  d.style.cssText = 'position:fixed;right:14px;bottom:calc(84px + env(safe-area-inset-bottom));z-index:75;background:#fff;border:2px solid var(--turuncu);border-radius:14px;padding:12px 14px;box-shadow:0 10px 30px rgba(0,0,0,.2);max-width:320px';
  d.innerHTML = `<div class="kalin" style="color:var(--turuncu-k)">Yeni sürüm hazır: v${esc(_yeniSurum.surum)}</div>
    <div class="soluk kucuk" style="margin:4px 0 10px">Kullandığınız: v${SURUM}${_yeniSurum.not ? '<br>' + esc(_yeniSurum.not) : ''}</div>
    <div class="satir"><button class="btn turuncu kucuk" id="surumGuncelle">Şimdi güncelle</button><button class="btn duz kucuk" id="surumSonra">Sonra</button></div>`;
  document.body.appendChild(d);
  $('#surumSonra').onclick = () => { d.remove(); setTimeout(surumUyarisi, 30 * 60000); };
  $('#surumGuncelle').onclick = async () => {
    if ($('.alt-cubuk #bitir') && !await onayla('Güncellensin mi?', 'Açık paket kaybolmaz; güncellemeden sonra kaldığınız yerden devam edersiniz.', 'Güncelle')) return;
    $('#surumGuncelle').disabled = true; $('#surumGuncelle').textContent = 'Güncelleniyor…';
    guncelle();
  };
}
// Önbelleği temizleyip yeni sürümü yükler
async function guncelle(surum) {
  const d = document.createElement('div');
  d.style.cssText = 'position:fixed;inset:0;z-index:200;background:rgba(11,74,139,.92);color:#fff;display:flex;align-items:center;justify-content:center;font-size:20px;font-weight:600;text-align:center;padding:20px';
  d.textContent = 'Program güncelleniyor' + (surum ? ' (v' + surum + ')' : '') + '…';
  document.body.appendChild(d);
  try { if (window.caches) for (const k of await caches.keys()) await caches.delete(k); } catch (e) {}
  try { const kayit = navigator.serviceWorker && await navigator.serviceWorker.getRegistration(); if (kayit) await kayit.update(); } catch (e) {}
  location.reload();
}
async function surumOku() {
  const r = await fetch('surum.json?t=' + Date.now(), { cache: 'no-store' });
  if (!r.ok) throw new Error('Sürüm bilgisi alınamadı');
  return r.json();
}
// Her açılışta: yeni sürüm varsa kendiliğinden güncellenir (aynı sürüm için bir kez dener, döngüye girmez)
async function acilistaGuncelle() {
  try {
    const j = await surumOku();
    if (!(j && j.surum && surumKarsilastir(j.surum, SURUM) > 0)) return;
    let denendi = null; try { denendi = sessionStorage.getItem('ucel_pk_guncelleme'); } catch (e) {}
    if (denendi === j.surum) { _yeniSurum = j; surumUyarisi(); return; }
    try { sessionStorage.setItem('ucel_pk_guncelleme', j.surum); } catch (e) {}
    guncelle(j.surum);
  } catch (e) {}
}
// Menüdeki "Güncellemeyi denetle"
async function elleDenetle() {
  try {
    const j = await surumOku();
    if (j && j.surum && surumKarsilastir(j.surum, SURUM) > 0) return guncelle(j.surum);
    toast('Program güncel · v' + SURUM, 'ok');
  } catch (e) { toast('Güncelleme denetlenemedi: internet bağlantısını kontrol edin.', 'hata'); }
}
setInterval(surumDenetle, 5 * 60000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) surumDenetle(); });
acilistaGuncelle();

// ================= başlat =================
if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
window.addEventListener('unhandledrejection', e => { if (e.reason && e.reason.eski) { e.preventDefault(); return; } const m = e.reason && (e.reason.message || e.reason); if (m && !/aborted/i.test(m)) console.warn(m); });
if (!window.__ucelKilit) baslat();
