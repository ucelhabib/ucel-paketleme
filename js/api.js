/* Üçel Paketleme ve Sevkiyat — sunucu bağlantısı (Supabase REST, kütüphanesiz) */
'use strict';
const SB_URL = 'https://pjxcmcomoygjskjtgzhl.supabase.co';
const SB_KEY = 'sb_publishable_qI80lIO0HH-ztczgEsZSdg_wq6LR8dh';
const OTURUM_ANAHTARI = 'ucel_pk_oturum';

const Api = (() => {
  let oturum = null;
  try { oturum = JSON.parse(localStorage.getItem(OTURUM_ANAHTARI) || 'null'); } catch (e) { oturum = null; }
  let yenileniyor = null;
  const okuDepo = () => { try { return JSON.parse(localStorage.getItem(OTURUM_ANAHTARI) || 'null'); } catch (e) { return null; } };
  // Başka sekme oturumu yenilediyse ya da çıkış yaptıysa bu sekme de onu kullansın
  window.addEventListener('storage', e => { if (e.key === OTURUM_ANAHTARI) oturum = okuDepo(); });

  function kaydet(o) {
    oturum = o;
    try { o ? localStorage.setItem(OTURUM_ANAHTARI, JSON.stringify(o)) : localStorage.removeItem(OTURUM_ANAHTARI); } catch (e) {}
  }
  function oturumAl(j) {
    return { access_token: j.access_token, refresh_token: j.refresh_token, expires_at: Date.now() + (j.expires_in || 3600) * 1000, eposta: j.user && j.user.email };
  }
  async function hataMetni(r) {
    let t = ''; try { t = await r.text(); } catch (e) {}
    let j = null; try { j = JSON.parse(t); } catch (e) {}
    const m = j && (j.message || j.msg || j.error_description || j.error) || t || ('HTTP ' + r.status);
    return turkce(String(m), r.status);
  }
  function turkce(m, st) {
    if (/Invalid login credentials/i.test(m)) return 'E-posta veya şifre hatalı.';
    if (/Email not confirmed/i.test(m)) return 'Hesap henüz etkin değil. Yöneticiyle görüşün.';
    if (/JWT expired|invalid JWT|token is expired/i.test(m)) return 'Oturum süresi doldu, tekrar giriş yapın.';
    if (/Failed to fetch|NetworkError|Load failed/i.test(m)) return 'Sunucuya ulaşılamadı. İnternet bağlantısını kontrol edin.';
    if (/new password should be different/i.test(m)) return 'Yeni şifre eskisiyle aynı olamaz.';
    if (/Password should be at least/i.test(m)) return 'Şifre en az 8 karakter olmalı.';
    if (/rate limit/i.test(m)) return 'Çok fazla deneme yapıldı. Biraz bekleyip tekrar deneyin.';
    if (/invalid input syntax for type (numeric|integer)/i.test(m)) return 'Sayı alanına geçersiz değer yazıldı. Yalnız rakam girin.';
    if (st === 413) return 'Dosya çok büyük.';
    return m;
  }
  async function istek(url, ayar) {
    try { return await fetch(url, ayar); }
    catch (e) { const h = new Error('Sunucuya ulaşılamadı. İnternet bağlantısını kontrol edin.'); h.ag = true; throw h; }
  }

  // Kullanıcı adı: büyük/küçük harf ve Türkçe karakter fark etmez (Süleyman = SÜLEYMAN = suleyman)
  function sadeAd(s) {
    return String(s || '').trim().toLocaleLowerCase('tr')
      .replace(/ı/g, 'i').replace(/i̇/g, 'i').replace(/ş/g, 's').replace(/ğ/g, 'g').replace(/ü/g, 'u').replace(/ö/g, 'o').replace(/ç/g, 'c')
      .replace(/[âà]/g, 'a').replace(/[îì]/g, 'i').replace(/[ûù]/g, 'u');
  }
  function adaylar(girdi) {
    const g = String(girdi || '').trim();
    if (g.indexOf('@') >= 0) return [sadeAd(g).replace(/\s+/g, '')];
    const s = sadeAd(g).replace(/[^a-z0-9.\s_-]/g, '');
    const l = [s.replace(/[\s.]+/g, ''), s.split(/\s+/)[0]].filter(Boolean);
    return [...new Set(l)].map(x => x + '@ucel.com');
  }
  async function giris(girdi, sifre) {
    let sonHata = 'Kullanıcı adı veya şifre hatalı.';
    for (const eposta of adaylar(girdi)) {
      const r = await istek(SB_URL + '/auth/v1/token?grant_type=password', {
        method: 'POST', headers: { apikey: SB_KEY, 'Content-Type': 'application/json' },
        body: JSON.stringify({ email: eposta, password: sifre })
      });
      if (r.ok) { kaydet(oturumAl(await r.json())); return oturum; }
      sonHata = await hataMetni(r);
      if (!/hatalı/.test(sonHata)) break;
    }
    throw new Error(sonHata.replace('E-posta veya şifre hatalı.', 'Kullanıcı adı veya şifre hatalı.'));
  }
  // Şifresiz giriş: sunucu yalnız "şifresiz" işaretli kullanıcının onaylı cihazına oturum verir; değilse null döner
  async function sifresizGiris(cihaz) {
    if (!cihaz) return null;
    const r = await istek(SB_URL + '/functions/v1/sifresiz-giris', {
      method: 'POST', headers: { apikey: SB_KEY, 'Content-Type': 'application/json' }, body: JSON.stringify({ cihaz })
    });
    if (!r.ok) return null;
    let j = null; try { j = await r.json(); } catch (e) { return null; }
    if (!j || !j.access_token || !j.refresh_token) return null;
    kaydet(oturumAl(j)); return oturum;
  }
  async function yenile() {
    if (!oturum || !oturum.refresh_token) return false;
    if (yenileniyor) return yenileniyor;
    yenileniyor = (async () => {
      const kilitli = async fn => (navigator.locks && navigator.locks.request) ? navigator.locks.request('ucel_pk_yenile', fn) : fn();
      return kilitli(async () => {
      try {
        const d = okuDepo();
        if (d && oturum && d.refresh_token !== oturum.refresh_token) { oturum = d; if (Date.now() < d.expires_at - 60000) return true; }
        if (!oturum) return false;
        const r = await istek(SB_URL + '/auth/v1/token?grant_type=refresh_token', {
          method: 'POST', headers: { apikey: SB_KEY, 'Content-Type': 'application/json' },
          body: JSON.stringify({ refresh_token: oturum.refresh_token })
        });
        if (!r.ok) {
          const d2 = okuDepo();
          if (d2 && d2.refresh_token !== oturum.refresh_token) { oturum = d2; return true; }
          if (r.status >= 400 && r.status < 500) kaydet(null);
          return false;
        }
        kaydet(oturumAl(await r.json()));
        return true;
      } catch (e) { return false; }
      });
    })().finally(() => { setTimeout(() => { yenileniyor = null; }, 0); });
    return yenileniyor;
  }
  async function token() {
    if (!oturum) return null;
    if (Date.now() > oturum.expires_at - 60000) await yenile();
    return oturum && oturum.access_token;
  }
  async function cikis() {
    const t = oturum && oturum.access_token;
    kaydet(null);
    if (t) { try { await fetch(SB_URL + '/auth/v1/logout', { method: 'POST', headers: { apikey: SB_KEY, Authorization: 'Bearer ' + t } }); } catch (e) {} }
  }
  // Önizleme (yönetici başka kullanıcının ekranına bakarken): hiçbir yazma isteği gitmez
  let salt = false;
  const saltDenetle = () => { if (salt) throw Object.assign(new Error('Önizlemede değişiklik yapılmaz. Üstteki "Önizlemeden çık" ile kendi ekranınıza dönün.'), { onizleme: true }); };
  async function sifreDegistir(yeni) {
    saltDenetle();
    const t = await token();
    const r = await istek(SB_URL + '/auth/v1/user', {
      method: 'PUT', headers: { apikey: SB_KEY, Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' },
      body: JSON.stringify({ password: yeni })
    });
    if (!r.ok) throw new Error(await hataMetni(r));
    await rpc('ps_sifre_degisti');
  }

  // Veritabanı işlemi (RPC). İkinci denemede oturum yenilenir.
  async function rpc(ad, arg, tekrar) {
    const t = await token();
    if (!t) { const e = new Error('Oturum yok. Tekrar giriş yapın.'); e.oturum = true; throw e; }
    const r = await istek(SB_URL + '/rest/v1/rpc/' + ad, {
      method: 'POST',
      headers: { apikey: SB_KEY, Authorization: 'Bearer ' + t, 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify(arg || {})
    });
    if (r.status === 401 && !tekrar && await yenile()) return rpc(ad, arg, true);
    if (r.status === 401) { kaydet(null); const e = new Error('Oturum süresi doldu, tekrar giriş yapın.'); e.oturum = true; throw e; }
    if (!r.ok) {
      const m = await hataMetni(r);
      const e = new Error(m);
      if (/cihaz onaylı değil/i.test(m)) e.cihaz = true;
      if (r.status >= 500 && r.status !== 500) e.ag = true; // 502/503/504: sunucu geçici olarak yok
      throw e;
    }
    const metin = await r.text();
    return metin ? JSON.parse(metin) : null;
  }

  // Depolama
  async function dosyaYukle(yol, blob, mime) {
    saltDenetle();
    const t = await token();
    const r = await istek(SB_URL + '/storage/v1/object/paketleme/' + yol.split('/').map(encodeURIComponent).join('/'), {
      method: 'POST', headers: { apikey: SB_KEY, Authorization: 'Bearer ' + t, 'Content-Type': mime || 'application/octet-stream', 'x-upsert': 'false' },
      body: blob
    });
    if (!r.ok) throw new Error('Dosya yüklenemedi: ' + await hataMetni(r));
  }
  async function dosyaAl(yol) {
    const t = await token();
    const r = await istek(SB_URL + '/storage/v1/object/authenticated/paketleme/' + yol.split('/').map(encodeURIComponent).join('/'), {
      headers: { apikey: SB_KEY, Authorization: 'Bearer ' + t }
    });
    if (!r.ok) throw new Error('Dosya alınamadı: ' + await hataMetni(r));
    return r.blob();
  }
  async function dosyaSil(yol) {
    saltDenetle();
    const t = await token();
    const r = await istek(SB_URL + '/storage/v1/object/paketleme', {
      method: 'DELETE', headers: { apikey: SB_KEY, Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' },
      body: JSON.stringify({ prefixes: [yol] })
    });
    if (!r.ok) throw new Error('Dosya silinemedi: ' + await hataMetni(r));
  }

  return { sadeAd, giris, sifresizGiris, cikis, rpc, sifreDegistir, dosyaYukle, dosyaAl, dosyaSil, saltAyarla: v => { salt = !!v; }, girisVar: () => !!oturum, eposta: () => oturum && oturum.eposta };
})();
