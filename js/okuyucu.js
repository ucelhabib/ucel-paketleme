/* Karekod okuyucu: kamera (BarcodeDetector ya da jsQR) + ses/titreşim geri bildirimi */
'use strict';
// Okutma geri bildirimi: ayırt edilir sesler + titreşim + Türkçe kısa söz + tam ekran renk.
// Gürültülü fabrikada da duyulsun diye sesler yüksek ve kare/testere dalga; söz tabletin Türkçe sesiyle söylenir.
const Ses = (() => {
  let ctx = null;
  const soz = () => { try { return localStorage.getItem('ucel_pk_soz') !== 'kapali'; } catch (e) { return true; } };
  function cal(frekans, sure, tur, ses, gecikme) {
    try {
      ctx = ctx || new (window.AudioContext || window.webkitAudioContext)();
      if (ctx.state === 'suspended') ctx.resume();
      const t0 = ctx.currentTime + (gecikme || 0);
      const o = ctx.createOscillator(), g = ctx.createGain();
      o.type = tur || 'square'; o.frequency.setValueAtTime(frekans, t0);
      g.gain.setValueAtTime(0.0001, t0);
      g.gain.exponentialRampToValueAtTime(ses || 0.5, t0 + 0.01);
      g.gain.setValueAtTime(ses || 0.5, t0 + sure * 0.7);
      g.gain.exponentialRampToValueAtTime(0.0001, t0 + sure);
      o.connect(g); g.connect(ctx.destination); o.start(t0); o.stop(t0 + sure + 0.02);
    } catch (e) {}
  }
  const titre = d => { try { navigator.vibrate && navigator.vibrate(d); } catch (e) {} };
  function trSes() { try { return (speechSynthesis.getVoices() || []).find(v => /^tr/i.test(v.lang)) || null; } catch (e) { return null; } }
  try { speechSynthesis && speechSynthesis.getVoices(); } catch (e) {}
  // Tek zamanlayıcı: yeni okutmanın sözü, öncekinin bekleyen sözünü iptal eder (yeşil ekranda "Başka pakette" denmesin)
  let sozZaman = null;
  function soyle(metin, gecikme) {
    clearTimeout(sozZaman);
    try { if (speechSynthesis.speaking || speechSynthesis.pending) speechSynthesis.cancel(); } catch (e) {}
    if (!metin || !soz()) return;
    try {
      const v = trSes(); if (!v) return;                 // Türkçe ses yoksa başka dilde okumasın
      sozZaman = setTimeout(() => {
        const u = new SpeechSynthesisUtterance(metin); u.voice = v; u.lang = v.lang; u.rate = 1.05; u.volume = 1;
        speechSynthesis.speak(u);
      }, gecikme || 0);
    } catch (e) {}
  }
  function ekran(renk) {
    let f = document.getElementById('ekranFlas');
    if (!f) { f = document.createElement('div'); f.id = 'ekranFlas'; document.body.appendChild(f); }
    f.style.background = renk; f.style.opacity = '0.42';
    clearTimeout(f._z); f._z = setTimeout(() => { f.style.opacity = '0'; }, 320);
  }
  return {
    // Doğru: iki kısa yükselen bip
    ok(soz) { cal(1046, 0.09, 'square', 0.45); cal(1568, 0.13, 'square', 0.45, 0.1); titre(70); ekran('#1a8a4a'); soyle(soz, 260); },
    // Hata: üç kalın, uzun vızıltı
    hata(soz) { cal(196, 0.22, 'sawtooth', 0.6); cal(185, 0.22, 'sawtooth', 0.6, 0.27); cal(175, 0.32, 'sawtooth', 0.6, 0.54); titre([300, 90, 300, 90, 400]); ekran('#c62828'); soyle(soz || 'Hata', 950); },
    // Dikkat: iki eşit orta ton
    uyar(soz) { cal(740, 0.14, 'square', 0.45); cal(740, 0.14, 'square', 0.45, 0.2); titre([140, 80, 140]); ekran('#e08a00'); soyle(soz, 420); },
    soyle, sozAcik: soz, turkceSesVar: () => !!trSes(),
    sozDegistir(acik) { try { localStorage.setItem('ucel_pk_soz', acik ? 'acik' : 'kapali'); } catch (e) {} }
  };
})();

const Okuyucu = (() => {
  let akis = null, dongu = 0, kap = null, sonKod = '', sonZaman = 0, tespit = null, durdu = true, nesil = 0;

  async function jsqrYukle() { if (!window.jsQR) await kutuphane('jsqr'); }

  async function ac(baslik, geriCagir) {
    kapat();
    const benim = ++nesil;
    durdu = false;
    kap = document.createElement('div');
    kap.className = 'kamera';
    kap.innerHTML = `<video playsinline muted autoplay></video><div class="cerceve"></div><div class="flas"></div>
      <div class="bilgi">${esc(baslik || 'Karekodu çerçeveye tutun')}</div>
      <div class="alt"><button class="btn ikincil" data-k="kapat">Kapat</button></div>`;
    document.body.appendChild(kap);
    kap.querySelector('[data-k=kapat]').onclick = kapat;
    const video = kap.querySelector('video');
    let yeni;
    try {
      yeni = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false });
    } catch (e) {
      if (benim !== nesil) return;
      kapat();
      toast('Kamera açılamadı. Tarayıcıda kamera iznini verin. (' + (e.name || e.message) + ')', 'hata');
      return;
    }
    if (benim !== nesil) { yeni.getTracks().forEach(t => t.stop()); return; }
    akis = yeni;
    video.srcObject = akis;
    try { await video.play(); } catch (e) {}
    tespit = null;
    if ('BarcodeDetector' in window) {
      try { const f = await BarcodeDetector.getSupportedFormats(); if (f.includes('qr_code')) tespit = new BarcodeDetector({ formats: ['qr_code'] }); } catch (e) { tespit = null; }
    }
    if (!tespit) await jsqrYukle();
    if (benim !== nesil) return;
    const tuval = document.createElement('canvas');
    const c2 = tuval.getContext('2d', { willReadFrequently: true });
    const tara = async () => {
      if (durdu || benim !== nesil) return;
      if (video.readyState >= 2) {
        let kod = null;
        try {
          if (tespit) {
            const s = await tespit.detect(video);
            if (s && s.length) kod = s[0].rawValue;
          } else {
            const w = video.videoWidth, h = video.videoHeight;
            const k = Math.min(w, h) * 0.8, x = (w - k) / 2, y = (h - k) / 2, olcek = Math.min(1, 640 / k);
            tuval.width = Math.round(k * olcek); tuval.height = Math.round(k * olcek);
            c2.drawImage(video, x, y, k, k, 0, 0, tuval.width, tuval.height);
            const img = c2.getImageData(0, 0, tuval.width, tuval.height);
            const r = window.jsQR(img.data, img.width, img.height, { inversionAttempts: 'dontInvert' });
            if (r && r.data) kod = r.data;
          }
        } catch (e) {}
        if (kod) {
          const simdi = Date.now();
          if (kod !== sonKod || simdi - sonZaman > 2500) {
            sonKod = kod; sonZaman = simdi;
            try { await geriCagir(kod); } catch (e) { console.warn(e); }
          }
        }
      }
      dongu = setTimeout(tara, tespit ? 120 : 160);
    };
    tara();
  }
  function flas(renk) {
    if (!kap) return;
    const f = kap.querySelector('.flas');
    f.style.background = renk; f.style.opacity = '0.45';
    setTimeout(() => { f.style.opacity = '0'; }, 280);
  }
  function bilgi(metin) { if (kap) kap.querySelector('.bilgi').textContent = metin; }
  function kapat() {
    nesil++;
    durdu = true;
    clearTimeout(dongu);
    if (akis) { akis.getTracks().forEach(t => t.stop()); akis = null; }
    if (kap) { kap.remove(); kap = null; }
  }
  return { ac, kapat, flas, bilgi, acik: () => !!kap };
})();
