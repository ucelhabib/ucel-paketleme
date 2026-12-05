/* Karekod okuyucu: kamera (BarcodeDetector ya da jsQR) + ses/titreşim geri bildirimi */
'use strict';
const Ses = (() => {
  let ctx = null;
  function cal(frekans, sure, tur, ses) {
    try {
      ctx = ctx || new (window.AudioContext || window.webkitAudioContext)();
      if (ctx.state === 'suspended') ctx.resume();
      const o = ctx.createOscillator(), g = ctx.createGain();
      o.type = tur || 'sine'; o.frequency.value = frekans;
      g.gain.setValueAtTime(ses || 0.25, ctx.currentTime);
      g.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + sure);
      o.connect(g); g.connect(ctx.destination); o.start(); o.stop(ctx.currentTime + sure);
    } catch (e) {}
  }
  return {
    ok() { cal(1250, 0.12, 'sine'); try { navigator.vibrate && navigator.vibrate(60); } catch (e) {} },
    hata() { cal(220, 0.35, 'square', 0.2); setTimeout(() => cal(180, 0.35, 'square', 0.2), 180); try { navigator.vibrate && navigator.vibrate([200, 80, 200]); } catch (e) {} },
    uyar() { cal(660, 0.18, 'triangle'); try { navigator.vibrate && navigator.vibrate(120); } catch (e) {} }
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
