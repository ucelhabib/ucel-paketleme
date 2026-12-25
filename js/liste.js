/* Tekla assembly listesi okuyucu — Üçel Yükleme Planı'ndan alındı (gerçek listelerle denenmiş) */
'use strict';
// ===== Tekla liste okuyucu: assembly / part / cıvata listesi (TXT / CSV / Excel satırları) =====
// parseListText(text) | parseListRows(rows[][]) -> { kind:'assembly'|'part'|'bolt', rows, cols, warnings, ... }

const _trLower = (s) => String(s ?? '').toLocaleLowerCase('tr').replace(/[ı]/g, 'i').replace(/[ş]/g, 's').replace(/[ğ]/g, 'g').replace(/[ü]/g, 'u').replace(/[ö]/g, 'o').replace(/[ç]/g, 'c').trim();

const F_COMMON = {
  totW: [/^(total|tot\.?|toplam|top\.?|tum)\s*(net\s*)?(weight|agirlik|agir|kg|mass)/, /(weight|agirlik|agir).*(total|toplam|\btum)/],
  qty: [/^(no\.?|nr\.?|qty|quantity|adet|miktar|number|count|pcs|sayi|ad\.?)$/, /^(qty|adet|miktar|quantity)\b/],
  name: [/^(name|ad|adi|isim|aciklama|description|assembly name|montaj adi|part name|parca adi)$/, /\b(name|isim|adi)\b/],
  profile: [/^(profile|profil|main\s*part\s*profile|ana\s*parca\s*profil)/, /profil/],
  length: [/^(length|boy|uzunluk|l)\b/, /^(len\.?)\b/],
  width: [/^(width|en|genislik|w)\b/],
  height: [/^(height|yukseklik|h)\b/],
  weight: [/^(net\s*)?(weight|agirlik|agir|mass|kutle)\b/, /^(unit\s*weight|birim\s*(agirlik|agir))\b/, /^kg$/],
  vol: [/^(volume|hacim)\b/],
  area: [/^(area|alan|boya\s*alani|paint\s*area)\b/],
  phase: [/^(phase|faz)\b/],
  finish: [/^(status|durum|imalat|finish|fabrication)\b/],
  material: [/^(material|malzeme|grade|kalite)\b/],
};
const P_ASM_MARK = [/^(assembly|asmbly|assy|asm\.?|montaj|cast\s*unit)\s*(pos|position|mark|poz|no\b|numara)/, /^(assembly|montaj)$/];
const P_PART_MARK = [/^(part|parca|single\s*part)\s*(pos|position|mark|poz|no\b|numara)/, /^(part|parca)$/];
const P_GEN_MARK = [/^(pos|position|mark|poz|pozisyon|isaret)\b/];
const KIND_FIELDS = {
  assembly: [['totW'], ['mark', [...P_ASM_MARK, ...P_GEN_MARK]], ['qty'], ['name'], ['profile'], ['length'], ['width'], ['height'], ['weight'], ['vol'], ['area'], ['phase'], ['finish']],
  part: [['totW'], ['mark', P_PART_MARK], ['amark', P_ASM_MARK], ['qty'], ['name'], ['profile'], ['material'], ['length'], ['width'], ['height'], ['weight'], ['vol'], ['area'], ['phase']],
  bolt: [['totW'], ['bstd', [/^(bolt\s*standard|standard|standart|norm|bolt\s*type|civata\s*(tipi|standardi))/]], ['bsize', [/^(size|cap|diameter|bolt\s*size|civata\s*capi|olcu|m)$/, /^(size|cap|diameter)\b/]], ['blen', [/^(length|boy|uzunluk|bolt\s*length)\b/]], ['bgrade', [/^(grade|kalite|class|sinif|mukavemet)/]], ['qty'], ['weight'], ['phase']],
};

function _unitOf(h) { const m = String(h).match(/[\[(]\s*([^\])]+)\s*[\])]/); return m ? _trLower(m[1]) : ''; }
function _cleanHeader(h) { return _trLower(String(h).replace(/[\[(][^\])]*[\])]/g, '').replace(/[:*]/g, '')).replace(/\s+/g, ' ').trim(); }

function _mapHeader(cells, kind) {
  const map = {}, used = new Set();
  for (const [f, own] of KIND_FIELDS[kind]) {
    const pats = own || F_COMMON[f];
    for (const pat of pats) {
      const i = cells.findIndex((c, k) => !used.has(k) && pat.test(_cleanHeader(c)));
      if (i >= 0) { map[f] = i; used.add(i); break; }
    }
  }
  return map;
}

function _detectLocale(values) {
  let comma = 0, dot = 0;
  for (const v of values) {
    if (typeof v === 'number') continue;
    const s = String(v).trim();
    if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s) || /^-?\d+,\d+$/.test(s)) comma++;
    else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s) || /^-?\d+\.\d+$/.test(s)) dot++;
  }
  return comma > dot ? 'tr' : 'en';
}
function _num(v, loc) {
  if (typeof v === 'number') return v;
  let s = String(v ?? '').trim().replace(/\s/g, '').replace(/[a-zA-Z²³%]+$/, '');
  if (!s) return NaN;
  if (loc === 'tr') s = s.replace(/\./g, '').replace(',', '.'); else s = s.replace(/,/g, '');
  const n = parseFloat(s);
  return isNaN(n) ? NaN : n;
}

function _splitLine(line, delim) {
  if (delim) {
    const out = []; let cur = '', q = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (c === '"') { if (q && line[i + 1] === '"') { cur += '"'; i++; } else q = !q; }
      else if (c === delim && !q) { out.push(cur); cur = ''; }
      else cur += c;
    }
    out.push(cur);
    return out.map(x => x.trim());
  }
  return line.trim().split(/\s{2,}|\t/).map(x => x.trim());
}

function parseListText(text, forceKind) {
  const lines = String(text).replace(/\r/g, '').split('\n');
  const sample = lines.slice(0, 80).join('\n');
  const counts = { '\t': (sample.match(/\t/g) || []).length, ';': (sample.match(/;/g) || []).length, ',': (sample.match(/,/g) || []).length };
  let delim = null;
  if (counts['\t'] > 10) delim = '\t'; else if (counts[';'] > 10) delim = ';'; else if (counts[','] > 30 && !/\d,\d/.test(sample.slice(0, 2000))) delim = ',';
  const rows = lines.map(l => /^[\s\-=_*.]+$/.test(l) ? [] : _splitLine(l, delim));
  const res = parseListRows(rows, { fixedWidth: !delim, forceKind, titleText: sample, rawLines: lines });
  res.delim = delim;
  return res;
}

function _findHeader(rows, kind) {
  let best = null;
  for (let i = 0; i < Math.min(rows.length, 80); i++) {
    const r = rows[i]; if (!r || r.length < 2) continue;
    const m = _mapHeader(r, kind);
    const key = kind === 'bolt' ? 'bsize' : 'mark';
    if (m[key] == null) continue;
    const score = Object.keys(m).length + 2 + (m.qty != null ? 1 : 0) + (kind === 'part' && m.amark != null ? 1 : 0) + (kind === 'bolt' && (m.bstd != null || m.blen != null) ? 1 : 0);
    if (!best || score > best.score) best = { i, m, score };
  }
  return best;
}

function parseListRows(rows, opts = {}) {
  const title = _trLower(opts.titleText || rows.slice(0, 10).map(r => (r || []).join(' ')).join(' '));
  const cand = {};
  for (const k of ['assembly', 'part', 'bolt']) cand[k] = _findHeader(rows, k);
  let kind = opts.forceKind;
  if (!kind) {
    if (cand.bolt && cand.bolt.score >= 4 && (/bolt|civata|cıvata/.test(title) || cand.bolt.m.bstd != null)) kind = 'bolt';
    else if (cand.part && cand.part.score >= 4 && (!cand.assembly || cand.part.score >= cand.assembly.score || /part\s*list|parca\s*listesi/.test(title))) kind = 'part';
    else kind = 'assembly';
  }
  const best = cand[kind];
  if (!best || best.score < 4) return { kind, rows: [], cols: {}, warnings: ['Başlık satırı bulunamadı (Poz / Assembly pos. / Part pos. / Size sütunu gerekli).'], headerIndex: -1 };
  const hdr = rows[best.i].slice(), map = best.m, hdrLen = hdr.length;
  const units = {};
  for (const f in map) units[f] = _unitOf(hdr[map[f]]);
  const next = rows[best.i + 1];
  if (next && next.length && next.every(c => /^[\[(]?[a-zA-Z0-9²³\/.]*[\])]?$/.test(String(c))) && next.some(c => /mm|kg|m2|m3|m²|m³|\bm\b|\bt\b/i.test(String(c)))) {
    for (const f in map) if (!units[f] && next[map[f]]) units[f] = _trLower(String(next[map[f]]).replace(/[\[\]()]/g, ''));
  }
  const raw = rows.slice(best.i + 1);
  const numF = ['qty', 'length', 'width', 'height', 'weight', 'totW', 'vol', 'area', 'blen'];
  const locVals = [];
  for (const r of raw) for (const f of numF) if (map[f] != null && r && r[map[f]] != null) locVals.push(r[map[f]]);
  const loc = _detectLocale(locVals);
  const textCols = ['name', 'profile', 'bstd', 'material'].map(f => map[f]).filter(x => x != null);
  const mid = textCols.length ? Math.min(...textCols) : -1;
  const keyF = kind === 'bolt' ? 'bsize' : 'mark';
  const lenU = (u) => /^m$/.test(u) ? 1000 : /^cm$/.test(u) ? 10 : 1;
  const wU = (u) => /^t$|^ton/.test(u) ? 1000 : 1;
  const vU = (u) => /mm3|mm³/.test(u) ? 1e-9 : /dm3|dm³|^l$/.test(u) ? 1e-3 : /cm3|cm³/.test(u) ? 1e-6 : 1;
  let labels = null;
  if (opts.fixedWidth && opts.rawLines) {
    labels = []; const re = /\S+(?: \S+)*/g; let m; const hl = opts.rawLines[best.i] || '';
    while ((m = re.exec(hl))) labels.push({ s: m.index, e: m.index + m[0].length });
    if (labels.length !== hdrLen) labels = null;
  }
  const data = [];
  for (let r of raw) {
    if (!r || !r.length || r.every(c => c === '' || c == null)) continue;
    if (/^(total|toplam|genel toplam|sum|grand)/.test(_trLower(r[0]))) continue;
    if (opts.fixedWidth && labels) {
      const line = opts.rawLines[best.i + 1 + raw.indexOf(r)] ?? '';
      const out = new Array(hdrLen).fill('');
      const re = /\S+(?: \S+)*/g; let m;
      while ((m = re.exec(line))) {
        const ts = m.index, te = ts + m[0].length;
        let bi = -1, bo = -1, bd = Infinity;
        labels.forEach((L, k) => {
          const ov = Math.min(te, L.e) - Math.max(ts, L.s);
          const d = Math.abs((ts + te) / 2 - (L.s + L.e) / 2);
          if (ov > bo || (ov === bo && d < bd)) { bo = ov; bd = d; bi = k; }
        });
        if (bo <= 0) { bi = labels.reduce((b, L, k) => Math.abs((ts + te) / 2 - (L.s + L.e) / 2) < Math.abs((ts + te) / 2 - (labels[b].s + labels[b].e) / 2) ? k : b, 0); }
        out[bi] = out[bi] ? out[bi] + ' ' + m[0] : m[0];
      }
      r = out;
    }
    const get = (f) => map[f] != null ? r[map[f]] : undefined;
    const key = String(get(keyF) ?? '').trim();
    if (!key || /^[-=_*]+$/.test(key)) continue;
    let qty = map.qty != null ? _num(get('qty'), loc) : 1;
    if (!(qty > 0)) continue;
    const row = {
      mark: key, qty,
      amark: String(get('amark') ?? '').trim(),
      name: String(get('name') ?? '').trim(),
      profile: String(get('profile') ?? '').trim(),
      material: String(get('material') ?? '').trim(),
      L: _num(get('length'), loc) * lenU(units.length || ''),
      W: _num(get('width'), loc) * lenU(units.width || ''),
      H: _num(get('height'), loc) * lenU(units.height || ''),
      weight: _num(get('weight'), loc) * wU(units.weight || ''),
      totW: _num(get('totW'), loc) * wU(units.totW || ''),
      vol: _num(get('vol'), loc) * vU(units.vol || 'm3'),
      area: _num(get('area'), loc),
      phase: String(get('phase') ?? '').trim(),
      finish: String(get('finish') ?? '').trim(),
    };
    if (kind === 'bolt') {
      const size = key.replace(/^m/i, 'M'), blen = _num(get('blen'), loc), grade = String(get('bgrade') ?? '').trim(), std = String(get('bstd') ?? '').trim();
      row.bsize = size; row.blen = blen; row.bgrade = grade; row.bstd = std;
      row.mark = (/^M/i.test(size) ? size.toUpperCase() : 'M' + size) + (blen > 0 ? 'x' + Math.round(blen) : '') + (grade ? ' ' + grade : '');
      row.name = 'Cıvata ' + row.mark + (std ? ' (' + std + ')' : '');
      row.L = blen;
    }
    data.push(row);
  }
  let weightIsTotal = false;
  if (map.weight != null && map.totW == null && /total|toplam/.test(_cleanHeader(hdr[map.weight]))) weightIsTotal = true;
  for (const d of data) {
    if (weightIsTotal) { d.totW = d.weight; d.weight = d.totW / d.qty; }
    if (!(d.weight > 0) && d.totW > 0) d.weight = d.totW / d.qty;
    if (kind === 'bolt' && !(d.weight > 0)) {
      const dmm = parseFloat(String(d.bsize).replace(/[^\d.]/g, '')) || 16, L = d.blen > 0 ? d.blen : 4 * dmm;
      d.weight = 7.85e-6 * (Math.PI / 4 * dmm * dmm * L + 1.9 * dmm * dmm * dmm); d.wEst = true;
    }
    if (!(d.totW > 0) && d.weight > 0) d.totW = d.weight * d.qty;
  }
  // aynı anahtar (parça listesinde poz + montaj) birleştir
  const agg = new Map();
  for (const d of data) {
    const k = _trLower(d.mark) + (kind === 'part' ? '|' + _trLower(d.amark) : '');
    if (!agg.has(k)) agg.set(k, Object.assign({}, d));
    else { const a = agg.get(k); a.totW = (a.totW || 0) + (d.totW || 0); a.qty += d.qty; a.weight = a.totW / a.qty; }
  }
  const out = [...agg.values()];
  const warnings = [];
  if (!out.length) warnings.push('Başlık bulundu ama satır okunamadı.');
  if (kind !== 'bolt' && map.weight == null && map.totW == null) warnings.push('Ağırlık sütunu yok; ağırlıklar IFC/hacimden alınacak.');
  if (kind === 'bolt' && out.some(d => d.wEst)) warnings.push('Cıvata ağırlıkları listede yok; çap ve boydan tahmin edildi.');
  if (map.qty == null) warnings.push('Adet sütunu yok; her satır 1 adet sayıldı.');
  if (kind === 'part' && map.amark == null) warnings.push('Parça listesinde montaj (Assembly pos.) sütunu yok; gevşek parça ayrımı yapılamaz.');
  return { kind, rows: out, cols: map, units, locale: loc, warnings, headerIndex: best.i, header: hdr };
}

// geriye dönük adlar
const parseAssemblyText = (t) => parseListText(t, 'assembly');
const parseAssemblyRows = (r, o) => parseListRows(r, Object.assign({}, o, { forceKind: 'assembly' }));

// Dosyayı oku → { satirlar:[{poz,ad,profil,boy,birim_kg,adet}], uyarilar:[], toplamKg }
async function listeDosyaOku(dosya) {
  const ad = (dosya.name || '').toLowerCase();
  let res;
  if (/\.(xlsx|xlsm|xls|ods)$/.test(ad)) {
    await kutuphane('xlsx');
    const wb = XLSX.read(await dosya.arrayBuffer(), { type: 'array' });
    let enIyi = null;
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '' });
      const r = parseAssemblyRows(rows.map(x => x.map(c => (typeof c === 'number' ? c : String(c ?? '').trim()))));
      if (!enIyi || r.rows.length > enIyi.rows.length) enIyi = r;
    }
    res = enIyi;
  } else {
    const buf = await dosya.arrayBuffer();
    let text = new TextDecoder('utf-8').decode(buf);
    if (text.includes('�')) text = new TextDecoder('windows-1254').decode(buf);
    res = parseAssemblyText(text);
  }
  const satirlar = (res.rows || []).map(d => ({
    poz: String(d.mark).trim().toUpperCase(),
    ad: d.name || '',
    profil: d.profile || '',
    boy: isFinite(d.L) && d.L > 0 ? Math.round(d.L) : null,
    birim_kg: isFinite(d.weight) && d.weight > 0 ? Math.round(d.weight * 100) / 100 : 0,
    adet: Math.round(d.qty)
  })).filter(s => s.poz && s.adet > 0);
  const uyarilar = (res.warnings || []).slice();
  const kesirli = (res.rows || []).filter(d => Math.abs(d.qty - Math.round(d.qty)) > 1e-6).map(d => d.mark);
  if (kesirli.length) uyarilar.push('Adedi tam sayı olmayan satırlar yuvarlandı: ' + kesirli.slice(0, 8).join(', '));
  const bar = satirlar.filter(s => s.poz.includes('|')).map(s => s.poz);
  if (bar.length) uyarilar.push('Poz adında | işareti var (kullanılamaz): ' + bar.join(', '));
  const kgsiz = satirlar.filter(s => !(s.birim_kg > 0)).map(s => s.poz);
  if (kgsiz.length) uyarilar.push(kgsiz.length + ' pozda ağırlık yok: ' + kgsiz.slice(0, 8).join(', ') + (kgsiz.length > 8 ? '…' : ''));
  return { satirlar, uyarilar, toplamKg: satirlar.reduce((a, s) => a + s.adet * s.birim_kg, 0) };
}
