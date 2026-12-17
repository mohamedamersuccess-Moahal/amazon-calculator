/* Shared paste-from-Excel: tab-separated only, Arabic digits, header or type detection, preview with column picker */
(function(){
const AR = '٠١٢٣٤٥٦٧٨٩', FA = '۰۱۲۳۴۵۶۷۸۹';
function toNum(v){
  let s = String(v ?? '').trim(); if (!s) return NaN;
  s = s.replace(/[٠-٩]/g, d => AR.indexOf(d)).replace(/[۰-۹]/g, d => FA.indexOf(d)).replace(/٫/g,'.').replace(/[٬,]/g,'');
  s = s.replace(/(جنيه|ج\.م|ج|egp|le)/gi,'').trim();
  if (!/^-?\d+(\.\d+)?$/.test(s)) return NaN;
  return parseFloat(s);
}
const hasLetters = s => /[A-Za-z\u0600-\u06FF]/.test(String(s).replace(/(جنيه|ج)/g,'')) && isNaN(toNum(s));
function split(text){
  return String(text||'').split(/\r?\n/).map(l => l.replace(/\s+$/,'')).filter(l => l.trim())
    .map(l => l.split(/\t|؛/).map(c => c.trim()));
}
const HEAD = {
  code: /كود|رقم الصنف|code|sku/i,
  name: /الصنف|اسم|المنتج|البيان|الإسم|الاسم|item|name/i,
  qty: /الكمية|كمية|عدد|qty|quantity/i,
  price: /سعر الوحدة|السعر|سعر|س\.?بيع|price/i,
  cost: /جملة|تكلفة|cost/i,
  sale: /بيع|sale/i
};
function guess(rows, fields){
  const first = rows[0] || [];
  const isHeader = first.length > 1 && first.every(c => isNaN(toNum(c))) && first.some(c => Object.values(HEAD).some(r => r.test(c)));
  const map = {}; const notes = [];
  if (isHeader) {
    const used = new Set();
    const order = fields.includes('cost') ? ['code','name','qty','cost','price'] : ['code','name','qty','price'];
    for (const f of order) {
      if (!fields.includes(f)) continue;
      let re = HEAD[f]; if (f === 'price' && fields.includes('cost')) re = HEAD.sale;
      const i = first.findIndex((c, j) => !used.has(j) && re.test(c));
      if (i >= 0) { map[f] = i; used.add(i); }
    }
    return {header:true, map, notes};
  }
  const sample = rows.find(r => r.some(hasLetters)) || first;
  const ni = sample.findIndex(hasLetters);
  if (ni >= 0 && fields.includes('name')) map.name = ni;
  if (fields.includes('code')) { for (let j = 0; j < Math.max(ni,0); j++) if (/^\d+$/.test(String(sample[j]).trim())) { map.code = j; break; } }
  const nums = []; for (let j = (ni >= 0 ? ni+1 : 0); j < sample.length; j++) if (!isNaN(toNum(sample[j]))) nums.push(j);
  const numFields = fields.filter(f => ['qty','cost','price'].includes(f));
  numFields.forEach((f, k) => { if (nums[k] !== undefined) map[f] = nums[k]; });
  if (nums.length > numFields.length) notes.push('فيه ' + (nums.length - numFields.length) + ' عمود أرقام زيادة اتشال (اتأكد من اختيار الأعمدة تحت)');
  return {header:false, map, notes};
}
function build(rows, map, header, fields){
  const body = header ? rows.slice(1) : rows;
  return body.map(r => {
    const it = {};
    for (const f of fields) { const i = map[f]; const raw = i === undefined || i === '' ? '' : (r[i] ?? ''); it[f] = (f === 'code' || f === 'name') ? String(raw).trim() : toNum(raw); }
    const errs = [], warns = [];
    if (!it.name && !it.code) errs.push('مفيش اسم صنف');
    if (!(it.qty > 0)) errs.push('الكمية لازم تبقى أكبر من صفر'); else if (!Number.isInteger(it.qty)) errs.push('الكمية لازم تبقى عدد قطع صحيح');
    const pf = fields.includes('cost') ? 'cost' : 'price';
    if (!(it[pf] > 0)) errs.push(fields.includes('cost') ? 'سعر الجملة ناقص' : 'سعر الوحدة ناقص');
    if (it.qty > 0 && it[pf] > 0 && it.qty > it[pf]) warns.push('الكمية أكبر من السعر: اتأكد إن الكمية مش السعر');
    else if (it.qty > 100) warns.push('كمية كبيرة: اتأكد إنها مش السعر');
    return {it, errs, warns};
  });
}
function mount(box, opt){
  const fields = opt.fields, labels = opt.labels;
  box.replaceChildren();
  const hint = document.createElement('p'); hint.className = 'hint'; hint.textContent = opt.hint || 'انسخ الأعمدة من إكسل والصقها هنا، وبعدين اضغط معاينة. هتشوف البنود قبل ما تتضاف، وتقدر تغيّر كل عمود يروح فين.';
  const ta = document.createElement('textarea'); ta.placeholder = opt.placeholder || '';
  const row = document.createElement('div'); row.className = 'row';
  const bp = document.createElement('button'); bp.type = 'button'; bp.textContent = 'معاينة';
  row.append(bp);
  const pv = document.createElement('div'); pv.className = 'pv';
  box.append(hint, ta, row, pv);
  let rows = [], g = null;
  function render(){
    pv.replaceChildren(); if (!rows.length) return;
    const items = build(rows, g.map, g.header, fields);
    const maps = document.createElement('div'); maps.className = 'fields'; maps.style.marginTop = '12px';
    const cols = Math.max(...rows.map(r => r.length));
    const sample = (g.header ? rows[1] : rows[0]) || [];
    for (const f of fields) {
      const l = document.createElement('label'); l.textContent = labels[f];
      const s = document.createElement('select');
      s.append(new Option('مش موجود', ''));
      for (let j = 0; j < cols; j++) s.append(new Option('عمود ' + (j+1) + (g.header && rows[0][j] ? ' (' + rows[0][j] + ')' : (sample[j] ? ': ' + String(sample[j]).slice(0,18) : '')), String(j)));
      s.value = g.map[f] === undefined ? '' : String(g.map[f]);
      s.onchange = () => { if (s.value === '') delete g.map[f]; else g.map[f] = +s.value; render(); };
      l.append(s); maps.append(l);
    }
    pv.append(maps);
    for (const n of g.notes) { const p = document.createElement('p'); p.className = 'warn'; p.textContent = n; pv.append(p); }
    const wrap = document.createElement('div'); wrap.className = 'scroll';
    const t = document.createElement('table'); t.className = 'list';
    const hr = t.createTHead().insertRow(); for (const f of fields) { const th = document.createElement('th'); th.textContent = labels[f]; hr.append(th); } const thh = document.createElement('th'); thh.textContent = 'الحالة'; hr.append(thh);
    const tb = t.createTBody(); let ok = 0, q = 0, v = 0; const pf = fields.includes('cost') ? 'cost' : 'price';
    for (const x of items) {
      const tr = tb.insertRow(); if (x.errs.length) tr.className = 'bad';
      for (const f of fields) { const c = tr.insertCell(); const val = x.it[f]; c.textContent = (typeof val === 'number') ? (isNaN(val) ? '—' : String(val)) : (val || '—'); }
      const c = tr.insertCell(); c.textContent = x.errs.length ? 'مش هيتضاف: ' + x.errs.join('، ') : (x.warns.length ? 'تنبيه: ' + x.warns.join('، ') : 'تمام');
      if (!x.errs.length) { ok++; q += x.it.qty; v += x.it.qty * x.it[pf]; }
    }
    wrap.append(t); pv.append(wrap);
    const sum = document.createElement('p'); sum.className = 'hint'; sum.style.marginTop = '10px';
    sum.textContent = ok + ' بند هيتضاف · ' + q + ' قطعة · القيمة ' + new Intl.NumberFormat('en-US',{maximumFractionDigits:2}).format(v) + ' جنيه' + (items.length - ok ? ' · ' + (items.length - ok) + ' بند مرفوض' : '');
    pv.append(sum);
    const r2 = document.createElement('div'); r2.className = 'row';
    const ba = document.createElement('button'); ba.type = 'button'; ba.textContent = 'إضافة البنود'; ba.disabled = !ok;
    const br = document.createElement('button'); br.type = 'button'; br.className = 'ghost'; br.textContent = 'استبدال البنود الحالية'; br.disabled = !ok;
    const bc = document.createElement('button'); bc.type = 'button'; bc.className = 'ghost'; bc.textContent = 'إلغاء';
    const go = replace => { opt.onAdd(items.filter(x => !x.errs.length).map(x => x.it), replace); ta.value = ''; rows = []; render(); };
    ba.onclick = () => go(false); br.onclick = () => go(true); bc.onclick = () => { rows = []; render(); };
    r2.append(ba, br, bc); pv.append(r2);
  }
  bp.onclick = () => { rows = split(ta.value); if (!rows.length) return; g = guess(rows, fields); render(); };
}
window.MoahalPaste = {toNum, split, guess, build, mount};
})();
