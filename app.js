/* المنتجات بتتقرأ من products.xlsx على طول. مش محتاج تعدل هنا. */
(() => {
  'use strict';
  const $ = s => document.querySelector(s);
  const all = s => document.querySelectorAll(s);
  const esc = s => String(s).replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
  const t = v => v === undefined || v === null ? '' : String(v).trim();
  const norm = s => s.toLowerCase().replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[\u064b-\u0652\s\-.]+/g, '');
  const wa = msg => `https://wa.me/${CONFIG.whatsapp}?text=${encodeURIComponent(msg)}`;

  let products = [], byKey = new Map(), cat = '', limit = 48;
  const picked = {};
  let order = {};
  try { order = JSON.parse(localStorage.getItem('curaf-order')) || {}; } catch (e) {}

  function load(buf) {
    const wb = XLSX.read(buf);
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
    if (rows.length && !('اسم المنتج' in rows[0])) throw new Error('أسماء الأعمدة اتغيرت');
    products = rows.map((r, i) => ({
      i, code: t(r['الكود']), name: t(r['اسم المنتج']) || t(r['الاسم بالإنجليزي']), en: t(r['الاسم بالإنجليزي']),
      cat: t(r['القسم']) || 'منتجات أخرى', brand: t(r['الماركة']),
      sizes: t(r['المقاسات']).split(/[,،]/).map(t).filter(Boolean),
      price: Number(r['السعر']) || 0, img: t(r['الصورة']), show: t(r['ظاهر']) !== 'لا'
    })).filter(p => p.show && p.name);
    byKey = new Map();
    products.forEach(p => { p.id = p.code || p.en || p.name; (p.sizes.length ? p.sizes : ['']).forEach(z => byKey.set(p.id + '|' + z, [p, z])); });
    for (const k in order) if (!byKey.has(k)) delete order[k];
    const uniq = f => [...new Set(products.map(f).filter(Boolean))];
    $('#cats').innerHTML = ['', ...uniq(p => p.cat)].map(c => `<button data-c="${esc(c)}" aria-pressed="${c === cat}">${esc(c || 'الكل')}</button>`).join('');
    $('#brand').innerHTML = '<option value="">كل الماركات</option>' + uniq(p => p.brand).sort().map(b => `<option>${esc(b)}</option>`).join('');
    $('#total').textContent = products.length + ' صنف';
    $('#pick').hidden = true;
    grid(); sync();
  }

  const qty = (k, n) => `<div class="qty" data-k="${esc(k)}"><button data-d="1" aria-label="زوّد">+</button><input type="number" min="0" max="9999" value="${n}" aria-label="الكمية"><button data-d="-1" aria-label="قلّل">−</button></div>`;

  function card(p) {
    const z = picked[p.id] || p.sizes[0] || '', k = p.id + '|' + z;
    const img = p.img ? `<img loading="lazy" alt="${esc(p.name)}" src="images/${encodeURIComponent(p.img)}">` : esc(p.brand.split('/').pop().trim() || 'CURA');
    return `<div class="pic">${img}</div><div class="info"><h3>${esc(p.name)}</h3>` +
      (p.sizes.length ? `<div class="sizes">${p.sizes.map(s => `<button data-z="${esc(s)}" aria-pressed="${s === z}">${esc(s)}</button>`).join('')}</div>` : '') +
      (p.price ? `<div class="price">${p.price.toLocaleString('en')} ج.م</div>` : '') +
      (order[k] ? qty(k, order[k]) : `<button class="btn" data-add="${esc(k)}">أضف للطلب</button>`) + '</div>';
  }

  function grid() {
    const words = $('#q').value.split(/\s+/).map(norm).filter(Boolean), brand = $('#brand').value;
    const list = products.filter(p => {
      const hay = norm(p.name + p.en + p.brand + p.cat + p.code);
      return (!cat || p.cat === cat) && (!brand || p.brand === brand) && words.every(w => hay.includes(w));
    });
    $('#grid').innerHTML = list.slice(0, limit).map(p => `<li data-i="${p.i}">${card(p)}</li>`).join('');
    $('#more').hidden = list.length <= limit;
    $('#status').textContent = list.length ? '' : 'مفيش منتج بالاسم ده، ابعتلنا على الواتساب.';
  }

  function set(k, n) {
    n = Math.max(0, Math.min(9999, Math.floor(n) || 0));
    if (n) order[k] = n; else delete order[k];
    try { localStorage.setItem('curaf-order', JSON.stringify(order)); } catch (e) {}
    const p = byKey.get(k)[0], li = $(`#grid li[data-i="${p.i}"]`);
    if (li) li.innerHTML = card(p);
    sync();
  }

  function lines() {
    return Object.entries(order).map(([k, n]) => { const [p, z] = byKey.get(k); return { k, n, p, z }; });
  }

  function sync() {
    const l = lines();
    all('.count').forEach(c => c.textContent = l.length);
    $('.float').hidden = !l.length;
    $('#items').innerHTML = l.map(x => `<li>${esc(x.p.name)} ${esc(x.z)}${qty(x.k, x.n)}</li>`).join('') || '<li>لسه مضفتش أصناف.</li>';
    const total = l.reduce((s, x) => s + x.p.price * x.n, 0);
    $('#sum').textContent = total && l.every(x => x.p.price) ? `الإجمالي التقريبي: ${total.toLocaleString('en')} ج.م` : '';
  }

  document.addEventListener('click', e => {
    const b = e.target.closest('button');
    if (!b) return;
    if (b.dataset.add) set(b.dataset.add, 1);
    else if (b.dataset.d) { const k = b.closest('.qty').dataset.k; set(k, (order[k] || 0) + Number(b.dataset.d)); }
    else if (b.dataset.z) { const li = b.closest('li'), p = products.find(x => x.i == li.dataset.i); picked[p.id] = b.dataset.z; li.innerHTML = card(p); }
    else if ('c' in b.dataset) { cat = b.dataset.c; limit = 48; all('#cats button').forEach(x => x.setAttribute('aria-pressed', x === b)); grid(); }
    else if ('open' in b.dataset) $('#dlg').showModal();
    else if (b.id === 'shut') $('#dlg').close();
    else if (b.id === 'more') { limit += 48; grid(); }
  });
  document.addEventListener('change', e => { const q = e.target.closest('.qty'); if (q) set(q.dataset.k, +e.target.value); });
  $('#q').addEventListener('input', () => { limit = 48; grid(); });
  $('#brand').addEventListener('change', () => { limit = 48; grid(); });
  $('#order').addEventListener('submit', e => {
    e.preventDefault();
    const l = lines();
    if (!l.length) return;
    const msg = ['السلام عليكم، عايز أطلب:', ...l.map(x => `- [${x.p.code}] ${x.p.name} ${x.z}\u200f × ${x.n}`),
      'الصيدلية: ' + $('#pharmacy').value, 'المنطقة: ' + $('#area').value].join('\n');
    window.open(wa(msg), '_blank', 'noopener');
  });
  $('#pick input').addEventListener('change', async e => { try { load(await e.target.files[0].arrayBuffer()); } catch (x) { $('#status').textContent = 'الملف مش مقروء: ' + x.message; } });

  $('#hello').href = wa('السلام عليكم');
  $('#links').innerHTML = [`<a href="${wa('السلام عليكم')}" target="_blank" rel="noopener">واتساب</a>`,
    ...CONFIG.phones.map(n => `<a href="tel:+2${n}" dir="ltr">${n}</a>`),
    CONFIG.facebook && `<a href="${esc(CONFIG.facebook)}" target="_blank" rel="noopener">فيسبوك</a>`,
    `<span>${esc(CONFIG.address)}</span>`, CONFIG.hours && `<span>${esc(CONFIG.hours)}</span>`].filter(Boolean).join('');

  fetch('products.xlsx', { cache: 'no-cache' })
    .then(r => { if (!r.ok) throw new Error(); return r.arrayBuffer(); })
    .then(load)
    .catch(() => { $('#status').textContent = 'المنتجات مش ظاهرة. لو فاتح الموقع من جهازك، اختار الملف:'; $('#pick').hidden = location.protocol !== 'file:'; });
})();
