// ===== VANILLA COLLECTION — APP.JS =====

let allProducts = [];
let orderItems = [];
let currentProduct = null;

// ===== INIT =====
document.addEventListener('DOMContentLoaded', () => {
  loadProducts();
  document.getElementById('searchInput').addEventListener('input', onSearch);
  document.getElementById('excelUpload').addEventListener('change', uploadExcel);
  document.getElementById('modalQty').addEventListener('input', updateModalPreview);
  document.getElementById('modalPrice').addEventListener('input', updateModalPreview);
});

// ===== PRODUCTS =====
async function loadProducts() {
  const res = await fetch('/api/products');
  allProducts = await res.json();
  renderCatalog(allProducts);
}

function renderCatalog(products) {
  const body = document.getElementById('catalogBody');
  document.getElementById('productCount').textContent = `${products.length} позиций`;

  if (!products.length) {
    body.innerHTML = `<tr class="empty-row"><td colspan="4">
      <div class="empty-state">
        <div class="empty-icon"><svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/></svg></div>
        <p>Загрузите Excel-файл с товарами</p>
        <p class="empty-hint">Поддерживаются колонки: Наименование, Артикул, Цена, Категория</p>
      </div>
    </td></tr>`;
    return;
  }

  body.innerHTML = products.map(p => `
    <tr>
      <td class="td-art">${p.article || '—'}</td>
      <td>${escapeHtml(p.name)}</td>
      <td class="td-price">${p.price ? formatNum(p.price) + ' ₸' : '—'}</td>
      <td class="td-action">
        <button class="btn-add-item" onclick="openAddModal(${p.id})" title="Добавить в заказ">+</button>
      </td>
    </tr>
  `).join('');
}

// ===== SEARCH =====
function onSearch(e) {
  const q = e.target.value.toLowerCase().trim();
  document.getElementById('searchClear').classList.toggle('visible', q.length > 0);
  if (!q) { renderCatalog(allProducts); return; }
  const filtered = allProducts.filter(p =>
    p.name.toLowerCase().includes(q) ||
    (p.article && p.article.toLowerCase().includes(q)) ||
    (p.category && p.category.toLowerCase().includes(q))
  );
  renderCatalog(filtered);
}

function clearSearch() {
  document.getElementById('searchInput').value = '';
  document.getElementById('searchClear').classList.remove('visible');
  renderCatalog(allProducts);
}

// ===== UPLOAD =====
async function uploadExcel(e) {
  const file = e.target.files[0];
  if (!file) return;
  const status = document.getElementById('uploadStatus');
  status.textContent = 'Загрузка...';

  const fd = new FormData();
  fd.append('file', file);

  try {
    const res = await fetch('/api/upload', { method: 'POST', body: fd });
    const data = await res.json();
    if (data.success) {
      status.textContent = `✓ ${data.count} товаров загружено`;
      showToast(`Загружено ${data.count} позиций`);
      await loadProducts();
      setTimeout(() => { status.textContent = ''; }, 4000);
    } else {
      status.textContent = '✗ ' + (data.error || 'Ошибка');
      showToast('Ошибка: ' + data.error, true);
    }
  } catch (err) {
    status.textContent = '✗ Ошибка сети';
  }
  e.target.value = '';
}

// ===== MODAL =====
function openAddModal(productId) {
  currentProduct = allProducts.find(p => p.id === productId);
  if (!currentProduct) return;

  document.getElementById('modalProductName').textContent = currentProduct.name;
  document.getElementById('modalQty').value = 1;
  document.getElementById('modalPrice').value = currentProduct.price || '';
  updateModalPreview();

  document.getElementById('modalOverlay').classList.add('open');
  setTimeout(() => document.getElementById('modalQty').select(), 80);
}

function closeModal() {
  document.getElementById('modalOverlay').classList.remove('open');
  currentProduct = null;
}

function updateModalPreview() {
  const qty = parseFloat(document.getElementById('modalQty').value) || 0;
  const price = parseFloat(document.getElementById('modalPrice').value) || 0;
  document.getElementById('modalTotalPreview').textContent = formatNum(qty * price) + ' ₸';
}

function confirmAdd() {
  if (!currentProduct) return;
  const qty = parseInt(document.getElementById('modalQty').value) || 1;
  const price = parseFloat(document.getElementById('modalPrice').value) || 0;

  // Check if already in order
  const existing = orderItems.find(i => i.id === currentProduct.id);
  if (existing) {
    existing.qty += qty;
    existing.price = price;
  } else {
    orderItems.push({
      id: currentProduct.id,
      name: currentProduct.name,
      article: currentProduct.article || '',
      qty,
      price
    });
  }

  closeModal();
  renderOrder();
  showToast(`${currentProduct.name.slice(0, 30)} добавлен`);
}

// ===== ORDER =====
function renderOrder() {
  const container = document.getElementById('orderItems');
  const empty = document.getElementById('orderEmpty');

  if (!orderItems.length) {
    container.innerHTML = '';
    container.appendChild(empty);
    updateTotals();
    return;
  }

  // Preserve empty div reference
  container.innerHTML = orderItems.map((item, idx) => `
    <div class="order-item">
      <div>
        <div class="order-item-name" title="${escapeHtml(item.name)}">${escapeHtml(item.name)}</div>
        ${item.article ? `<div class="order-item-art">${item.article}</div>` : ''}
      </div>
      <div class="qty-control">
        <button class="qty-btn" onclick="changeQty(${idx}, -1)">−</button>
        <input class="qty-input" type="number" min="1" value="${item.qty}" onchange="setQty(${idx}, this.value)">
        <button class="qty-btn" onclick="changeQty(${idx}, 1)">+</button>
      </div>
      <div class="order-item-price">${formatNum(item.price)} ₸</div>
      <div class="order-item-total">${formatNum(item.qty * item.price)} ₸</div>
      <button class="btn-remove" onclick="removeItem(${idx})">×</button>
    </div>
  `).join('');

  updateTotals();
}

function changeQty(idx, delta) {
  orderItems[idx].qty = Math.max(1, orderItems[idx].qty + delta);
  renderOrder();
}

function setQty(idx, val) {
  const q = parseInt(val);
  if (q > 0) orderItems[idx].qty = q;
  renderOrder();
}

function removeItem(idx) {
  orderItems.splice(idx, 1);
  renderOrder();
}

function clearOrder() {
  if (!orderItems.length) return;
  if (confirm('Очистить заказ?')) {
    orderItems = [];
    renderOrder();
  }
}

function updateTotals() {
  const commission = parseFloat(document.getElementById('commissionInput').value) || 0;
  const subtotal = orderItems.reduce((s, i) => s + i.qty * i.price, 0);
  const total = subtotal + commission;
  const totalQty = orderItems.reduce((s, i) => s + i.qty, 0);

  document.getElementById('totalItems').textContent = totalQty + ' шт.';
  document.getElementById('totalAmount').textContent = formatNum(total) + ' ₸';
  document.getElementById('totalWords').textContent = total > 0 ? numToWords(total) : '—';
}

// ===== GENERATE =====
async function generateOrder() {
  if (!orderItems.length) {
    showToast('Добавьте товары в заказ', true);
    return;
  }

  const commission = parseFloat(document.getElementById('commissionInput').value) || 0;
  const customer = document.getElementById('customerInput').value.trim();

  const btn = document.getElementById('btnGenerate');
  btn.textContent = 'Формирую...';
  btn.disabled = true;

  try {
    const res = await fetch('/api/generate-order', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ items: orderItems, customer, commission })
    });

    if (!res.ok) throw new Error('Ошибка сервера');

    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const filename = res.headers.get('Content-Disposition')?.match(/filename\*?=(?:UTF-8'')?(.+)/)?.[1] || 'zakas.xlsx';
    const a = document.createElement('a');
    a.href = url;
    a.download = decodeURIComponent(filename);
    a.click();
    URL.revokeObjectURL(url);
    showToast('Заказ сформирован и скачан');
  } catch (e) {
    showToast('Ошибка при формировании', true);
  }

  btn.innerHTML = `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg> Сформировать заказ (XLSX)`;
  btn.disabled = false;
}

// ===== UTILS =====
function formatNum(n) {
  return Math.round(n).toLocaleString('ru-RU');
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

let toastTimer;
function showToast(msg, isError = false) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.style.borderColor = isError ? '#c0392b' : '';
  t.style.color = isError ? '#e74c3c' : '';
  t.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove('show'), 2800);
}

// Russian number to words (for total in words display)
function numToWords(n) {
  const ones = ['','один','два','три','четыре','пять','шесть','семь','восемь','девять',
    'десять','одиннадцать','двенадцать','тринадцать','четырнадцать','пятнадцать',
    'шестнадцать','семнадцать','восемнадцать','девятнадцать'];
  const tens = ['','','двадцать','тридцать','сорок','пятьдесят','шестьдесят','семьдесят','восемьдесят','девяносто'];
  const hundreds = ['','сто','двести','триста','четыреста','пятьсот','шестьсот','семьсот','восемьсот','девятьсот'];
  const thousandsF = ['','одна','две','три','четыре','пять','шесть','семь','восемь','девять',
    'десять','одиннадцать','двенадцать','тринадцать','четырнадцать','пятнадцать',
    'шестнадцать','семнадцать','восемнадцать','девятнадцать'];

  function three(n, fem) {
    if (!n) return '';
    const parts = [];
    const h = Math.floor(n/100);
    const r = n%100;
    if (h) parts.push(hundreds[h]);
    if (r < 20) { if (r) parts.push((fem ? thousandsF : ones)[r]); }
    else { parts.push(tens[Math.floor(r/10)]); if (r%10) parts.push((fem ? thousandsF : ones)[r%10]); }
    return parts.join(' ');
  }

  n = Math.round(n);
  if (!n) return 'Ноль тенге 00 тиын';

  const parts = [];
  const M = Math.floor(n/1000000);
  const T = Math.floor((n%1000000)/1000);
  const R = n%1000;

  if (M) {
    const s = three(M);
    parts.push(s + ' ' + (M%100>=11&&M%100<=19?'миллионов':M%10===1?'миллион':M%10<=4?'миллиона':'миллионов'));
  }
  if (T) {
    const s = three(T, true);
    parts.push(s + ' ' + (T%100>=11&&T%100<=19?'тысяч':T%10===1?'тысяча':T%10<=4?'тысячи':'тысяч'));
  }
  if (R) parts.push(three(R));

  let result = parts.join(' ').trim();
  const r10 = n%10, r100 = n%100;
  const tengeWord = (r100>=11&&r100<=19)?'тенге':(r10===1?'тенге':r10<=4?'тенге':'тенге');
  result = result.charAt(0).toUpperCase() + result.slice(1) + ' ' + tengeWord + ' 00 тиын';
  return result;
}

// Close modal on Escape
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') closeModal();
});
