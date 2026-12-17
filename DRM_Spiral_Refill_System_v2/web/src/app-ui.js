export function mountSpiralDesk() {
const root = document.querySelector('#app');
const state = { file: null, rows: [], headers: [], result: null };
let xlsxModule;

async function loadXlsx() {
  if (!xlsxModule) xlsxModule = await import('xlsx');
  return xlsxModule;
}

root.innerHTML = `
  <main class="shell">
    <header class="hero">
      <div class="hero-mark">DRM</div>
      <div>
        <p class="eyebrow">إدارة وإعادة تعبئة</p>
        <h1>دفتر الحلزونات</h1>
        <p class="lead">مبيعات واضحة، وتعبئة أسهل. ارفع التقرير وحدد فترة التعبئة.</p>
      </div>
      <button id="language-toggle" class="language-toggle" type="button">English</button>
    </header>

    <section class="panel upload-panel">
      <div class="section-title"><span class="step">١</span><div><h2>رفع التقرير</h2></div></div>
      <label class="dropzone" id="dropzone" for="file-input">
        <span class="upload-icon" aria-hidden="true">↑</span>
        <strong id="upload-title">اختر ملف Excel أو CSV</strong>
        <span id="upload-meta">الصيغ المدعومة: XLS، XLSX، XLSM، CSV</span>
        <input id="file-input" type="file" accept=".xls,.xlsx,.xlsm,.csv" />
      </label>
      <div id="file-status" class="file-status" role="status"></div>
    </section>

    <section class="panel">
      <div class="section-title"><span class="step">٢</span><div><h2>تحديد فترة التعبئة</h2><p>اختر وقت التعبئة السابقة والحالية لحساب المبيعات بينهما.</p></div></div>
      <div class="date-grid">
        <div class="date-field"><label for="start-date">تاريخ آخر تعبئة</label><div class="date-control"><input id="start-date" class="date-text" type="text" inputmode="numeric" placeholder="DD/MM/YYYY" maxlength="10" autocomplete="off" /><button id="start-date-picker" class="date-picker-button" type="button" aria-label="اختيار التاريخ">▦</button><input id="start-date-native" class="native-date-source" type="date" tabindex="-1" aria-hidden="true" /></div></div>
        <label>وقت آخر تعبئة<input id="start-time" type="text" inputmode="numeric" placeholder="HH:MM" value="08:00" maxlength="5" /></label>
        <div class="date-field"><label for="end-date">تاريخ التعبئة الحالية</label><div class="date-control"><input id="end-date" class="date-text" type="text" inputmode="numeric" placeholder="DD/MM/YYYY" maxlength="10" autocomplete="off" /><button id="end-date-picker" class="date-picker-button" type="button" aria-label="اختيار التاريخ">▦</button><input id="end-date-native" class="native-date-source" type="date" tabindex="-1" aria-hidden="true" /></div></div>
        <label>وقت التعبئة الحالية<input id="end-time" type="text" inputmode="numeric" placeholder="HH:MM" value="17:00" maxlength="5" /></label>
      </div>
      <button id="calculate" class="primary" type="button" disabled>حساب المبيعات</button>
      <div id="error" class="error" role="alert"></div>
    </section>

    <section id="results" class="results" hidden></section>
    <footer>© جميع الحقوق محفوظة</footer>
  </main>`;

const $ = (selector) => document.querySelector(selector);
const input = $('#file-input');
const dropzone = $('#dropzone');
function setUiText(selector, value) {
  const element = $(selector);
  element.textContent = value;
  applyLanguage(element);
}
const translations = [
  ['جميع الحقوق محفوظة', 'All rights reserved'],
  ['إدارة وإعادة تعبئة', 'Refill Management'],
  ['دفتر الحلزونات', 'Spiral Desk'],
  ['مبيعات واضحة، وتعبئة أسهل. ارفع التقرير وحدد فترة التعبئة.', 'Clear sales, easier refills. Upload your report and choose a refill period.'],
  ['رفع التقرير', 'Upload report'],
  ['اختر ملف Excel أو CSV', 'Choose an Excel or CSV file'],
  ['الصيغ المدعومة:', 'Supported formats:'],
  ['تحديد فترة التعبئة', 'Set the refill period'],
  ['اختر وقت التعبئة السابقة والحالية لحساب المبيعات بينهما.', 'Choose the previous and current refill times to calculate sales between them.'],
  ['تاريخ آخر تعبئة', 'Previous refill date'],
  ['وقت آخر تعبئة', 'Previous refill time'],
  ['تاريخ التعبئة الحالية', 'Current refill date'],
  ['وقت التعبئة الحالية', 'Current refill time'],
  ['حساب المبيعات', 'Calculate sales'],
  ['١', '1'],
  ['٢', '2'],
  ['الملف لا يحتوي على صفوف معاملات.', 'The file contains no transaction rows.'],
  ['الأعمدة الناقصة:', 'Missing columns:'],
  ['معاملة', 'transactions'],
  ['تم تحميل الملف بنجاح', 'File uploaded successfully'],
  ['تعذر قراءة الملف.', 'Could not read the file.'],
  ['تعذرت قراءة الملف.', 'Could not read the file.'],
  ['وقت التعبئة الحالية لازم يكون بعد آخر تعبئة.', 'The current refill time must be after the previous refill time.'],
  ['مباع', 'Sold'],
  ['مفيش مبيعات', 'No sales'],
  ['النتيجة', 'Results'],
  ['تفاصيل كل حلزون', 'Spiral details'],
  ['سعر الوحدة ظاهر مرة واحدة، والكمية في عمود مستقل.', 'Unit price is shown once, with quantity in a separate column.'],
  ['تخصيص وتصدير Excel', 'Customize and export Excel'],
  ['تخصيص تقرير الإكسل', 'Customize your Excel report'],
  ['حدد شكل التقرير ولغته والأوراق المطلوبة.', 'Choose the report style, language, and sheets to include.'],
  ['لغة التقرير', 'Report language'],
  ['العربية', 'Arabic'],
  ['الإنجليزية', 'English'],
  ['ألوان التقرير', 'Report colors'],
  ['أزرق بحري', 'Ocean blue'],
  ['أخضر هادئ', 'Soft green'],
  ['وردي داكن', 'Berry'],
  ['محتوى الملف', 'Workbook contents'],
  ['ملخص الحلزونات', 'Spiral summary'],
  ['المبيعات المحسوبة', 'Counted sales'],
  ['المعاملات المستبعدة', 'Excluded transactions'],
  ['إلغاء', 'Cancel'],
  ['تصدير التقرير', 'Export report'],
  ['إغلاق', 'Close'],
  ['حدد ورقة واحدة على الأقل للتصدير.', 'Select at least one sheet to export.'],
  ['تعذر إنشاء ملف الإكسل.', 'Could not create the Excel file.'],
  ['معاملة سعرها ينتهي بـ .00؛ مش هتظهر تحت رقم حلزون محدد.', 'transaction(s) end in .00 and cannot be assigned to a specific spiral.'],
  ['مفيش مبيعات اتطابقت مع فترة التعبئة المختارة. تفاصيل المعاملات وأسباب استبعادها ظاهرة بالأسفل.', 'No sales matched the selected refill period. Transaction details and exclusion reasons are shown below.'],
  ['القطع المباعة', 'Items sold'],
  ['حلزونات عليها مبيعات', 'Spirals with sales'],
  ['المرتجعات', 'Refunds'],
  ['المعاملات المستبعدة', 'Excluded transactions'],
  ['الحلزون', 'Spiral'],
  ['المباع', 'Sold quantity'],
  ['سعر القطعة', 'Unit price'],
  ['المرتجع', 'Refund quantity'],
  ['الحالة', 'Status'],
  ['لا توجد حلزونات معروفة في الملف.', 'No known spirals were found in the file.'],
  ['تفاصيل المعاملات المحسوبة (', 'Counted transactions ('],
  ['المعاملات المستبعدة وأسبابها (', 'Excluded transactions and reasons ('],
  ['لا توجد معاملات لعرضها.', 'No transactions to display.'],
  ['Outside selected date/time range', 'خارج نطاق التاريخ والوقت المحدد'],
  ['Status is not Approved', 'الحالة ليست Approved'],
  ['Voided transaction', 'معاملة ملغاة'],
  ['Voided transaction pair – matched card, amount and RRN', 'زوج معاملات ملغى – تطابق رقم البطاقة والمبلغ وRRN'],
  ['Refund/reversal/cancel/return type or Is Void = Yes', 'نوع المعاملة مرتجع أو عكس أو إلغاء أو إرجاع، أو Is Void = Yes'],
  ['Invalid or zero amount', 'المبلغ غير صالح أو يساوي صفرًا'],
  ['Exclusion Reason', 'سبب الاستبعاد']
];
let language = 'ar';
const languagePairs = {
  en: [...translations].sort(([a], [b]) => b.length - a.length),
  ar: [...translations].map(([ar, en]) => [en, ar]).sort(([a], [b]) => b.length - a.length)
};

function applyLanguage(container = root) {
  const toEnglish = language === 'en';
  const pairs = languagePairs[language];
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT);
  let node;
  while ((node = walker.nextNode())) {
    let value = node.nodeValue;
    for (const [from, to] of pairs) value = value.replaceAll(from, to);
    if (toEnglish) value = value.replaceAll('،', ',');
    if (value !== node.nodeValue) node.nodeValue = value;
  }
  const localizedElements = [
    ...(container.matches?.('[placeholder], [title], [aria-label]') ? [container] : []),
    ...container.querySelectorAll('[placeholder], [title], [aria-label]')
  ];
  for (const element of localizedElements) {
    for (const attribute of ['placeholder', 'title', 'aria-label']) {
      if (!element.hasAttribute(attribute)) continue;
      let value = element.getAttribute(attribute);
      for (const [from, to] of pairs) value = value.replaceAll(from, to);
      if (toEnglish) value = value.replaceAll('،', ',');
      if (value !== element.getAttribute(attribute)) element.setAttribute(attribute, value);
    }
  }
  if (container !== root) return;
  document.documentElement.lang = language;
  document.documentElement.dir = toEnglish ? 'ltr' : 'rtl';
  document.title = toEnglish ? 'Spiral Desk | DRM' : 'DRM | دفتر الحلزونات';
  $('#language-toggle').textContent = toEnglish ? 'العربية' : 'English';
}

$('#language-toggle').addEventListener('click', () => {
  language = language === 'ar' ? 'en' : 'ar';
  try { localStorage.setItem('drm-language', language); } catch {}
  applyLanguage();
});
try {
  const savedLanguage = localStorage.getItem('drm-language');
  if (savedLanguage === 'en') language = 'en';
} catch {}
applyLanguage();

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (char) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[char]);
}

function amountNumber(value) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const normalized = String(value ?? '').trim().replace(/[,$\s]/g, '');
  if (!normalized) return NaN;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : NaN;
}

function spiralFromAmount(value) {
  const cents = Math.round(Math.abs(Number(value)) * 100);
  return cents % 100;
}

function normalizeId(value) {
  if (value === null || value === undefined) return '';
  return String(value).trim().replace(/\.0$/, '');
}

function excelSerialDate(value) {
  const d = xlsxModule.SSF.parse_date_code(value);
  if (!d) return null;
  return new Date(d.y, d.m - 1, d.d, d.H, d.M, Math.floor(d.S));
}

function datePart(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  if (typeof value === 'number' && value > 0) {
    const d = excelSerialDate(value);
    return d ? new Date(d.getFullYear(), d.getMonth(), d.getDate()) : null;
  }
  const parsed = new Date(String(value ?? '').trim());
  return Number.isNaN(parsed.getTime()) ? null : new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
}

function timeParts(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return [value.getHours(), value.getMinutes(), value.getSeconds()];
  if (typeof value === 'number' && value >= 0 && value < 1) {
    const seconds = Math.round(value * 86400);
    return [Math.floor(seconds / 3600) % 24, Math.floor((seconds % 3600) / 60), seconds % 60];
  }
  const match = String(value ?? '').trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  return match ? [Number(match[1]), Number(match[2]), Number(match[3] || 0)] : null;
}

function transactionDateTime(row) {
  const date = datePart(row.Date);
  const time = timeParts(row.Time);
  if (!date || !time) return null;
  date.setHours(time[0], time[1], time[2], 0);
  return date;
}

function dateTimeFromInputs(dateSelector, timeSelector) {
  const date = $(dateSelector).value.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  const time = $(timeSelector).value.trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!date || !time) return null;
  const day = Number(date[1]), month = Number(date[2]), year = Number(date[3]);
  const hour = Number(time[1]), minute = Number(time[2]), second = Number(time[3] || 0);
  if (month < 1 || month > 12 || hour > 23 || minute > 59 || second > 59) return null;
  const value = new Date(year, month - 1, day, hour, minute, second);
  return value.getFullYear() === year && value.getMonth() === month - 1 && value.getDate() === day ? value : null;
}

function approved(row) { return String(row.Status ?? '').trim().toLowerCase() === 'approved'; }
function isVoid(row) { return ['true', '1'].includes(String(row['Is Void'] ?? '').trim().toLowerCase()); }
function isNotVoid(row) { return ['yes', 'no', 'false', '0', 'nan', ''].includes(String(row['Is Void'] ?? '').trim().toLowerCase()); }
function isRefundType(row) {
  const voidValue = String(row['Is Void'] ?? '').trim().toLowerCase();
  // Some terminals identify a refund only by a negative amount and leave
  // Transaction Type blank or set it to a generic value such as Sale.
  const amount = amountNumber(row.Amount);
  return voidValue === 'yes' || (Number.isFinite(amount) && amount < 0) ||
    /refund|reversal|return|credit|chargeback/i.test(String(row['Transaction Type'] ?? ''));
}
function isSaleType(row) { return !isRefundType(row) && !/void|cancel/i.test(String(row['Transaction Type'] ?? '')); }

function findVoidPairs(rows) {
  const paired = new Set();
  const groups = new Map();
  for (let i = 0; i < rows.length; i += 1) {
    const row = rows[i];
    const tid = normalizeId(row.TID), pan = normalizeId(row.PAN), rrn = normalizeId(row.RRN);
    const amount = amountNumber(row.Amount);
    if (!tid || !pan || !rrn || !Number.isFinite(amount)) continue;
    const signature = [tid, pan, rrn, Math.round(amount * 100)].join('|');
    if (!groups.has(signature)) groups.set(signature, []);
    groups.get(signature).push(i);
  }
  // DRM can place the void and its original transaction far apart in the
  // export, so match by transaction identifiers across the whole report.
  for (const indices of groups.values()) {
    const voidIndices = indices.filter((index) => isVoid(rows[index]));
    const saleIndices = indices.filter((index) => !isVoid(rows[index]));
    const pairCount = Math.min(voidIndices.length, saleIndices.length);
    for (let i = 0; i < pairCount; i += 1) {
      paired.add(voidIndices[i]);
      paired.add(saleIndices[i]);
    }
  }
  return paired;
}

function parseFile(file) {
  const reader = new FileReader();
  reader.onload = async () => {
    try {
      const XLSX = await loadXlsx();
      const bytes = new Uint8Array(reader.result);
      const prefix = new TextDecoder().decode(bytes.subarray(0, Math.min(bytes.length, 1024)));
      const isHtml = /^\s*(?:\uFEFF)?<(?:!doctype\s+html|html)\b/i.test(prefix);
      let matrix;
      if (isHtml) {
        // DRM downloads an HTML table with an .xls name. Excel's locale-sensitive
        // date conversion swaps day and month for dates such as 10/12/2026.
        const htmlDocument = new DOMParser().parseFromString(new TextDecoder().decode(bytes), 'text/html');
        const table = htmlDocument.querySelector('table');
        if (!table) throw new Error('No data table found in the HTML report.');
        matrix = [...table.querySelectorAll('tr')].map((row) =>
          [...row.querySelectorAll('th, td')].map((cell) => cell.textContent.trim())
        ).filter((row) => row.length);
      } else {
        const workbook = XLSX.read(bytes, { type: 'array', cellDates: true });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
      }
      if (matrix.length < 2) throw new Error('الملف لا يحتوي على صفوف معاملات.');
      const headers = matrix[0].map((value) => String(value).trim());
      const rows = matrix.slice(1).filter((cells) => cells.some((cell) => cell !== '')).map((cells) =>
        Object.fromEntries(headers.map((header, index) => {
          const value = cells[index] ?? '';
          if (isHtml && header === 'Date') {
            const match = String(value).trim().match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
            if (match) return [header, new Date(Number(match[3]), Number(match[2]) - 1, Number(match[1]))];
          }
          return [header, value];
        }))
      );
      const required = ['Amount', 'Date', 'Time', 'Status', 'Is Void', 'Transaction Type', 'TID', 'PAN', 'RRN'];
      const missing = required.filter((header) => !headers.includes(header));
      if (missing.length) throw new Error(`الأعمدة الناقصة: ${missing.join('، ')}`);
      state.file = file;
      state.rows = rows;
      state.headers = headers;
      state.result = null;
      $('#upload-title').textContent = file.name;
      setUiText('#upload-meta', `${rows.length.toLocaleString('en-US')} معاملة · ${formatBytes(file.size)}`);
      setUiText('#file-status', 'تم تحميل الملف بنجاح');
      $('#file-status').className = 'file-status success';
      $('#calculate').disabled = false;
      $('#error').textContent = '';
      $('#results').hidden = true;
    } catch (error) {
      $('#file-status').textContent = '';
      setUiText('#error', error.message || 'تعذر قراءة الملف.');
    }
  };
  reader.onerror = () => setUiText('#error', 'تعذرت قراءة الملف.');
  reader.readAsArrayBuffer(file);
}

function formatBytes(bytes) {
  return bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(1)} KB` : `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

function priceList(rows, absolute = false) {
  const prices = [...new Set(rows.map((row) => (absolute ? Math.abs(amountNumber(row.Amount)) : amountNumber(row.Amount)).toFixed(2)))].sort((a, b) => Number(a) - Number(b));
  return prices.join('، ');
}

function calculate() {
  $('#error').textContent = '';
  const start = dateTimeFromInputs('#start-date', '#start-time');
  const end = dateTimeFromInputs('#end-date', '#end-time');
  if (!start || !end || start >= end) { setUiText('#error', 'وقت التعبئة الحالية لازم يكون بعد آخر تعبئة.'); return; }

  const { rows } = state;
  const voidPairs = findVoidPairs(rows);
  const transactions = rows.map((row, index) => ({
    row, index, datetime: transactionDateTime(row), amount: amountNumber(row.Amount)
  }));
  const included = [];
  const refunds = [];
  const excluded = [];
  const reasons = new Map();

  for (const tx of transactions) {
    const { row, index, datetime, amount } = tx;
    const inPeriod = datetime && datetime >= start && datetime <= end;
    const goodAmount = Number.isFinite(amount) && amount > 0;
    let reason = '';
    if (!inPeriod) reason = 'Outside selected date/time range';
    else if (!approved(row)) reason = 'Status is not Approved';
    else if (!isNotVoid(row)) reason = 'Voided transaction';
    else if (voidPairs.has(index)) reason = 'Voided transaction pair – matched card, amount and RRN';
    else if (!isSaleType(row)) reason = 'Refund/reversal/cancel/return type or Is Void = Yes';
    else if (!goodAmount) reason = 'Invalid or zero amount';
    if (reason) { reasons.set(index, reason); excluded.push({ ...row, 'Exclusion Reason': reason }); }
    if (inPeriod && approved(row) && isNotVoid(row) && !voidPairs.has(index) && isSaleType(row) && goodAmount) included.push(row);
    if (inPeriod && approved(row) && isNotVoid(row) && !voidPairs.has(index) && isRefundType(row) && Number.isFinite(amount) && amount !== 0) refunds.push(row);
  }

  const knownSpirals = new Set();
  for (const { row, index, amount } of transactions) {
    if (!approved(row) || !isNotVoid(row)) continue;
    if (voidPairs.has(index)) continue;
    if (isSaleType(row) && Number.isFinite(amount) && amount > 0) knownSpirals.add(spiralFromAmount(amount));
    if (isRefundType(row) && Number.isFinite(amount) && amount !== 0) knownSpirals.add(spiralFromAmount(Math.abs(amount)));
  }
  knownSpirals.delete(0);

  const summary = [...knownSpirals].sort((a, b) => a - b).map((spiral) => {
    const sales = included.filter((row) => spiralFromAmount(amountNumber(row.Amount)) === spiral);
    const returns = refunds.filter((row) => spiralFromAmount(Math.abs(amountNumber(row.Amount))) === spiral);
    const quantitiesByPrice = new Map();
    for (const sale of sales) {
      const price = amountNumber(sale.Amount).toFixed(2);
      quantitiesByPrice.set(price, (quantitiesByPrice.get(price) || 0) + 1);
    }
    const returnedByPrice = new Map();
    for (const refund of returns) {
      const price = Math.abs(amountNumber(refund.Amount)).toFixed(2);
      returnedByPrice.set(price, (returnedByPrice.get(price) || 0) + 1);
    }
    const prices = [...new Set([...quantitiesByPrice.keys(), ...returnedByPrice.keys()])]
      .sort((a, b) => Number(a) - Number(b));
    const netSoldByPrice = new Map(prices.map((price) => [
      price,
      Math.max(0, (quantitiesByPrice.get(price) || 0) - (returnedByPrice.get(price) || 0))
    ]));
    const netSoldQuantity = [...netSoldByPrice.values()].reduce((total, quantity) => total + quantity, 0);
    const formatPriceCounts = (counts) => prices.map((price) => counts.get(price) || 0).join('\n');
    return {
      Spiral: String(spiral).padStart(2, '0'),
      'Sold Quantity': netSoldQuantity,
      'Sold by Price': formatPriceCounts(netSoldByPrice),
      'Unit Price': prices.join('\n') || '—',
      'Refund Quantity': returns.length,
      'Refund by Price': formatPriceCounts(returnedByPrice),
      Status: netSoldQuantity ? 'Sold' : 'No sales'
    };
  });
  const includedView = included.map((row) => ({ ...row, Spiral: spiralFromAmount(amountNumber(row.Amount)), Amount: amountNumber(row.Amount) }));
  state.result = {
    summary, included: includedView, excluded, start, end,
    includedCount: included.length, refundCount: refunds.length,
    zeroSpiralCount: included.filter((row) => spiralFromAmount(amountNumber(row.Amount)) === 0).length
  };
  renderResults();
}

function renderPriceCounts(value, total) {
  if (!value || !value.includes('\n')) return `<span class="quantity-total">${total}</span>`;
  return `<div class="quantity-list">${value.split('\n').map((quantity) => `<span>${escapeHtml(quantity)}</span>`).join('')}</div>`;
}

function renderPriceLines(value) {
  if (!value || !value.includes('\n')) return escapeHtml(value || '—');
  return `<div class="price-list">${value.split('\n').map((price) => `<span>${escapeHtml(price)}</span>`).join('')}</div>`;
}

function renderResults() {
  const result = state.result;
  const resultNode = $('#results');
  const rows = result.summary.map((row) => `<tr>
    <td class="spiral-cell">${escapeHtml(row.Spiral)}</td>
    <td class="sold-cell">${renderPriceCounts(row['Sold by Price'], row['Sold Quantity'])}</td>
    <td class="price-cell">${renderPriceLines(row['Unit Price'])}</td>
    <td class="refund-cell">${renderPriceCounts(row['Refund by Price'], row['Refund Quantity'])}</td>
    <td><span class="status ${row.Status === 'Sold' ? 'status-sold' : 'status-empty'}">${row.Status === 'Sold' ? 'مباع' : 'مفيش مبيعات'}</span></td>
  </tr>`).join('');
  resultNode.innerHTML = `
    <div class="results-heading"><div><p class="eyebrow">النتيجة</p><h2>تفاصيل كل حلزون</h2><p class="result-note">سعر الوحدة ظاهر مرة واحدة، والكمية في عمود مستقل.</p></div><button id="download" class="secondary" type="button">تخصيص وتصدير Excel</button></div>
    <dialog id="export-dialog" class="export-dialog">
      <form id="export-form">
        <div class="export-dialog-heading"><div><p class="eyebrow">Excel</p><h2>تخصيص تقرير الإكسل</h2><p>حدد شكل التقرير ولغته والأوراق المطلوبة.</p></div><button id="export-close" class="icon-button" type="button" aria-label="إغلاق">×</button></div>
        <label class="export-language">لغة التقرير
          <select id="export-language"><option value="ar">العربية</option><option value="en">الإنجليزية</option></select>
        </label>
        <fieldset class="theme-picker"><legend>ألوان التقرير</legend>
          <label class="theme-option"><input type="radio" name="export-theme" value="ocean" checked /><span class="theme-swatches ocean-swatches"><i></i><i></i></span><span>أزرق بحري</span></label>
          <label class="theme-option"><input type="radio" name="export-theme" value="green" /><span class="theme-swatches green-swatches"><i></i><i></i></span><span>أخضر هادئ</span></label>
          <label class="theme-option"><input type="radio" name="export-theme" value="berry" /><span class="theme-swatches berry-swatches"><i></i><i></i></span><span>وردي داكن</span></label>
        </fieldset>
        <fieldset class="sheet-picker"><legend>محتوى الملف</legend>
          <label><input type="checkbox" name="export-sheet" value="summary" checked /> ملخص الحلزونات</label>
          <label><input type="checkbox" name="export-sheet" value="sales" checked /> المبيعات المحسوبة</label>
          <label><input type="checkbox" name="export-sheet" value="excluded" checked /> المعاملات المستبعدة</label>
        </fieldset>
        <p id="export-error" class="error" role="alert"></p>
        <div class="export-actions"><button id="export-cancel" class="secondary" type="button">إلغاء</button><button class="primary export-submit" type="submit">تصدير التقرير</button></div>
      </form>
    </dialog>
    ${result.zeroSpiralCount ? `<p class="notice">${language === 'ar' ? `${result.zeroSpiralCount} معاملة سعرها ينتهي بـ .00؛ مش هتظهر تحت رقم حلزون محدد.` : `${result.zeroSpiralCount} transactions have amounts ending in .00 and cannot be assigned to a specific spiral.`}</p>` : ''}
    ${result.includedCount === 0 ? '<p class="notice">مفيش مبيعات اتطابقت مع فترة التعبئة المختارة. تفاصيل المعاملات وأسباب استبعادها ظاهرة بالأسفل.</p>' : ''}
    <div class="metrics">
      <article><span>القطع المباعة</span><strong>${result.includedCount.toLocaleString('en-US')}</strong></article>
      <article><span>حلزونات عليها مبيعات</span><strong>${result.summary.filter((row) => row['Sold Quantity'] > 0).length.toLocaleString('en-US')}</strong></article>
      <article><span>المرتجعات</span><strong class="metric-refund">${result.refundCount.toLocaleString('en-US')}</strong></article>
      <article><span>المعاملات المستبعدة</span><strong>${result.excluded.length.toLocaleString('en-US')}</strong></article>
    </div>
    <div class="table-wrap"><table><thead><tr><th>الحلزون</th><th>المباع</th><th>سعر القطعة</th><th>المرتجع</th><th>الحالة</th></tr></thead><tbody>${rows || '<tr><td colspan="5" class="empty">لا توجد حلزونات معروفة في الملف.</td></tr>'}</tbody></table></div>
    <details><summary>تفاصيل المعاملات المحسوبة (${result.included.length})</summary>${renderDetailTable(result.included)}</details>
    <details${result.includedCount === 0 ? ' open' : ''}><summary>المعاملات المستبعدة وأسبابها (${result.excluded.length})</summary>${renderDetailTable(result.excluded)}</details>`;
  resultNode.hidden = false;
  applyLanguage(resultNode);
  const exportDialog = $('#export-dialog');
  $('#download').addEventListener('click', () => {
    $('#export-language').value = language;
    $('#export-error').textContent = '';
    exportDialog.showModal();
  });
  $('#export-close').addEventListener('click', () => exportDialog.close());
  $('#export-cancel').addEventListener('click', () => exportDialog.close());
  $('#export-form').addEventListener('submit', (event) => {
    event.preventDefault();
    downloadReport();
  });
}

function renderDetailTable(rows) {
  if (!rows.length) return '<p class="empty">لا توجد معاملات لعرضها.</p>';
  const headers = [...new Set(rows.flatMap((row) => Object.keys(row)))];
  return `<div class="detail-wrap"><table class="detail-table"><thead><tr>${headers.map((header) => `<th>${escapeHtml(header)}</th>`).join('')}</tr></thead><tbody>${rows.map((row) => `<tr>${headers.map((header) => `<td>${escapeHtml(row[header])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
}

async function downloadReport() {
  const selectedSheets = [...document.querySelectorAll('input[name="export-sheet"]:checked')].map((input) => input.value);
  if (!selectedSheets.length) {
    setUiText('#export-error', 'حدد ورقة واحدة على الأقل للتصدير.');
    return;
  }
  try {
    const { exportStyledReport } = await import('./excel-export.service.js');
    await exportStyledReport({
      result: state.result,
      sourceHeaders: state.headers,
      selectedSheets,
      themeName: document.querySelector('input[name="export-theme"]:checked').value,
      outputLanguage: $('#export-language').value
    });
    $('#export-dialog').close();
    $('#export-error').textContent = '';
  } catch (error) {
    setUiText('#export-error', error.message || 'تعذر إنشاء ملف الإكسل.');
  }
}

function setDefaultDates() {
  const today = new Date();
  const displayDate = `${String(today.getDate()).padStart(2, '0')}/${String(today.getMonth() + 1).padStart(2, '0')}/${today.getFullYear()}`;
  const pickerDate = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
  for (const id of ['start', 'end']) {
    $(`#${id}-date`).value = displayDate;
    $(`#${id}-date-native`).value = pickerDate;
    $(`#${id}-date-picker`).addEventListener('click', () => {
      const picker = $(`#${id}-date-native`);
      try { picker.showPicker(); } catch { picker.click(); }
    });
    $(`#${id}-date-native`).addEventListener('change', (event) => {
      const [year, month, day] = event.target.value.split('-');
      if (year && month && day) $(`#${id}-date`).value = `${day}/${month}/${year}`;
    });
  }
  for (const id of ['start-time', 'end-time']) {
    const timeInput = $(`#${id}`);
    timeInput.addEventListener('focus', () => timeInput.select());
    timeInput.addEventListener('input', () => {
      const digits = timeInput.value.replace(/\D/g, '').slice(0, 4);
      timeInput.value = digits.length > 2 ? `${digits.slice(0, 2)}:${digits.slice(2)}` : digits.length === 2 ? `${digits}:` : digits;
      timeInput.setSelectionRange(timeInput.value.length, timeInput.value.length);
    });
  }
}

input.addEventListener('change', (event) => { if (event.target.files?.[0]) parseFile(event.target.files[0]); });
dropzone.addEventListener('dragover', (event) => { event.preventDefault(); dropzone.classList.add('dragging'); });
dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragging'));
dropzone.addEventListener('drop', (event) => {
  event.preventDefault(); dropzone.classList.remove('dragging');
  if (event.dataTransfer.files?.[0]) parseFile(event.dataTransfer.files[0]);
});
$('#calculate').addEventListener('click', calculate);
setDefaultDates();
}


