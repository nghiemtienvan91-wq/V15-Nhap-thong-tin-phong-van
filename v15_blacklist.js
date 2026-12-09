/* =====================================================================
 * V15 – MODULE DANH SÁCH ĐEN
 * Cách gắn: thêm 1 dòng ngay trước </body> của v15_index.html (SAU thẻ <script> chính):
 *     <script src="v15_blacklist.js"></script>
 * (hoặc dán toàn bộ nội dung file này vào một thẻ <script> mới đặt sau thẻ script chính)
 * Không sửa bất kỳ dòng nào của mã V15 cũ.
 * ===================================================================== */
(function () {
  'use strict';
  const BL_KEY = 'v15_blacklist';
  const LABEL = 'PHÁT HIỆN TRONG DANH SÁCH ĐEN';
  const LABEL_SOFT = 'NGHI NGỜ TRONG DANH SÁCH ĐEN';
  const p2 = n => String(n).padStart(2, '0');
  function toYmd(v) {   // Date / số serial Excel / chuỗi dd/mm/yyyy | yyyy-mm-dd  ->  yyyy-mm-dd
    if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) return v.getFullYear() + '-' + p2(v.getMonth() + 1) + '-' + p2(v.getDate());
    if (typeof v === 'number' && v > 1000 && v < 80000 && window.XLSX && XLSX.SSF) { const d = XLSX.SSF.parse_date_code(v); if (d) return d.y + '-' + p2(d.m) + '-' + p2(d.d); }
    const s = String(v == null ? '' : v).trim();
    let m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})/); if (m) return m[3] + '-' + p2(m[2]) + '-' + p2(m[1]);
    m = s.match(/^(\d{4})[\/.\-](\d{1,2})[\/.\-](\d{1,2})/); if (m) return m[1] + '-' + p2(m[2]) + '-' + p2(m[3]);
    return '';
  }
  const vn = ymd => ymd ? ymd.split('-').reverse().join('/') : '';
  const $ = id => document.getElementById(id);
  const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const key = v => String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

  // ---------- Rút số CCCD (12) / CMND cũ (9) từ 1 ô ----------
  // pad=true: ô nằm trong cột số định danh -> Excel hay làm mất số 0 đầu nên bù lại (8->9, 10/11->12)
  function nums(v, pad) {
    const out = [];
    const s = typeof v === 'number' ? String(Math.round(v)) : String(v == null ? '' : v);
    (s.match(/\d+/g) || []).forEach(d => {
      if (pad) { if (d.length === 8) d = d.padStart(9, '0'); else if (d.length === 10 || d.length === 11) d = d.padStart(12, '0'); }
      if (d.length === 9 || d.length === 12) out.push(d);
    });
    return out;
  }

  // ---------- Dữ liệu danh sách đen ----------
  let entries = [], idx = new Map(), idx6 = new Map(), idxNd = new Map(), meta = { file: '', at: '' };
  const put = (m, k, i) => { if (!m.has(k)) m.set(k, []); m.get(k).push(i); };
  function buildIndex() {
    idx = new Map(); idx6 = new Map(); idxNd = new Map();
    entries.forEach((e, i) => {
      e.nums.forEach(n => { put(idx, n, i); if (n.length === 12) put(idx6, n.slice(-6), i); });
      if (e.hoTen && e.ngaySinh) put(idxNd, key(e.hoTen) + '|' + e.ngaySinh, i);
    });
  }
  function parseRows(rows) {
    const out = [];
    rows.forEach(row => {
      const e = { hoTen: '', lyDo: '', maNv: '', ngaySinh: '', nums: [] };
      let numCols = 0;
      Object.keys(row).forEach(h => {
        const k = key(h), v = row[h];
        if (/ngay sinh|^sinh( |$)|dob|nam sinh/.test(k)) { e.ngaySinh = toYmd(v); return; }
        if (/^ma nv|ma nhan vien|ma so nv/.test(k)) { e.maNv = String(v).trim(); return; }
        if (/ngay|noi cap|han|sinh|dien thoai|sdt|phone/.test(k)) return;
        if (/(^| )(cccd|cmnd|cmt|cmtnd)( |$)|can cuoc|chung minh|dinh danh/.test(k)) { numCols++; nums(v, true).forEach(n => e.nums.push(n)); }
        else if (/ho va ten|ho ten|^ten( |$)|nguoi lao dong/.test(k)) e.hoTen = String(v).trim();
        else if (/ly do|ghi chu|note|noi dung/.test(k)) e.lyDo = String(v).trim();
      });
      if (!numCols) Object.keys(row).forEach(h => { if (!/ngay|sinh|dien thoai|sdt|phone/.test(key(h))) nums(row[h], false).forEach(n => e.nums.push(n)); });
      e.nums = Array.from(new Set(e.nums));
      if (e.nums.length || (e.hoTen && e.ngaySinh)) out.push(e);
    });
    return out;
  }
  // File thật thường có dòng tiêu đề/ngày cập nhật phía trên: tự dò dòng tiêu đề cột; tên cột trùng (2 cột "Số CMND") được đánh số.
  function parseSheet(aoa) {
    let hi = -1;
    for (let i = 0; i < Math.min(aoa.length, 25) && hi < 0; i++) {
      if ((aoa[i] || []).filter(c => /cmnd|cccd|cmt|ho va ten|ho ten|ly do|can cuoc/.test(key(c))).length >= 2) hi = i;
    }
    if (hi < 0) hi = 0;
    const seen = {};
    const hdr = (aoa[hi] || []).map((h, j) => {
      h = String(h == null ? '' : h).trim() || ('cot ' + j);
      seen[h] = (seen[h] || 0) + 1;
      return seen[h] > 1 ? h + ' ' + seen[h] : h;
    });
    return parseRows(aoa.slice(hi + 1).map(r => { const o = {}; hdr.forEach((h, j) => { o[h] = (r && r[j] !== undefined) ? r[j] : ''; }); return o; }));
  }
  function parseWorkbook(wb) {
    let all = [];
    wb.SheetNames.forEach(sn => { all = all.concat(parseSheet(XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: true }))); });
    return all;
  }
  function check(info) {
    const cand = new Set();
    [info.cccd].concat(info.cmnd || []).forEach(n => { n = String(n || '').replace(/\D/g, ''); if (n.length === 9 || n.length === 12) cand.add(n); });
    const hits = new Map();
    cand.forEach(n => (idx.get(n) || []).forEach(i => { if (!hits.has(i)) hits.set(i, []); hits.get(i).push(n); }));
    const out = Array.from(hits).map(([i, ns]) => ({ entry: entries[i], numbers: ns, soft: false }));
    if (!out.length && info.hoTen && info.ngaySinh) {   // không trùng số nào: thử họ tên + ngày sinh -> chỉ NGHI NGỜ
      (idxNd.get(key(info.hoTen) + '|' + info.ngaySinh) || []).forEach(i => out.push({ entry: entries[i], numbers: [], soft: true }));
    }
    return out;
  }
  const level = hits => hits.some(h => !h.soft) ? 'hard' : 'soft';
  function noteFor(hits, name) {
    const soft = level(hits) === 'soft';
    const list = soft ? hits : hits.filter(h => !h.soft);
    return (soft ? LABEL_SOFT : LABEL) + ' → ' + list.slice(0, 3).map(h => {
      let t = soft ? 'trùng họ tên + ngày sinh ' + vn(h.entry.ngaySinh) : h.numbers.map(n => (n.length === 12 ? 'CCCD ' : 'CMND cũ ') + n).join(', ') + ' khớp';
      if (h.entry.hoTen) { t += ' · DS đen: ' + h.entry.hoTen; if (!soft && name && key(h.entry.hoTen) !== key(name)) t += ' (LỆCH HỌ TÊN)'; }
      if (h.entry.maNv) t += ' · Mã NV cũ ' + h.entry.maNv;
      if (h.entry.lyDo) t += ' · Lý do: ' + h.entry.lyDo;
      return t;
    }).join(' | ') + (list.length > 3 ? ' | (+' + (list.length - 3) + ' dòng khác)' : '');
  }
  function persist() {
    try { localStorage.setItem(BL_KEY, JSON.stringify({ entries, meta })); } catch (e) { console.warn('Không lưu được danh sách đen:', e); }
  }

  // ---------- Giao diện ----------
  const css = document.createElement('style');
  css.textContent =
    '.input.bl-hit{border-color:#dc2626!important;background:#fef2f2!important;color:#b91c1c!important;font-weight:700;box-shadow:0 0 0 3px rgba(220,38,38,.2)}' +
    '.bl-alert{border:3px solid #dc2626;background:#fee2e2;color:#991b1b;border-radius:10px;padding:12px;font-weight:700;animation:blp 1s ease-in-out 3}' +
    '.bl-weak{border:2px solid #f59e0b;background:#fffbeb;color:#92400e;border-radius:10px;padding:10px;font-weight:600;font-size:13px}' +
    '@keyframes blp{50%{background:#fca5a5}}' +
    '#resultBody tr.bl-row td{background:#fee2e2!important;color:#b91c1c;font-weight:700}' +
    '#resultBody tr.bl-soft td{background:#ffedd5!important;color:#9a3412;font-weight:700}' +
    '#blToast{position:fixed;left:50%;top:14px;transform:translateX(-50%);z-index:9999;max-width:92vw;background:#b91c1c;color:#fff;border-radius:12px;padding:12px 18px;font-weight:700;box-shadow:0 8px 24px rgba(0,0,0,.35);display:none;cursor:pointer}';
  document.head.appendChild(css);

  const sec = document.createElement('section');
  sec.className = 'card p-4';
  sec.innerHTML =
    '<div class="flex flex-col md:flex-row md:items-end gap-3">' +
    '<div class="flex-1"><label class="label">Tải danh sách đen (Excel/CSV)</label><input id="blFile" type="file" accept=".xlsx,.xls,.csv" class="input bg-white"></div>' +
    '<button class="btn btn-primary" id="blLoad" type="button">Nạp danh sách đen</button>' +
    '<button class="btn btn-gray" id="blClear" type="button">Xóa danh sách đen</button></div>' +
    '<div id="blStatus" class="text-sm text-gray-500 mt-3"></div>' +
    '<div class="text-xs text-gray-500 mt-1">Nhận diện cột: Họ và tên, CCCD, CMND / CMND cũ (hoặc cột chung “CCCD/CMND”), Lý do / Ghi chú. Đối chiếu theo số CCCD 12 số và số CMND cũ 9 số. Người trùng vẫn được ghi nhận, nhưng bôi đỏ và gắn ghi chú.</div>';
  const firstSec = document.querySelector('main section');
  if (firstSec) firstSec.after(sec); else document.body.appendChild(sec);

  $('ageWarningBox').insertAdjacentHTML('beforebegin',
    '<div><label class="label">Số CMND cũ (9 số, nếu có)</label>' +
    '<input id="inputCMND" class="input" maxlength="12" inputmode="numeric" autocomplete="off" placeholder="Tự điền từ QR hoặc nhập tay"></div>' +
    '<div id="blAlertBox" class="md:col-span-3 hidden"></div>');
  const toast = document.createElement('div');
  toast.id = 'blToast'; document.body.appendChild(toast);
  toast.addEventListener('click', () => { toast.style.display = 'none'; });
  let toastTimer = null;
  function showToast(t) { toast.textContent = '⛔ ' + t; toast.style.display = 'block'; clearTimeout(toastTimer); toastTimer = setTimeout(() => { toast.style.display = 'none'; }, 9000); }

  function status() {
    const el = $('blStatus');
    el.textContent = entries.length
      ? 'Đang có ' + entries.length.toLocaleString('vi-VN') + ' người trong danh sách đen (' + idx.size.toLocaleString('vi-VN') + ' số CCCD/CMND)' + (meta.file ? ' · file: ' + meta.file : '') + (meta.at ? ' · nạp lúc ' + meta.at : '') + '.'
      : 'Chưa nạp danh sách đen.';
  }

  // ---------- Số CMND cũ lấy từ QR (qua cầu nối) ----------
  let qrNums = [];
  function stash(p) {
    qrNums = [];
    Object.keys(p || {}).forEach(k => nums(p[k], false).forEach(n => qrNums.push(n)));
    const cccd = String(p && p.cccd || '').replace(/\D/g, '').padStart(12, '0');
    const explicit = String(p && p.cmndCu || '').replace(/\D/g, '');   // trường cmndCu do Code.gs gửi sang
    const old = explicit.length === 9 ? explicit : qrNums.find(n => n.length === 9 && n !== cccd);
    $('inputCMND').value = old || '';
  }
  if (typeof window.qrBridgeCall === 'function') {
    const _call = window.qrBridgeCall;
    window.qrBridgeCall = function () {
      return _call.apply(this, arguments).then(r => { try { if (r && r.parsed) stash(r.parsed); } catch (e) { console.warn(e); } return r; });
    };
  }

  // ---------- Đối chiếu trên biểu mẫu ----------
  function formInfo() {
    const raw = ($('inputCCCD').value || '').replace(/\D/g, '');
    let cccd = raw.length === 12 ? raw : '';
    const sel = (typeof currentSelectedCandidate !== 'undefined') ? currentSelectedCandidate : null;
    if (!cccd && sel && /^\d{12}$/.test(sel.cccdFull || '')) cccd = sel.cccdFull;
    const cmnd = qrNums.slice();
    const c = ($('inputCMND').value || '').replace(/\D/g, '');
    if (c) cmnd.push(c);
    return { cccd, cmnd, raw6: (!cccd && raw.length === 6) ? raw : '', hoTen: $('inputHoTen').value || '', ngaySinh: $('inputNgaySinh').value || '' };
  }
  let current = [], lastSig = '';
  function refresh() {
    const info = formInfo();
    current = entries.length ? check(info) : [];
    const box = $('blAlertBox');
    const lv = current.length ? level(current) : '';
    ['inputCCCD', 'inputHoTen', 'inputCMND'].forEach(id => $(id).classList.toggle('bl-hit', lv === 'hard'));
    if (current.length) {
      box.className = 'md:col-span-3 ' + (lv === 'hard' ? 'bl-alert' : 'bl-weak');
      box.innerHTML = (lv === 'hard' ? '⛔ ' + LABEL : '⚠ ' + LABEL_SOFT) + '<div style="font-weight:600;margin-top:4px">' + esc(noteFor(current, info.hoTen).replace(/^[^→]*→ /, '')) +
        '</div><div style="font-weight:500;font-size:12px;margin-top:4px">' + (lv === 'hard' ? '' : 'Không trùng số CCCD/CMND nào, chỉ trùng họ tên + ngày sinh: hãy kiểm tra thêm. ') + 'Vẫn có thể bấm Thêm / Cập nhật ứng viên – hệ thống sẽ ghi nhận kèm ghi chú.</div>';
      const sig = lv + current.map(h => h.numbers.join()).join('|') + current.length;
      if (sig !== lastSig && navigator.vibrate) navigator.vibrate(lv === 'hard' ? [200, 100, 200] : 120);
      lastSig = sig;
    } else {
      lastSig = '';
      const weak = (entries.length && info.raw6) ? (idx6.get(info.raw6) || []) : [];
      if (weak.length) {
        box.className = 'md:col-span-3 bl-weak';
        box.textContent = 'Lưu ý: 6 số cuối này trùng với ' + weak.length + ' người trong danh sách đen (' +
          weak.slice(0, 3).map(i => entries[i].hoTen || 'chưa có tên').join(', ') + '). Hãy nhập đủ 12 số / quét QR để đối chiếu chính xác.';
      } else { box.className = 'md:col-span-3 hidden'; box.textContent = ''; }
    }
    return current;
  }
  $('inputCMND').addEventListener('input', function () { this.value = this.value.replace(/\D/g, '').slice(0, 12); });
  // Người vận hành tự gõ lại CCCD (sự kiện thật) -> bỏ CMND cũ lấy từ lượt QR trước, tránh đối chiếu nhầm
  $('inputNgaySinh').addEventListener('input', () => setTimeout(refresh, 0)); $('inputNgaySinh').addEventListener('change', () => setTimeout(refresh, 0));
  $('inputCCCD').addEventListener('input', e => { if (e.isTrusted) { qrNums = []; $('inputCMND').value = ''; } });
  ['inputCCCD', 'inputCMND', 'inputHoTen'].forEach(id => $(id).addEventListener('input', () => setTimeout(refresh, 0)));

  // ---------- Bọc các hàm của V15 (không sửa mã cũ) ----------
  const _select = window.selectDuplicateCandidate;
  if (_select) window.selectDuplicateCandidate = function () { const r = _select.apply(this, arguments); refresh(); return r; };

  const _reset = window.resetForm;
  window.resetForm = function () {
    const r = _reset.apply(this, arguments);
    qrNums = []; $('inputCMND').value = ''; refresh();
    return r;
  };

  const _save = window.saveAndAddCandidate;
  window.saveAndAddCandidate = function () {
    refresh();                                   // tính lại ngay trước khi ghi (kể cả chế độ TỰ ĐỘNG)
    const pre = formInfo();
    const before = sessionResults[0];
    const r = _save.apply(this, arguments);
    const item = sessionResults[0];
    if (item && item !== before) {               // ghi thành công
      const old = pre.cmnd.find(n => n.length === 9);
      if (old) item.cmndCu = old;
      const hits = entries.length ? check({ cccd: item.cccdFull, cmnd: pre.cmnd, hoTen: item.hoTen, ngaySinh: item.ngaySinh }) : [];
      if (hits.length) {
        const lv = level(hits);
        item.denDen = lv === 'hard' ? true : 'nghi';
        item.ghiChuDenDen = noteFor(hits, item.hoTen);
        showToast((lv === 'hard' ? LABEL : LABEL_SOFT) + ': ' + item.hoTen + ' (' + item.cccdFull + ')');
        try { showMessage('Đã ghi ' + item.hoTen + ' – ' + item.ghiChuDenDen, lv === 'hard' ? 'error' : 'warning'); } catch (e) {}
      }
      try { localStorage.setItem(SESSION_KEY, JSON.stringify(sessionResults)); } catch (e) {}
      window.renderTable();
    }
    return r;
  };

  // ---------- Bảng kết quả: thêm cột + bôi đỏ ----------
  const _render = window.renderTable;
  function decorate() {
    const body = $('resultBody'); if (!body) return;
    const tr0 = body.closest('table').querySelector('thead tr');
    if (tr0 && !tr0.querySelector('[data-bl]')) {
      ['CMND cũ', 'Danh sách đen'].forEach(t => { const th = document.createElement('th'); th.className = 'text-left p-3'; th.dataset.bl = '1'; th.textContent = t; tr0.appendChild(th); });
    }
    let n = 0, ns = 0;
    Array.prototype.forEach.call(body.rows, (tr, i) => {
      const it = sessionResults[i]; if (!it) return;
      const a = document.createElement('td'); a.className = 'p-3'; a.textContent = it.cmndCu || '';
      const b = document.createElement('td'); b.className = 'p-3'; b.textContent = it.denDen ? it.ghiChuDenDen : '';
      if (it.denDen) { b.style.whiteSpace = 'normal'; b.style.minWidth = '320px'; }
      tr.appendChild(a); tr.appendChild(b);
      if (it.denDen === true) { tr.classList.add('bl-row'); n++; }
      else if (it.denDen) { tr.classList.add('bl-soft'); ns++; }
    });
    const rc = $('resultCount');
    if (rc && n) rc.textContent += ' · ⛔ ' + n + ' người trong danh sách đen';
    if (rc && ns) rc.textContent += ' · ⚠ ' + ns + ' nghi ngờ';
  }
  window.renderTable = function () { const r = _render.apply(this, arguments); decorate(); return r; };

  // ---------- Xuất Excel: thêm cột (SheetJS bản miễn phí không tô màu được) ----------
  const _dl = window.downloadMasterExcel;
  window.downloadMasterExcel = function () {
    const orig = XLSX.utils.json_to_sheet;
    XLSX.utils.json_to_sheet = function (rows, opt) {
      if (Array.isArray(rows) && rows.length && rows[0] && rows[0]['STT'] !== undefined) {
        rows = rows.map(r => { const it = sessionResults[r['STT'] - 1] || {}; return Object.assign({}, r, { 'CMND cũ': it.cmndCu || '', 'Danh sách đen': it.denDen === true ? 'CÓ' : (it.denDen ? 'NGHI NGỜ' : ''), 'Ghi chú danh sách đen': it.ghiChuDenDen || '' }); });
      }
      return orig.call(this, rows, opt);
    };
    try { return _dl.apply(this, arguments); } finally { XLSX.utils.json_to_sheet = orig; }
  };

  // ---------- Nạp / xóa danh sách đen ----------
  function rescanSession() {   // chỉ THÊM cờ cho người đã ghi trước khi nạp danh sách đen, không gỡ cờ cũ
    let n = 0;
    sessionResults.forEach(it => {
      if (it.denDen === true) return;
      const hits = check({ cccd: it.cccdFull, cmnd: it.cmndCu ? [it.cmndCu] : [], hoTen: it.hoTen, ngaySinh: it.ngaySinh });
      if (hits.length && (!it.denDen || level(hits) === 'hard')) { it.denDen = level(hits) === 'hard' ? true : 'nghi'; it.ghiChuDenDen = noteFor(hits, it.hoTen); n++; }
    });
    if (n) { try { localStorage.setItem(SESSION_KEY, JSON.stringify(sessionResults)); } catch (e) {} }
    return n;
  }
  $('blLoad').addEventListener('click', () => {
    const f = $('blFile').files[0];
    if (!f) { showMessage('Vui lòng chọn file danh sách đen.', 'warning'); return; }
    const rd = new FileReader();
    rd.onload = e => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'array' });   // KHÔNG dùng cellDates: số serial -> ngày không bị lệch múi giờ
        const all = parseWorkbook(wb);
        if (!all.length) { showMessage('Không tìm thấy số CCCD (12 số) hoặc CMND (9 số) nào trong file. Kiểm tra tên cột (cần cột có chữ CMND/CCCD).', 'error'); return; }
        entries = all; meta = { file: f.name, at: new Date().toLocaleString('vi-VN') };
        buildIndex(); persist(); status(); refresh();
        const n = rescanSession(); window.renderTable();
        showMessage('Đã nạp danh sách đen: ' + entries.length.toLocaleString('vi-VN') + ' người.' + (n ? ' Phát hiện ' + n + ' người trong kết quả hiện tại thuộc danh sách đen.' : ''), n ? 'warning' : 'success');
      } catch (err) { console.error(err); showMessage('Không đọc được file danh sách đen.', 'error'); }
    };
    rd.readAsArrayBuffer(f);
  });
  $('blClear').addEventListener('click', () => {
    if (!confirm('Xóa toàn bộ danh sách đen đã lưu trên trình duyệt? (Ghi chú đã gắn cho người đã ghi vẫn được giữ.)')) return;
    entries = []; meta = { file: '', at: '' }; buildIndex(); localStorage.removeItem(BL_KEY); status(); refresh();
    showMessage('Đã xóa danh sách đen.', 'success');
  });

  // ---------- Khởi động ----------
  try {
    const saved = JSON.parse(localStorage.getItem(BL_KEY) || 'null');
    if (saved && Array.isArray(saved.entries)) { entries = saved.entries; meta = saved.meta || meta; buildIndex(); }
  } catch (e) {}
  try {
    const sp = new URLSearchParams(location.search), c = (sp.get('cmnd') || '').replace(/\D/g, '');
    if (c) { $('inputCMND').value = c.slice(0, 12); sp.delete('cmnd'); history.replaceState({}, document.title, location.pathname + (sp.toString() ? '?' + sp.toString() : '') + location.hash); }
  } catch (e) {}
  status(); rescanSession(); window.renderTable(); refresh();
  window.V15BL = { nums, parseRows, parseSheet, parseWorkbook, check, level, noteFor, setEntries: a => { entries = a; buildIndex(); } };
})();
