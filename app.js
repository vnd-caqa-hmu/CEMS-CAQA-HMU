// Giao diện web tĩnh Công cụ Khảo thí HMU. Logic xử lý nằm trong js/*.js.
import * as pdfjsLib from './lib/pdf.min.mjs';
import { formatDate, sameDate, weekday } from './js/util.js';
import { extractPdf, groupExams } from './js/pdf-parser.js';
import { checkDuplicates, checkCapacity, detailSummary, notedStudents } from './js/checks.js';
import { matchSchedule, buildReportLines, aliasKey, scheduleKey } from './js/matcher.js';
import { buildReport } from './js/report-export.js';
import { readReportSheet, computePayroll, buildPayrollWorkbook, SOURCES, SOURCE_LABEL } from './js/payroll.js';
import { buildConfig, loadLocal, saveLocal, exportDefaultConfig } from './js/config.js';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('./lib/pdf.worker.min.mjs', import.meta.url).href;
const ExcelJS = window.ExcelJS;
const TEMPLATE_KEY = 'cems.template.v1';
const DAYS = ['Chủ nhật', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'];

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => [...document.querySelectorAll(sel)];
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const money = (n) => Number(n || 0).toLocaleString('vi-VN');
const pad = (n) => String(n).padStart(2, '0');
const dateToInput = (d) => (d ? `${d.y}-${pad(d.m)}-${pad(d.d)}` : '');
const inputToDate = (v) => { const m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? { d: +m[3], m: +m[2], y: +m[1] } : null; };
const dayLabel = (d) => (d ? `${DAYS[weekday(d)]}, ${formatDate(d)}` : '');

function setStatus(el, msg, kind = '') {
  el.textContent = msg;
  el.className = `status ${kind}`;
}

function download(buf, name, type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') {
  const url = URL.createObjectURL(new Blob([buf], { type }));
  const a = Object.assign(document.createElement('a'), { href: url, download: name });
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function table(columns, rows, rowClass = () => '') {
  const head = columns.map((c) => `<th class="${c.num ? 'num' : ''}">${esc(c.label)}</th>`).join('');
  const body = rows.map((r) => `<tr class="${rowClass(r)}">${columns.map((c) => {
    const v = c.html ? c.html(r) : esc(c.get ? c.get(r) : r[c.key]);
    return `<td class="${c.left ? 'left' : ''}${c.num ? ' num' : ''}">${v}</td>`;
  }).join('')}</tr>`).join('');
  return `<table><thead><tr>${head}</tr></thead><tbody>${body || `<tr><td colspan="${columns.length}" class="muted">Không có dữ liệu</td></tr>`}</tbody></table>`;
}

// ---------------- Cấu hình ----------------
// Mọi người dùng chung config/default.json; máy này chỉ lưu thêm cặp ghép tay (và bản nháp của quản trị).
const IS_ADMIN = new URLSearchParams(location.search).has('admin');
let DEFAULTS = null;
let local = {};
let cfg = null;

async function initConfig() {
  const res = await fetch('config/default.json', { cache: 'no-cache' });
  DEFAULTS = await res.json();
  local = loadLocal();
  if (!IS_ADMIN) delete local.abbreviations; // bản nháp viết tắt chỉ dùng cho quản trị
  cfg = buildConfig(DEFAULTS, local);
}
const persist = () => { saveLocal(local); cfg = buildConfig(DEFAULTS, local); };

/** Ghi nhớ (hoặc bỏ, khi scheduleKey = null) một cặp ghép tay trên máy này. */
function setAlias(k, sk) {
  local.aliases = local.aliases || {};
  if (sk === null && !(k in (DEFAULTS.aliases || {}))) delete local.aliases[k];
  else local.aliases[k] = sk;
}

// ---------------- Tabs ----------------
$$('.tab').forEach((b) => b.addEventListener('click', () => {
  $$('.tab').forEach((x) => x.classList.toggle('active', x === b));
  $$('.panel').forEach((p) => p.classList.toggle('active', p.id === `tab-${b.dataset.tab}`));
  if (b.dataset.tab === 'settings') renderSettings();
}));

// =====================================================================
// ① KIỂM TRA DANH SÁCH THI
// =====================================================================
const state = { tc: null, schedule: null, scheduleIssues: [], files: [] };

function checkDate() { return inputToDate($('#check-date').value); }

/** Sheet đầu tiên (theo thứ tự tab trong Excel), bỏ qua sheet bị ẩn. */
function firstSheet(wb) {
  const list = wb.worksheets.slice().sort((a, b) => (a.orderNo ?? a.id) - (b.orderNo ?? b.id));
  return list.find((w) => !w.state || w.state === 'visible') || list[0];
}

/**
 * Đọc File tổ chức thi MỘT lần (sheet đầu tiên, theo mẫu báo cáo, từ dòng 19) rồi dùng chung:
 * tab ① lấy GIỜ THI, TÊN MÔN, KHỐI, ĐỐI TƯỢNG, LẦN; tab ② lấy thêm Họ tên CBCT.
 * Gọi được từ ô chọn file ở cả tab ① và tab ②.
 */
async function loadTcFile(f) {
  const st = $('#schedule-status');
  try {
    setStatus(st, 'Đang đọc file…');
    setStatus($('#pay-status'), 'Đang đọc file…');
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await f.arrayBuffer());
    const ws = firstSheet(wb);
    if (!ws) throw new Error('file không có sheet nào.');
    const rep = readReportSheet(ws);
    state.tc = { fileName: f.name, sheetName: ws.name, report: rep };
    state.schedule = rep.rows.map((r) => ({ time: r.time, subject: r.subject, khoi: r.khoi, doiTuong: r.doiTuong, lan: r.lan, cbctCount: r.cbctCount, cbctNames: r.cbctNames }));
    state.scheduleIssues = rep.warnings.filter((w) => !/ngày thi|Tên sheet là ngày/i.test(w));
    pay.report = rep;
    if (rep.date) $('#check-date').value = dateToInput(rep.date);
    $('#pay-date').value = $('#check-date').value;
    if (!state.schedule.length) {
      setStatus(st, `Sheet đầu tiên "${ws.name}" không có môn thi nào từ dòng 19 (cần có GIỜ THI và TÊN MÔN). Hãy kiểm tra sheet cần check đã để ở vị trí đầu tiên chưa.`, 'err');
    } else {
      setStatus(st, `✓ Đã đọc ${state.schedule.length} môn thi từ sheet "${ws.name}"${rep.date ? ` – ${dayLabel(rep.date)}` : ''}. Tab ② Thù lao dùng luôn file này.`, 'ok');
    }
  } catch (err) {
    state.tc = null;
    state.schedule = null;
    state.scheduleIssues = [];
    pay.report = null;
    setStatus(st, `Không đọc được file: ${err.message}`, 'err');
  }
  renderTcSource();
  recompute();
  computePay();
}

/** Tên file đang dùng, hiện ở cả 2 tab. */
function renderTcSource() {
  const label = state.tc ? `${state.tc.fileName} – sheet "${state.tc.sheetName}"` : '';
  $('#pay-source').innerHTML = state.tc
    ? `Đang dùng: <b>${esc(label)}</b> (đã tải ở tab ①).`
    : 'Chưa có file. Tải <b>File tổ chức thi</b> ở tab ① Kiểm tra DS thi, hoặc chọn file tại đây.';
  if (!state.tc) { $('#pay-results').hidden = true; setStatus($('#pay-status'), ''); }
}

['#schedule-file', '#pay-file'].forEach((sel) => $(sel).addEventListener('change', (e) => {
  const f = e.target.files[0];
  e.target.value = '';
  if (f) loadTcFile(f);
}));

$('#check-date').addEventListener('change', () => {
  $('#pay-date').value = $('#check-date').value; // một ngày thi dùng chung cho 2 tab
  recompute();
  computePay();
});

// Kéo thả PDF
const dz = $('#dropzone');
['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('drag'); }));
['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('drag'); }));
dz.addEventListener('drop', (e) => addPdfs([...e.dataTransfer.files]));
$('#pdf-input').addEventListener('change', (e) => { addPdfs([...e.target.files]); e.target.value = ''; });

async function addPdfs(list) {
  const pdfs = list.filter((f) => /\.pdf$/i.test(f.name));
  if (!pdfs.length) return;
  const bar = $('#pdf-progress');
  bar.hidden = false;
  for (let i = 0; i < pdfs.length; i++) {
    const f = pdfs[i];
    bar.querySelector('span').textContent = `Đang đọc ${i + 1}/${pdfs.length}: ${f.name}`;
    bar.querySelector('div').style.width = `${(i / pdfs.length) * 100}%`;
    try {
      const parsed = await extractPdf(await f.arrayBuffer(), pdfjsLib, f.name);
      state.files = state.files.filter((x) => x.fileName !== f.name).concat(parsed);
    } catch (e) {
      state.files = state.files.filter((x) => x.fileName !== f.name).concat({ fileName: f.name, subject: '', doiTuong: '', lan: '', date: null, rows: [], warnings: [`Không đọc được file: ${e.message}`] });
    }
  }
  bar.hidden = true;
  // Chưa có ngày thi (file tổ chức thi không ghi ngày) thì lấy ngày theo PDF
  if (!checkDate()) {
    const d = state.files.find((f) => f.date)?.date;
    if (d) { $('#check-date').value = dateToInput(d); $('#pay-date').value = dateToInput(d); computePay(); }
  }
  recompute();
}

function renderFileList() {
  $('#file-list').innerHTML = state.files.map((f, i) => `<span class="chip ${f.warnings.length ? 'warn' : ''}" title="${esc(f.subject)} – ${esc(f.doiTuong)} – ${f.rows.length} SV">
    ${esc(f.fileName)} (${f.rows.length})<button data-i="${i}" title="Bỏ file">×</button></span>`).join('')
    + (state.files.length ? ' <button class="btn small" id="btn-clear-pdf">Xóa tất cả</button>' : '');
  $$('#file-list .chip button').forEach((b) => b.addEventListener('click', () => { state.files.splice(+b.dataset.i, 1); recompute(); }));
  $('#btn-clear-pdf')?.addEventListener('click', () => { state.files = []; recompute(); });
}

let lastResults = [];
let lastDetail = [];
let lastNoted = [];

function recompute() {
  renderFileList();
  const box = $('#check-results');
  const files = state.files.filter((f) => f.rows.length);
  if (!state.files.length && !state.schedule) { box.hidden = true; return; }
  box.hidden = false;

  const d = checkDate();
  const groups = groupExams(files);
  const schedule = state.schedule || [];
  const results = matchSchedule(schedule, groups, cfg);
  lastResults = results;
  const dups = checkDuplicates(files);
  const caps = checkCapacity(files, cfg.rooms, cfg.maxPerProctor ?? 48);
  lastDetail = detailSummary(files);
  lastNoted = notedStudents(files);

  // Cảnh báo
  const warns = [];
  for (const c of caps.filter((x) => x.status === 'over')) {
    warns.push(['red', `Phòng ${c.base} – ca ${c.time}: ${c.total} SV vượt công suất ${c.capacity} (${Object.entries(c.parts).map(([r, n]) => `${r}: ${n}`).join(', ')})`]);
  }
  for (const c of caps) {
    for (const d of c.doorsOver) warns.push(['red', `Cửa ${d.door} – ca ${c.time}: ${d.n} SV, vượt ${c.maxPerDoor} SV mà 1 CBCT được phụ trách (cộng tất cả môn/đối tượng xếp cùng cửa trong ca).`]);
  }
  for (const x of dups) {
    warns.push(['red', `Trùng mã SV ${x.msv} – ca ${x.time}: ${x.entries.map((e) => `${e.name ? e.name + ' – ' : ''}${e.subject} (${e.doiTuong}, phòng ${e.room})`).join(' | ')}`]);
  }
  for (const f of state.files) {
    if (d && f.date && !sameDate(f.date, d)) warns.push(['red', `File ${f.fileName} là ngày thi ${formatDate(f.date)}, khác ngày đang kiểm tra ${formatDate(d)}.`]);
    for (const w of f.warnings) warns.push(['amber', `${f.fileName}: ${w}`]);
  }
  if (state.schedule) {
    for (const r of results.filter((x) => x.status === 'missing-pdf')) warns.push(['amber', `File tổ chức thi có môn "${r.schedule.subject}" (${r.schedule.khoi} – ${r.schedule.doiTuong}, ${r.schedule.time}) nhưng chưa có PDF.`]);
    for (const r of results.filter((x) => x.status === 'unmatched-pdf')) warns.push(['amber', `PDF môn "${r.group.subject}" (${r.group.doiTuong}, ${r.group.time}) không có trong file tổ chức thi.`]);
  }
  for (const m of state.scheduleIssues) warns.push(['amber', `File tổ chức thi – ${m}`]);
  const unknownCap = caps.filter((x) => x.status === 'unknown').map((x) => x.base);
  if (unknownCap.length) warns.push(['amber', `Phòng không có trong danh sách phòng thi của hệ thống: ${[...new Set(unknownCap)].join(', ')}. Kiểm tra lại số phòng trong PDF.`]);
  $('#warnings').innerHTML = warns.length
    ? `<ul class="warn-list">${warns.map(([k, m]) => `<li class="${k}">${k === 'red' ? '⛔' : '⚠'} ${esc(m)}</li>`).join('')}</ul>`
    : '<p class="ok-msg">✓ Không phát hiện vấn đề: không trùng mã SV, không phòng nào vượt công suất.</p>';

  // Thẻ tóm tắt
  const nRed = warns.filter((w) => w[0] === 'red').length;
  const totalSv = files.reduce((s, f) => s + f.rows.length, 0);
  const matched = results.filter((r) => r.schedule && r.group).length;
  $('#summary-cards').innerHTML = [
    `<div class="stat ${nRed ? 'red' : 'green'}"><div class="label">Lỗi cần xử lý</div><div class="value">${nRed}</div></div>`,
    `<div class="stat amber"><div class="label">Cần xem lại</div><div class="value">${warns.length - nRed}</div></div>`,
    state.schedule ? `<div class="stat"><div class="label">Môn trong file TC thi có PDF</div><div class="value">${matched}/${schedule.length}</div></div>` : '',
    `<div class="stat"><div class="label">Số file PDF · nhóm môn</div><div class="value">${state.files.length} · ${groups.length}</div></div>`,
    `<div class="stat"><div class="label">Tổng thí sinh</div><div class="value">${totalSv.toLocaleString('vi-VN')}</div></div>`,
  ].join('');

  renderMatchTable(results, groups);
  renderDupTable(dups, files);

  $('#capacity-table').innerHTML = table([
    { label: 'Ca thi', key: 'time' },
    { label: 'Phòng', key: 'base' },
    {
      label: `SV từng cửa (1 CBCT ≤ ${cfg.maxPerProctor ?? 48})`, left: true,
      html: (r) => Object.entries(r.parts).sort(([a], [b]) => a.localeCompare(b, 'vi', { numeric: true }))
        .map(([k, v]) => (v > r.maxPerDoor ? `<b class="err-text">⛔ ${esc(k)}: ${v}</b>` : `${esc(k)}: ${v}`)).join(' · '),
    },
    { label: 'Tổng SV', key: 'total', num: true },
    { label: 'Công suất', get: (r) => r.capacity ?? '?', num: true },
    {
      label: 'Tình trạng',
      get: (r) => [r.status === 'over' && '⛔ Vượt công suất', r.status === 'unknown' && 'Chưa khai', r.doorsOver.length && '⛔ Cửa vượt số SV/CBCT']
        .filter(Boolean).join(' · ') || '✓',
    },
  ], caps, (r) => (r.doorsOver.length ? 'over' : r.status === 'ok' ? '' : r.status));

  $('#detail-table').innerHTML = table([
    { label: 'Giờ thi', key: 'time' },
    { label: 'Tên môn', key: 'subject', left: true },
    { label: 'Đối tượng', key: 'doiTuong', left: true },
    { label: 'Tổ', key: 'to' },
    { label: 'Lần', key: 'lan' },
    { label: 'Phòng', key: 'room' },
    { label: 'Số MSV', key: 'count', num: true },
    { label: 'KĐ ĐK', key: 'kddk', num: true },
    { label: 'MT/HT/BL', key: 'mthtbl', num: true },
    { label: 'Ghi chú khác', key: 'other', num: true },
  ], lastDetail);

  $('#noted-table').innerHTML = table(NOTED_COLS, lastNoted, (r) => (r.kind === 'other' ? 'review' : ''));
}

const NOTED_COLS = [
  { label: 'Giờ thi', key: 'time' }, { label: 'Tên môn', key: 'subject', left: true }, { label: 'Đối tượng', key: 'doiTuong', left: true },
  { label: 'Phòng', key: 'room' }, { label: 'Mã SV', key: 'msv' }, { label: 'Họ và tên', key: 'name', left: true },
  { label: 'Ghi chú (PDF)', key: 'note', left: true }, { label: 'Loại', key: 'kindLabel' },
];

/** Bảng MSV trùng trong cùng ca: mỗi lần xuất hiện một dòng, gộp theo (ca, MSV). */
function renderDupTable(dups, files) {
  const box = $('#dup-table');
  if (!files.length) { box.innerHTML = '<p class="muted">Chưa có file PDF để kiểm tra.</p>'; return; }
  if (!dups.length) { box.innerHTML = '<p class="ok-msg">✓ Không có mã SV nào trùng.</p>'; return; }
  const rows = dups.flatMap((d, i) => d.entries.map((e, j) => ({ ...e, stt: j === 0 ? i + 1 : '', time: j === 0 ? d.time : '', msv: j === 0 ? d.msv : '', times: j === 0 ? d.entries.length : '', first: j === 0 })));
  box.innerHTML = `<p class="small"><b class="err-text">⛔ Có ${dups.length} mã SV bị trùng trong cùng ca.</b></p>` + table([
    { label: 'STT', key: 'stt' },
    { label: 'Ca thi', key: 'time' },
    { label: 'Mã SV', key: 'msv' },
    { label: 'Số lần', key: 'times', num: true },
    { label: 'Họ và tên', key: 'name', left: true },
    { label: 'Tên môn', key: 'subject', left: true },
    { label: 'Đối tượng', key: 'doiTuong', left: true },
    { label: 'Phòng', key: 'room' },
    { label: 'File PDF', key: 'fileName', left: true },
  ], rows, (r) => (r.first ? 'over dup-first' : 'over'));
}

function renderMatchTable(results, groups) {
  const statusIcon = { auto: '✓', review: '🟡', 'missing-pdf': '✗ thiếu PDF', 'unmatched-pdf': '✗ ngoài lịch' };
  const cls = { auto: '', review: 'review', 'missing-pdf': 'missing', 'unmatched-pdf': 'unmatched' };
  const html = table([
    { label: '', html: (r) => statusIcon[r.status] },
    { label: 'Giờ', get: (r) => (r.schedule || r.group).time },
    { label: 'Tên môn (file TC thi)', left: true, get: (r) => r.schedule?.subject ?? '—' },
    { label: 'Khối', get: (r) => r.schedule?.khoi ?? '' },
    { label: 'Đối tượng (file TC thi)', left: true, get: (r) => r.schedule?.doiTuong ?? '' },
    { label: 'Lần', get: (r) => (r.schedule || r.group).lan },
    {
      label: 'PDF ghép', left: true,
      html: (r, i) => {
        if (!r.schedule) return `${esc(r.group.subject)} · ${esc(r.group.doiTuong)}<br><span class="muted small">${esc(r.group.sourceFiles.join(', '))}</span>`;
        const same = groups.filter((g) => g.time === r.schedule.time);
        const opts = [`<option value="">— chưa có PDF —</option>`].concat(same.map((g) => `<option value="${esc(g.key)}" ${r.group === g ? 'selected' : ''}>${esc(g.subject)} · ${esc(g.doiTuong)} · lần ${esc(g.lan)}</option>`));
        const confirm = r.status === 'review' ? ` <button class="btn small" data-confirm="${esc(scheduleKey(r.schedule))}">Đúng</button>` : '';
        return `<select data-sched="${esc(scheduleKey(r.schedule))}" data-time="${esc(r.schedule.time)}">${opts.join('')}</select>${confirm}`;
      },
    },
    { label: 'Phòng', get: (r) => r.group?.rooms.join(', ') ?? '' },
    { label: 'SL', num: true, get: (r) => r.group?.count ?? '' },
    { label: 'KĐ ĐK', num: true, get: (r) => r.group?.kddk ?? '' },
    { label: 'MT/HT/BL', num: true, get: (r) => r.group?.mthtbl ?? '' },
  ], results, (r) => cls[r.status]);
  $('#match-table').innerHTML = html;

  const byKey = new Map(groups.map((g) => [g.key, g]));
  $$('#match-table select').forEach((sel) => sel.addEventListener('change', () => {
    const sk = sel.dataset.sched;
    // Bỏ ghi nhớ cũ trỏ tới dòng lịch này
    for (const [k, v] of Object.entries(cfg.aliases)) if (v === sk) setAlias(k, null);
    const g = byKey.get(sel.value);
    if (g) setAlias(aliasKey(g), sk);
    persist();
    recompute();
  }));
  $$('#match-table button[data-confirm]').forEach((b) => b.addEventListener('click', () => {
    const r = results.find((x) => x.schedule && scheduleKey(x.schedule) === b.dataset.confirm);
    if (r?.group) { setAlias(aliasKey(r.group), b.dataset.confirm); persist(); recompute(); }
  }));
}

async function getTemplate() {
  const stored = IS_ADMIN ? localStorage.getItem(TEMPLATE_KEY) : null; // mẫu thử chỉ dùng cho quản trị
  if (stored) {
    const { data } = JSON.parse(stored);
    return Uint8Array.from(atob(data), (c) => c.charCodeAt(0)).buffer;
  }
  const res = await fetch('templates/Mau_Bao_cao.xlsx');
  if (!res.ok) throw new Error('Không tải được file mẫu có sẵn.');
  return res.arrayBuffer();
}

$('#btn-export-report').addEventListener('click', async () => {
  const st = $('#export-status');
  const d = checkDate();
  if (!d) return setStatus(st, 'Hãy chọn ngày thi.', 'err');
  const lines = buildReportLines(lastResults);
  if (!lines.length) return setStatus(st, 'Chưa có dữ liệu để xuất.', 'err');
  if (lastResults.some((r) => r.status === 'review') && !window.confirm('Còn dòng 🟡 chưa xác nhận ghép. Vẫn xuất báo cáo?')) return;
  try {
    setStatus(st, 'Đang tạo file…');
    const buf = await buildReport(await getTemplate(), d, lines, ExcelJS, state.tc?.report.staff);
    download(buf, `TC_thi_${formatDate(d, '.')}.xlsx`);
    setStatus(st, `✓ Đã xuất ${lines.length} môn thi.`, 'ok');
  } catch (e) {
    setStatus(st, e.message, 'err');
  }
});

$('#btn-export-detail').addEventListener('click', async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Thong_ke_chi_tiet');
  ws.addRow(['GIỜ THI', 'TÊN MÔN', 'ĐỐI TƯỢNG', 'TỔ', 'LẦN', 'PHÒNG', 'SỐ MSV', 'SỐ TS KĐ ĐK', 'SỐ TS MT/HT/BL', 'GHI CHÚ KHÁC']).font = { bold: true };
  lastDetail.forEach((r) => ws.addRow([r.time, r.subject, r.doiTuong, r.to, r.lan, r.room, r.count, r.kddk, r.mthtbl, r.other]));
  [10, 40, 30, 10, 6, 10, 10, 12, 14, 13].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  // Sheet 2: từng thí sinh có ghi chú, để biết cụ thể ai là KĐ ĐK, ai MT/HT/BL.
  const ws2 = wb.addWorksheet('DS_co_ghi_chu');
  ws2.addRow(NOTED_COLS.map((c) => c.label.toUpperCase())).font = { bold: true };
  lastNoted.forEach((r) => ws2.addRow(NOTED_COLS.map((c) => r[c.key])));
  [10, 40, 30, 10, 14, 28, 24, 14].forEach((w, i) => { ws2.getColumn(i + 1).width = w; });
  const d = checkDate();
  download(await wb.xlsx.writeBuffer(), `Thong_ke_chi_tiet_${d ? formatDate(d, '.') : ''}.xlsx`);
});

// =====================================================================
// ② THÙ LAO
// =====================================================================
// Dùng chung File tổ chức thi đã tải (xem loadTcFile ở tab ①).
const pay = { report: null, result: null, view: 'YHDP' };

$('#pay-date').addEventListener('change', () => computePay());

function computePay() {
  const st = $('#pay-status');
  if (!pay.report) return;
  const d = inputToDate($('#pay-date').value);
  $('#pay-day').textContent = d ? `${dayLabel(d)} → ${cfg.payDays.includes(weekday(d)) ? 'tính tất cả các ca' : `chỉ tính ca từ ${cfg.afterHours}`}` : '';
  const nNames = pay.report.rows.reduce((s, r) => s + r.names.length, 0);
  const msgs = pay.report.warnings.filter((w) => !(d && /Không xác định được ngày thi/.test(w)));
  if (!nNames) msgs.push('Chưa có tên CBCT nào trong cột H (Họ tên CBCT) của file.');
  setStatus(st, `Đọc ${pay.report.rows.length} dòng môn thi, ${nNames} lượt CBCT. ${msgs.join(' ')}`, msgs.length ? 'err' : 'ok');
  if (!d) { $('#pay-results').hidden = true; return; }
  pay.result = computePayroll(d, pay.report.rows, cfg);
  $('#pay-results').hidden = false;
  renderPay();
}

function renderPay() {
  const r = pay.result;
  $('#pay-cards').innerHTML = SOURCES.map((s) => `<div class="stat"><div class="label">${SOURCE_LABEL[s]}</div><div class="value">${money(r.bySource[s].total)}đ</div></div>`).join('')
    + `<div class="stat green"><div class="label">Tổng cộng</div><div class="value">${money(r.total)}đ</div></div>`;
  const views = [...SOURCES.map((s) => [s, `${SOURCE_LABEL[s]} (${r.bySource[s].lines.length})`]), ['person', 'Theo cán bộ'], ['detail', `Chi tiết ca (${r.payable.length})`], ['skipped', `Không tính (${r.skipped.length})`]];
  $('#pay-subtabs').innerHTML = views.map(([k, l]) => `<button data-v="${k}" class="${pay.view === k ? 'active' : ''}">${esc(l)}</button>`).join('');
  $$('#pay-subtabs button').forEach((b) => b.addEventListener('click', () => { pay.view = b.dataset.v; renderPay(); }));
  const dutyCols = [
    { label: 'Giờ', key: 'time' }, { label: 'Buổi', key: 'session' }, { label: 'Họ và tên', key: 'name', left: true },
    { label: 'Tên môn', key: 'subject', left: true }, { label: 'Khối', key: 'khoi' }, { label: 'Đối tượng', key: 'doiTuong', left: true },
    { label: 'Nguồn', get: (x) => SOURCE_LABEL[x.source] },
  ];
  let html;
  if (SOURCES.includes(pay.view)) {
    const src = r.bySource[pay.view];
    html = table([
      { label: 'STT', get: (x) => (x.total ? '' : src.lines.indexOf(x) + 1) }, { label: 'Họ và tên', key: 'name', left: true }, { label: 'Buổi', key: 'session' },
      { label: 'Số ca', key: 'count', num: true }, { label: 'Thành tiền', get: (x) => money(x.amount), num: true },
    ], [...src.lines, { name: 'TỔNG CỘNG', session: '', count: src.lines.reduce((s, x) => s + x.count, 0), amount: src.total, total: true }], (x) => (x.total ? 'total' : ''));
  } else if (pay.view === 'person') {
    html = table([
      { label: 'Họ và tên', key: 'name', left: true },
      ...SOURCES.map((s) => ({ label: SOURCE_LABEL[s], get: (x) => money(x[s]), num: true })),
      { label: 'Tổng', get: (x) => money(x.total), num: true },
    ], r.byPerson);
  } else {
    html = table(dutyCols, pay.view === 'detail' ? r.payable : r.skipped);
  }
  $('#pay-table').innerHTML = html;
}

$('#btn-export-pay').addEventListener('click', async () => {
  if (!pay.result) return;
  const d = pay.result.date;
  download(await buildPayrollWorkbook(pay.result, ExcelJS), `Thanh_toan_coi_thi_${d ? formatDate(d, '.') : ''}.xlsx`);
});

// =====================================================================
// ⚙ QUẢN TRỊ (chỉ hiện khi mở trang với ?admin)
// Công suất phòng, mức tiền, nguồn thanh toán nằm trong config/default.json, không hiển thị.
// =====================================================================
function renderSettings() {
  if (!IS_ADMIN) return;
  $('#cfg-abbr').value = Object.entries(cfg.abbreviations || {}).map(([k, v]) => `${k} = ${v}`).join('\n');
  $('#alias-count').textContent = Object.keys(cfg.aliases || {}).length;
  $('#alias-local-count').textContent = Object.keys(local.aliases || {}).length;
  const t = localStorage.getItem(TEMPLATE_KEY);
  $('#template-name').textContent = t ? `${JSON.parse(t).name} (đang thử trên máy này)` : 'Mẫu có sẵn (templates/Mau_Bao_cao.xlsx)';
}

function readAbbreviations() {
  const abbreviations = {};
  for (const line of $('#cfg-abbr').value.split('\n')) {
    const m = line.match(/^\s*([^=]+?)\s*=\s*(.+?)\s*$/);
    if (m) abbreviations[m[1]] = m[2];
  }
  return abbreviations;
}

if (IS_ADMIN) {
  $('#tab-btn-settings').hidden = false;
  $('#tab-settings').hidden = false;

  $('#btn-save-cfg').addEventListener('click', () => {
    local.abbreviations = readAbbreviations();
    persist();
    renderSettings();
    recompute();
    setStatus($('#cfg-status'), '✓ Đã lưu bản nháp trên máy này. Bấm "Xuất cấu hình" để đưa lên cho mọi người.', 'ok');
  });

  $('#btn-export-cfg').addEventListener('click', () => {
    local.abbreviations = readAbbreviations();
    persist();
    download(exportDefaultConfig(DEFAULTS, cfg), 'default.json', 'application/json');
    setStatus($('#cfg-status'), '✓ Đã xuất default.json. Chép vào thư mục config/ (thay file cũ) rồi commit + push. Sau khi web cập nhật, bấm "Bỏ bản nháp".', 'ok');
  });

  $('#btn-reset-cfg').addEventListener('click', () => {
    if (!window.confirm('Bỏ bản nháp trên máy này (từ viết tắt và các cặp ghép tay chưa đưa lên) để dùng đúng cấu hình chung đang chạy trên web?')) return;
    local = {};
    persist();
    renderSettings();
    recompute();
    setStatus($('#cfg-status'), 'Đã bỏ bản nháp, đang dùng cấu hình chung.', 'ok');
  });

  $('#template-input').addEventListener('change', async (e) => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    try {
      const buf = await f.arrayBuffer();
      const test = new ExcelJS.Workbook();
      await test.xlsx.load(buf);
      let bin = '';
      new Uint8Array(buf).forEach((b) => { bin += String.fromCharCode(b); });
      localStorage.setItem(TEMPLATE_KEY, JSON.stringify({ name: f.name, data: btoa(bin) }));
      renderSettings();
      setStatus($('#cfg-status'), `✓ Đang thử file mẫu ${f.name} trên máy này.`, 'ok');
    } catch (err) {
      setStatus($('#cfg-status'), `File mẫu không hợp lệ: ${err.message}`, 'err');
    }
  });
  $('#btn-reset-template').addEventListener('click', () => { localStorage.removeItem(TEMPLATE_KEY); renderSettings(); });
  $('#btn-download-template').addEventListener('click', async () => {
    download(await getTemplate(), 'Mau_Bao_cao.xlsx');
  });
}

// Bỏ các cặp ghép tay đã chọn trên máy này (người dùng thường không thấy nút này).
$('#btn-clear-alias').addEventListener('click', () => {
  delete local.aliases;
  persist();
  renderSettings();
  recompute();
});

// ---------------- Khởi động ----------------
await initConfig();
renderSettings();
renderTcSource();

