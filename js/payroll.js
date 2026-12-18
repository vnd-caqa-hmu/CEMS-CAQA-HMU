// Tính thù lao coi thi theo buổi, tách 3 nguồn: Viện YHDP, Viện RHM, Trường.
import { normalizeText, normalizeTime, parseViDate, sameDate, timeToMinutes, weekday, formatDate } from './util.js';

export const SOURCES = ['YHDP', 'RHM', 'Truong'];
export const SOURCE_LABEL = { YHDP: 'Viện YHDP', RHM: 'Viện RHM', Truong: 'Trường' };
const SESSION_ORDER = { 'Sáng': 0, 'Chiều': 1, 'Tối': 2 };

/** Lấy chữ của một ô ExcelJS (chuỗi, số, rich text, công thức). */
export function cellText(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map((t) => t.text).join('');
    if ('result' in v) return cellText(v.result);
    if ('text' in v) return String(v.text);
    if (v instanceof Date) return v.toISOString();
  }
  return String(v);
}
const cellRaw = (v) => (v && typeof v === 'object' && !(v instanceof Date) && 'result' in v ? v.result : v);

/** Tách ô Họ tên CBCT thành danh sách tên, bỏ số thứ tự. */
export function splitNames(cell) {
  if (cell === null || cell === undefined) return [];
  return String(cell)
    .split(/\n|,|;/)
    .map((s) => s.replace(/^\s*\d+\s*[.,)\-]*\s*-*\s*/, '').replace(/\s+/g, ' ').trim())
    .filter((s) => s && !/^\d+$/.test(s));
}

/** Khóa so tên người: NFC, chữ thường, gộp khoảng trắng. */
export const personKey = (name) => String(name).normalize('NFC').toLowerCase().replace(/\s+/g, ' ').trim();

/**
 * Xếp nguồn thanh toán theo Đối tượng + Khối. sources: {YHDP:[...], RHM:[...]}
 * Từ khóa 1 từ khớp khi một từ trong chuỗi bằng, bắt đầu hoặc kết thúc bằng nó
 * (CNYTCC, Y3RHM); từ khóa nhiều từ khớp theo cụm từ.
 */
export function classifySource(row, sources = {}) {
  const text = normalizeText(`${row.doiTuong || ''} ${row.khoi || ''}`);
  const tokens = text.split(' ').filter(Boolean);
  for (const src of ['YHDP', 'RHM']) {
    for (const kw of sources[src] || []) {
      const k = normalizeText(kw);
      if (!k) continue;
      const hit = k.includes(' ')
        ? ` ${text} `.includes(` ${k} `)
        : tokens.some((t) => t === k || (k.length >= 3 && (t.startsWith(k) || t.endsWith(k))));
      if (hit) return src;
    }
  }
  return 'Truong';
}

export function session(time) {
  const m = timeToMinutes(time);
  if (m < 12 * 60) return 'Sáng';
  if (m < 17 * 60) return 'Chiều';
  return 'Tối';
}

export function isPayable(date, time, cfg) {
  const days = cfg.payDays ?? [6, 0];
  if (days.includes(weekday(date))) return true;
  return timeToMinutes(time) >= timeToMinutes(cfg.afterHours || '17:00');
}

export function rateFor(count, rates = [200000, 400000, 500000]) {
  if (count <= 0) return 0;
  return rates[Math.min(count, rates.length) - 1];
}

/**
 * Đọc sheet báo cáo ngày (dòng 19 tới dòng "TỔNG SỐ").
 * Ngày: ưu tiên tên sheet (dd.mm.yy), không có thì W1–W3.
 */
export function readReportSheet(ws) {
  const warnings = [];
  const fromName = parseViDate(ws.name);
  const w = ['W1', 'W2', 'W3'].map((a) => Number(cellRaw(ws.getCell(a).value)));
  const fromCells = w.every((n) => Number.isFinite(n) && n > 0) ? { d: w[0], m: w[1], y: w[2] } : null;
  const date = fromName || fromCells;
  if (fromName && fromCells && !sameDate(fromName, fromCells)) {
    warnings.push(`Tên sheet là ngày ${formatDate(fromName)} nhưng ô W1–W3 ghi ${formatDate(fromCells)}. Đang dùng ngày theo tên sheet, hãy kiểm tra lại.`);
  }
  if (!date) warnings.push('Không xác định được ngày thi, hãy chọn ngày bằng tay.');

  const rows = [];
  for (let r = 19; r <= Math.max(ws.rowCount, 19); r++) {
    const c = cellText(ws.getCell(`C${r}`).value).trim();
    if (normalizeText(c) === 'tong so') break;
    const time = normalizeTime(cellRaw(ws.getCell(`B${r}`).value));
    if (!time || !c) {
      const hasNames = splitNames(cellText(ws.getCell(`H${r}`).value)).length > 0;
      if (hasNames) warnings.push(`Bỏ qua dòng ${r}: có tên CBCT nhưng ${!time ? 'không đọc được giờ thi' : 'thiếu tên môn'}.`);
      continue;
    }
    rows.push({
      row: r,
      time,
      subject: c,
      khoi: cellText(ws.getCell(`D${r}`).value).trim(),
      doiTuong: cellText(ws.getCell(`E${r}`).value).replace(/\s+/g, ' ').trim(),
      lan: cellText(cellRaw(ws.getCell(`F${r}`).value)).trim(),
      cbctCount: cellRaw(ws.getCell(`G${r}`).value) ?? null, // SL CBCT, giữ nguyên để xuất lại
      cbctNames: cellText(ws.getCell(`H${r}`).value), // Họ tên CBCT, giữ nguyên cách ghi
      rooms: cellText(ws.getCell(`I${r}`).value).trim(),
      names: splitNames(cellText(ws.getCell(`H${r}`).value)),
    });
  }
  // Thành phần tổ chức thi (dòng 12–16) để xuất lại vào báo cáo.
  const staff = {};
  for (const a of STAFF_CELLS) {
    const v = cellText(ws.getCell(a).value).trim();
    if (v) staff[a] = v;
  }
  return { date, rows, warnings, staff };
}

/** Ô Thành phần tổ chức thi: Giám sát, CBTC, Trực KT1–3 (cột D) và Thanh tra… (cột I). */
export const STAFF_CELLS = ['D12', 'D13', 'D14', 'D15', 'D16', 'I12', 'I13', 'I14', 'I15'];

/** Tính tiền: mỗi (CBCT, buổi, nguồn) áp mức 1/2/≥3 ca. */
export function computePayroll(date, rows, cfg) {
  const payable = [];
  const skipped = [];
  const seen = new Set();
  const display = new Map(); // khóa → cách viết đầu tiên
  for (const r of rows) {
    const source = classifySource(r, cfg.sources);
    const ses = session(r.time);
    const ok = date ? isPayable(date, r.time, cfg) : false;
    for (const raw of r.names) {
      const pk = personKey(raw);
      if (!display.has(pk)) display.set(pk, raw.normalize('NFC').replace(/\s+/g, ' ').trim());
      const name = display.get(pk);
      const duty = { name, time: r.time, session: ses, source, subject: r.subject, khoi: r.khoi, doiTuong: r.doiTuong, rooms: r.rooms || '' };
      if (!ok) { skipped.push(duty); continue; }
      const k = `${name}|${r.time}|${source}`;
      if (seen.has(k)) continue; // cùng giờ, cùng nguồn ghi 2 dòng → 1 ca
      seen.add(k);
      payable.push(duty);
    }
  }
  const bySource = Object.fromEntries(SOURCES.map((s) => [s, { lines: [], total: 0 }]));
  const groups = new Map();
  for (const d of payable) {
    const k = `${d.source}|${d.name}|${d.session}`;
    if (!groups.has(k)) groups.set(k, { source: d.source, name: d.name, session: d.session, count: 0 });
    groups.get(k).count++;
  }
  const persons = new Map();
  for (const g of groups.values()) {
    const amount = rateFor(g.count, cfg.rates);
    bySource[g.source].lines.push({ name: g.name, session: g.session, count: g.count, amount });
    bySource[g.source].total += amount;
    if (!persons.has(g.name)) persons.set(g.name, { name: g.name, YHDP: 0, RHM: 0, Truong: 0, total: 0 });
    const p = persons.get(g.name);
    p[g.source] += amount;
    p.total += amount;
  }
  const byName = (a, b) => a.name.localeCompare(b.name, 'vi');
  for (const s of SOURCES) bySource[s].lines.sort((a, b) => byName(a, b) || SESSION_ORDER[a.session] - SESSION_ORDER[b.session]);
  const byPerson = [...persons.values()].sort(byName);
  const total = SOURCES.reduce((t, s) => t + bySource[s].total, 0);
  const byTime = (a, b) => a.time.localeCompare(b.time) || byName(a, b);
  return { date, payable: payable.sort(byTime), skipped: skipped.sort(byTime), bySource, byPerson, total };
}

/** Xuất file Excel thanh toán. */
export async function buildPayrollWorkbook(result, ExcelJS) {
  const wb = new ExcelJS.Workbook();
  const money = '#,##0';
  const title = result.date ? `ngày ${formatDate(result.date)}` : '';
  const addSheet = (name, heading, columns, rows, totalCol) => {
    const ws = wb.addWorksheet(name);
    ws.addRow([heading]).font = { bold: true, size: 13 };
    ws.addRow([]);
    const h = ws.addRow(columns.map((c) => c.header));
    h.font = { bold: true };
    h.eachCell((c) => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F2' } }; });
    rows.forEach((r, i) => ws.addRow(columns.map((c) => (c.key === '#' ? i + 1 : r[c.key]))));
    if (totalCol) {
      const t = ws.addRow(columns.map((c, i) => (i === 1 ? 'TỔNG CỘNG' : c.key === totalCol ? rows.reduce((s, r) => s + r[totalCol], 0) : null)));
      t.font = { bold: true };
    }
    columns.forEach((c, i) => {
      const col = ws.getColumn(i + 1);
      col.width = c.width || 16;
      if (c.money) col.numFmt = money;
    });
    ws.eachRow((row, n) => { if (n >= 3) row.eachCell({ includeEmpty: true }, (c) => { c.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } }; }); });
    return ws;
  };
  const srcCols = [
    { header: 'STT', key: '#', width: 6 },
    { header: 'Họ và tên', key: 'name', width: 28 },
    { header: 'Buổi', key: 'session', width: 10 },
    { header: 'Số ca', key: 'count', width: 8 },
    { header: 'Thành tiền', key: 'amount', width: 14, money: true },
  ];
  const sheetName = { YHDP: 'Vien_YHDP', RHM: 'Vien_RHM', Truong: 'Truong' };
  for (const s of SOURCES) {
    addSheet(sheetName[s], `THANH TOÁN COI THI – ${SOURCE_LABEL[s].toUpperCase()} – ${title}`, srcCols, result.bySource[s].lines, 'amount');
  }
  addSheet('Theo_GV', `TỔNG HỢP THEO CÁN BỘ – ${title}`, [
    { header: 'STT', key: '#', width: 6 },
    { header: 'Họ và tên', key: 'name', width: 28 },
    { header: 'Viện YHDP', key: 'YHDP', money: true },
    { header: 'Viện RHM', key: 'RHM', money: true },
    { header: 'Trường', key: 'Truong', money: true },
    { header: 'Tổng', key: 'total', money: true },
  ], result.byPerson, 'total');
  const dutyCols = [
    { header: 'STT', key: '#', width: 6 },
    { header: 'Giờ thi', key: 'time', width: 9 },
    { header: 'Buổi', key: 'session', width: 9 },
    { header: 'Họ và tên', key: 'name', width: 28 },
    { header: 'Tên môn', key: 'subject', width: 36 },
    { header: 'Khối', key: 'khoi', width: 10 },
    { header: 'Đối tượng', key: 'doiTuong', width: 28 },
    { header: 'Phòng', key: 'rooms', width: 20 },
    { header: 'Nguồn', key: 'sourceLabel', width: 12 },
  ];
  const lbl = (arr) => arr.map((d) => ({ ...d, sourceLabel: SOURCE_LABEL[d.source] }));
  addSheet('Chi_tiet_ca', `CHI TIẾT CA COI THI ĐƯỢC TÍNH – ${title}`, dutyCols, lbl(result.payable));
  addSheet('Khong_tinh', `CA KHÔNG TÍNH TIỀN (TRONG GIỜ HÀNH CHÍNH) – ${title}`, dutyCols, lbl(result.skipped));
  return wb.xlsx.writeBuffer();
}
