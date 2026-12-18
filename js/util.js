// Tiện ích dùng chung: chuẩn hóa chữ tiếng Việt, giờ, ngày, phòng.

/** Bỏ dấu, đ→d, chữ thường, ký tự không phải chữ/số thành khoảng trắng. */
export function normalizeText(s) {
  return String(s ?? '')
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/[đĐ]/g, 'd')
    .replace(/Ð/g, 'd') // chữ Ð (Icelandic) hay gặp trong PDF
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

const pad = (n) => String(n).padStart(2, '0');

/** Chuẩn hóa giờ về "HH:MM". Nhận "08h30", "8h", "08:30:00", phân số ngày Excel, Date. */
export function normalizeTime(v) {
  if (v === null || v === undefined || v === '') return null;
  if (v instanceof Date) {
    return `${pad(v.getUTCHours())}:${pad(v.getUTCMinutes())}`;
  }
  if (typeof v === 'number') {
    if (v < 0) return null;
    const mins = Math.round((v % 1) * 24 * 60);
    return `${pad(Math.floor(mins / 60) % 24)}:${pad(mins % 60)}`;
  }
  const m = String(v).trim().match(/^(\d{1,2})\s*[hH:]\s*(\d{1,2})?/);
  if (!m) return null;
  const h = Number(m[1]);
  const mi = Number(m[2] ?? 0);
  if (h > 23 || mi > 59) return null;
  return `${pad(h)}:${pad(mi)}`;
}

/** Số phút từ 0h của chuỗi "HH:MM". */
export function timeToMinutes(t) {
  const [h, m] = String(t).split(':').map(Number);
  return h * 60 + m;
}

/** Đọc ngày: "T3 01/12/2026", "1/12/2026", "01.12.26", "Date(2026,11,1)", Date. */
export function parseViDate(v, defaultYear = null) {
  if (v === null || v === undefined || v === '') return null;
  if (v instanceof Date) {
    return { d: v.getUTCDate(), m: v.getUTCMonth() + 1, y: v.getUTCFullYear() };
  }
  const s = String(v);
  let m = s.match(/Date\((\d{4}),\s*(\d{1,2}),\s*(\d{1,2})/);
  if (m) return { d: Number(m[3]), m: Number(m[2]) + 1, y: Number(m[1]) };
  m = s.match(/(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{2,4})/);
  if (m) {
    let y = Number(m[3]);
    if (y < 100) y += 2000;
    const d = Number(m[1]);
    const mo = Number(m[2]);
    if (d < 1 || d > 31 || mo < 1 || mo > 12) return null;
    return { d, m: mo, y };
  }
  m = s.match(/(?:^|\s|T\d\s*)(\d{1,2})\s*\/\s*(\d{1,2})\s*$/);
  if (m && defaultYear) {
    const d = Number(m[1]);
    const mo = Number(m[2]);
    if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) return { d, m: mo, y: defaultYear };
  }
  return null;
}

export const sameDate = (a, b) => !!a && !!b && a.d === b.d && a.m === b.m && a.y === b.y;

/** Thứ trong tuần (0 = CN, 6 = T7). */
export const weekday = (dt) => new Date(Date.UTC(dt.y, dt.m - 1, dt.d)).getUTCDay();

export const formatDate = (dt, sep = '/') => `${pad(dt.d)}${sep}${pad(dt.m)}${sep}${dt.y}`;

const EMPTY_NOTES = ['', 'none', 'nan', 'kdd', 'khong xac dinh', 'chua co thong tin'];

/**
 * Phân loại ô Ghi chú của một thí sinh trong PDF:
 * 'kddk' (KĐĐK, KĐ ĐK, KDDK, KĐ-ĐK, Không đủ điều kiện),
 * 'mthtbl' (MT, Miễn thi, HT, Hoãn thi, BL, Bảo lưu), 'other' (ghi chú khác), null (trống).
 */
export function classifyNote(note) {
  const n = normalizeText(note);
  if (EMPTY_NOTES.includes(n)) return null;
  if (n.replace(/ /g, '').includes('kddk') || n.includes('khong du dieu kien')) return 'kddk';
  const tokens = n.split(' ');
  if (['mt', 'ht', 'bl'].some((t) => tokens.includes(t)) || /mien thi|hoan thi|bao luu/.test(n)) return 'mthtbl';
  return 'other';
}

/** Phòng gốc: cụm số đầu tiên ("402A" → "402"); không có số thì giữ nguyên. */
export function roomBase(room) {
  const s = String(room ?? '').trim();
  const m = s.match(/\d+/);
  return m ? m[0] : s;
}

function bigrams(s) {
  const t = ` ${normalizeText(s)} `;
  const out = new Map();
  for (let i = 0; i < t.length - 1; i++) {
    const g = t.slice(i, i + 2);
    out.set(g, (out.get(g) || 0) + 1);
  }
  return out;
}

/** Độ giống 0..1 (hệ số Dice trên cặp ký tự). */
export function similarity(a, b) {
  const A = bigrams(a);
  const B = bigrams(b);
  let inter = 0;
  let total = 0;
  for (const [g, n] of A) { total += n; if (B.has(g)) inter += Math.min(n, B.get(g)); }
  for (const n of B.values()) total += n;
  return total === 0 ? 0 : (2 * inter) / total;
}
