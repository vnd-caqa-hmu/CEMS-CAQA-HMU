// Các kiểm tra trên danh sách thi: trùng mã SV, công suất phòng, bảng tổng hợp.
import { roomBase, classifyNote } from './util.js';

const NOTE_LABEL = { kddk: 'KĐ ĐK', mthtbl: 'MT/HT/BL', other: 'Ghi chú khác' };

/** Danh sách thí sinh có ghi chú (KĐ ĐK, MT/HT/BL, khác) để biết cụ thể là ai. */
export function notedStudents(files) {
  const out = [];
  for (const { f, r } of allRows(files)) {
    const kind = classifyNote(r.note);
    if (!kind) continue;
    out.push({ time: r.time, subject: f.subject, doiTuong: f.doiTuong, lan: f.lan, room: r.room, msv: r.msv, name: r.name, note: r.note, kind, kindLabel: NOTE_LABEL[kind], fileName: f.fileName });
  }
  const order = { kddk: 0, mthtbl: 1, other: 2 };
  return out.sort((a, b) => a.time.localeCompare(b.time) || a.subject.localeCompare(b.subject, 'vi') || order[a.kind] - order[b.kind] || a.room.localeCompare(b.room, 'vi', { numeric: true }));
}

function* allRows(files) {
  for (const f of files) for (const r of f.rows) yield { f, r };
}

/** Cùng ca (giờ thi) mà một MSV xuất hiện từ 2 lần. */
export function checkDuplicates(files) {
  const map = new Map();
  for (const { f, r } of allRows(files)) {
    const msv = r.msv.trim();
    if (!msv) continue;
    const key = `${r.time}|${msv}`;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push({ subject: f.subject, doiTuong: f.doiTuong, room: r.room, name: r.name, fileName: f.fileName });
  }
  const out = [];
  for (const [key, entries] of map) {
    if (entries.length < 2) continue;
    const [time, msv] = key.split('|');
    out.push({ time, msv, entries });
  }
  return out.sort((a, b) => a.time.localeCompare(b.time) || a.msv.localeCompare(b.msv));
}

/** Tên cửa chuẩn hóa: "302 a" → "302A", "302" → "302" (không ghi cửa). */
export function doorKey(room) {
  const s = String(room ?? '').trim().toUpperCase();
  const m = s.match(/(\d+)\s*([A-Z])?/);
  return m ? `${m[1]}${m[2] || ''}` : s;
}

/**
 * Tổng SV theo (ca, phòng gốc) so với công suất, và số SV từng cửa (A/B) trong ca:
 * mỗi cửa 1 CBCT phụ trách, tối đa maxPerDoor SV. rooms: [{room, capacity}]
 */
export function checkCapacity(files, rooms = [], maxPerDoor = 48) {
  const capOf = new Map(rooms.filter((r) => r.room).map((r) => [roomBase(r.room), Number(r.capacity)]));
  const map = new Map();
  for (const { r } of allRows(files)) {
    if (!r.room) continue;
    const base = roomBase(r.room);
    const key = `${r.time}|${base}`;
    if (!map.has(key)) map.set(key, { time: r.time, base, total: 0, parts: {} });
    const g = map.get(key);
    g.total++;
    const door = doorKey(r.room);
    g.parts[door] = (g.parts[door] || 0) + 1;
  }
  return [...map.values()]
    .map((g) => {
      const capacity = capOf.has(g.base) && Number.isFinite(capOf.get(g.base)) ? capOf.get(g.base) : null;
      const status = capacity === null ? 'unknown' : g.total > capacity ? 'over' : 'ok';
      const doorsOver = maxPerDoor ? Object.entries(g.parts).filter(([, n]) => n > maxPerDoor).map(([door, n]) => ({ door, n })) : [];
      return { ...g, capacity, status, doorsOver, maxPerDoor };
    })
    .sort((a, b) => a.time.localeCompare(b.time) || a.base.localeCompare(b.base, 'vi', { numeric: true }));
}

/** Tổng SV theo (ca, phòng) — như bảng "Kiểm tra tổng số SV theo phòng" bản cũ. */
export function roomSummary(files) {
  const map = new Map();
  for (const { r } of allRows(files)) {
    const key = `${r.time}|${r.room}`;
    map.set(key, (map.get(key) || 0) + 1);
  }
  return [...map.entries()]
    .map(([k, total]) => { const [time, room] = k.split('|'); return { time, room, total }; })
    .sort((a, b) => a.time.localeCompare(b.time) || a.room.localeCompare(b.room, 'vi', { numeric: true }));
}

/** Tổ: số thuần hoặc trống → "-", có chữ (CH 33, NT48) → giữ nguyên. */
export function processTo(v) {
  const s = String(v ?? '').trim();
  if (!s || ['none', 'nan', 'kđđ', 'chưa có thông tin'].includes(s.toLowerCase())) return '-';
  if (/^\d+$/.test(s)) return '-';
  return s;
}

/** Thống kê chi tiết theo Môn – Phòng – Tổ, đếm KĐ ĐK, MT/HT/BL, ghi chú khác. */
export function detailSummary(files) {
  const map = new Map();
  for (const { f, r } of allRows(files)) {
    const to = processTo(r.to);
    const key = [r.time, f.subject, f.doiTuong, to, f.lan, r.room].join('|');
    if (!map.has(key)) map.set(key, { time: r.time, subject: f.subject, doiTuong: f.doiTuong, to, lan: f.lan, room: r.room, count: 0, kddk: 0, mthtbl: 0, other: 0 });
    const g = map.get(key);
    g.count++;
    const kind = classifyNote(r.note);
    if (kind) g[kind]++;
  }
  return [...map.values()].sort(
    (a, b) => a.time.localeCompare(b.time) || a.subject.localeCompare(b.subject, 'vi') || a.room.localeCompare(b.room, 'vi', { numeric: true })
  );
}
