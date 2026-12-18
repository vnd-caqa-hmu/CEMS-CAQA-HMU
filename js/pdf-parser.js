// Đọc PDF danh sách thi: phần đầu trang (môn, đối tượng, lần, ngày) + bảng thí sinh.
import { normalizeText, normalizeTime, parseViDate, classifyNote } from './util.js';

const HEADER_KEYS = [
  ['stt', ['stt']],
  ['msv', ['msv', 'ma sv', 'ma sinh vien']],
  ['name', ['ho va ten', 'ho ten']],
  ['lop', ['lop']],
  ['to', ['to']],
  ['room', ['phong', 'phong thi']],
  ['time', ['ca thi', 'gio thi', 'ca']],
  ['note', ['ghi chu']],
];

function keyOfHeader(str) {
  const n = normalizeText(str);
  for (const [k, names] of HEADER_KEYS) if (names.includes(n)) return k;
  return null;
}

/** Gom các mẩu chữ thành dòng theo toạ độ y (PDF: y lớn ở trên). */
function toLines(items) {
  const sorted = items
    .filter((it) => String(it.str).trim() !== '')
    .slice()
    .sort((a, b) => b.y - a.y || a.x - b.x);
  const lines = [];
  for (const it of sorted) {
    const last = lines[lines.length - 1];
    if (last && Math.abs(last.y - it.y) <= 2.5) last.items.push(it);
    else lines.push({ y: it.y, items: [it] });
  }
  for (const l of lines) {
    l.items.sort((a, b) => a.x - b.x);
    l.text = l.items.map((i) => String(i.str).trim()).join(' ').replace(/\s+/g, ' ');
  }
  return lines;
}

const center = (it) => it.x + (it.w || 0) / 2;

function parseHeaderText(text, hdr) {
  let m = text.match(/DANH SÁCH THÍ SINH DỰ THI TRẮC NGHIỆM\s*\n?\s*([^\n]*)/i);
  if (m) {
    let subj = m[1].trim();
    if (!subj) {
      const after = text.slice(m.index + m[0].length).split('\n').map((s) => s.trim()).filter(Boolean);
      subj = after[0] || '';
    }
    if (subj) hdr.subject = subj;
    const dt = text.match(/1\.\s*Đối tượng\s*:\s*(.*?)(?:\s+2\.\s*Lần thi|\n|$)/i);
    if (dt) hdr.doiTuong = dt[1].trim();
    const lan = text.match(/Lần thi\s*:\s*(\d+)/i);
    if (lan) hdr.lan = lan[1];
  } else {
    m = text.match(/DANH SÁCH THÍ SINH DỰ THI MÔN\s*:\s*([^\n]*)/i);
    if (m) {
      hdr.subject = m[1].trim();
      const dl = text.match(/ĐỐI TƯỢNG\s*:\s*(.*?)\s*-\s*LẦN\s*(\d+)/i);
      if (dl) { hdr.doiTuong = dl[1].trim(); hdr.lan = dl[2]; }
    }
  }
  const nd = text.match(/Ngày thi\s*:\s*([^\n]*)/i);
  if (nd) {
    const d = parseViDate(nd[1]);
    if (d) hdr.date = d;
  }
}

/**
 * @param {Array<Array<{str:string,x:number,y:number,w:number}>>} pages
 * @param {string} [fileName]
 */
export function parsePdfPages(pages, fileName = '') {
  const hdr = { subject: '', doiTuong: '', lan: '', date: null };
  const rows = [];
  const warnings = [];
  let cols = null; // [{key, c}]

  for (const items of pages) {
    const lines = toLines(items);
    const headerLineIdx = lines.findIndex((l) => {
      const keys = l.items.map((i) => keyOfHeader(i.str));
      return keys.includes('stt') && keys.includes('msv');
    });
    const textAbove = lines
      .slice(0, headerLineIdx >= 0 ? headerLineIdx : lines.length)
      .map((l) => l.text)
      .join('\n');
    parseHeaderText(textAbove, hdr);

    if (headerLineIdx >= 0) {
      cols = lines[headerLineIdx].items
        .map((i) => ({ key: keyOfHeader(i.str), c: center(i) }))
        .filter((c) => c.key);
    }
    if (!cols) continue;

    let prev = null;
    for (const line of lines.slice(headerLineIdx + 1)) {
      const rec = {};
      for (const it of line.items) {
        const c = center(it);
        let best = cols[0];
        for (const col of cols) if (Math.abs(col.c - c) < Math.abs(best.c - c)) best = col;
        rec[best.key] = rec[best.key] ? `${rec[best.key]} ${String(it.str).trim()}` : String(it.str).trim();
      }
      const msv = (rec.msv || '').trim();
      if (msv && /\d/.test(msv)) {
        prev = {
          stt: rec.stt || '',
          msv,
          name: rec.name || '',
          lop: rec.lop || '',
          to: rec.to || '',
          room: (rec.room || '').trim(),
          time: normalizeTime(rec.time) || (rec.time || '').trim(),
          note: (rec.note || '').trim(),
          y: line.y,
        };
        rows.push(prev);
      } else if (prev && prev.y - line.y < 14 && !/^page \d+ of \d+$/i.test(line.text)) {
        // Dòng tràn (tên dài xuống dòng): nối vào dòng trước.
        for (const k of ['name', 'lop', 'note']) if (rec[k]) prev[k] = `${prev[k]} ${rec[k]}`.trim();
        prev.y = line.y;
      }
    }
  }

  hdr.subject = hdr.subject.replace(/^\d+\s+/, '').trim();
  if (!hdr.subject) warnings.push('Không đọc được tên môn');
  if (!rows.length) warnings.push('Không đọc được bảng thí sinh');
  const missingTime = rows.filter((r) => !/^\d\d:\d\d$/.test(r.time)).length;
  if (missingTime) warnings.push(`${missingTime} dòng không đọc được ca thi`);
  for (const r of rows) delete r.y;
  return { fileName, ...hdr, rows, warnings };
}

/** Trình duyệt / Node: đọc PDF bằng pdf.js rồi phân tích. */
export async function extractPdf(data, pdfjsLib, fileName = '') {
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(data), isEvalSupported: false }).promise;
  const pages = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    pages.push(tc.items.map((it) => ({ str: it.str, x: it.transform[4], y: it.transform[5], w: it.width })));
  }
  await doc.destroy();
  return parsePdfPages(pages, fileName);
}

/** Gom thí sinh thành nhóm môn thi: (giờ, môn, đối tượng, lần). */
export function groupExams(files) {
  const map = new Map();
  for (const f of files) {
    for (const r of f.rows) {
      const key = [r.time, f.subject, f.doiTuong, f.lan].join('|');
      if (!map.has(key)) {
        map.set(key, { key, time: r.time, subject: f.subject, doiTuong: f.doiTuong, lan: f.lan, date: f.date, rooms: new Set(), count: 0, kddk: 0, mthtbl: 0, sourceFiles: new Set() });
      }
      const g = map.get(key);
      if (r.room) g.rooms.add(r.room);
      g.count++;
      const kind = classifyNote(r.note);
      if (kind === 'kddk') g.kddk++;
      if (kind === 'mthtbl') g.mthtbl++;
      g.sourceFiles.add(f.fileName);
    }
  }
  return [...map.values()]
    .map((g) => ({ ...g, rooms: [...g.rooms].sort((a, b) => a.localeCompare(b, 'vi', { numeric: true })), sourceFiles: [...g.sourceFiles] }))
    .sort((a, b) => a.time.localeCompare(b.time) || a.subject.localeCompare(b.subject, 'vi'));
}
