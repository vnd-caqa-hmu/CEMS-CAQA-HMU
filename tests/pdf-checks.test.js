import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import { extractPdf, groupExams, parsePdfPages } from '../js/pdf-parser.js';
import { checkDuplicates, checkCapacity, roomSummary, detailSummary, notedStudents } from '../js/checks.js';
import { classifyNote } from '../js/util.js';

const SAMPLE = 'tests/fixtures/sample.pdf';

test('đọc PDF mẫu', { skip: !fs.existsSync(SAMPLE) }, async () => {
  const f = await extractPdf(fs.readFileSync(SAMPLE), pdfjs, 'sample.pdf');
  assert.equal(f.subject, 'Tiếng anh CN nâng cao 2 (nghe, đọc)');
  assert.equal(f.doiTuong, 'Y2 ĐD TT');
  assert.equal(f.lan, '1');
  assert.deepEqual(f.date, { d: 1, m: 12, y: 2026 });
  assert.equal(f.rows.length, 120);
  assert.equal(f.rows[0].stt, '1');
  assert.match(f.rows[0].msv, /^\d{10}$/);
  assert.ok(f.rows[0].name.length > 3);
  assert.match(f.rows[0].room, /^\d{3}[AB]$/);
  assert.equal(f.rows[0].time, '08:30');
  assert.equal(f.rows.filter((r) => r.note === 'KĐ ĐK').length, 6);
  assert.deepEqual(f.warnings, []);
  const [g] = groupExams([f]);
  assert.deepEqual(g.rooms, ['401A', '402A', '403A']);
  assert.equal(g.count, 120);
  assert.equal(g.kddk, 6);
});

// PDF giả lập dạng "MÔN :" với 1 trang
const it = (str, x, y, w = 20) => ({ str, x, y, w });
const fakePage = [
  it('DANH SÁCH THÍ SINH DỰ THI MÔN : Vi sinh', 100, 800, 200),
  it('ĐỐI TƯỢNG : BS YHDP - LẦN 2', 100, 785, 200),
  it('STT', 20, 700), it('MSV', 80, 700), it('HỌ VÀ TÊN', 200, 700, 60), it('TỔ', 400, 700), it('PHÒNG', 450, 700), it('CA THI', 500, 700), it('GHI CHÚ', 560, 700),
  it('1', 25, 680, 5), it('0000000001', 70, 680, 40), it('Nguyễn Văn A', 180, 680, 60), it('CH 33', 398, 680), it('402 B', 452, 680), it('8h30', 502, 680),
];

test('PDF dạng "MÔN :"', () => {
  const f = parsePdfPages([fakePage], 'b.pdf');
  assert.equal(f.subject, 'Vi sinh');
  assert.equal(f.doiTuong, 'BS YHDP');
  assert.equal(f.lan, '2');
  assert.equal(f.rows[0].room, '402 B');
  assert.equal(f.rows[0].time, '08:30');
  assert.equal(f.rows[0].to, 'CH 33');
});

const mk = (subject, doiTuong, rows) => ({ fileName: subject + doiTuong, subject, doiTuong, lan: '1', date: null, rows, warnings: [] });
const st = (msv, room, time = '08:30', note = '', to = '1') => ({ stt: '', msv, name: '', lop: '', to, room, time, note });

test('cùng môn khác đối tượng cùng ca không bị gộp', () => {
  const g = groupExams([mk('Vi sinh', 'YHDP', [st('1', '301A')]), mk('Vi sinh', 'XNYH', [st('2', '301A')])]);
  assert.equal(g.length, 2);
});

test('trùng mã SV cùng ca', () => {
  const files = [mk('A', 'X', [st('111', '401A'), st('222', '401A')]), mk('B', 'Y', [st('111', '303A'), st('333', '303A', '13:30')])];
  const d = checkDuplicates(files);
  assert.equal(d.length, 1);
  assert.equal(d[0].msv, '111');
  assert.deepEqual(d[0].entries.map((e) => e.subject), ['A', 'B']);
  const other = [mk('A', 'X', [st('111', '401A')]), mk('B', 'Y', [st('111', '303A', '13:30')])];
  assert.equal(checkDuplicates(other).length, 0);
});

test('công suất phòng gộp cửa A/B', () => {
  const rows = [...Array(45)].map((_, i) => st('a' + i, '402A')).concat([...Array(47)].map((_, i) => st('b' + i, '402 B')));
  const files = [mk('A', 'X', rows.slice(0, 45)), mk('B', 'Y', rows.slice(45)), mk('C', 'Z', [st('c', '501')])];
  const cap = checkCapacity(files, [{ room: '402', capacity: 80 }]);
  const r402 = cap.find((c) => c.base === '402');
  assert.equal(r402.total, 92);
  assert.equal(r402.status, 'over');
  assert.deepEqual(r402.parts, { '402A': 45, '402B': 47 });
  assert.deepEqual(r402.doorsOver, []);
  assert.equal(cap.find((c) => c.base === '501').status, 'unknown');
  assert.equal(checkCapacity(files, [{ room: '402', capacity: 92 }]).find((c) => c.base === '402').status, 'ok');
});

test('cửa vượt số SV 1 CBCT phụ trách (nhiều đối tượng cùng cửa trong 1 ca)', () => {
  const files = [mk('LLCB YHCT', 'Y3', [...Array(40)].map((_, i) => st('a' + i, '302A', '15:00'))), mk('LLCB YHCT', 'Y5', [...Array(18)].map((_, i) => st('b' + i, '302 a', '15:00')))];
  const r = checkCapacity(files, [{ room: '302', capacity: 72 }], 48).find((c) => c.base === '302');
  assert.equal(r.status, 'ok');
  assert.deepEqual(r.doorsOver, [{ door: '302A', n: 58 }]);
});

test('bảng tổng hợp phòng và chi tiết', () => {
  const files = [mk('A', 'X', [st('1', '401A', '08:30', 'KĐ ĐK', 'CH 33'), st('2', '401A', '08:30', '', '5'), st('3', '402A')])];
  assert.deepEqual(roomSummary(files), [{ time: '08:30', room: '401A', total: 2 }, { time: '08:30', room: '402A', total: 1 }]);
  const d = detailSummary(files);
  assert.equal(d.length, 3);
  assert.deepEqual(d.find((x) => x.to === 'CH 33'), { time: '08:30', subject: 'A', doiTuong: 'X', to: 'CH 33', lan: '1', room: '401A', count: 1, kddk: 1, mthtbl: 0, other: 0 });
  assert.equal(d.find((x) => x.room === '402A').to, '-');
});

test('phân loại ghi chú KĐ ĐK, MT/HT/BL, khác', () => {
  for (const s of ['KĐĐK', 'KĐ ĐK', 'kddk', 'KĐ-ĐK', 'Không đủ điều kiện']) assert.equal(classifyNote(s), 'kddk', s);
  for (const s of ['MT', 'Miễn thi', 'HT', 'hoãn thi', 'BL', 'Bảo lưu']) assert.equal(classifyNote(s), 'mthtbl', s);
  assert.equal(classifyNote('Thi lại'), 'other');
  for (const s of ['', 'none', 'Không xác định']) assert.equal(classifyNote(s), null, s);
  const files = [mk('A', 'X', [st('1', '401A', '08:30', 'Miễn thi'), st('2', '401A', '08:30', 'Thi lại'), st('3', '401A', '08:30', 'KDDK')])];
  assert.deepEqual(notedStudents(files).map((x) => x.kindLabel), ['KĐ ĐK', 'MT/HT/BL', 'Ghi chú khác']);
  const g = groupExams(files)[0];
  assert.deepEqual([g.kddk, g.mthtbl], [1, 1]);
});
