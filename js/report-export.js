// Ghi báo cáo tổ chức thi vào file Excel mẫu (giữ định dạng, công thức).
import { timeToMinutes } from './util.js';

export const FIRST_ROW = 19;
export const LAST_ROW = 123;

const pad = (n) => String(n).padStart(2, '0');

/**
 * Đổi số dòng trong công thức / vùng ô sau khi xóa các dòng trống (lastData+1 … LAST_ROW):
 * dòng > LAST_ROW lùi lên `del` dòng; dòng trong vùng bị xóa (chỉ gặp ở cuối vùng như G19:G123) → lastData.
 */
export function shiftRows(text, lastData, del) {
  return String(text).replace(/(\$?[A-Z]{1,3}\$?)(\d+)(?![\d(])/g, (m, col, row) => {
    const r = Number(row);
    if (r > LAST_ROW) return `${col}${r - del}`;
    if (r > lastData) return `${col}${lastData}`;
    return m;
  });
}

/** Xóa các dòng môn không dùng để TỔNG SỐ, phần vấn đề bất thường và ô ký nằm ngay dưới dòng môn cuối. */
function removeEmptyRows(ws, lastData) {
  const del = LAST_ROW - lastData;
  if (del <= 0) return;
  // Duyệt các ô có công thức (bỏ qua ô phụ của vùng gộp, vì gán vào đó sẽ ghi đè ô chính).
  const eachFormula = (fn) => ws.eachRow({ includeEmpty: false }, (row) => row.eachCell({ includeEmpty: false }, (cell) => {
    const v = cell.value;
    if (cell.master.address === cell.address && v && typeof v === 'object' && ('sharedFormula' in v || 'formula' in v)) fn(cell);
  }));
  // Công thức dùng chung (shared formula) đổi thành công thức thường trước khi xóa dòng.
  eachFormula((cell) => { cell.value = { formula: cell.formula }; });
  // Ô gộp phía dưới: bỏ gộp, xóa dòng, gộp lại ở vị trí mới.
  const below = Object.values(ws._merges || {}).map((m) => m.range).filter((r) => Number(r.match(/\d+/)[0]) > LAST_ROW);
  below.forEach((r) => ws.unMergeCells(r));
  // Tạo sẵn các dòng trống ở cuối để spliceRows ghi đè (nếu không, dòng cũ còn sót lại ở cuối sheet).
  const end = ws.rowCount;
  for (let r = end + 1; r <= end + del; r++) ws.getRow(r);
  ws.spliceRows(lastData + 1, del);
  below.forEach((r) => ws.mergeCells(shiftRows(r, lastData, del)));
  eachFormula((cell) => { cell.value = { formula: shiftRows(cell.value.formula, lastData, del) }; });
  if (ws.pageSetup?.printArea) ws.pageSetup.printArea = shiftRows(ws.pageSetup.printArea, lastData, del);
  for (const cf of ws.conditionalFormattings || []) cf.ref = shiftRows(cf.ref, lastData, del);
}

/**
 * @param {ArrayBuffer|Uint8Array} templateBuf  file mẫu .xlsx
 * @param {{d,m,y}} date
 * @param {Array<{time,subject,khoi,doiTuong,lan,cbctCount,cbctNames,rooms,count,kddk,mthtbl}>} lines
 * @param {*} ExcelJS
 * @param {Object<string,string>} [staff]  Thành phần tổ chức thi lấy từ file TC thi tải lên (ô D12…I15)
 * @returns {Promise<ArrayBuffer>}
 */
export async function buildReport(templateBuf, date, lines, ExcelJS, staff = {}) {
  const max = LAST_ROW - FIRST_ROW + 1;
  if (lines.length > max) throw new Error(`Quá ${max} môn thi, file mẫu chỉ có ${max} dòng (19–123).`);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuf);
  const ws = wb.getWorksheet('Mau') || wb.worksheets[0];
  for (const other of wb.worksheets.slice()) if (other.id !== ws.id) wb.removeWorksheet(other.id);
  ws.name = `${pad(date.d)}.${pad(date.m)}.${String(date.y).slice(-2)}`;
  ws.getCell('W1').value = date.d;
  ws.getCell('W2').value = date.m;
  ws.getCell('W3').value = date.y;
  for (const [addr, v] of Object.entries(staff || {})) ws.getCell(addr).value = v;

  // Cột A (TT): đánh số lại theo số môn thực tế để ô "Số môn thi" (=COUNT(A:A)) đúng.
  for (let r = FIRST_ROW; r <= LAST_ROW; r++) ws.getCell(`A${r}`).value = r - FIRST_ROW < lines.length ? r - FIRST_ROW + 1 : null;

  lines.forEach((l, i) => {
    const r = FIRST_ROW + i;
    const set = (col, v) => { if (v !== null && v !== undefined && v !== '') ws.getCell(`${col}${r}`).value = v; };
    if (l.time && /^\d\d:\d\d$/.test(l.time)) {
      const c = ws.getCell(`B${r}`);
      c.value = timeToMinutes(l.time) / (24 * 60);
      c.numFmt = 'h:mm';
    }
    set('C', l.subject);
    set('D', l.khoi);
    set('E', l.doiTuong);
    const lan = Number(l.lan);
    set('F', Number.isFinite(lan) && String(l.lan).trim() !== '' ? lan : l.lan);
    set('G', l.cbctCount);
    set('H', l.cbctNames);
    set('I', (l.rooms || []).join(', '));
    set('J', l.count);
    set('K', l.kddk);
    set('L', l.mthtbl);
  });
  removeEmptyRows(ws, FIRST_ROW + Math.max(lines.length, 1) - 1);
  // Bỏ kết quả công thức cũ để Excel/LibreOffice tính lại khi mở file.
  ws.eachRow({ includeEmpty: false }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell) => {
      const v = cell.value;
      if (v && typeof v === 'object' && 'formula' in v && !v.sharedFormula) cell.value = { formula: v.formula };
    });
  });
  wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
  return wb.xlsx.writeBuffer();
}
