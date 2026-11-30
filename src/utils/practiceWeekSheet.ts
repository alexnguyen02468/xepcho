/**
 * File chiếu 35 tuần: trang đầu là mục lục, mỗi tuần sau đó đúng một trang ngang.
 * Danh sách lớp chia hai nửa, cùng kiểu danh sách lúc kiểm tra.
 * Ngắt trang đặt dưới dòng cuối của mục lục và của mỗi tuần, không đặt dưới tiêu đề.
 * Tỉ lệ in tính sẵn để cả 7 cột và cả danh sách nằm trong một trang A4 ngang.
 */

import ExcelJS from 'exceljs';
import { seatExcelValue } from './labSeatingAssign';

/** A4 ngang, lề 0. Chừa chỗ để cột cuối và dòng cuối không bị Excel đẩy sang trang khác. */
const PAGE_WIDTH_UNITS = 140;
const PAGE_HEIGHT_PT = 545;
const TITLE_HEIGHT = 28;
const HEADER_HEIGHT = 24;
const DATA_ROW_HEIGHT = 20;
const BACK_LINK_HEIGHT = 18;
const TOC_HINT_HEIGHT = 22;
const TOC_LINK_HEIGHT = 64;
/** Bỏ cột ngăn giữa hai nửa danh sách, vì cột đó quá hẹp để ghi "Tuần n". */
const TOC_COLUMNS = [1, 2, 3, 5, 6, 7];
const TOC_LINK_ROWS = Math.ceil(35 / TOC_COLUMNS.length);
/** Dòng tiêu đề, dòng hướng dẫn, rồi các dòng liên kết. */
const TOC_ROWS = 2 + TOC_LINK_ROWS;

export interface PracticeWeekStudent {
  stt: number | string;
  name: string;
  weeks: string[];
}

export interface PracticeWeekClass {
  className: string;
  students: PracticeWeekStudent[];
}

const BORDER = {
  top: { style: 'thin' as const, color: { argb: 'FF94A3B8' } },
  bottom: { style: 'thin' as const, color: { argb: 'FF94A3B8' } },
  left: { style: 'thin' as const, color: { argb: 'FF94A3B8' } },
  right: { style: 'thin' as const, color: { argb: 'FF94A3B8' } }
};

function writePracticeTrio(
  excelRow: ExcelJS.Row,
  startCol: number,
  student: PracticeWeekStudent | undefined,
  weekIndex: number,
  zebra: string,
  shrinkName: boolean
): void {
  if (!student) return;
  const sttCell = excelRow.getCell(startCol);
  const nameCell = excelRow.getCell(startCol + 1);
  const seatCell = excelRow.getCell(startCol + 2);
  sttCell.value = student.stt;
  nameCell.value = student.name;
  sttCell.font = { name: 'Arial', size: 14, bold: true, color: { argb: 'FF1F2937' } };
  nameCell.font = { name: 'Arial', size: 14, bold: true, color: { argb: 'FF1F2937' } };
  for (const cell of [sttCell, nameCell]) {
    cell.alignment = {
      vertical: 'middle',
      horizontal: cell === nameCell ? 'left' : 'center',
      wrapText: false,
      shrinkToFit: cell === nameCell && shrinkName
    };
    cell.border = BORDER;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebra } };
  }
  const seat = student.weeks[weekIndex] || '';
  const rich = seatExcelValue(seat);
  seatCell.value = rich;
  seatCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false, shrinkToFit: false };
  seatCell.border = BORDER;
  seatCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebra } };
  if (typeof rich === 'string') {
    seatCell.font = { name: 'Arial', size: 15, bold: true, color: { argb: 'FF1D4ED8' } };
  }
}

/** Bề rộng theo chữ dài nhất. Cùng hệ số với danh sách chiếu lúc kiểm tra. */
function columnWidth(text: string, min: number, max: number): number {
  return Math.min(max, Math.max(min, Math.ceil(text.length * 1.45) + 3));
}

/**
 * Tỉ lệ in để một tuần vừa một trang. Không dùng Fit-to cùng ngắt trang thủ công:
 * Excel khi đó tách tiêu đề khỏi danh sách và đẩy cột cuối sang trang bên.
 */
function pageScale(totalWidth: number, weekHeight: number): number {
  const widthScale = totalWidth > 0 ? PAGE_WIDTH_UNITS / totalWidth : 1;
  const heightScale = weekHeight > 0 ? PAGE_HEIGHT_PT / weekHeight : 1;
  return Math.max(10, Math.min(100, Math.floor(Math.min(1, widthScale, heightScale) * 100)));
}

/** Liên kết nội bộ. File Excel lưu công thức theo dấu phẩy, Excel tiếng Việt vẫn mở được. */
function weekLinkFormula(sheetName: string, row: number, label: string): string {
  const sheet = sheetName.replace(/'/g, "''");
  const text = label.replace(/"/g, '""');
  return `HYPERLINK("#'${sheet}'!A${row}","${text}")`;
}

/** Trang đầu: 35 ô bấm được, mỗi ô nhảy tới đầu trang của tuần. */
function writeWeekIndex(ws: ExcelJS.Worksheet, className: string, weekTitleRows: number[]): number {
  let rowIndex = 1;
  ws.mergeCells(rowIndex, 1, rowIndex, 7);
  const title = ws.getCell(rowIndex, 1);
  title.value = `MỤC LỤC XẾP CHỖ — LỚP ${className}`;
  title.font = { name: 'Arial', size: 18, bold: true, color: { argb: 'FFFFFFFF' } };
  title.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
  title.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false, shrinkToFit: true };
  ws.getRow(rowIndex).height = TITLE_HEIGHT;
  rowIndex += 1;

  ws.mergeCells(rowIndex, 1, rowIndex, 7);
  const hint = ws.getCell(rowIndex, 1);
  hint.value = 'Nhấn vào tuần để chuyển tới trang xếp chỗ tương ứng';
  hint.font = { name: 'Arial', size: 12, italic: true, color: { argb: 'FF334155' } };
  hint.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  hint.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false, shrinkToFit: true };
  ws.getRow(rowIndex).height = TOC_HINT_HEIGHT;
  rowIndex += 1;

  const linkStart = rowIndex;
  for (let week = 0; week < 35; week++) {
    const gridRow = Math.floor(week / TOC_COLUMNS.length);
    const excelRow = ws.getRow(linkStart + gridRow);
    excelRow.height = TOC_LINK_HEIGHT;
    const label = `Tuần ${week + 1}`;
    const cell = excelRow.getCell(TOC_COLUMNS[week % TOC_COLUMNS.length]);
    cell.value = {
      formula: weekLinkFormula(ws.name || 'Lop', weekTitleRows[week], label),
      result: label
    };
    cell.font = { name: 'Arial', size: 16, bold: true, color: { argb: 'FF1D4ED8' }, underline: true };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false, shrinkToFit: true };
    cell.border = BORDER;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
  }

  const lastTocRow = linkStart + TOC_LINK_ROWS - 1;
  if (lastTocRow !== TOC_ROWS) {
    throw new Error('Mục lục không khớp số dòng đã tính.');
  }
  ws.getRow(lastTocRow).addPageBreak();
  return TOC_ROWS + 1;
}

export function writeClassWeekSheet(ws: ExcelJS.Worksheet, item: PracticeWeekClass): void {
  const students = item.students;
  const mid = Math.ceil(students.length / 2);
  const left = students.slice(0, mid);
  const right = students.slice(mid);
  const rowCount = Math.max(left.length, right.length);
  const longestName = students.reduce((best, student) => student.name.length > best.length ? student.name : best, 'Họ và tên');
  const longestSeat = students.reduce((best, student) => {
    const seat = student.weeks.reduce((long, value) => (value || '').length > long.length ? value : long, '');
    return seat.length > best.length ? seat : best;
  }, 'Chỗ ngồi');
  const longestStt = students.reduce((best, student) => {
    const text = String(student.stt);
    return text.length > best.length ? text : best;
  }, 'STT');
  let nameWidth = columnWidth(longestName, 18, 70);
  const seatWidth = columnWidth(longestSeat, 16, 36);
  const sttWidth = columnWidth(longestStt, 6, 10);
  const fixedWidth = sttWidth * 2 + seatWidth * 2 + 2;
  const weekHeight = BACK_LINK_HEIGHT + TITLE_HEIGHT + HEADER_HEIGHT + rowCount * DATA_ROW_HEIGHT;
  const heightFits = weekHeight <= PAGE_HEIGHT_PT;
  const roomForNames = PAGE_WIDTH_UNITS - fixedWidth;
  const shrinkName = heightFits && nameWidth * 2 > roomForNames && roomForNames >= 32;
  if (shrinkName) nameWidth = Math.floor(roomForNames / 2);
  const totalWidth = fixedWidth + nameWidth * 2;
  const scale = totalWidth <= PAGE_WIDTH_UNITS && heightFits ? 100 : pageScale(totalWidth, weekHeight);
  const rowsPerWeek = 3 + rowCount;
  const firstWeekRow = TOC_ROWS + 1;
  const weekTitleRows = Array.from({ length: 35 }, (_, week) => firstWeekRow + week * rowsPerWeek);
  let rowIndex = writeWeekIndex(ws, item.className || '', weekTitleRows);

  for (let week = 0; week < 35; week++) {
    ws.mergeCells(rowIndex, 1, rowIndex, 7);
    const back = ws.getCell(rowIndex, 1);
    const backLabel = '← Mục lục';
    back.value = {
      formula: weekLinkFormula(ws.name || 'Lop', 1, backLabel),
      result: backLabel
    };
    back.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FF1D4ED8' }, underline: true };
    back.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
    back.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false, shrinkToFit: true };
    ws.getRow(rowIndex).height = BACK_LINK_HEIGHT;
    rowIndex += 1;

    ws.mergeCells(rowIndex, 1, rowIndex, 7);
    const title = ws.getCell(rowIndex, 1);
    title.value = `XẾP CHỖ THỰC HÀNH — LỚP ${item.className || ''} — TUẦN ${week + 1}`;
    title.font = { name: 'Arial', size: 18, bold: true, color: { argb: 'FFFFFFFF' } };
    title.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    title.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false, shrinkToFit: true };
    ws.getRow(rowIndex).height = TITLE_HEIGHT;
    rowIndex += 1;

    const header = ws.getRow(rowIndex);
    header.height = HEADER_HEIGHT;
    ['STT', 'Họ và tên', 'Chỗ ngồi', '', 'STT', 'Họ và tên', 'Chỗ ngồi'].forEach((text, colIdx) => {
      if (!text) return;
      const cell = header.getCell(colIdx + 1);
      cell.value = text;
      cell.font = { name: 'Arial', size: 15, bold: true, color: { argb: 'FFDC2626' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false };
      cell.border = BORDER;
    });
    rowIndex += 1;

    for (let index = 0; index < rowCount; index++) {
      const excelRow = ws.getRow(rowIndex);
      excelRow.height = DATA_ROW_HEIGHT;
      const zebra = index % 2 === 0 ? 'FFFFFFFF' : 'FFF0F7FF';
      writePracticeTrio(excelRow, 1, left[index], week, zebra, shrinkName);
      writePracticeTrio(excelRow, 5, right[index], week, zebra, shrinkName);
      rowIndex += 1;
    }
    if (week < 34) ws.getRow(rowIndex - 1).addPageBreak();
  }

  ws.getColumn(1).width = sttWidth;
  ws.getColumn(5).width = sttWidth;
  ws.getColumn(2).width = nameWidth;
  ws.getColumn(6).width = nameWidth;
  ws.getColumn(3).width = seatWidth;
  ws.getColumn(7).width = seatWidth;
  ws.getColumn(4).width = 2;

  const lastRow = Math.max(1, rowIndex - 1);
  const blankHeader = '&L&C&R';
  ws.pageSetup = {
    orientation: 'landscape',
    paperSize: 9,
    scale,
    fitToPage: false,
    horizontalCentered: false,
    verticalCentered: false,
    showRowColHeaders: false,
    showGridLines: false,
    margins: { left: 0, right: 0, top: 0, bottom: 0, header: 0, footer: 0 },
    printArea: `A1:G${lastRow}`
  };
  ws.headerFooter = {
    differentFirst: false,
    differentOddEven: false,
    oddHeader: blankHeader,
    oddFooter: blankHeader,
    evenHeader: blankHeader,
    evenFooter: blankHeader,
    firstHeader: blankHeader,
    firstFooter: blankHeader
  };
  ws.views = [{
    style: 'pageLayout',
    zoomScale: 100,
    showGridLines: false,
    showRuler: false
  }];
}
