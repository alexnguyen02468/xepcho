/**
 * Xếp chỗ thực hành 35 tuần.
 * Máy mới lấy từ file Excel (cột Máy mới đánh dấu x). Máy tốt còn lại là máy cũ.
 * Không chỉ định máy mới (không có cột Máy mới hoặc không đánh x máy nào) thì mọi máy như nhau, không luân phiên.
 * Có cả máy cũ và máy mới: học sinh ngồi máy cũ tuần này thì tuần sau ngồi máy mới (và ngược lại).
 * Ngoại lệ: một dãy (cũ hoặc mới) phải ngồi chung trong khi dãy kia còn máy trống thì vài em được rải
 * sang máy trống của dãy kia (tuần đó ngồi lại cùng loại máy), xoay vòng các em qua các tuần.
 * Phòng không còn máy trống thì luân phiên giữ nguyên.
 * Máy có từ 2 học sinh trở lên: mọi học sinh trên máy đó đều ghi "Ngồi chung Máy ...".
 */

export interface MachineRoomSheet {
  broken: number[];
  newMachines: number[] | null;
  maxMachineNumber: number;
  machineCount: number;
  hasNewColumn: boolean;
}

function parseMachineNumber(value: unknown): number | null {
  if (typeof value === 'number' && Number.isFinite(value)) {
    const n = Math.floor(value);
    return n > 0 ? n : null;
  }
  const match = String(value ?? '').match(/\d+/);
  if (!match) return null;
  const n = parseInt(match[0], 10);
  return !isNaN(n) && n > 0 ? n : null;
}

function isBrokenMark(value: unknown): boolean {
  const statusStr = String(value ?? '').trim().toLowerCase();
  return statusStr === 'x'
    || statusStr.startsWith('x')
    || statusStr.includes('hỏng')
    || statusStr.includes('hư')
    || statusStr === '1';
}

/** Đọc sheet máy: Số máy, Bị hỏng (x), Máy mới (x). Không có cột Máy mới thì newMachines = null. */
export function parseMachineRoomRows(json: unknown[][]): MachineRoomSheet {
  let machineColIndex = 0;
  let statusColIndex = 1;
  let newColIndex = -1;
  let startRowIndex = 0;
  let headerFound = false;

  const maxScanRows = Math.min(10, json.length);
  for (let r = 0; r < maxScanRows; r++) {
    const row = json[r];
    if (!row || !Array.isArray(row)) continue;

    let foundMachineCol = -1;
    let foundStatusCol = -1;
    let foundNewCol = -1;

    row.forEach((cell, idx) => {
      const cellStr = String(cell || '').toLowerCase().trim();
      if (cellStr.includes('máy mới') || cellStr.includes('may moi')) {
        foundNewCol = idx;
      } else if (cellStr.includes('số máy') || cellStr.includes('so may') || cellStr === 'máy' || cellStr === 'may') {
        foundMachineCol = idx;
      } else if (
        cellStr.includes('bị hỏng') ||
        cellStr.includes('bi hong') ||
        cellStr.includes('hỏng') ||
        cellStr.includes('hư') ||
        cellStr.includes('tình trạng') ||
        cellStr.includes('status')
      ) {
        foundStatusCol = idx;
      }
    });

    if (foundMachineCol !== -1 && foundStatusCol !== -1) {
      machineColIndex = foundMachineCol;
      statusColIndex = foundStatusCol;
      newColIndex = foundNewCol;
      startRowIndex = r + 1;
      headerFound = true;
      break;
    }
  }

  if (!headerFound && json.length > 0) {
    const firstCellStr = String((json[0] as unknown[])?.[0] || '').trim();
    startRowIndex = isNaN(Number(firstCellStr)) && !/\d+/.test(firstCellStr) ? 1 : 0;
  }

  const brokenList: number[] = [];
  const newList: number[] = [];
  const listedMachines = new Set<number>();
  let maxMachineNumber = 0;

  for (let r = startRowIndex; r < json.length; r++) {
    const row = json[r];
    if (!row || !Array.isArray(row) || row.length === 0) continue;

    const machineNum = parseMachineNumber(row[machineColIndex]);
    if (machineNum === null) continue;
    listedMachines.add(machineNum);
    if (machineNum > maxMachineNumber) maxMachineNumber = machineNum;

    if (isBrokenMark(row[statusColIndex])) brokenList.push(machineNum);
    if (newColIndex >= 0 && String(row[newColIndex] ?? '').trim().toLowerCase() === 'x') {
      newList.push(machineNum);
    }
  }

  return {
    broken: Array.from(new Set(brokenList)).sort((a, b) => a - b),
    newMachines: newColIndex >= 0 ? Array.from(new Set(newList)).sort((a, b) => a - b) : null,
    maxMachineNumber,
    machineCount: listedMachines.size,
    hasNewColumn: newColIndex >= 0
  };
}

export function listGoodMachines(totalMachines: number, broken: Iterable<number>): number[] {
  const brokenSet = new Set(broken);
  const good: number[] = [];
  const total = Math.max(0, Math.floor(totalMachines) || 0);
  for (let i = 1; i <= total; i++) {
    if (!brokenSet.has(i)) good.push(i);
  }
  return good;
}

export function splitOldNewMachines(
  goodMachines: number[],
  newMachineIds?: Iterable<number> | null
): {
  oldMachines: number[];
  newMachines: number[];
} {
  // Không chỉ định máy mới: mọi máy như nhau (cùng một dãy, không luân phiên).
  const newSet = new Set(newMachineIds ?? []);
  const oldMachines: number[] = [];
  const newMachines: number[] = [];
  for (const id of goodMachines) {
    if (newSet.has(id)) newMachines.push(id);
    else oldMachines.push(id);
  }
  return { oldMachines, newMachines };
}

export interface PracticeSeatingPlan {
  weeks: string[][];
  alternates: boolean;
  oldCount: number;
  newCount: number;
}

export interface SeatTextRun {
  text: string;
  kind: 'text' | 'machine';
}

/** Tách chữ ("Ngồi chung Máy ", "Máy ") và số máy để tô màu riêng. */
export function splitSeatRuns(label: string): SeatTextRun[] {
  const text = String(label ?? '');
  const matched = text.match(/^(.*?)(\d+)\s*$/);
  if (!matched || !matched[2]) return [{ text, kind: 'text' }];
  const runs: SeatTextRun[] = [];
  if (matched[1]) runs.push({ text: matched[1], kind: 'text' });
  runs.push({ text: matched[2], kind: 'machine' });
  return runs;
}

const SEAT_TEXT_COLOR = 'FF1D4ED8';
const SEAT_NUMBER_COLOR = 'FFDC2626';

/** Ô Excel: chữ giữ màu xanh, số máy màu đỏ. */
export function seatExcelValue(label: string): string | {
  richText: { text: string; font: { name: string; size: number; bold: boolean; color: { argb: string } } }[];
} {
  const runs = splitSeatRuns(label);
  if (runs.length === 1 && runs[0].kind === 'text') return runs[0].text;
  return {
    richText: runs.map(run => ({
      text: run.text,
      font: {
        name: 'Arial',
        size: 15,
        bold: true,
        color: { argb: run.kind === 'machine' ? SEAT_NUMBER_COLOR : SEAT_TEXT_COLOR }
      }
    }))
  };
}

function seatLabel(machineNo: number, countOnMachine: number, assignShared: boolean): string {
  if (countOnMachine <= 1) return `Máy ${machineNo}`;
  if (assignShared) return `Ngồi chung Máy ${machineNo}`;
  return 'Ngồi chung';
}

function gcd(a: number, b: number): number {
  return b === 0 ? a : gcd(b, a % b);
}

function coprimeStep(n: number): number {
  if (n <= 1) return 1;
  let step = Math.max(1, Math.floor(n / 3));
  let guard = 0;
  while (gcd(step, n) !== 1 && guard <= n) {
    step += 1;
    if (step >= n) step = 1;
    guard += 1;
  }
  return step;
}

const shareStepCache = new Map<string, number>();

/** Bước xoay sao cho số tuần ngồi chung của các HS trong nhóm lệch nhau ít nhất. */
function bestShareStep(n: number, shared: number, visitTotal: number): number {
  if (n <= 1 || shared <= 0 || shared >= n || visitTotal <= 1) return 1;
  const key = `${n}|${shared}|${visitTotal}`;
  const cached = shareStepCache.get(key);
  if (cached !== undefined) return cached;

  let bestStep = 1;
  let bestSpan = Number.POSITIVE_INFINITY;
  for (let step = 1; step < n; step++) {
    const counts = new Array<number>(n).fill(0);
    for (let v = 0; v < visitTotal; v++) {
      const base = (v * step) % n;
      for (let k = 0; k < shared; k++) counts[(base + k) % n] += 1;
    }
    let min = counts[0];
    let max = counts[0];
    for (let i = 1; i < n; i++) {
      if (counts[i] < min) min = counts[i];
      if (counts[i] > max) max = counts[i];
    }
    const span = max - min;
    if (span < bestSpan) {
      bestSpan = span;
      bestStep = step;
      if (span === 0) break;
    }
  }
  shareStepCache.set(key, bestStep);
  return bestStep;
}

/**
 * Gán một nhóm học sinh vào một dãy máy cho lượt `visit`.
 * Chia đều: một số máy nhận thêm đúng 1 học sinh, không dồn 4–5 em lên một máy khi còn máy khác ít hơn.
 * Xoay suất ngồi chung và số máy theo từng lượt.
 */
function assignCohortToPool(
  studentIdxs: number[],
  machines: number[],
  visit: number,
  labels: string[],
  assignShared: boolean,
  visitTotal: number
): void {
  const n = studentIdxs.length;
  const m = machines.length;
  if (n === 0 || m === 0) return;

  const useCount = Math.min(n, m);
  const base = Math.floor(n / useCount);
  const extra = n % useCount;

  const sharedSeats: { machineNo: number; count: number }[] = [];
  const soloSeats: { machineNo: number; count: number }[] = [];
  for (let i = 0; i < useCount; i++) {
    const machineNo = machines[(i + visit) % m];
    const count = base + (i < extra ? 1 : 0);
    const seat = { machineNo, count };
    const target = count >= 2 ? sharedSeats : soloSeats;
    for (let k = 0; k < count; k++) target.push(seat);
  }

  const used = new Array<boolean>(n).fill(false);
  const sharerLocal: number[] = [];
  const shared = sharedSeats.length;
  if (shared > 0) {
    const step = bestShareStep(n, shared, visitTotal);
    const baseIdx = (visit * step) % n;
    for (let k = 0; k < shared; k++) {
      const local = (baseIdx + k) % n;
      used[local] = true;
      sharerLocal.push(local);
    }
  }
  const soloLocal: number[] = [];
  for (let i = 0; i < n; i++) {
    if (!used[i]) soloLocal.push(i);
  }

  const place = (locals: number[], seats: { machineNo: number; count: number }[]) => {
    const len = locals.length;
    if (len === 0) return;
    const mix = coprimeStep(len);
    for (let i = 0; i < len; i++) {
      const seat = seats[(i * mix + visit) % len];
      labels[studentIdxs[locals[i]]] = seatLabel(seat.machineNo, seat.count, assignShared);
    }
  };

  place(sharerLocal, sharedSeats);
  place(soloLocal, soloSeats);
}

/**
 * Số học sinh ngồi ở dãy máy P trong một tuần.
 * Luân phiên máy cũ/mới là luật, trừ khi một dãy phải ngồi chung trong lúc dãy kia còn máy trống:
 * khi đó chuyển vừa đủ số em sang máy trống của dãy kia (không chuyển thêm).
 * Phòng không còn máy trống thì giữ nguyên luân phiên.
 */
export function balancedPoolShare(cohortOnP: number, cohortOnQ: number, poolP: number, poolQ: number): number {
  if (cohortOnP > poolP && cohortOnQ < poolQ) {
    return cohortOnP - Math.min(cohortOnP - poolP, poolQ - cohortOnQ);
  }
  if (cohortOnQ > poolQ && cohortOnP < poolP) {
    return cohortOnP + Math.min(cohortOnQ - poolQ, poolP - cohortOnP);
  }
  return cohortOnP;
}

/** Lấy `count` học sinh liên tiếp của nhóm, điểm bắt đầu xoay theo lượt để không dồn cho cùng các em. */
function pickRotating(group: number[], count: number, visit: number): { moved: number[]; stay: number[] } {
  const n = group.length;
  if (count <= 0 || n === 0) return { moved: [], stay: group.slice() };
  const start = (visit * count) % n;
  const movedSet = new Set<number>();
  for (let k = 0; k < Math.min(count, n); k++) movedSet.add((start + k) % n);
  const moved: number[] = [];
  const stay: number[] = [];
  group.forEach((idx, i) => (movedSet.has(i) ? moved : stay).push(idx));
  return { moved, stay };
}

/**
 * Một tuần luân phiên: nhóm X sang dãy P, nhóm Y sang dãy Q.
 * Nếu một dãy thiếu máy mà dãy kia còn chỗ, một số em của nhóm đông được rải sang dãy kia
 * (tuần đó các em ngồi lại cùng loại máy), để tránh ngồi chung khi phòng còn máy trống.
 */
function assignBalancedWeek(
  groupX: number[],
  poolP: number[],
  visitX: number,
  groupY: number[],
  poolQ: number[],
  visitY: number,
  labels: string[],
  assignShared: boolean,
  visitTotal: number
): void {
  const onP = balancedPoolShare(groupX.length, groupY.length, poolP.length, poolQ.length);
  let onP_X = groupX;
  let onQ_Y = groupY;
  if (onP < groupX.length) {
    const { moved, stay } = pickRotating(groupX, groupX.length - onP, visitX);
    onP_X = stay;
    onQ_Y = groupY.concat(moved);
  } else if (onP > groupX.length) {
    const { moved, stay } = pickRotating(groupY, onP - groupX.length, visitY);
    onQ_Y = stay;
    onP_X = groupX.concat(moved);
  }
  assignCohortToPool(onP_X, poolP, visitX, labels, assignShared, visitTotal);
  assignCohortToPool(onQ_Y, poolQ, visitY, labels, assignShared, visitTotal);
}

export function buildPracticeSeating(
  studentCount: number,
  goodMachines: number[],
  assignShared: boolean,
  weekCount = 35,
  newMachineIds?: Iterable<number> | null
): PracticeSeatingPlan {
  const { oldMachines, newMachines } = splitOldNewMachines(goodMachines, newMachineIds);
  const weeks: string[][] = Array.from({ length: weekCount }, () => Array(studentCount).fill(''));
  const alternates = oldMachines.length > 0 && newMachines.length > 0 && studentCount > 0;

  if (!alternates) {
    const pool = newMachines.length > 0 ? newMachines : oldMachines;
    const all = Array.from({ length: studentCount }, (_, i) => i);
    for (let w = 0; w < weekCount; w++) {
      assignCohortToPool(all, pool, w, weeks[w], assignShared, weekCount);
    }
    return {
      weeks,
      alternates: false,
      oldCount: oldMachines.length,
      newCount: newMachines.length
    };
  }

  const newFirst: number[] = [];
  const oldFirst: number[] = [];
  for (let i = 0; i < studentCount; i++) {
    if (i % 2 === 0) newFirst.push(i);
    else oldFirst.push(i);
  }

  let newFirstOnNew = 0;
  let newFirstOnOld = 0;
  let oldFirstOnNew = 0;
  let oldFirstOnOld = 0;
  const oddVisits = Math.ceil(weekCount / 2);
  const evenVisits = Math.floor(weekCount / 2);

  for (let w = 0; w < weekCount; w++) {
    const oddWeek = w % 2 === 0;
    if (oddWeek) {
      assignBalancedWeek(
        newFirst, newMachines, newFirstOnNew,
        oldFirst, oldMachines, oldFirstOnOld,
        weeks[w], assignShared, oddVisits
      );
      newFirstOnNew += 1;
      oldFirstOnOld += 1;
    } else {
      assignBalancedWeek(
        newFirst, oldMachines, newFirstOnOld,
        oldFirst, newMachines, oldFirstOnNew,
        weeks[w], assignShared, evenVisits
      );
      newFirstOnOld += 1;
      oldFirstOnNew += 1;
    }
  }

  return {
    weeks,
    alternates: true,
    oldCount: oldMachines.length,
    newCount: newMachines.length
  };
}
