import { ClassMachineStats, ClassSeatingResult, StudentAssignment } from '../types';
import { buildPracticeSeating } from './labSeatingAssign';

/**
 * Tính toán chính xác số lượng máy ngồi 1 HS, 2 HS, 3 HS cho từng lớp
 */
export function computeClassMachineStats(studentCount: number, goodMachines: number): ClassMachineStats {
  if (goodMachines <= 0) {
    return {
      count1HS: 0,
      count2HS: 0,
      count3HS: 0,
      count0HS: 0,
      countOther: 0,
      students1HS: 0,
      students2HS: 0,
      students3HS: 0
    };
  }
  if (studentCount <= goodMachines) {
    return {
      count1HS: studentCount,
      count2HS: 0,
      count3HS: 0,
      count0HS: goodMachines - studentCount,
      countOther: 0,
      students1HS: studentCount,
      students2HS: 0,
      students3HS: 0
    };
  }
  const S = studentCount - goodMachines;
  const q = Math.floor(S / goodMachines);
  const r = S % goodMachines;

  let count1HS = 0;
  let count2HS = 0;
  let count3HS = 0;
  let count0HS = 0;
  let countOther = 0;

  const addGroup = (studentsPerMachine: number, numMachines: number) => {
    if (numMachines <= 0) return;
    if (studentsPerMachine === 0) count0HS += numMachines;
    else if (studentsPerMachine === 1) count1HS += numMachines;
    else if (studentsPerMachine === 2) count2HS += numMachines;
    else if (studentsPerMachine === 3) count3HS += numMachines;
    else countOther += numMachines;
  };

  addGroup(q + 2, r);
  addGroup(q + 1, goodMachines - r);

  return {
    count1HS,
    count2HS,
    count3HS,
    count0HS,
    countOther,
    students1HS: count1HS * 1,
    students2HS: count2HS * 2,
    students3HS: count3HS * 3
  };
}

export function statsFromSeatLabels(labels: string[], goodMachines: number): ClassMachineStats {
  const occupancy = new Map<number, number>();
  for (const label of labels) {
    const matched = String(label).match(/(\d+)\s*$/);
    if (!matched) continue;
    const id = Number(matched[1]);
    occupancy.set(id, (occupancy.get(id) || 0) + 1);
  }

  let count1HS = 0;
  let count2HS = 0;
  let count3HS = 0;
  let countOther = 0;
  for (const count of occupancy.values()) {
    if (count === 1) count1HS += 1;
    else if (count === 2) count2HS += 1;
    else if (count === 3) count3HS += 1;
    else if (count > 3) countOther += 1;
  }

  return {
    count1HS,
    count2HS,
    count3HS,
    count0HS: Math.max(0, goodMachines - occupancy.size),
    countOther,
    students1HS: count1HS,
    students2HS: count2HS * 2,
    students3HS: count3HS * 3
  };
}

function describeMachineMix(stats: ClassMachineStats): string {
  if (stats.countOther > 0) return `phải ghép trên 3 HS (${stats.countOther} máy)`;
  if (stats.count3HS > 0) return `ghép 3 HS ở ${stats.count3HS} máy, 2 HS ở ${stats.count2HS} máy`;
  if (stats.count2HS > 0 && stats.count1HS > 0) {
    return `${stats.count2HS} máy ngồi 2 HS và ${stats.count1HS} máy ngồi 1 HS`;
  }
  if (stats.count2HS > 0) return `chia đều ${stats.count2HS} máy ngồi 2 HS`;
  return 'mỗi HS một máy';
}

function sameMachineMix(a: ClassMachineStats, b: ClassMachineStats): boolean {
  return a.count1HS === b.count1HS
    && a.count2HS === b.count2HS
    && a.count3HS === b.count3HS
    && a.count0HS === b.count0HS
    && a.countOther === b.countOther;
}

/**
 * Xếp chỗ 35 tuần cho một lớp, cùng thuật toán chức năng 7 của pcgd:
 * tuần lẻ / tuần chẵn đảo nhóm máy cũ ↔ máy mới; máy có 2–3 HS thì cả nhóm ghi "Ngồi chung Máy ...".
 */
export function buildClassSeating(
  className: string,
  students: { stt: number | string; name: string }[],
  goodMachines: number[],
  assignShared: boolean,
  newMachineIds: number[] | null
): ClassSeatingResult {
  const N = students.length;
  const countGood = goodMachines.length;
  const plan = buildPracticeSeating(N, goodMachines, assignShared, 35, newMachineIds);
  const countedPlan = assignShared ? plan : buildPracticeSeating(N, goodMachines, true, 35, newMachineIds);
  const week1Stats = statsFromSeatLabels(countedPlan.weeks[0] ?? [], countGood);
  const week2Stats = statsFromSeatLabels(countedPlan.weeks[1] ?? countedPlan.weeks[0] ?? [], countGood);
  const mixNote = plan.alternates
    ? (sameMachineMix(week1Stats, week2Stats)
      ? `Luân phiên máy cũ/máy mới mỗi tuần. ${describeMachineMix(week1Stats)}`
      : `Luân phiên máy cũ/máy mới. Tuần lẻ: ${describeMachineMix(week1Stats)}. Tuần chẵn: ${describeMachineMix(week2Stats)}`)
    : plan.newCount === 0
      ? `Không chỉ định máy mới, các máy như nhau. ${describeMachineMix(week1Stats)}`
      : `Không đủ cả máy cũ và máy mới để luân phiên. ${describeMachineMix(week1Stats)}`;

  return {
    className,
    totalGoodMachines: countGood,
    weekStats: week1Stats,
    assessmentNote: mixNote,
    students: students.map((std, idx): StudentAssignment => ({
      stt: std.stt ?? (idx + 1),
      name: std.name,
      weeks: Array.from({ length: 35 }, (_, w) => plan.weeks[w]?.[idx] ?? '')
    }))
  };
}

/**
 * Dữ liệu mẫu học sinh tiếng Việt phục vụ kiểm thử nhanh
 */
export function getSampleClasses(): ClassSeatingResult[] {
  const class1Names = [
    'Nguyễn An Bình', 'Trần Bảo Châu', 'Lê Hoàng Dũng', 'Phạm Quỳnh Giang',
    'Hoàng Minh Hải', 'Vũ Thu Hương', 'Đặng Gia Huy', 'Bùi Bích Hạnh',
    'Đỗ Tuấn Kiệt', 'Hồ Mỹ Linh', 'Ngô Quang Long', 'Dương Thúy Mai',
    'Lý Quốc Nam', 'Võ Phương Nga', 'Trịnh Hữu Nghĩa', 'Phan Kim Ngân',
    'Mai Trọng Nhân', 'Cao Tuyết Nhung', 'Lương Thành Phát', 'Tô Lan Phương',
    'Tạ Hữu Phước', 'Đinh Thanh Quân', 'Lâm Thảo Quyên', 'Chu Minh Sang',
    'Đoàn Như Quỳnh', 'Hà Vĩnh Thụy', 'Bạch Ngọc Trinh', 'Diệp Anh Tú',
    'Nghiêm Quốc Uy', 'Lục Thùy Vân', 'Quách Đình Vũ', 'Chung Cẩm Tú',
    'Thái Nhật Minh', 'Phùng Khánh Linh', 'Tôn Thất Bách', 'Trương Vĩnh Kỳ',
    'Hứa Kim Tuyền', 'Ân Quốc Bảo', 'Lê Thị Diệu Hiền', 'Nguyễn Đức Trí'
  ];

  const class2Names = [
    'Nguyễn Văn An', 'Lê Thị Ánh', 'Trần Quốc Bảo', 'Phạm Đình Chiểu',
    'Hoàng Đức Duy', 'Vũ Hồng Đăng', 'Đỗ Minh Đức', 'Bùi Hoàng Gia',
    'Đặng Ngọc Hà', 'Hồ Thái Hưng', 'Ngô Đức Khang', 'Dương Khánh Linh',
    'Lý Gia Mẫn', 'Võ Hoài Nam', 'Trịnh Bích Ngọc', 'Phan Hải Phong',
    'Mai Đăng Quang', 'Cao Thùy Trang', 'Lương Vĩnh Thuận', 'Tô Minh Tiến',
    'Tạ Phương Thảo', 'Đinh Quốc Toàn', 'Lâm Tuấn Tú', 'Chu Ánh Tuyết',
    'Đoàn Văn Tuyên', 'Hà Thảo Vy', 'Bạch Gia Uyên', 'Diệp Minh Vương',
    'Nghiêm Hoàng Long', 'Lục Tấn Đạt', 'Quách Gia Bảo', 'Chung Thanh Bình',
    'Thái Ngọc Diệp', 'Phùng Tấn Khoa', 'Tôn Nữ Quỳnh Như', 'Trương Minh Nhật'
  ];

  return [
    {
      className: '10A1',
      students: class1Names.map((name, i) => ({
        stt: i + 1,
        name,
        weeks: []
      }))
    },
    {
      className: '10A2',
      students: class2Names.map((name, i) => ({
        stt: i + 1,
        name,
        weeks: []
      }))
    }
  ];
}
