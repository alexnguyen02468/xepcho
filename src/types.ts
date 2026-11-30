export interface StudentAssignment {
  stt: number | string;
  name: string;
  weeks: string[]; // 35 tuần
}

export interface ClassSeatingResult {
  className: string;
  students: StudentAssignment[];
  totalGoodMachines?: number;
  /** Thống kê máy của tuần 1 theo đúng nhãn đã xếp (luân phiên máy cũ/mới). */
  weekStats?: ClassMachineStats;
  /** Đánh giá phân bổ máy ghi vào sheet thống kê. */
  assessmentNote?: string;
}

export interface ClassMachineStats {
  count1HS: number;
  count2HS: number;
  count3HS: number;
  count0HS: number;
  countOther: number;
  students1HS: number;
  students2HS: number;
  students3HS: number;
}

export interface StudentFileInfo {
  fileName: string;
  size: string;
  classSummaries: { name: string; count: number }[];
  totalStudents: number;
}

export interface BrokenFileStatus {
  fileName: string;
  brokenCount: number;
  totalInFile: number;
  brokenList: number[];
  machineCount: number;
  maxMachineNumber: number;
  newList: number[];
  hasNewColumn: boolean;
}
