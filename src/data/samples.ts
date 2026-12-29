import { UploadedSourceState } from '../types';
import { CellMatrix, parseEbmMatrix, parseWeeklyReportMatrix } from '../lib/parsers';
import { buildDefaultTkb, DEFAULT_CLASS_MAPPINGS } from './defaults';
import { calculateSessionDate, createClassMapper } from '../lib/normalizers';

const LESSON_TOPICS = [
  'Unit 4: Travel & Culture\nSpeaking practice & pair roleplay',
  'Unit 5: Technology Today — Reading comprehension\r\nVocabulary quiz & error correction',
  'Unit 6: Environment & Sustainability\nListening Task 1–2 & group discussion',
  'Grammar Focus: Present Perfect vs Past Simple\nWorkbook exercises pp. 34–35',
  'Academic Writing: Opinion Paragraph\nBrainstorming & thesis statement review',
  'Project Presentation: Healthy Habits\nPeer feedback & pronunciation drills',
  'Mid-term Review: Speaking & Reading skills\r\nMock test walkthrough',
];

const TEACHER_COMMENTS = [
  'Class participated actively\nPronunciation improved clearly.',
  'Good engagement in group work.\r\nRemind students to review new vocabulary.',
  'Students completed all tasks on time.\nStrong critical thinking in discussion.',
  'Focused session with steady progress.\nHomework submitted by most students.',
];

/**
 * Generate deterministic sample Stage 2 weekly report matrices for a given week (default Tuần 17).
 * Intentionally exercises ALL edge cases from the prompt:
 * - THCS_6 rendered as HORIZONTAL matrix ("Lớp/Ngày học" header!)
 * - THCS_2, THPT_2, THPT_6 rendered as VERTICAL matrices (with blank class cells for fill-down!)
 * - Multi-line text (\r\n, \n) inside cells to verify SharePoint cleaning -> " | "
 * - Real absence in tenbaihoc: "Lớp nghỉ do trùng lịch kiểm tra giữa HK1" (class 10A3)
 * - False-positive test comment in nhanxetcuagv: "Học sinh Nam xin nghỉ ốm" (class 6A1) -> MUST STAY "Có báo cáo"!
 * - All-week absent class: 12A6 -> keeps prior milestone unchanged when locking week!
 * - Missing report class: 11A7 -> shows as "Trống / Chưa có BC"
 * - Extra unmapped class in report: "10B9" -> triggers warning
 * - Ignored class in report: "12OEA_3" -> silently ignored!
 */
export function buildSampleWeeklySources(
  tuanhoc: number,
  ngayThu2: string
): Record<string, UploadedSourceState> {
  const tkb = buildDefaultTkb();
  const mapper = createClassMapper(DEFAULT_CLASS_MAPPINGS);

  // Deduplicate by (source, reportClass, date)
  const seen = new Set<string>();
  const verticalRows: Record<'THCS_2' | 'THPT_2' | 'THPT_6', unknown[][]> = {
    THCS_2: [['Lớp', 'Ngày học', 'Giáo trình', 'Nội dung bài học', 'BTVN', 'Nhận xét giáo viên']],
    THPT_2: [['Lớp', 'Ngày học', 'Giáo trình', 'Nội dung bài học', 'BTVN', 'Nhận xét giáo viên']],
    THPT_6: [
      [
        'Tên lớp/Class',
        'Date/ Ngày học',
        'Material/ Giáo trình',
        'Teaching Notes/ Nội dung giảng dạy',
        'Homework/ BTVN',
        "Teacher's comment/ Nhận xét giáo viên",
        'Notes/ Ghi chú',
      ],
    ],
  };

  // Horizontal block for THCS_6
  const hHeader: unknown[] = ['Lớp/Ngày học'];
  const hMaterial: unknown[] = ['Giáo trình'];
  const hContent: unknown[] = ['Nội dung bài học'];
  const hHomework: unknown[] = ['BTVN'];
  const hComment: unknown[] = ['Nhận xét giáo viên'];

  let lastClassBySource: Record<string, string> = {};
  let idx = 0;

  for (const entry of tkb) {
    const dbClass = entry.lopday;
    const repClass = mapper.toReportName(dbClass);
    const dateStr = calculateSessionDate(ngayThu2, entry.thutrongtuan);
    const src = entry.nguon_mac_dinh as 'THCS_2' | 'THCS_6' | 'THPT_2' | 'THPT_6';
    const dedupKey = `${src}|${repClass}|${dateStr}`;
    if (seen.has(dedupKey)) continue;
    seen.add(dedupKey);

    // Intentionally leave 11A7 missing from reports
    if (dbClass === '11A7') continue;

    let content = LESSON_TOPICS[idx % LESSON_TOPICS.length];
    let comment = TEACHER_COMMENTS[idx % TEACHER_COMMENTS.length];
    let hw = `Workbook p.${20 + (idx % 15)}`;
    const material = src.includes('6') ? 'IELTS Mindset 2' : 'Global Success';

    // Edge case 1: real absence in tenbaihoc
    if (dbClass === '10A3') {
      content = 'Lớp nghỉ do trùng lịch kiểm tra giữa HK1';
      comment = '';
      hw = '';
    }
    // Edge case 2: all-week absent class
    if (dbClass === '12A6') {
      content = 'Tạm nghỉ học tham gia hội khỏe Phù Đổng';
      comment = '';
      hw = '';
    }
    // Edge case 3: false positive in nhanxetcuagv (must remain "Có báo cáo" when scanning tenbaihoc only)
    if (dbClass === '6A1') {
      content = 'Unit 4: My Neighbourhood\nReading & Vocabulary practice';
      comment = 'Học sinh Nam xin nghỉ ốm; cả lớp học tập nghiêm túc.';
    }
    // Edge case 4: double period clarity for 10A1 Wednesday (D2)
    if (dbClass === '10A1' && entry.thutrongtuan === 4) {
      content = 'Speaking Part 2: Describing a memorable trip\nFluency & coherence drill';
      comment = 'Well-prepared presentations from all groups.';
    }

    idx++;

    if (src === 'THCS_6') {
      hHeader.push(`${repClass}/${dateStr}`);
      hMaterial.push(material);
      hContent.push(content);
      hHomework.push(hw);
      hComment.push(comment);
    } else {
      // Simulate merged cells on consecutive identical class names (blank cell for fill-down)
      const displayClass = lastClassBySource[src] === repClass ? '' : repClass;
      lastClassBySource[src] = repClass;
      if (src === 'THPT_6') {
        verticalRows.THPT_6.push([displayClass, dateStr, material, content, hw, comment, '']);
      } else {
        verticalRows[src].push([displayClass, dateStr, material, content, hw, comment]);
      }
    }
  }

  // Add ignored class 12OEA_3 & extra unmapped class 10B9 to exercise warnings/filtering
  const sampleDate = calculateSessionDate(ngayThu2, 3);
  verticalRows.THPT_6.push([
    '12OEA_3',
    sampleDate,
    'IELTS Foundation',
    'Ignored system-external class',
    '',
    '',
    'Bỏ qua tự động',
  ]);
  verticalRows.THPT_2.push([
    '10B9',
    sampleDate,
    'Global Success',
    'Extra class not present in TKB',
    'Ex 1',
    'Kiểm tra lại TKB',
  ]);

  const thcs6Matrix: CellMatrix = [
    ['BÁO CÁO HỌC TẬP TUẦN - KHỐI THCS 6 TIẾT'],
    [`Tuần ${tuanhoc} (Từ ngày ${ngayThu2})`],
    [],
    hHeader,
    hMaterial,
    hContent,
    hHomework,
    hComment,
  ];

  const nowIso = new Date().toISOString();
  const buildState = (
    key: 'THCS_2' | 'THCS_6' | 'THPT_2' | 'THPT_6',
    fileName: string,
    sheetName: string,
    matrix: CellMatrix
  ): UploadedSourceState => {
    const parsed = parseWeeklyReportMatrix(matrix, key, sheetName);
    return {
      sourceKey: key,
      fileName,
      selectedSheet: sheetName,
      availableSheets: [sheetName, `Tuần ${tuanhoc - 1}`, `Tuần ${tuanhoc + 1}`],
      detectedLayout: parsed.layout,
      matchedByRegex: true,
      records: parsed.records,
      lastLoadedAt: nowIso,
      origin: 'sample',
    };
  };

  return {
    THCS_2: buildState('THCS_2', `BaoCao_THCS_2_T${tuanhoc}.xlsx`, `Tuần ${tuanhoc}`, verticalRows.THCS_2),
    THCS_6: buildState('THCS_6', `BaoCao_THCS_6_T${tuanhoc}.xlsx`, `Tuân ${tuanhoc}`, thcs6Matrix), // intentionally typo "Tuân" to verify regex!
    THPT_2: buildState('THPT_2', `BaoCao_THPT_2_T${tuanhoc}.xlsx`, `Tuần ${tuanhoc}`, verticalRows.THPT_2),
    THPT_6: buildState('THPT_6', `BaoCao_THPT_6_T${tuanhoc}.xlsx`, `Tuần ${tuanhoc}`, verticalRows.THPT_6),
  };
}

/**
 * Deterministic Stage 1 sample matrix matching exact EBM layout (header at row 13 / index 12).
 */
export function buildSampleEbmMatrix(ngayThu2: string): CellMatrix {
  const mon = ngayThu2;
  const tue = calculateSessionDate(ngayThu2, 3);
  const wed = calculateSessionDate(ngayThu2, 4);
  const thu = calculateSessionDate(ngayThu2, 5);

  const matrix: CellMatrix = [];
  for (let i = 0; i < 12; i++) {
    matrix.push([i === 0 ? 'NHẬT KÝ GIẢNG DẠY HỆ THỐNG EBM — OEA VIETNAM' : i === 1 ? 'Trường THCS & THPT M.V. Lômônôxốp (2026–2027)' : '']);
  }

  // Row 13 (index 12): Exact header
  matrix.push([
    'STT',
    'Lesson/Buổi học',
    'Tên lớp/Class',
    'Date/Ngày học',
    'Material/Giáo trình',
    'Teaching Notes/Nội dung giảng dạy',
    'Homework/BTVN',
    "Teacher's comment/Nhận xét giáo viên",
    'Notes/Ghi chú',
  ]);

  // Row 14+ (index 13+): Data rows exercising normalization + "nt" filtering + mixed dates
  matrix.push([
    1,
    'Tiết 1',
    '2026LM_9OEA1',
    wed,
    'IELTS Mindset 2',
    'Unit 5: Reading headings\nVocabulary matching',
    'Workbook p.42',
    'Strong focus across the class.',
    '',
  ]);
  matrix.push([
    2,
    'Tiết 2',
    '2026LM_9OEA1',
    wed,
    'IELTS Mindset 2',
    'nt',
    '',
    '',
    'Tiết nối tiếp',
  ]);
  matrix.push([
    3,
    'Tiết 3',
    '2026LM_12OEA-2',
    tue,
    'IELTS Mindset 3',
    'Writing Task 2: Advantages & Disadvantages\r\nOutline practice',
    'Finish body paragraph 1',
    'Good academic phrasing.',
    '',
  ]);
  matrix.push([
    4,
    'Tiết 4',
    '2026LM_12OEA-2',
    tue,
    'IELTS Mindset 3',
    ' NT ',
    '',
    '',
    '',
  ]);
  matrix.push([
    5,
    'Tiết 1',
    'A1(7A,8A)',
    tue,
    'Solutions Pre-Int',
    'Unit 3: On Screen — Speaking',
    'Prepare 1-min talk',
    'Active pair discussions.',
    '',
  ]);
  matrix.push([
    6,
    'Tiết 1',
    '2026LM_10A1',
    '2026-12-21',
    'Global Success 10',
    'Unit 4: For a better community',
    'Ex 3 p.45',
    'Enthusiastic volunteers.',
    '',
  ]);
  matrix.push([
    7,
    'Tiết 2',
    'D2',
    mon,
    'IELTS Mindset 2',
    'Listening Section 2 practice\nMap labelling',
    'Review audio script',
    'Check spelling carefully.',
    '',
  ]);
  matrix.push([
    8,
    'Tiết 1',
    'D1',
    thu,
    'IELTS Mindset 3',
    'Speaking Part 3 abstract questions',
    'Record 2-min response',
    'Confident delivery.',
    '',
  ]);
  matrix.push([
    9,
    'Tiết 1',
    '6A1',
    mon,
    'Global Success 6',
    'Unit 4: My Neighbourhood',
    'Workbook p.28',
    'Học sinh Nam xin nghỉ ốm; lớp trật tự.',
    '',
  ]);
  matrix.push([
    10,
    'Tiết 1',
    '10A3',
    mon,
    'Global Success 10',
    'Lớp nghỉ do trùng lịch kiểm tra giữa HK1',
    '',
    '',
    '',
  ]);

  return matrix;
}

export function buildSampleEbmSummary(ngayThu2: string) {
  return parseEbmMatrix(buildSampleEbmMatrix(ngayThu2), 'maunhatky_tuan17.xlsx', 'Nhat_Ky_EBM');
}
