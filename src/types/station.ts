export type TargetReportColumnKey =
  | 'className'
  | 'date'
  | 'material'
  | 'teachingNotes'
  | 'homework'
  | 'comment'
  | 'origComment'
  | 'aiComment'
  | 'notes'
  | 'teacherName'
  | 'empty';

export interface TargetReportColumnDef {
  header: string;
  field: TargetReportColumnKey;
  hidden?: boolean;
}

export interface TeacherInputSheetConfig {
  id: string;
  code: string;
  teacherName: string;
  sheetUrl: string;
  sheetName: string;
  detectedDocTitle?: string;
  detectedColumnSummary?: string;
  lastPulledTab?: string;
  lastSyncedAt?: string;
  recordCount?: number;
  error?: string;
}

export interface TargetReportConfig {
  id: string;
  code: string;
  label: string;
  sheetUrl: string;
  layout: 'vertical' | 'horizontal';
  classPatternNote: string;
  classPrefixes: string[];
  columns: TargetReportColumnDef[];
  horizontalHeaderLabel: string;
  horizontalRows: TargetReportColumnDef[];
  detectedFromLink: boolean;
  detectedDocTitle?: string;
  detectedSheetName?: string;
  availableWeeks?: number[];
  lastInspectedAt?: string;
}

export interface TranslationRule {
  id: string;
  pattern: string;
  replacement: string;
}

export interface StudentRosterEntry {
  id: string;
  className: string;
  fullName: string;
  aliases: string[];
}

export interface ClassSemesterProfile {
  id: string;
  className: string;
  teacherName: string;
  material: string;
  targetReportId?: string;
}

export interface AmbiguousStudentFlag {
  mentioned: string;
  candidates: string[];
}

export type TranslationStatus = 'pending' | 'suggested' | 'approved' | 'edited_approved';

export interface StationSessionRecord {
  id: string;
  sourceSheetId: string;
  sourceSheetUrl: string;
  teacherName: string;
  className: string;
  date: string; // dd/mm/yyyy
  weekNumber?: number;
  sourceTabName?: string;
  targetReportId: string;

  // Original English input from teacher
  origMaterial: string;
  origTeachingNotes: string;
  origHomework: string;
  origComment: string;
  origNotes: string;

  // AI suggested Vietnamese output
  aiMaterial: string;
  aiTeachingNotes: string;
  aiHomework: string;
  aiComment: string;
  aiNotes: string;

  // Final human-checked Vietnamese output (used for copy/export)
  finalMaterial: string;
  finalTeachingNotes: string;
  finalHomework: string;
  finalComment: string;
  finalNotes: string;

  // AI context metadata
  matchedStudents: string[];
  ambiguousNames: AmbiguousStudentFlag[];
  isAbsent: boolean;
  needsReview: boolean;
  reviewNote: string;

  // Human-in-the-loop review state
  status: TranslationStatus;
  reviewedAt?: string;
}

export interface StationState {
  version: number;
  rosterSheetUrl: string;
  classProfileSheetUrl?: string;
  preferSemesterProfile?: boolean;
  teacherInputs: TeacherInputSheetConfig[];
  targetReports: TargetReportConfig[];
  classProfiles: ClassSemesterProfile[];
  roster: StudentRosterEntry[];
  translationRules?: TranslationRule[];
  /** How parent messages address each teacher, by teacherInputs id */
  teacherTitles?: Record<string, 'Thầy' | 'Cô'>;
  sessions: StationSessionRecord[];
}
