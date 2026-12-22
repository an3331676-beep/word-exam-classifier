export type PassageQuestionType = 'reading' | 'cloze';
export type EnglishQuestionType = PassageQuestionType | 'listening';
export type StandaloneBlockQuestionType = 'seven_choose_five' | 'writing';
export type SevenChooseFiveSubType = 'reading_7_of_5' | 'dialogue_7_of_5';
export type QuestionType =
  | 'choice'
  | 'fill'
  | 'solution'
  | EnglishQuestionType
  | StandaloneBlockQuestionType
  | 'unknown';
export type ExportQuestionType = Exclude<QuestionType, 'unknown' | 'solution'>;
export type SectionType = Exclude<QuestionType, 'unknown'> | 'unsupported';

export const isPassageQuestionType = (
  type: QuestionType,
): type is PassageQuestionType => type === 'reading' || type === 'cloze';

export const isEnglishQuestionType = (
  type: QuestionType,
): type is EnglishQuestionType => isPassageQuestionType(type) || type === 'listening';

export const isStandaloneBlockQuestionType = (
  type: SectionType,
): type is StandaloneBlockQuestionType => type === 'seven_choose_five' || type === 'writing';

export interface ExamSource {
  id: string;
  fileName: string;
}

export interface BlockNumber {
  value: number;
  level: number;
  numId: string;
  label: string;
}

export interface Block {
  index: number;
  kind: 'paragraph' | 'table';
  text: string;
  xml: string;
  number?: BlockNumber;
  relationshipIds: string[];
  hasFormula: boolean;
  issues: string[];
}

export interface DocumentResource {
  relationshipId: string;
  type: string;
  targetPath: string;
  contentType: string;
  bytes: Uint8Array;
}

export interface ParsedExam {
  source: ExamSource;
  blocks: Block[];
  resources: Map<string, DocumentResource>;
  issues: string[];
}

export interface QuestionDraft {
  id: string;
  sourceId: string;
  originalNumber: string;
  sectionTitle?: string;
  sectionType?: SectionType;
  subType?: SevenChooseFiveSubType;
  slotNumbers?: string[];
  isPassageExercise?: boolean;
  optionLabels?: string[];
  textboxOptionCount?: number;
  startBlock: number;
  endBlock: number;
  issues: string[];
}

export interface ClassifiedQuestion extends QuestionDraft {
  type: QuestionType;
  reason: string;
  groupId?: string;
  outputNumber?: number;
  answerId?: string;
  answerIds?: string[];
}

export interface QuestionGroup {
  id: string;
  sourceId: string;
  type: EnglishQuestionType;
  originalLabel?: string;
  materialStartBlock: number;
  materialEndBlock: number;
  questionIds: string[];
  issues: string[];
}

export interface ListeningTranscript {
  id: string;
  sourceId: string;
  originalLabel?: string;
  startBlock: number;
  endBlock: number;
  groupId?: string;
  issues: string[];
}

export interface AnswerItem {
  id: string;
  sourceId: string;
  originalNumber?: string;
  slotRange?: [number, number];
  targetSectionType?: StandaloneBlockQuestionType;
  text: string;
  startBlock: number;
  endBlock: number;
  groupLabel?: string;
  questionId?: string;
  issues: string[];
}

export interface OutputNumber {
  questionId: string;
  value: number;
}

export interface ReviewItem {
  id: string;
  sourceId: string;
  startBlock: number;
  endBlock: number;
  reason: string;
}

export interface SegmentResult {
  questions: QuestionDraft[];
  reviewItems: ReviewItem[];
  answerBlocks: Block[];
  transcriptBlocks: Block[];
}

export interface FileError {
  fileName: string;
  message: string;
}

export interface BatchResult {
  exams: ParsedExam[];
  questions: ClassifiedQuestion[];
  groups: QuestionGroup[];
  answers: AnswerItem[];
  transcripts: ListeningTranscript[];
  numberingByType: Partial<Record<ExportQuestionType, OutputNumber[]>>;
  reviewItems: ReviewItem[];
  fileErrors: FileError[];
}

export interface UploadLike {
  name: string;
  arrayBuffer(): Promise<ArrayBuffer>;
}
