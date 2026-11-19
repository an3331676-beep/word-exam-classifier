# English Listening Extraction Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox syntax for tracking.

**Goal:** Add English listening extraction to the browser-only Word exam tool, with cross-document group and question numbering, mapped answers, grouped transcripts, Word export, print output, and GitHub Pages delivery.

**Architecture:** Extend the existing grouped English question model with a listening type. Keep passage grouping unchanged, add a listening-specific grouper and a separate transcript parser/associator, then feed both through the current batch, preview, numbering, answer, export, and print pipelines.

**Tech Stack:** TypeScript 5.9, Vite 7, Vitest 4, jsdom, JSZip, WordprocessingML, GitHub Actions and GitHub Pages.

---

## File structure

- Modify src/exams/model.ts for listening and transcript types.
- Modify src/exams/segment.ts to recognize listening sections and separate transcript blocks.
- Modify src/exams/classify.ts and src/exams/renumber.ts to classify and number listening questions.
- Modify src/exams/group-english.ts so it remains responsible only for reading and cloze passages.
- Create src/exams/listening.ts for listening group markers, question ranges, and group membership.
- Create src/exams/transcripts.ts for transcript parsing and group association.
- Modify src/exams/answers.ts for listening group labels in answer sections.
- Modify src/exams/import-batch.ts to assemble groups, transcripts, numbering, answers, and review items.
- Modify src/exams/export-docx.ts to export listening groups and transcripts.
- Modify src/app.ts, src/ui/type-selector.ts, src/ui/group-view.ts, and src/style.css for selection, preview, print, and responsive styling.
- Modify README.md for the fifth export type and transcript behavior.
- Modify existing tests and create tests/listening.test.ts and tests/transcripts.test.ts.

### Task 1: Extend the domain model and independent numbering

**Files:**
- Modify: src/exams/model.ts
- Modify: src/exams/classify.ts
- Modify: src/exams/renumber.ts
- Modify: src/exams/segment.ts
- Modify: src/exams/import-batch.ts
- Modify: tests/model.test.ts
- Modify: tests/renumber.test.ts
- Modify: tests/app.test.ts

- [ ] **Step 1: Write failing model and numbering tests**

Add these assertions to tests/model.test.ts:

~~~ts
import { describe, expect, test } from 'vitest';
import { isEnglishQuestionType, isPassageQuestionType } from '../src/exams/model';

describe('question type model', () => {
  test('recognizes listening as grouped English but not a passage type', () => {
    expect(isEnglishQuestionType('listening')).toBe(true);
    expect(isPassageQuestionType('listening')).toBe(false);
    expect(isPassageQuestionType('reading')).toBe(true);
    expect(isPassageQuestionType('cloze')).toBe(true);
  });
});
~~~

Extend the all-types case in tests/renumber.test.ts with:

~~~ts
question('a-l', 'listening', '6'),
question('b-l', 'listening', '1'),
~~~

and assert:

~~~ts
expect(result.numberingByType.listening?.map((item) => item.value)).toEqual([1, 2]);
expect(result.questions.filter((item) => item.type === 'listening').map((item) => item.outputNumber))
  .toEqual([1, 2]);
~~~

- [ ] **Step 2: Run the focused tests and verify RED**

Run:

~~~powershell
npm.cmd test -- --run tests/model.test.ts tests/renumber.test.ts
~~~

Expected: TypeScript or assertion failures because listening, isPassageQuestionType, and numberingByType.listening do not exist.

- [ ] **Step 3: Add the listening and transcript types**

Update src/exams/model.ts so the type definitions and guards are:

~~~ts
export type PassageQuestionType = 'reading' | 'cloze';
export type EnglishQuestionType = PassageQuestionType | 'listening';
export type QuestionType =
  | 'choice'
  | 'fill'
  | 'solution'
  | EnglishQuestionType
  | 'unknown';
export type ExportQuestionType = Exclude<QuestionType, 'unknown' | 'solution'>;
export type SectionType = Exclude<QuestionType, 'unknown'> | 'unsupported';

export const isEnglishQuestionType = (
  type: QuestionType,
): type is EnglishQuestionType =>
  type === 'reading' || type === 'cloze' || type === 'listening';

export const isPassageQuestionType = (
  type: QuestionType,
): type is PassageQuestionType => type === 'reading' || type === 'cloze';
~~~

Add:

~~~ts
export interface ListeningTranscript {
  id: string;
  sourceId: string;
  originalLabel?: string;
  startBlock: number;
  endBlock: number;
  groupId?: string;
  issues: string[];
}
~~~

Change QuestionGroup.type to EnglishQuestionType. Add transcriptBlocks to SegmentResult and transcripts to BatchResult:

~~~ts
export interface SegmentResult {
  questions: QuestionDraft[];
  reviewItems: ReviewItem[];
  answerBlocks: Block[];
  transcriptBlocks: Block[];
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
~~~

- [ ] **Step 4: Keep the intermediate project compiling**

In src/exams/segment.ts, initialize transcriptBlocks and include it in the return value:

~~~ts
const transcriptBlocks: Block[] = [];

return { questions, reviewItems, answerBlocks, transcriptBlocks };
~~~

In src/exams/import-batch.ts, return an empty transcript list until Task 5 wires the parser:

~~~ts
transcripts: [],
~~~

Add transcripts: [] to every BatchResult fixture in tests/app.test.ts.

In src/exams/classify.ts, add the label:

~~~ts
listening: '依据英语听力栏目',
~~~

In src/exams/renumber.ts, set:

~~~ts
export const EXPORT_TYPES: ExportQuestionType[] = [
  'choice',
  'fill',
  'reading',
  'cloze',
  'listening',
];
~~~

- [ ] **Step 5: Run the tests and build**

Run:

~~~powershell
npm.cmd test -- --run tests/model.test.ts tests/renumber.test.ts tests/app.test.ts
npm.cmd run build
~~~

Expected: all focused tests pass and Vite reports a successful build.

- [ ] **Step 6: Commit**

~~~powershell
git add src/exams/model.ts src/exams/classify.ts src/exams/renumber.ts src/exams/segment.ts src/exams/import-batch.ts tests/model.test.ts tests/renumber.test.ts tests/app.test.ts
git commit -m "feat: add English listening domain type"
~~~

### Task 2: Segment listening questions, answers, and transcript sections

**Files:**
- Modify: src/exams/segment.ts
- Modify: tests/segment.test.ts

- [ ] **Step 1: Write failing segmentation tests**

Add to tests/segment.test.ts:

~~~ts
test.each([
  '三、英语听力（共 15 小题）',
  '听力部分',
  'Listening Test (30 points)',
  'Listening Comprehension',
])('recognizes %s as a listening section', (title) => {
  const result = segmentExam(examWith([
    block(0, title),
    block(1, '6. What does the man mean?'),
    block(2, 'A. One B. Two C. Three D. Four'),
  ]));
  expect(result.questions[0].sectionType).toBe('listening');
});

test('separates answers and listening transcripts regardless of their input order', () => {
  const result = segmentExam(examWith([
    block(0, '英语听力'),
    block(1, '1. What is the answer?'),
    block(2, '听力原文'),
    block(3, 'Conversation 1'),
    block(4, 'M: Good morning.'),
    block(5, '参考答案'),
    block(6, '1. A'),
  ]));
  expect(result.questions).toHaveLength(1);
  expect(result.transcriptBlocks.map((item) => item.index)).toEqual([3, 4]);
  expect(result.answerBlocks.map((item) => item.index)).toEqual([6]);
});

test('treats a trailing 听力材料 heading as transcript but keeps an in-question heading as material', () => {
  const result = segmentExam(examWith([
    block(0, '英语听力'),
    block(1, '听力材料'),
    block(2, '1. First question'),
    block(3, '听力材料'),
    block(4, 'Conversation 1'),
    block(5, 'M: Transcript text.'),
  ]));
  expect(result.questions[0]).toMatchObject({ startBlock: 2, endBlock: 3 });
  expect(result.transcriptBlocks.map((item) => item.index)).toEqual([4, 5]);
});
~~~

- [ ] **Step 2: Run the focused test and verify RED**

Run:

~~~powershell
npm.cmd test -- --run tests/segment.test.ts
~~~

Expected: listening headings remain unsupported and transcriptBlocks is empty.

- [ ] **Step 3: Add listening and transcript heading detection**

Add listening patterns to SECTION_PATTERNS in src/exams/segment.ts:

~~~ts
{ pattern: /^(?:英语)?(?:听力|听力部分|听力理解)(?:$|[\s（(:，,])/, type: 'listening' },
{ pattern: /^(?:Listening|Listening Test|Listening Comprehension)(?:$|[\s（(:，,])/i, type: 'listening' },
~~~

Add:

~~~ts
function strictTranscriptHeading(block: Block): boolean {
  const text = normalize(block.text);
  return text.length <= 40
    && /^(?:[一二三四五六七八九十]+[、.])?\s*(?:听力原文|录音稿|听力文本|Listening Scripts?|Tape\s*Script|Tapescript)\s*$/i
      .test(text);
}

function isAmbiguousTranscriptHeading(exam: ParsedExam, block: Block): boolean {
  if (!/^听力材料\s*$/.test(normalize(block.text))) return false;
  return !exam.blocks
    .slice(block.index + 1)
    .some((candidate) => mainQuestionNumber(candidate) !== undefined);
}
~~~

Replace the one-way inAnswerSection flag with:

~~~ts
let supplementSection: 'answers' | 'transcript' | undefined;
~~~

At the top of each loop iteration, handle headings before routing content:

~~~ts
if (isAnswerHeading(block)) {
  closeCurrent(block.index);
  closeUnassigned(block.index);
  supplementSection = 'answers';
  continue;
}

if (strictTranscriptHeading(block) || isAmbiguousTranscriptHeading(exam, block)) {
  closeCurrent(block.index);
  closeUnassigned(block.index);
  supplementSection = 'transcript';
  continue;
}

if (supplementSection === 'answers') {
  answerBlocks.push(block);
  continue;
}

if (supplementSection === 'transcript') {
  transcriptBlocks.push(block);
  continue;
}
~~~

Remove the old inAnswerSection branch. Keep non-trailing 听力材料 as ordinary unassigned material so the listening grouper can use it.

- [ ] **Step 4: Run segmentation tests and the full build**

Run:

~~~powershell
npm.cmd test -- --run tests/segment.test.ts
npm.cmd run build
~~~

Expected: segmentation tests pass and TypeScript has no errors.

- [ ] **Step 5: Commit**

~~~powershell
git add src/exams/segment.ts tests/segment.test.ts
git commit -m "feat: segment listening and transcript sections"
~~~

### Task 3: Build listening groups from material prompts and question ranges

**Files:**
- Create: src/exams/listening.ts
- Create: tests/listening.test.ts
- Modify: src/exams/group-english.ts

- [ ] **Step 1: Write failing listening grouping tests**

Create tests/listening.test.ts with helpers matching tests/group-english.test.ts and these cases:

~~~ts
import { describe, expect, test } from 'vitest';
import {
  detectListeningGroupMarker,
  groupListeningQuestions,
} from '../src/exams/listening';
import type { Block, ClassifiedQuestion, ParsedExam } from '../src/exams/model';

const block = (index: number, text: string): Block => ({
  index,
  kind: 'paragraph',
  text,
  xml: '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>',
  relationshipIds: [],
  hasFormula: false,
  issues: [],
});

const question = (id: string, number: string, startBlock: number, endBlock: number): ClassifiedQuestion => ({
  id,
  sourceId: 'exam',
  originalNumber: number,
  sectionTitle: '英语听力',
  sectionType: 'listening',
  startBlock,
  endBlock,
  issues: [],
  type: 'listening',
  reason: '依据英语听力栏目',
});

const examWith = (blocks: Block[]): ParsedExam => ({
  source: { id: 'exam', fileName: '听力卷.docx' },
  blocks,
  resources: new Map(),
  issues: [],
});

describe('listening groups', () => {
  test.each([
    ['听下面一段对话，回答第6至7题', 6, 7],
    ['听下面一段独白，回答第 8 到 10 题', 8, 10],
    ['听第3段材料，回答第11、12题', 11, 12],
    ['听下面一段对话，回答第5题', 5, 5],
  ])('reads the range from %s', (text, start, end) => {
    expect(detectListeningGroupMarker(text)).toMatchObject({ start, end });
  });

  test('groups range prompts and trims the preceding question before the next prompt', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '听下面一段对话，回答第6至7题'),
      block(2, '6. First question'),
      block(3, '7. Second question'),
      block(4, '听下面一段独白，回答第8至9题'),
      block(5, '8. Third question'),
      block(6, '9. Fourth question'),
    ]);
    const result = groupListeningQuestions(exam, [
      question('q6', '6', 2, 3),
      question('q7', '7', 3, 5),
      question('q8', '8', 5, 6),
      question('q9', '9', 6, 7),
    ]);
    expect(result.groups.map((group) => group.questionIds)).toEqual([
      ['q6', 'q7'],
      ['q8', 'q9'],
    ]);
    expect(result.groups.map((group) => group.materialStartBlock)).toEqual([1, 4]);
    expect(result.questions.find((item) => item.id === 'q7')?.endBlock).toBe(4);
  });

  test('creates a review group when no material marker exists', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '1. First question'),
      block(2, '2. Second question'),
    ]);
    const result = groupListeningQuestions(exam, [
      question('q1', '1', 1, 2),
      question('q2', '2', 2, 3),
    ]);
    expect(result.groups[0].questionIds).toEqual(['q1', 'q2']);
    expect(result.groups[0].issues).toContain('未识别到独立的听力材料标记');
    expect(result.reviewItems[0].reason).toContain('听力材料标记');
  });

  test('flags overlapping question ranges for review', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '听下面一段对话，回答第6至7题'),
      block(2, '6. First question'),
      block(3, '7. Second question'),
      block(4, '听下面一段独白，回答第7至8题'),
      block(5, '8. Third question'),
    ]);
    const result = groupListeningQuestions(exam, [
      question('q6', '6', 2, 3),
      question('q7', '7', 3, 5),
      question('q8', '8', 5, 6),
    ]);
    expect(result.reviewItems.map((item) => item.reason))
      .toContain('听力题组题号范围冲突');
  });
});
~~~

- [ ] **Step 2: Run the test and verify RED**

Run:

~~~powershell
npm.cmd test -- --run tests/listening.test.ts
~~~

Expected: FAIL because src/exams/listening.ts does not exist.

- [ ] **Step 3: Keep passage grouping limited to reading and cloze**

In src/exams/group-english.ts, use these imports and signature:

~~~ts
import { isPassageQuestionType } from './model';
import type {
  ClassifiedQuestion,
  ParsedExam,
  PassageQuestionType,
  QuestionGroup,
} from './model';
~~~

In the existing groupType function, change the type parameter from EnglishQuestionType to PassageQuestionType. Do not change its body.

Replace the isEnglishQuestionType filter with:

~~~ts
const passageTypes = outputQuestions
  .map((question) => question.type)
  .filter(isPassageQuestionType);
const types = [...new Set(passageTypes)];
~~~

Keep groupType typed with PassageQuestionType so listening can never enter passage-label grouping.

- [ ] **Step 4: Implement listening marker detection and grouping**

Create src/exams/listening.ts with these exported interfaces and functions:

~~~ts
import type {
  ClassifiedQuestion,
  ParsedExam,
  QuestionGroup,
  ReviewItem,
} from './model';

export interface ListeningGroupMarker {
  index: number;
  label: string;
  start?: number;
  end?: number;
}

function normalized(text: string): string {
  return text.normalize('NFKC').replace(/[—–]/g, '-').replace(/\s+/g, ' ').trim();
}

function numericRange(text: string): { start: number; end: number } | undefined {
  const range = text.match(/第?\s*(\d{1,3})\s*(?:至|到|[-~～])\s*(\d{1,3})\s*(?:个小)?题/);
  if (range) return { start: Number(range[1]), end: Number(range[2]) };
  const pair = text.match(/第?\s*(\d{1,3})\s*[、,，]\s*(\d{1,3})\s*(?:个小)?题/);
  if (pair) return { start: Number(pair[1]), end: Number(pair[2]) };
  const single = text.match(/第?\s*(\d{1,3})\s*(?:个小)?题/);
  return single ? { start: Number(single[1]), end: Number(single[1]) } : undefined;
}

export function detectListeningGroupMarker(
  text: string,
  index = -1,
): ListeningGroupMarker | undefined {
  const value = normalized(text);
  if (value.length > 120) return undefined;
  const chinese = /^(?:请)?听(?:下面|第\s*[一二三四五六七八九十0-9]+)?(?:一段)?(?:对话|独白|材料|短文)/.test(value);
  const english = /^(?:Conversation|Talk|Part)\s+[A-Z0-9一二三四五六七八九十]+(?:\s*[:：.-])?$/i.test(value);
  if (!chinese && !english) return undefined;
  const range = numericRange(value);
  return { index, label: value, ...(range ?? {}) };
}

function sectionStart(exam: ParsedExam, first: ClassifiedQuestion): number {
  const title = normalized(first.sectionTitle ?? '');
  let result = first.startBlock;
  for (const block of exam.blocks) {
    if (block.index >= first.startBlock) break;
    if (normalized(block.text) === title) result = block.index;
  }
  return result;
}

export function groupListeningQuestions(
  exam: ParsedExam,
  inputQuestions: ClassifiedQuestion[],
): {
  groups: QuestionGroup[];
  questions: ClassifiedQuestion[];
  reviewItems: ReviewItem[];
} {
  const questions = inputQuestions.map((question) => ({
    ...question,
    issues: [...question.issues],
  }));
  const listening = questions
    .filter((question) => question.type === 'listening')
    .sort((a, b) => a.startBlock - b.startBlock);
  if (!listening.length) return { groups: [], questions, reviewItems: [] };

  const firstSectionBlock = sectionStart(exam, listening[0]);
  const markers = exam.blocks
    .filter((block) => block.index > firstSectionBlock && block.index < listening.at(-1)!.endBlock)
    .flatMap((block) => {
      const marker = detectListeningGroupMarker(block.text, block.index);
      return marker ? [marker] : [];
    });

  const groups: QuestionGroup[] = [];
  const claimed = new Set<string>();
  const reviewItems: ReviewItem[] = [];

  const rangedMarkers = markers.filter(
    (marker) => marker.start !== undefined && marker.end !== undefined,
  );
  for (let left = 0; left < rangedMarkers.length; left += 1) {
    for (let right = left + 1; right < rangedMarkers.length; right += 1) {
      const first = rangedMarkers[left];
      const second = rangedMarkers[right];
      if (second.start! > first.end! || first.start! > second.end!) continue;
      reviewItems.push({
        id: exam.source.id + ':listening:range-conflict:' + left + ':' + right,
        sourceId: exam.source.id,
        startBlock: first.index,
        endBlock: second.index + 1,
        reason: '听力题组题号范围冲突',
      });
    }
  }

  for (const [markerIndex, marker] of markers.entries()) {
    const nextMarker = markers[markerIndex + 1];
    const members = listening.filter((question) => {
      if (claimed.has(question.id)) return false;
      const original = Number(question.originalNumber);
      if (marker.start !== undefined && marker.end !== undefined) {
        return original >= marker.start && original <= marker.end;
      }
      return question.startBlock > marker.index
        && (!nextMarker || question.startBlock < nextMarker.index);
    });
    if (!members.length) continue;
    const id = exam.source.id + ':listening:group-' + (groups.length + 1);
    groups.push({
      id,
      sourceId: exam.source.id,
      type: 'listening',
      originalLabel: marker.label,
      materialStartBlock: marker.index,
      materialEndBlock: members[0].startBlock,
      questionIds: members.map((question) => question.id),
      issues: [],
    });
    for (const member of members) {
      member.groupId = id;
      claimed.add(member.id);
      if (nextMarker && member.endBlock > nextMarker.index) {
        member.endBlock = nextMarker.index;
      }
    }
  }

  const unclaimed = listening.filter((question) => !claimed.has(question.id));
  if (unclaimed.length) {
    const id = exam.source.id + ':listening:group-' + (groups.length + 1);
    const reason = '未识别到独立的听力材料标记';
    groups.push({
      id,
      sourceId: exam.source.id,
      type: 'listening',
      materialStartBlock: firstSectionBlock + 1,
      materialEndBlock: unclaimed[0].startBlock,
      questionIds: unclaimed.map((question) => question.id),
      issues: [reason],
    });
    for (const member of unclaimed) member.groupId = id;
    reviewItems.push({
      id: id + ':review',
      sourceId: exam.source.id,
      startBlock: firstSectionBlock + 1,
      endBlock: unclaimed.at(-1)!.endBlock,
      reason,
    });
  }

  groups.sort((a, b) => a.materialStartBlock - b.materialStartBlock);
  return { groups, questions, reviewItems };
}
~~~

- [ ] **Step 5: Run grouping tests and build**

Run:

~~~powershell
npm.cmd test -- --run tests/listening.test.ts tests/group-english.test.ts
npm.cmd run build
~~~

Expected: both grouping suites pass and passage grouping remains unchanged.

- [ ] **Step 6: Commit**

~~~powershell
git add src/exams/listening.ts src/exams/group-english.ts tests/listening.test.ts
git commit -m "feat: group English listening questions"
~~~

### Task 4: Parse and associate listening transcripts

**Files:**
- Create: src/exams/transcripts.ts
- Create: tests/transcripts.test.ts

- [ ] **Step 1: Write failing transcript tests**

Create tests/transcripts.test.ts:

~~~ts
import { describe, expect, test } from 'vitest';
import {
  associateListeningTranscripts,
  parseListeningTranscripts,
} from '../src/exams/transcripts';
import type {
  Block,
  ClassifiedQuestion,
  ListeningTranscript,
  ParsedExam,
  QuestionGroup,
} from '../src/exams/model';

const block = (index: number, text: string): Block => ({
  index,
  kind: 'paragraph',
  text,
  xml: '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>',
  relationshipIds: [],
  hasFormula: false,
  issues: [],
});

const exam: ParsedExam = {
  source: { id: 'paper', fileName: '听力卷.docx' },
  blocks: [
    block(10, '听下面一段对话，回答第6至7题'),
    block(11, 'M: Good morning.'),
    block(12, '听下面一段独白，回答第8至9题'),
    block(13, 'W: Welcome to our school.'),
  ],
  resources: new Map(),
  issues: [],
};

const questions: ClassifiedQuestion[] = [
  { id: 'q6', sourceId: 'paper', originalNumber: '6', startBlock: 1, endBlock: 2, issues: [], type: 'listening', reason: '', groupId: 'g1' },
  { id: 'q7', sourceId: 'paper', originalNumber: '7', startBlock: 2, endBlock: 3, issues: [], type: 'listening', reason: '', groupId: 'g1' },
  { id: 'q8', sourceId: 'paper', originalNumber: '8', startBlock: 3, endBlock: 4, issues: [], type: 'listening', reason: '', groupId: 'g2' },
  { id: 'q9', sourceId: 'paper', originalNumber: '9', startBlock: 4, endBlock: 5, issues: [], type: 'listening', reason: '', groupId: 'g2' },
];

const groups: QuestionGroup[] = [
  { id: 'g1', sourceId: 'paper', type: 'listening', originalLabel: '听下面一段对话，回答第6至7题', materialStartBlock: 0, materialEndBlock: 1, questionIds: ['q6', 'q7'], issues: [] },
  { id: 'g2', sourceId: 'paper', type: 'listening', originalLabel: '听下面一段独白，回答第8至9题', materialStartBlock: 2, materialEndBlock: 3, questionIds: ['q8', 'q9'], issues: [] },
];

describe('listening transcripts', () => {
  test('splits transcript blocks at listening markers', () => {
    const parsed = parseListeningTranscripts('paper', exam.blocks);
    expect(parsed.map((item) => [item.startBlock, item.endBlock])).toEqual([
      [10, 12],
      [12, 14],
    ]);
  });

  test('associates transcript ranges with listening groups', () => {
    const parsed = parseListeningTranscripts('paper', exam.blocks);
    const result = associateListeningTranscripts(parsed, groups, questions, [exam]);
    expect(result.transcripts.map((item) => item.groupId)).toEqual(['g1', 'g2']);
    expect(result.reviewItems).toEqual([]);
  });

  test('keeps an ambiguous transcript and creates a review item', () => {
    const ambiguous: ListeningTranscript[] = [{
      id: 't1',
      sourceId: 'paper',
      startBlock: 11,
      endBlock: 12,
      issues: ['听力原文缺少题组标记'],
    }];
    const result = associateListeningTranscripts(ambiguous, groups, questions, [exam]);
    expect(result.transcripts[0].groupId).toBeUndefined();
    expect(result.reviewItems[0].reason).toBe('听力原文无法唯一关联到题组');
  });
});
~~~

- [ ] **Step 2: Run the test and verify RED**

Run:

~~~powershell
npm.cmd test -- --run tests/transcripts.test.ts
~~~

Expected: FAIL because src/exams/transcripts.ts does not exist.

- [ ] **Step 3: Implement transcript parsing and association**

Create src/exams/transcripts.ts:

~~~ts
import { detectListeningGroupMarker } from './listening';
import type {
  Block,
  ClassifiedQuestion,
  ListeningTranscript,
  ParsedExam,
  QuestionGroup,
  ReviewItem,
} from './model';

export function parseListeningTranscripts(
  sourceId: string,
  blocks: Block[],
): ListeningTranscript[] {
  if (!blocks.length) return [];
  const markers = blocks.flatMap((block) => {
    const marker = detectListeningGroupMarker(block.text, block.index);
    return marker ? [marker] : [];
  });
  if (!markers.length) {
    return [{
      id: sourceId + ':transcript:1',
      sourceId,
      startBlock: blocks[0].index,
      endBlock: blocks.at(-1)!.index + 1,
      issues: ['听力原文缺少题组标记'],
    }];
  }
  return markers.map((marker, index) => ({
    id: sourceId + ':transcript:' + (index + 1),
    sourceId,
    originalLabel: marker.label,
    startBlock: marker.index,
    endBlock: markers[index + 1]?.index ?? blocks.at(-1)!.index + 1,
    issues: [],
  }));
}

function normalize(value: string | undefined): string {
  return (value ?? '').normalize('NFKC').replace(/\s+/g, ' ').trim().toLowerCase();
}

export function associateListeningTranscripts(
  input: ListeningTranscript[],
  groups: QuestionGroup[],
  questions: ClassifiedQuestion[],
  exams: ParsedExam[],
): { transcripts: ListeningTranscript[]; reviewItems: ReviewItem[] } {
  const transcripts = input.map((item) => ({ ...item, issues: [...item.issues] }));
  const examById = new Map(exams.map((exam) => [exam.source.id, exam]));
  const questionById = new Map(questions.map((question) => [question.id, question]));
  const claimed = new Set<string>();
  const reviewItems: ReviewItem[] = [];

  for (const transcript of transcripts) {
    const sourceGroups = groups.filter(
      (group) => group.sourceId === transcript.sourceId
        && group.type === 'listening'
        && !claimed.has(group.id),
    );
    const exam = examById.get(transcript.sourceId);
    const firstText = exam?.blocks.find((block) => block.index === transcript.startBlock)?.text ?? '';
    const marker = detectListeningGroupMarker(firstText, transcript.startBlock);
    let candidates = sourceGroups.filter(
      (group) => normalize(group.originalLabel) === normalize(transcript.originalLabel),
    );

    if (!candidates.length && marker?.start !== undefined && marker.end !== undefined) {
      candidates = sourceGroups.filter((group) =>
        group.questionIds.some((id) => {
          const value = Number(questionById.get(id)?.originalNumber);
          return value >= marker.start! && value <= marker.end!;
        }),
      );
    }

    if (!candidates.length) {
      const sourceTranscripts = transcripts.filter((item) => item.sourceId === transcript.sourceId);
      const allSourceGroups = groups.filter(
        (group) => group.sourceId === transcript.sourceId && group.type === 'listening',
      );
      if (sourceTranscripts.length === allSourceGroups.length && !transcript.issues.length) {
        const position = sourceTranscripts.findIndex((item) => item.id === transcript.id);
        candidates = allSourceGroups[position] ? [allSourceGroups[position]] : [];
      }
    }

    if (candidates.length === 1) {
      transcript.groupId = candidates[0].id;
      claimed.add(candidates[0].id);
      continue;
    }

    const reason = '听力原文无法唯一关联到题组';
    if (!transcript.issues.includes(reason)) transcript.issues.push(reason);
    reviewItems.push({
      id: transcript.id + ':review',
      sourceId: transcript.sourceId,
      startBlock: transcript.startBlock,
      endBlock: transcript.endBlock,
      reason,
    });
  }
  return { transcripts, reviewItems };
}
~~~

- [ ] **Step 4: Run transcript tests and build**

Run:

~~~powershell
npm.cmd test -- --run tests/transcripts.test.ts
npm.cmd run build
~~~

Expected: transcript tests pass and TypeScript succeeds.

- [ ] **Step 5: Commit**

~~~powershell
git add src/exams/transcripts.ts tests/transcripts.test.ts
git commit -m "feat: associate listening transcripts"
~~~

### Task 5: Integrate listening into multi-document import and answer matching

**Files:**
- Modify: src/exams/import-batch.ts
- Modify: src/exams/answers.ts
- Modify: tests/import-batch.test.ts
- Modify: tests/answers.test.ts

- [ ] **Step 1: Write a failing multi-document import test**

Add to tests/import-batch.test.ts:

~~~ts
test('continues listening group and question order across uploaded documents', async () => {
  const first = await createDocxFixture([
    { text: '英语听力' },
    { text: '听下面一段对话，回答第1至2题' },
    { text: '1. First question' },
    { text: '2. Second question' },
    { text: '参考答案' },
    { text: '1. A' },
    { text: '2. B' },
    { text: '听力原文' },
    { text: '听下面一段对话，回答第1至2题' },
    { text: 'M: First transcript.' },
  ]);
  const second = await createDocxFixture([
    { text: 'Listening Test' },
    { text: '听下面一段独白，回答第6至7题' },
    { text: '6. Third question' },
    { text: '7. Fourth question' },
    { text: '听力原文' },
    { text: '听下面一段独白，回答第6至7题' },
    { text: 'W: Second transcript.' },
  ]);

  const result = await importBatch([
    upload('第一卷.docx', first),
    upload('第二卷.docx', second),
  ]);

  expect(result.groups.filter((item) => item.type === 'listening')).toHaveLength(2);
  expect(result.questions.filter((item) => item.type === 'listening').map((item) => item.outputNumber))
    .toEqual([1, 2, 3, 4]);
  expect(result.numberingByType.listening?.map((item) => item.value)).toEqual([1, 2, 3, 4]);
  expect(result.transcripts.map((item) => item.groupId)).toEqual([
    result.groups[0].id,
    result.groups[1].id,
  ]);
});
~~~

Add to tests/answers.test.ts:

~~~ts
test('uses a listening prompt as an answer group label', () => {
  const blocks: Block[] = [
    {
      index: 20,
      kind: 'paragraph',
      text: '听下面一段对话，回答第6至7题',
      xml: '',
      relationshipIds: [],
      hasFormula: false,
      issues: [],
    },
    {
      index: 21,
      kind: 'paragraph',
      text: '6. A',
      xml: '',
      relationshipIds: [],
      hasFormula: false,
      issues: [],
    },
  ];
  expect(parseAnswerBlocks('paper', blocks)).toEqual([
    expect.objectContaining({
      originalNumber: '6',
      groupLabel: '听下面一段对话，回答第6至7题',
    }),
  ]);
});
~~~

- [ ] **Step 2: Run import and answer tests and verify RED**

Run:

~~~powershell
npm.cmd test -- --run tests/import-batch.test.ts tests/answers.test.ts
~~~

Expected: listening groups and transcripts are empty.

- [ ] **Step 3: Recognize listening labels in answer sections**

In src/exams/answers.ts, import detectListeningGroupMarker. In parseAnswerBlocks, after detectPassageLabel, add:

~~~ts
const listeningLabel = detectListeningGroupMarker(text);
if (listeningLabel) {
  activeGroupLabel = listeningLabel.label;
  continue;
}
~~~

This prevents group prompts from being emitted as answer records and allows exact-label association before the original-number fallback.

- [ ] **Step 4: Wire listening groups and transcripts into importBatch**

Add these imports to src/exams/import-batch.ts:

~~~ts
import { groupListeningQuestions } from './listening';
import {
  associateListeningTranscripts,
  parseListeningTranscripts,
} from './transcripts';
~~~

Add:

~~~ts
const rawTranscripts: BatchResult['transcripts'] = [];
~~~

For each successfully parsed exam:

~~~ts
rawTranscripts.push(
  ...parseListeningTranscripts(exam.source.id, segmented.transcriptBlocks),
);

const passageGrouped = groupEnglishQuestions(exam, examQuestions);
const listeningGrouped = groupListeningQuestions(exam, passageGrouped.questions);
questions.push(...listeningGrouped.questions);
groups.push(...passageGrouped.groups, ...listeningGrouped.groups);
reviewItems.push(...listeningGrouped.reviewItems);
~~~

After numbering and answer association:

~~~ts
const associatedTranscripts = associateListeningTranscripts(
  rawTranscripts,
  groups,
  associated.questions,
  exams,
);
reviewItems.push(...associatedTranscripts.reviewItems);
~~~

Return:

~~~ts
transcripts: associatedTranscripts.transcripts,
~~~

- [ ] **Step 5: Run import, answer, listening, and transcript tests**

Run:

~~~powershell
npm.cmd test -- --run tests/import-batch.test.ts tests/answers.test.ts tests/listening.test.ts tests/transcripts.test.ts
npm.cmd run build
~~~

Expected: all focused suites pass; group and question arrays preserve upload order.

- [ ] **Step 6: Commit**

~~~powershell
git add src/exams/import-batch.ts src/exams/answers.ts tests/import-batch.test.ts tests/answers.test.ts
git commit -m "feat: import listening groups answers and transcripts"
~~~

### Task 6: Export grouped listening questions, answers, and transcripts to Word

**Files:**
- Modify: src/exams/export-docx.ts
- Modify: tests/export-docx.test.ts

- [ ] **Step 1: Write a failing Word export test**

Add to tests/export-docx.test.ts:

~~~ts
test('exports listening groups continuously and places transcripts after answers', async () => {
  const first = await createDocxFixture([
    { text: '英语听力' },
    { text: '听下面一段对话，回答第1至2题' },
    { text: '1. First question' },
    { text: '2. Second question' },
    { text: '参考答案' },
    { text: '1. A' },
    { text: '2. B' },
    { text: '听力原文' },
    { text: '听下面一段对话，回答第1至2题' },
    { text: 'M: First transcript.' },
  ]);
  const second = await createDocxFixture([
    { text: '英语听力' },
    { text: '听下面一段独白，回答第6题' },
    { text: '6. Third question' },
    { text: '听力原文' },
    { text: '听下面一段独白，回答第6题' },
    { text: 'W: Second transcript.' },
  ]);
  const result = await importBatch([
    { name: '第一卷.docx', arrayBuffer: async () => new Uint8Array(first).buffer },
    { name: '第二卷.docx', arrayBuffer: async () => new Uint8Array(second).buffer },
  ]);

  const exported = await exportCategoryDocx(
    'listening',
    result.questions,
    result.exams,
    result.groups,
    result.answers,
    result.transcripts,
  );
  const zip = await JSZip.loadAsync(exported.bytes);
  const xml = await zip.file('word/document.xml')!.async('string');

  expect(xml).toContain('英语听力汇总');
  expect(xml).toContain('听力 1');
  expect(xml).toContain('听力 2');
  expect(xml).toContain('1. First question');
  expect(xml).toContain('3. Third question');
  expect(xml.indexOf('答案与解析')).toBeGreaterThan(xml.indexOf('3. Third question'));
  expect(xml.indexOf('听力原文')).toBeGreaterThan(xml.indexOf('答案与解析'));
  expect(xml.indexOf('M: First transcript.')).toBeGreaterThan(xml.indexOf('听力原文'));
  expect(xml.indexOf('W: Second transcript.')).toBeGreaterThan(xml.indexOf('M: First transcript.'));
});
~~~

- [ ] **Step 2: Run the test and verify RED**

Run:

~~~powershell
npm.cmd test -- --run tests/export-docx.test.ts
~~~

Expected: exportCategoryDocx rejects the listening type or omits transcript content.

- [ ] **Step 3: Generalize grouped labels and accept transcripts**

In src/exams/export-docx.ts, use the complete type import:

~~~ts
import type {
  AnswerItem,
  ClassifiedQuestion,
  DocumentResource,
  ExportQuestionType,
  ListeningTranscript,
  ParsedExam,
  QuestionGroup,
} from './model';

const LABELS: Record<ExportableQuestionType, string> = {
  choice: '选择题汇总',
  fill: '填空题汇总',
  solution: '解答题汇总',
  reading: '英语阅读理解汇总',
  cloze: '英语完形填空汇总',
  listening: '英语听力汇总',
};

function groupLabel(type: ExportQuestionType, index: number): string {
  const prefix = type === 'reading' ? '阅读' : type === 'cloze' ? '完形' : '听力';
  return prefix + ' ' + (index + 1);
}
~~~

Extend exportCategoryDocx with:

~~~ts
transcripts: ListeningTranscript[] = [],
~~~

Set:

~~~ts
const isGroupedType = type === 'reading' || type === 'cloze' || type === 'listening';
~~~

Use groupLabel for both body and answer headings.

- [ ] **Step 4: Append transcript content after answers**

After the answer section, add:

~~~ts
if (type === 'listening') {
  const transcriptsByGroup = new Map(
    transcripts
      .filter((item) => item.groupId)
      .map((item) => [item.groupId!, item]),
  );
  const matchedGroups = typeGroups.filter((group) => transcriptsByGroup.has(group.id));
  if (matchedGroups.length) {
    bodyParts.push(
      textParagraph(
        '听力原文',
        '<w:pPr><w:pageBreakBefore/><w:spacing w:after="180"/></w:pPr><w:rPr><w:b/><w:sz w:val="30"/></w:rPr>',
      ),
    );
    for (const group of matchedGroups) {
      const groupIndex = typeGroups.findIndex((candidate) => candidate.id === group.id);
      const transcript = transcriptsByGroup.get(group.id)!;
      bodyParts.push(
        textParagraph(
          groupLabel('listening', groupIndex),
          '<w:pPr><w:spacing w:before="240" w:after="80"/><w:keepNext/></w:pPr><w:rPr><w:b/></w:rPr>',
        ),
      );
      const exam = examsById.get(transcript.sourceId);
      if (exam) renderBlocks(exam, transcript.startBlock, transcript.endBlock);
      else warnings.push('找不到听力原文 ' + transcript.id + ' 的来源文档');
    }
  }
}
~~~

- [ ] **Step 5: Run export tests and build**

Run:

~~~powershell
npm.cmd test -- --run tests/export-docx.test.ts
npm.cmd run build
~~~

Expected: reading export remains green and listening output follows questions, answers, transcripts.

- [ ] **Step 6: Commit**

~~~powershell
git add src/exams/export-docx.ts tests/export-docx.test.ts
git commit -m "feat: export grouped listening Word documents"
~~~

### Task 7: Add listening selection, preview, transcript status, and print output

**Files:**
- Modify: src/ui/type-selector.ts
- Modify: src/ui/group-view.ts
- Modify: src/app.ts
- Modify: src/style.css
- Modify: tests/app.test.ts

- [ ] **Step 1: Write failing UI tests**

Extend the grouped app fixture in tests/app.test.ts with these blocks:

~~~ts
{ index: 6, kind: 'paragraph', text: '听下面一段对话，回答第6题', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
{ index: 7, kind: 'paragraph', text: '6. What does the man mean?', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
{ index: 8, kind: 'paragraph', text: 'M: Good morning.', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
~~~

Add this question and group:

~~~ts
{
  id: 'listening-q',
  sourceId: 'paper',
  originalNumber: '6',
  startBlock: 7,
  endBlock: 8,
  issues: [],
  type: 'listening',
  reason: '栏目识别',
  groupId: 'listening-g',
  outputNumber: 1,
},
{
  id: 'listening-g',
  sourceId: 'paper',
  type: 'listening',
  originalLabel: '听下面一段对话，回答第6题',
  materialStartBlock: 6,
  materialEndBlock: 7,
  questionIds: ['listening-q'],
  issues: [],
},
~~~

Set the fixture transcript list to:

~~~ts
transcripts: [{
  id: 'listening-t',
  sourceId: 'paper',
  originalLabel: '听下面一段对话，回答第6题',
  startBlock: 8,
  endBlock: 9,
  groupId: 'listening-g',
  issues: [],
}],
~~~

Then add these interaction assertions:

~~~ts
const listening = root.querySelector<HTMLInputElement>('input[value="listening"]')!;
listening.click();
expect(importDocuments).toHaveBeenCalledOnce();
expect(root.textContent).toContain('英语听力提取结果');
expect(root.textContent).toContain('听力 1');
expect(root.textContent).toContain('已匹配听力原文');
~~~

In the export mock assertion, verify the sixth argument equals result.transcripts.

- [ ] **Step 2: Run the UI test and verify RED**

Run:

~~~powershell
npm.cmd test -- --run tests/app.test.ts
~~~

Expected: no listening radio exists.

- [ ] **Step 3: Add the listening selector and grouped preview**

Add to selectableTypes in src/ui/type-selector.ts:

~~~ts
{ value: 'listening', label: '英语听力', description: '整理对话、独白及所属小题' },
~~~

In src/ui/group-view.ts, replace the binary label with:

~~~ts
const labels = { reading: '阅读', cloze: '完形', listening: '听力' } as const;
const label = labels[group.type];
const materialLabel = group.type === 'listening' ? '听力说明 / 材料' : '文章材料';
~~~

Extend the options with hasTranscript?: boolean and render this badge in the header for listening groups:

~~~ts
const transcriptBadge = group.type === 'listening'
  ? '<em class="transcript-status">'
    + (options.hasTranscript ? '已匹配听力原文' : '未匹配听力原文')
    + '</em>'
  : '';
~~~

Use materialLabel in passage-label and include transcriptBadge next to the question count.

- [ ] **Step 4: Update app labels, counts, editing, grouping, export, and print**

In src/app.ts:

~~~ts
listening: '英语听力',
~~~

Import the grouped-type guard and transcript type:

~~~ts
import { isEnglishQuestionType } from './exams/model';
import type {
  AnswerItem,
  BatchResult,
  ClassifiedQuestion,
  DocumentResource,
  ExportQuestionType,
  ListeningTranscript,
  ParsedExam,
  QuestionGroup,
  QuestionType,
  UploadLike,
} from './exams/model';
~~~

Add listening to counts and the manual type selector:

~~~ts
const byType: Record<QuestionType, number> = {
  choice: 0,
  fill: 0,
  solution: 0,
  reading: 0,
  cloze: 0,
  listening: 0,
  unknown: 0,
};

(['choice', 'fill', 'reading', 'cloze', 'listening', 'unknown'] as QuestionType[])
~~~

Replace every reading-or-cloze grouped check in preview and print code with:

~~~ts
isEnglishQuestionType(selectedType)
isEnglishQuestionType(printType)
~~~

Build a transcriptByGroupId map from result.transcripts and pass hasTranscript to renderGroupView.

In renderExportPanel, show the listening-specific matched transcript total:

~~~ts
const matchedTranscriptCount = selectedType === 'listening'
  ? (result?.transcripts ?? []).filter((item) => item.groupId).length
  : 0;

const transcriptSummary = selectedType === 'listening'
  ? '<div class="answer-match-summary"><span>已匹配听力原文</span><b>'
    + matchedTranscriptCount
    + ' / '
    + (result?.groups.filter((group) => group.type === 'listening').length ?? 0)
    + '</b></div>'
  : '';
~~~

Render transcriptSummary immediately after the existing answer-match-summary.

Extend AppServices.exportCategory with transcripts?: ListeningTranscript[] and call:

~~~ts
services.exportCategory(
  type,
  questions,
  result.exams,
  result.groups,
  result.answers,
  result.transcripts,
);
~~~

For print output, use groupLabel logic equivalent to the Word exporter and append:

~~~ts
const transcriptBody = printType === 'listening'
  ? groups.map((group, groupIndex) => {
      const transcript = result?.transcripts.find((item) => item.groupId === group.id);
      const exam = transcript ? examById(transcript.sourceId) : undefined;
      if (!transcript || !exam) return '';
      const body = Array.from(
        { length: transcript.endBlock - transcript.startBlock },
        (_, index) => renderBlock(exam, transcript.startBlock + index, true),
      ).join('');
      return '<section><h2>听力 ' + (groupIndex + 1) + '</h2>' + body + '</section>';
    }).join('')
  : '';
~~~

Render transcriptBody in a print-listening-transcripts section after print-answers.

- [ ] **Step 5: Add responsive listening styles**

In src/style.css:

~~~css
.type-option-grid { grid-template-columns: repeat(5, minmax(0, 1fr)); }
.metric-grid { grid-template-columns: repeat(6, 1fr); }
.metric-listening { border-top: 4px solid #9a5a32; }
.question-card.type-listening { border-left-color: #9a5a32; }
.passage-card:has(.type-listening) { border-color: #d8bca8; background: #f8eee7; }
.transcript-status { margin-left: 10px; color: #f4e4d8; font-size: 11px; font-style: normal; }
.print-listening-transcripts { break-before: page; }
~~~

Keep the existing 980px two-column selector and three-column metric breakpoints, and the existing mobile one-column selector and two-column metrics.

- [ ] **Step 6: Run UI tests, full tests, and build**

Run:

~~~powershell
npm.cmd test -- --run tests/app.test.ts
npm.cmd test -- --run
npm.cmd run build
~~~

Expected: all tests pass and the production bundle builds.

- [ ] **Step 7: Commit**

~~~powershell
git add src/ui/type-selector.ts src/ui/group-view.ts src/app.ts src/style.css tests/app.test.ts
git commit -m "feat: add English listening interface"
~~~

### Task 8: Document behavior and run end-to-end verification

**Files:**
- Modify: README.md
- Modify: tests/workflow.test.js only if deployment checks need adjustment

- [ ] **Step 1: Update README**

Add this section to README.md after the current feature list:

~~~text
## 英语听力

英语听力按对话、独白或材料分组。题组和小题分别跨 Word 文档连续编号：

第一份：听力 1—3，小题 1—10
第二份：听力 4 起，小题 11 起

输出顺序：听力题目 → 答案与解析 → 听力原文

全部处理仍在浏览器本地完成。在线地址：
https://an3331676-beep.github.io/word-exam-classifier/
~~~

- [ ] **Step 2: Run fresh verification**

Run:

~~~powershell
npm.cmd test -- --run
npm.cmd run build
git diff --check
git status --short
~~~

Expected: every test file passes, Vite build succeeds, git diff has no whitespace errors, and only the intended README change is uncommitted.

- [ ] **Step 3: Commit documentation**

~~~powershell
git add README.md
git commit -m "docs: explain English listening extraction"
~~~

- [ ] **Step 4: Review requirements against the confirmed spec**

Verify manually from test names and implementation:

1. Five selectable export types are present.
2. Listening section headings are recognized in Chinese and English.
3. Dialogues, monologues, short conversations, and missing-marker fallback groups are covered.
4. Listening group numbers continue across documents.
5. Listening question numbers continue independently across documents.
6. Answers follow questions and use new question numbers.
7. Transcripts follow answers and use new group numbers.
8. Ambiguous groups and transcripts create review items.
9. Word images, tables, formulas, and old-number removal remain covered.
10. Switching types does not re-import documents.

- [ ] **Step 5: Push and verify GitHub Pages**

Run:

~~~powershell
git push origin main
git ls-remote origin refs/heads/main
~~~

Wait for the Deploy static site to Pages workflow for the pushed commit to finish successfully, then verify:

~~~powershell
curl.exe -sS -L -o NUL -w "%{http_code}" https://an3331676-beep.github.io/word-exam-classifier/
~~~

Expected: workflow conclusion success and HTTP status 200.

