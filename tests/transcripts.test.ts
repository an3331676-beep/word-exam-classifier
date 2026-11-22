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

test('retains the entire unmarked transcript with a review issue', () => {
  expect(parseListeningTranscripts('paper', [block(10, 'M: Good morning.'), block(11, 'W: Hello.')])).toEqual([
    { id: 'paper:transcript:1', sourceId: 'paper', startBlock: 10, endBlock: 12, issues: ['听力原文缺少题组标记'] },
  ]);
});

test('finds exact labels before considering ranges, regardless of input order', () => {
  const [first, second] = parseListeningTranscripts('paper', exam.blocks);
  const overlappingRange = { ...first, originalLabel: '听下面一段材料，回答第6至7题' };
  const exactMatch = { ...second, originalLabel: groups[0].originalLabel };
  const result = associateListeningTranscripts([overlappingRange, exactMatch], groups, questions, [exam]);
  expect(result.transcripts.map((item) => item.groupId)).toEqual([undefined, 'g1']);
});

test('uses the original question number when transcript and group labels differ', () => {
  const [first] = parseListeningTranscripts('paper', exam.blocks);
  const result = associateListeningTranscripts(
    [first],
    groups.map((group) => ({ ...group, originalLabel: undefined })),
    questions.map((question) => ({ ...question, outputNumber: Number(question.originalNumber) + 10 })),
    [exam],
  );
  expect(result.transcripts[0].groupId).toBe('g1');
});

test('uses source document order for clean fallback with equal counts', () => {
  const [first, second] = parseListeningTranscripts('paper', [
    block(10, 'Conversation 1'),
    block(11, 'Conversation 2'),
  ]);
  const otherGroup = { ...groups[0], id: 'other-group', sourceId: 'other', originalLabel: first.originalLabel };
  const result = associateListeningTranscripts([second, first], [groups[1], otherGroup, groups[0]], questions, []);
  expect(result.transcripts.map((item) => item.groupId)).toEqual(['g2', 'g1']);
});

test('blocks fallback when a transcript in the source has an issue', () => {
  const [first, second] = parseListeningTranscripts('paper', [
    block(10, 'Conversation 1'),
    block(11, 'Conversation 2'),
  ]);
  second.issues.push('听力原文缺少题组标记');
  const result = associateListeningTranscripts([first, second], groups, questions, []);
  expect(result.transcripts.map((item) => item.groupId)).toEqual([undefined, undefined]);
  expect(result.reviewItems).toHaveLength(2);
});

test('reviews both transcripts when they claim the same exact group', () => {
  const [first, second] = parseListeningTranscripts('paper', exam.blocks);
  const result = associateListeningTranscripts(
    [first, { ...second, originalLabel: first.originalLabel }],
    groups,
    questions,
    [exam],
  );
  expect(result.transcripts.map((item) => item.groupId)).toEqual([undefined, undefined]);
  expect(result.reviewItems).toHaveLength(2);
});

test('preserves unmarked text that precedes the first recognized marker', () => {
  const parsed = parseListeningTranscripts('paper', [
    block(9, 'W: An opening exchange.'),
    ...exam.blocks,
  ]);
  expect(parsed.map(({ startBlock, endBlock }) => [startBlock, endBlock])).toEqual([
    [9, 10], [10, 12], [12, 14],
  ]);
  expect(parsed[0].issues).toContain('听力原文缺少题组标记');
  const result = associateListeningTranscripts(parsed, groups, questions, [exam]);
  expect(result.transcripts.map((item) => item.groupId)).toEqual([undefined, 'g1', 'g2']);
  expect(result.reviewItems).toMatchObject([{ startBlock: 9, endBlock: 10, reason: '听力原文无法唯一关联到题组' }]);
});

test('blocks positional fallback for every listening group in a source with group issues', () => {
  const [first, second] = parseListeningTranscripts('paper', [
    block(10, 'Conversation 1'),
    block(11, 'Conversation 2'),
  ]);
  const result = associateListeningTranscripts(
    [first, second],
    [groups[0], { ...groups[1], issues: ['未识别到独立的听力材料标记'] }],
    questions,
    [],
  );
  expect(result.transcripts.map((item) => item.groupId)).toEqual([undefined, undefined]);
  expect(result.reviewItems).toHaveLength(2);
});
