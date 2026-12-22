import { describe, expect, test } from 'vitest';
import { groupEnglishQuestions } from '../src/exams/group-english';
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

  test('keeps explicit listening directions as material without a missing-marker review', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, 'A) 请听下面5段对话，每段对话读两遍。'),
      block(2, '此处可播放相关音频'),
      block(3, '1. First question'),
      block(4, '2. Second question'),
    ]);
    const result = groupListeningQuestions(exam, [question('q1', '1', 3, 4), question('q2', '2', 4, 5)]);
    expect(result.groups[0]).toMatchObject({ materialStartBlock: 1, materialEndBlock: 3, questionIds: ['q1', 'q2'] });
    expect(result.groups[0].issues).toEqual([]);
    expect(result.reviewItems).toEqual([]);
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

  test.each(['Conversation Two', 'Talk 2:', 'Part 1'])('reads the English label %s', (text) => {
    expect(detectListeningGroupMarker(text, 2)).toEqual({ index: 2, label: text });
  });

  test('keeps a long short-answer direction as the marker for listening questions 16-20', () => {
    const label = 'B）请听下面一段独白，根据独白内容完成五个句子，每空不超过3个单词。将答案填写到答题卡的相应位置。听独白前你将有50秒钟的时间阅读句子内容，独白读两遍。听完后，各小题给出5秒钟的作答时间，请根据所听内容完成答题卡上的答案。听力材料播放完毕后请立即停止作答。';
    expect(label.length).toBeGreaterThan(120);
    expect(detectListeningGroupMarker(label, 4)).toEqual({ index: 4, label });
  });

  test('carries a multi-question listening section direction into the next material group', () => {
    const direction = 'B）请听下面4段材料。每段材料后有几个小题，从题中所给的A、B、C三个选项中选出最佳选项。';
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '请听第1段材料，回答第1题。'),
      block(2, '1. First question'),
      block(3, direction),
      block(4, '请听第2段材料，回答第2题。'),
      block(5, '2. Second question'),
    ]);
    const result = groupListeningQuestions(exam, [question('q1', '1', 2, 3), question('q2', '2', 5, 6)]);
    expect(result.groups.map((group) => group.questionIds)).toEqual([['q1'], ['q2']]);
    expect(result.groups[1]).toMatchObject({ materialStartBlock: 3, materialEndBlock: 5 });
    expect(result.reviewItems).toEqual([]);
  });

  test('uses consecutive labels as the boundaries of single-question groups', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, 'Conversation Two'),
      block(2, '1. First question'),
      block(3, 'Talk 3'),
      block(4, '2. Second question'),
    ]);
    const input = [question('q1', '1', 2, 4), question('q2', '2', 4, 5)];
    const result = groupListeningQuestions(exam, input);
    expect(result.groups.map(({ questionIds }) => questionIds)).toEqual([['q1'], ['q2']]);
    expect(result.questions[0]).toMatchObject({ endBlock: 3, groupId: result.groups[0].id });
    expect(input[0]).toMatchObject({ endBlock: 4 });
    expect(input[0].groupId).toBeUndefined();
    expect(groupEnglishQuestions(exam, input).groups).toEqual([]);
  });

  test('preserves unclaimed questions and keeps their blocks separate from material', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '1. First question'),
      block(2, '听下面一段对话，回答第2题'),
      block(3, '2. Second question'),
    ]);
    const result = groupListeningQuestions(exam, [question('q1', '1', 1, 3), question('q2', '2', 3, 4)]);
    expect(result.groups.map(({ questionIds }) => questionIds)).toEqual([['q1'], ['q2']]);
    expect(result.questions[0].endBlock).toBe(2);
    expect(result.reviewItems[0]).toMatchObject({ startBlock: 1, endBlock: 2 });
  });

  test('preserves valid question bounds when an earlier range repeats a later question number', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '听下面一段对话，回答第1至2题'),
      block(2, '1. First question'),
      block(3, '听下面一段独白，回答第2题'),
      block(4, '2. Second question'),
    ]);
    const result = groupListeningQuestions(exam, [question('q1', '1', 2, 4), question('q2', '2', 4, 5)]);
    expect(result.groups.map(({ questionIds }) => questionIds)).toEqual([['q1'], ['q2']]);
    expect(result.questions[1].endBlock).toBe(5);
    expect(result.reviewItems.map(({ reason }) => reason)).toContain('听力题组题号范围冲突');
  });

  test('uses a parenthesized range to keep a following question outside the group', () => {
    const label = '听下面一段对话（第6至7题）';
    const exam = examWith([
      block(0, '英语听力'),
      block(1, label),
      block(2, '6. First question'),
      block(3, '7. Second question'),
      block(4, '8. Third question'),
    ]);
    const result = groupListeningQuestions(exam, [
      question('q6', '6', 2, 3),
      question('q7', '7', 3, 4),
      question('q8', '8', 4, 5),
    ]);
    expect(detectListeningGroupMarker(label)).toMatchObject({ start: 6, end: 7 });
    expect(result.groups[0]).toMatchObject({ originalLabel: label, questionIds: ['q6', 'q7'] });
    expect(result.groups[1].questionIds).toEqual(['q8']);
  });

  test('preserves the full material span for review when a range has no matching questions', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '听下面一段对话，回答第6至7题'),
      block(2, 'Additional material'),
      block(3, '8. Unmatched question'),
    ]);
    const result = groupListeningQuestions(exam, [question('q8', '8', 3, 4)]);
    expect(result.groups.map(({ questionIds }) => questionIds)).toEqual([['q8']]);
    expect(result.groups[0].materialStartBlock).toBe(3);
    expect(result.reviewItems).toContainEqual(expect.objectContaining({
      startBlock: 1,
      endBlock: 3,
      reason: '听力材料标记的题号范围未匹配到小题',
    }));
  });

  test('preserves unmatched material up to the next prompt when no questions intervene', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '听下面一段对话，回答第1至2题'),
      block(2, 'Additional material'),
      block(3, '听下面一段独白，回答第3题'),
      block(4, '3. Third question'),
    ]);
    const result = groupListeningQuestions(exam, [question('q3', '3', 4, 5)]);
    expect(result.groups.map(({ questionIds }) => questionIds)).toEqual([['q3']]);
    expect(result.groups[0].materialStartBlock).toBe(3);
    expect(result.reviewItems).toEqual([expect.objectContaining({
      startBlock: 1,
      endBlock: 3,
      reason: '听力材料标记的题号范围未匹配到小题',
    })]);
  });

  test('creates individual groups for prompts in numbered question paragraphs', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '1. 听下面一段对话，回答第1题。Where is Jack?'),
      block(2, '2. 听下面一段对话，回答第2题。What is Mary doing?'),
    ]);
    const result = groupListeningQuestions(exam, [question('q1', '1', 1, 2), question('q2', '2', 2, 3)]);
    expect(result.groups).toMatchObject([
      { originalLabel: '听下面一段对话，回答第1题', materialStartBlock: 1, materialEndBlock: 1, questionIds: ['q1'] },
      { originalLabel: '听下面一段对话，回答第2题', materialStartBlock: 2, materialEndBlock: 2, questionIds: ['q2'] },
    ]);
    expect(result.reviewItems).toEqual([]);
  });

  test('reviews the inline prompt block when its declared range excludes its own question', () => {
    const exam = examWith([
      block(0, '英语听力'),
      block(1, '1. 听下面一段对话，回答第2题。Where is Jack?'),
      block(2, '听下面一段对话，回答第3题'),
      block(3, '3. What is Mary doing?'),
    ]);
    const result = groupListeningQuestions(exam, [question('q1', '1', 1, 3), question('q3', '3', 3, 4)]);
    expect(result.reviewItems).toContainEqual(expect.objectContaining({
      startBlock: 1,
      endBlock: 2,
      reason: '听力材料标记的题号范围未匹配到小题',
    }));
  });

  test('stops an unnumbered prompt at the end of its listening section', () => {
    const exam = examWith([
      block(0, 'Listening'),
      block(1, 'Talk 1'),
      block(2, '1. First question'),
      block(3, 'Reading Comprehension'),
      block(4, '2. Reading question'),
      block(5, 'Listening'),
      block(6, '3. Third question'),
    ]);
    const result = groupListeningQuestions(exam, [
      { ...question('q1', '1', 2, 3), sectionTitle: 'Listening' },
      { ...question('q2', '2', 4, 5), type: 'reading', sectionType: 'reading', sectionTitle: 'Reading Comprehension' },
      { ...question('q3', '3', 6, 7), sectionTitle: 'Listening' },
    ]);
    expect(result.groups.map(({ questionIds }) => questionIds)).toEqual([['q1'], ['q3']]);
    expect(result.groups[0].originalLabel).toBe('Talk 1');
    expect(result.groups[1].issues).toContain('未识别到独立的听力材料标记');
    expect(result.questions[1].groupId).toBeUndefined();
  });
});

test('reviews orphan prompts through the end of their material without crossing a section boundary', () => {
  const exam = examWith([
    block(0, '英语听力'),
    block(1, 'Talk 1'),
    block(2, '1. First question'),
    block(3, 'Talk 2'),
    block(4, 'Extra material for talk two'),
    block(5, 'Talk 3'),
    block(6, 'Extra material for talk three'),
    block(7, 'Reading Comprehension'),
    block(8, '2. Reading question'),
  ]);
  const result = groupListeningQuestions(exam, [
    question('q1', '1', 2, 7),
    { ...question('q2', '2', 8, 9), type: 'reading', sectionType: 'reading', sectionTitle: 'Reading Comprehension' },
  ]);
  expect(result.groups.map(({ questionIds }) => questionIds)).toEqual([['q1']]);
  expect(result.questions[0].endBlock).toBe(3);
  expect(result.reviewItems).toMatchObject([
    { startBlock: 3, endBlock: 5, reason: '听力材料标记后未找到可关联的小题' },
    { startBlock: 5, endBlock: 7, reason: '听力材料标记后未找到可关联的小题' },
  ]);
});
