import { describe, expect, test } from 'vitest';
import { associateAnswers, parseAnswerBlocks } from '../src/exams/answers';
import type { Block, ClassifiedQuestion, QuestionGroup } from '../src/exams/model';

const answerBlock = (index: number, text: string): Block => ({
  index,
  kind: 'paragraph',
  text,
  xml: '',
  relationshipIds: [],
  hasFormula: false,
  issues: [],
});

const questions: ClassifiedQuestion[] = [21, 22, 23].map((originalNumber, index) => ({
  id: `q${originalNumber}`,
  sourceId: 'paper',
  originalNumber: String(originalNumber),
  startBlock: index,
  endBlock: index + 1,
  issues: [],
  type: 'reading',
  reason: '栏目识别',
  groupId: index < 2 ? 'g1' : 'g2',
  outputNumber: index + 1,
}));

const groups: QuestionGroup[] = [
  {
    id: 'g1', sourceId: 'paper', type: 'reading', originalLabel: 'Passage A',
    materialStartBlock: 0, materialEndBlock: 1, questionIds: ['q21', 'q22'], issues: [],
  },
  {
    id: 'g2', sourceId: 'paper', type: 'reading', originalLabel: 'Passage B',
    materialStartBlock: 3, materialEndBlock: 4, questionIds: ['q23'], issues: [],
  },
];

describe('answers', () => {
  test('maps original answer numbers while preserving passage order', () => {
    const answers = parseAnswerBlocks('paper', [
      answerBlock(10, 'Passage A'),
      answerBlock(11, '21. A 解析：定位第一段。'),
      answerBlock(12, '22. B'),
      answerBlock(13, 'Passage B'),
      answerBlock(14, '23. C 解析：定位第二篇。'),
    ]);
    const mapped = associateAnswers(answers, questions, groups);

    expect(mapped.answers.map((answer) => [answer.questionId, answer.originalNumber, answer.groupLabel])).toEqual([
      ['q21', '21', 'Passage A'],
      ['q22', '22', 'Passage A'],
      ['q23', '23', 'Passage B'],
    ]);
    expect(mapped.questions.map((question) => question.answerId)).toEqual(
      mapped.answers.map((answer) => answer.id),
    );
    expect(mapped.reviewItems).toEqual([]);
  });

  test('marks duplicate answer numbers for review', () => {
    const parsed = parseAnswerBlocks('paper', [
      answerBlock(10, '21. A'),
      answerBlock(11, '21. B'),
    ]);
    expect(parsed.filter((answer) => answer.issues.includes('答案编号重复'))).toHaveLength(2);
  });

  test('uses the next unmatched question for an unnumbered answer', () => {
    const answers = parseAnswerBlocks('paper', [
      answerBlock(10, '21. A'),
      answerBlock(11, 'B，解析：第二题'),
    ]);
    const mapped = associateAnswers(answers, questions.slice(0, 2), groups.slice(0, 1));
    expect(mapped.answers.map((answer) => answer.questionId)).toEqual(['q21', 'q22']);
  });

  test('uses a listening prompt as an answer group label', () => {
    const prompt = '听下面一段对话，回答第6至7题';
    const answers = parseAnswerBlocks('paper', [
      answerBlock(20, prompt),
      answerBlock(21, '6. A'),
    ]);

    expect(answers).toEqual([
      expect.objectContaining({ originalNumber: '6', groupLabel: prompt }),
    ]);
  });

  test('falls back to a unique listening question number when group labels differ', () => {
    const answers = parseAnswerBlocks('paper', [
      answerBlock(10, 'Conversation 1'),
      answerBlock(11, '6. A'),
    ]);
    const listeningQuestion: ClassifiedQuestion = {
      ...questions[0], id: 'q6', originalNumber: '6', groupId: 'listening', type: 'listening',
    };
    const listeningGroup: QuestionGroup = {
      ...groups[0], id: 'listening', type: 'listening',
      originalLabel: '听下面一段对话，回答第6题', questionIds: ['q6'],
    };
    const otherSource: ClassifiedQuestion = { ...listeningQuestion, id: 'other-q6', sourceId: 'other' };

    const mapped = associateAnswers(answers, [listeningQuestion, otherSource], [listeningGroup]);
    expect(mapped.answers[0].questionId).toBe('q6');
    expect(mapped.questions[0].answerId).toBe(mapped.answers[0].id);
    expect(mapped.reviewItems).toEqual([]);

    const duplicate = { ...listeningQuestion, id: 'duplicate-q6', groupId: undefined };
    const ambiguous = associateAnswers(answers, [listeningQuestion, duplicate], [listeningGroup]);
    expect(ambiguous.answers[0].questionId).toBeUndefined();
    expect(ambiguous.reviewItems).toHaveLength(1);
  });

  test.each([
    { scenario: 'an earlier fallback competes with a later exact group label', fallbackFirst: true, groupCount: 1 },
    { scenario: 'another group has the same original number', fallbackFirst: false, groupCount: 2 },
  ])('reviews a mismatched listening label when $scenario', ({ fallbackFirst, groupCount }) => {
    const listeningGroups: QuestionGroup[] = groups.slice(0, groupCount).map((group, index) => ({
      ...group,
      type: 'listening',
      originalLabel: `Talk ${index + 1}`,
      questionIds: [`q6-${index + 1}`],
    }));
    const listeningQuestions: ClassifiedQuestion[] = listeningGroups.map((group, index) => ({
      ...questions[index],
      id: group.questionIds[0],
      originalNumber: '6',
      groupId: group.id,
      type: 'listening',
    }));
    const exact = ['Talk 1', '6. B'];
    const fallback = ['Conversation 1', '6. A'];
    const lines = fallbackFirst ? [...fallback, ...exact] : [...exact, ...fallback];
    const answers = parseAnswerBlocks('paper', lines.map((line, index) => answerBlock(10 + index, line)));

    const mapped = associateAnswers(answers, listeningQuestions, listeningGroups);
    const exactAnswer = mapped.answers.find((answer) => answer.text === '6. B');
    const fallbackAnswer = mapped.answers.find((answer) => answer.text === '6. A');

    expect(exactAnswer).toMatchObject({ questionId: 'q6-1' });
    expect(fallbackAnswer?.questionId).toBeUndefined();
    expect(mapped.reviewItems).toEqual([expect.objectContaining({ id: `${fallbackAnswer?.id}:review` })]);
  });

  test('reviews a mismatched listening label when another question type uses the same number', () => {
    const answers = parseAnswerBlocks('paper', [
      answerBlock(10, 'Talk 1'),
      answerBlock(11, '21. A'),
    ]);
    const listeningQuestion: ClassifiedQuestion = {
      ...questions[0],
      id: 'listening-21',
      type: 'listening',
      groupId: undefined,
    };

    const mapped = associateAnswers(answers, [questions[0], listeningQuestion], groups);

    expect(mapped.answers[0].questionId).toBeUndefined();
    expect(mapped.reviewItems).toEqual([expect.objectContaining({ id: `${mapped.answers[0].id}:review` })]);
  });

  test('resolves a numbered exact-label answer before an earlier label-only answer', () => {
    const listeningGroup: QuestionGroup = {
      ...groups[0], type: 'listening', originalLabel: 'Talk 1', questionIds: ['q21', 'q22'],
    };
    const listeningQuestions: ClassifiedQuestion[] = questions.slice(0, 2).map((question) => ({
      ...question,
      type: 'listening',
    }));
    const answers = parseAnswerBlocks('paper', [
      answerBlock(10, 'Talk 1'),
      answerBlock(11, 'B'),
      answerBlock(12, '21. A'),
    ]);

    const mapped = associateAnswers(answers, listeningQuestions, [listeningGroup]);

    expect(mapped.answers.map((answer) => answer.questionId)).toEqual(['q22', 'q21']);
    expect(mapped.reviewItems).toEqual([]);
  });
});
