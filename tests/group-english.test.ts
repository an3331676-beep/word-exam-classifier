import { describe, expect, test } from 'vitest';
import { detectPassageLabel, groupEnglishQuestions } from '../src/exams/group-english';
import type { Block, ClassifiedQuestion, ParsedExam } from '../src/exams/model';

const block = (index: number, text: string): Block => ({
  index,
  kind: 'paragraph',
  text,
  xml: `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`,
  relationshipIds: [],
  hasFormula: false,
  issues: [],
});

const question = (
  id: string,
  type: 'reading' | 'cloze',
  startBlock: number,
  endBlock: number,
): ClassifiedQuestion => ({
  id,
  sourceId: 'exam',
  originalNumber: id.replace(/\D/g, ''),
  sectionTitle: type === 'reading' ? '四、阅读理解' : '五、完形填空',
  sectionType: type,
  startBlock,
  endBlock,
  issues: [],
  type,
  reason: '栏目识别',
});

const examWith = (blocks: Block[]): ParsedExam => ({
  source: { id: 'exam', fileName: '英语卷.docx' },
  blocks,
  resources: new Map(),
  issues: [],
});

describe('groupEnglishQuestions', () => {
  test('groups explicit passages and trims the previous question before the next passage', () => {
    const exam = examWith([
      block(0, '四、阅读理解'),
      block(1, 'Passage A'),
      block(2, 'Article A text.'),
      block(3, '21. Question one'),
      block(4, 'A. One B. Two C. Three D. Four'),
      block(5, '22. Question two'),
      block(6, 'A. One B. Two C. Three D. Four'),
      block(7, 'Passage B'),
      block(8, 'Article B text.'),
      block(9, '23. Question three'),
      block(10, 'A. One B. Two C. Three D. Four'),
    ]);

    const result = groupEnglishQuestions(exam, [
      question('q21', 'reading', 3, 5),
      question('q22', 'reading', 5, 9),
      question('q23', 'reading', 9, 11),
    ]);

    expect(result.groups.map((group) => ({
      originalLabel: group.originalLabel,
      materialStartBlock: group.materialStartBlock,
      materialEndBlock: group.materialEndBlock,
      questionIds: group.questionIds,
    }))).toEqual([
      { originalLabel: 'Passage A', materialStartBlock: 1, materialEndBlock: 3, questionIds: ['q21', 'q22'] },
      { originalLabel: 'Passage B', materialStartBlock: 7, materialEndBlock: 9, questionIds: ['q23'] },
    ]);
    expect(result.questions.find((item) => item.id === 'q22')?.endBlock).toBe(7);
    expect(result.questions.map((item) => item.groupId)).toEqual([
      result.groups[0].id,
      result.groups[0].id,
      result.groups[1].id,
    ]);
  });

  test('creates one inferred article group when passage labels are absent', () => {
    const exam = examWith([
      block(0, '五、完形填空'),
      block(1, 'When I was young, there was a blank in the story.'),
      block(2, '1. A. went B. goes C. go D. going'),
      block(3, '2. A. happy B. happily C. happiness D. happier'),
    ]);

    const result = groupEnglishQuestions(exam, [
      question('q1', 'cloze', 2, 3),
      question('q2', 'cloze', 3, 4),
    ]);

    expect(result.groups).toHaveLength(1);
    expect(result.groups[0]).toMatchObject({
      type: 'cloze',
      materialStartBlock: 1,
      materialEndBlock: 2,
      questionIds: ['q1', 'q2'],
    });
  });

  test('recognizes bare A-D passage labels only in grouping context and separates each passage', () => {
    const exam = examWith([
      block(0, '四、阅读理解'),
      block(1, 'A'), block(2, 'First passage text.'), block(3, '35. First question?'),
      block(4, 'A. First option B. Second option C. Third option D. Fourth option'),
      block(5, 'B'), block(6, 'Second passage text.'), block(7, '36. Second question?'),
      block(8, 'A. First option B. Second option C. Third option D. Fourth option'),
      block(9, 'C'), block(10, 'Third passage text.'), block(11, '37. Third question?'),
      block(12, 'A. First option B. Second option C. Third option D. Fourth option'),
      block(13, 'D'), block(14, 'Fourth passage text.'), block(15, '38. Fourth question?'),
      block(16, 'A. First option B. Second option C. Third option D. Fourth option'),
      block(17, '参考答案'), block(18, 'A'), block(19, 'B'),
    ]);
    const result = groupEnglishQuestions(exam, [
      question('q35', 'reading', 3, 5),
      question('q36', 'reading', 7, 9),
      question('q37', 'reading', 11, 13),
      question('q38', 'reading', 15, 17),
    ]);
    expect(result.groups.map(({ originalLabel, materialStartBlock, materialEndBlock, questionIds }) => ({
      originalLabel, materialStartBlock, materialEndBlock, questionIds,
    }))).toEqual([
      { originalLabel: 'A', materialStartBlock: 1, materialEndBlock: 3, questionIds: ['q35'] },
      { originalLabel: 'B', materialStartBlock: 5, materialEndBlock: 7, questionIds: ['q36'] },
      { originalLabel: 'C', materialStartBlock: 9, materialEndBlock: 11, questionIds: ['q37'] },
      { originalLabel: 'D', materialStartBlock: 13, materialEndBlock: 15, questionIds: ['q38'] },
    ]);
    expect(detectPassageLabel('A')).toBeUndefined();
    expect(detectPassageLabel('A', true)).toBe('A');
    expect(detectPassageLabel('A.')).toBeUndefined();
    expect(detectPassageLabel('Passage A')).toBe('Passage A');
  });

  test('reports a missing reading number without inventing a question', () => {
    const exam = examWith([
      block(0, '四、阅读理解'),
      block(1, 'A'),
      block(2, 'Passage text.'),
      block(3, '67. Last visible question before the gap?'),
      block(4, '69. First visible question after the gap?'),
    ]);
    const result = groupEnglishQuestions(exam, [
      question('q67', 'reading', 3, 4),
      question('q69', 'reading', 4, 5),
    ]);

    expect(result.questions).toHaveLength(2);
    expect(result.reviewItems).toEqual([expect.objectContaining({
      sourceId: 'exam',
      startBlock: 3,
      endBlock: 5,
      reason: '原卷题号疑似缺失68',
    })]);
  });
});
