import { describe, expect, test } from 'vitest';
import { importBatch } from '../src/exams/import-batch';
import { createDocxFixture } from './helpers/docx-fixture';

const upload = (name: string, bytes: Uint8Array) => ({
  name,
  arrayBuffer: async () => new Uint8Array(bytes).buffer,
});

describe('importBatch', () => {
  test('keeps duplicate file names and isolates a broken document', async () => {
    const valid = await createDocxFixture([
      { text: '一、选择题' },
      { text: '1. 题干' },
      { text: 'A. 甲 B. 乙 C. 丙 D. 丁' },
    ]);

    const result = await importBatch([
      upload('同名卷.docx', valid),
      upload('损坏.docx', new Uint8Array([1, 2, 3])),
      upload('同名卷.docx', valid),
    ]);

    expect(result.exams).toHaveLength(2);
    expect(result.exams[0].source.id).not.toBe(result.exams[1].source.id);
    expect(result.questions).toHaveLength(2);
    expect(result.questions.every((question) => question.originalNumber === '1')).toBe(true);
    expect(result.fileErrors).toEqual([{ fileName: '损坏.docx', message: expect.stringContaining('无法读取') }]);
  });

  test('builds English passage groups for every imported document', async () => {
    const reading = await createDocxFixture([
      { text: '四、阅读理解' },
      { text: 'Passage A' },
      { text: 'An article about spring.' },
      { text: '21. What season is it?' },
      { text: 'A. Spring B. Summer C. Autumn D. Winter' },
      { text: '参考答案' },
      { text: 'Passage A' },
      { text: '21. A，解析：文章写的是春天。' },
    ]);

    const result = await importBatch([upload('阅读卷.docx', reading)]);

    expect(result.groups).toHaveLength(1);
    expect(result.groups[0]).toMatchObject({ type: 'reading', originalLabel: 'Passage A' });
    expect(result.questions[0].groupId).toBe(result.groups[0].id);
    expect(result.questions[0].outputNumber).toBe(1);
    expect(result.numberingByType.reading).toEqual([{ questionId: result.questions[0].id, value: 1 }]);
    expect(result.answers[0]).toMatchObject({
      originalNumber: '21',
      groupLabel: 'Passage A',
      questionId: result.questions[0].id,
    });
    expect(result.questions[0].answerId).toBe(result.answers[0].id);
  });

  test('reports a missing reading question number without adding a placeholder question', async () => {
    const reading = await createDocxFixture([
      { text: '四、阅读理解' },
      { text: 'A' },
      { text: 'An article about spring.' },
      { text: '67. What season is it?' },
      { text: 'A. Spring B. Summer C. Autumn D. Winter' },
      { text: '69. Which month comes next?' },
      { text: 'A. May B. June C. July D. August' },
    ]);

    const result = await importBatch([upload('缺题号阅读卷.docx', reading)]);

    expect(result.questions.map((item) => item.originalNumber)).toEqual(['67', '69']);
    expect(result.reviewItems).toContainEqual(expect.objectContaining({
      sourceId: result.exams[0].source.id,
      reason: '原卷题号疑似缺失68',
    }));
  });

  test('continues listening group and question order across uploaded documents', async () => {
    const firstPrompt = '听下面一段对话，回答第1至2题';
    const secondPrompt = '听下面一段独白，回答第6至7题';
    const first = await createDocxFixture([
      { text: '英语听力' },
      { text: firstPrompt },
      { text: '1. First question' },
      { text: '2. Second question' },
      { text: '参考答案' },
      { text: firstPrompt },
      { text: '1. A' },
      { text: '2. B' },
      { text: '听力原文' },
      { text: firstPrompt },
      { text: 'M: First transcript.' },
    ]);
    const second = await createDocxFixture([
      { text: 'Listening Test' },
      { text: secondPrompt },
      { text: '6. Third question' },
      { text: '7. Fourth question' },
      { text: '听力原文' },
      { text: secondPrompt },
      { text: 'W: Second transcript.' },
    ]);

    const result = await importBatch([
      upload('第一卷.docx', first),
      upload('第二卷.docx', second),
    ]);

    expect(result.fileErrors).toEqual([]);
    expect(result.groups.map(({ type, originalLabel }) => [type, originalLabel])).toEqual([
      ['listening', firstPrompt],
      ['listening', secondPrompt],
    ]);
    expect(result.questions.map(({ type, outputNumber }) => [type, outputNumber])).toEqual([
      ['listening', 1],
      ['listening', 2],
      ['listening', 3],
      ['listening', 4],
    ]);
    expect(result.numberingByType.listening?.map((item) => item.value)).toEqual([1, 2, 3, 4]);
    expect(result.groups.map((item) => item.questionIds)).toEqual([
      result.questions.slice(0, 2).map((item) => item.id),
      result.questions.slice(2).map((item) => item.id),
    ]);
    expect(result.answers.map((item) => item.questionId)).toEqual(result.groups[0].questionIds);
    expect(result.transcripts.map((item) => item.groupId)).toEqual([
      result.groups[0].id,
      result.groups[1].id,
    ]);
  });

  test('includes review items for listening transcripts with no unique group', async () => {
    const file = await createDocxFixture([
      { text: '听力原文' },
      { text: 'M: Unassigned transcript.' },
    ]);

    const result = await importBatch([upload('录音稿.docx', file)]);

    expect(result.transcripts).toHaveLength(1);
    expect(result.reviewItems).toContainEqual(expect.objectContaining({
      id: `${result.transcripts[0].id}:review`,
      reason: '听力原文无法唯一关联到题组',
    }));
  });

  test('keeps transcript slices separate across an intervening answer section', async () => {
    const prompt = '听下面一段对话，回答第6题';
    const file = await createDocxFixture([
      { text: '英语听力' },
      { text: prompt },
      { text: '6. What did she say?' },
      { text: '听力原文' },
      { text: prompt },
      { text: 'M: First transcript.' },
      { text: '参考答案' },
      { text: '6. A' },
      { text: '录音稿' },
      { text: 'W: Second transcript.' },
    ]);

    const result = await importBatch([upload('听力卷.docx', file)]);
    const [first, second] = result.transcripts;
    const transcriptText = ({ startBlock, endBlock }: typeof first) =>
      result.exams[0].blocks.slice(startBlock, endBlock).map((block) => block.text);

    expect(result.transcripts).toHaveLength(2);
    expect(transcriptText(first)).toEqual([prompt, 'M: First transcript.']);
    expect(first.groupId).toBe(result.groups[0].id);
    expect(transcriptText(second)).toEqual(['W: Second transcript.']);
    expect(second.originalLabel).toBeUndefined();
    expect(second.id).not.toBe(first.id);
    expect(result.answers.map((answer) => answer.text)).toEqual(['6. A']);
  });
});
