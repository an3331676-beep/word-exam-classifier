import { describe, expect, test } from 'vitest';
import type { Block, ParsedExam } from '../src/exams/model';
import { segmentExam } from '../src/exams/segment';

const block = (index: number, text: string, number?: number): Block => ({
  index,
  kind: 'paragraph',
  text,
  xml: `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`,
  relationshipIds: [],
  hasFormula: false,
  issues: [],
  ...(number ? { number: { value: number, level: 0, numId: '1', label: `${number}.` } } : {}),
});

const examWith = (blocks: Block[]): ParsedExam => ({
  source: { id: 'exam', fileName: '边界卷.docx' },
  blocks,
  resources: new Map(),
  issues: [],
});

describe('segmentExam', () => {
  test('keeps options, page continuations and subquestions with their main question', () => {
    const exam = examWith([
      block(0, '一、选择题'),
      block(1, '第一题题干', 1),
      block(2, 'A. 甲'),
      block(3, 'B. 乙 C. 丙 D. 丁'),
      block(4, '第二题题干', 2),
      block(5, '（1）第一小问'),
      block(6, '换页后的第二小问'),
      block(7, '二、解答题'),
      block(8, '求证结论', 3),
      block(9, '解：先连接辅助线'),
      block(10, '参考答案'),
      block(11, '1. A'),
    ]);

    const result = segmentExam(exam);

    expect(result.questions.map(({ originalNumber, startBlock, endBlock, sectionType }) => ({
      originalNumber,
      startBlock,
      endBlock,
      sectionType,
    }))).toEqual([
      { originalNumber: '1', startBlock: 1, endBlock: 4, sectionType: 'choice' },
      { originalNumber: '2', startBlock: 4, endBlock: 7, sectionType: 'choice' },
      { originalNumber: '3', startBlock: 8, endBlock: 10, sectionType: 'solution' },
    ]);
    expect(result.questions[1].endBlock).toBe(7);
  });

  test('marks same-paragraph multiple questions and unsupported sections for review', () => {
    const exam = examWith([
      block(0, '四、判断题'),
      block(1, '1. 地球是球体。 2. 月亮会发光。'),
    ]);

    const result = segmentExam(exam);

    expect(result.questions[0].sectionType).toBe('unsupported');
    expect(result.reviewItems.map((item) => item.reason).join(' ')).toContain('同一段落疑似包含多道题');
  });

  test('does not treat a sentence mentioning a question type as a section heading', () => {
    const exam = examWith([
      block(0, '一、解答题'),
      block(1, '请完成下面的问题', 1),
      block(2, '这道题包含选择题常见的四个选项，但需要说明理由。'),
      block(3, '第二题', 2),
    ]);

    const result = segmentExam(exam);

    expect(result.questions[0]).toMatchObject({ startBlock: 1, endBlock: 3, sectionType: 'solution' });
    expect(result.questions).toHaveLength(2);
  });

  test.each([
    ['四、阅读理解（共两篇）', 'reading'],
    ['Reading Comprehension', 'reading'],
    ['五、完形填空', 'cloze'],
    ['Cloze Test (15 points)', 'cloze'],
  ] as const)('recognizes English section %s', (title, sectionType) => {
    const result = segmentExam(examWith([
      block(0, title),
      block(1, '1. Which statement is correct?'),
    ]));
    expect(result.questions[0].sectionType).toBe(sectionType);
  });

  test.each([
    '用方框中所给词适当形式填空。每个词限用一次。',
    '从方框中所给的词中选最恰当的一个，并用其适当形式填空。',
    '从方框内选择适当的词并用其正确形式填空。',
    'Use the word bank to complete the passage.',
    '用方框中所给词的适当形式填空。',
  ])('keeps word bank prompt, table and passage in one fill material group: %s', (instruction) => {
    const result = segmentExam(examWith([
      block(0, '四、完形填空'),
      block(1, '23. This is the last cloze question.'),
      block(2, '五、选词填空'),
      block(3, instruction),
      { ...block(4, 'apple, bright, carefully'), kind: 'table', text: 'apple, bright, carefully' },
      block(5, 'The children (24) ______ in the garden.'),
      block(6, '(25) It was a sunny morning.'),
      block(7, '六、阅读理解'),
      block(8, '54. What happened next?'),
    ]));

    expect(result.questions).toHaveLength(3);
    expect(result.questions[0]).toMatchObject({ sectionType: 'cloze', startBlock: 1, endBlock: 2 });
    expect(result.questions[1]).toMatchObject({
      sectionType: 'fill', isPassageExercise: true, originalNumber: '', startBlock: 3, endBlock: 7,
    });
    expect(result.questions[2]).toMatchObject({ sectionType: 'reading', startBlock: 8, endBlock: 9 });
    expect(result.reviewItems).toEqual([]);
  });

  test('normalizes full width digits, letters and punctuation before segmenting', () => {
    const result = segmentExam(examWith([
      block(0, '一、选择题'),
      block(1, '１．选择正确的答案？'),
      block(2, 'Ａ．甲 Ｂ．乙 Ｃ．丙 Ｄ．丁'),
      block(3, '二、选词填空'),
      block(4, '从方框内选择适当的词并用其正确形式填空。'),
      block(5, '（２４）______'),
    ]));
    expect(result.questions.map((question) => question.sectionType)).toEqual(['choice', 'fill']);
    expect(result.questions[1].isPassageExercise).toBe(true);
  });

  test('does not flag cover notes, reading material or clear listening instructions as missing questions', () => {
    const result = segmentExam(examWith([
      block(0, '初中英语阶段性测试'),
      block(1, '姓名：________ 班级：________'),
      block(2, '考试说明：请将答案写在答题卡上。'),
      block(3, '一、阅读理解'),
      block(4, 'A'),
      block(5, 'This paragraph is the passage body before the first question.'),
      block(6, '35. What is the passage about?'),
      block(7, '二、听力测试'),
      block(8, 'A) 请听下面一段对话，回答第1至2题。'),
      block(9, '每段材料读两遍。'),
      block(10, '有一道无法判断归属的内容'),
      block(11, '1. What does Amy like?'),
    ]));
    expect(result.reviewItems).toEqual([
      expect.objectContaining({ startBlock: 8, endBlock: 11, reason: '内容没有可靠的主问题题号' }),
    ]);
  });

  test('ignores listening audition sample and keeps all twenty formal questions in listening', () => {
    const blocks = [
      block(0, '一、英语听力'),
      block(1, '现在是试听时间。'),
      block(2, '1. What does the boy want?'),
      block(3, '示例答案：B'),
      block(4, 'A) 请听下面5段对话。'),
      block(5, '选项并在答题卡上将该项涂黑。听完后，各小题给出5秒钟作答时间。'),
      block(6, '每段材料读两遍。'),
      ...Array.from({ length: 20 }, (_, index) => block(index + 7, `${index + 1}. Listening question ${index + 1}?`)),
    ];
    const result = segmentExam(examWith(blocks));
    expect(result.questions).toHaveLength(20);
    expect(result.questions.every((question) => question.sectionType === 'listening')).toBe(true);
    expect(result.questions[0].startBlock).toBe(7);
    expect(result.reviewItems).toEqual([]);
  });

  test('resumes formal listening after an audition answer without a formal-start phrase', () => {
    const result = segmentExam(examWith([
      block(0, '一、英语听力'),
      block(1, '现在是试听时间。'),
      block(2, '试听题 1. What is the weather like?'),
      block(3, '正确答案为 B。'),
      block(4, '1. Where will the speakers go?'),
      block(5, 'A. To a park.  B. To a shop.  C. To a school.'),
    ]));
    expect(result.questions.map((question) => question.startBlock)).toEqual([4]);
    expect(result.reviewItems).toEqual([]);
  });

  test('exits audition mode at the next non-listening section', () => {
    const result = segmentExam(examWith([
      block(0, '一、英语听力'),
      block(1, '现在是试听时间。'),
      block(2, '1. What is the weather like?'),
      block(3, '二、单项选择'),
      block(4, '21. Which one is correct?'),
      block(5, 'A. One  B. Two  C. Three  D. Four'),
    ]));
    expect(result.questions).toHaveLength(1);
    expect(result.questions[0]).toMatchObject({ startBlock: 4, sectionType: 'choice' });
    expect(result.reviewItems).toEqual([]);
  });

  test('keeps an orphaned choice instruction in review', () => {
    const result = segmentExam(examWith([
      block(0, '一、单项选择'),
      block(1, '请从每小题所给的四个选项中选出最佳答案。'),
    ]));
    expect(result.reviewItems).toContainEqual(expect.objectContaining({
      startBlock: 1,
      endBlock: 2,
      reason: '已识别选择题栏目说明，但未找到后续题目',
    }));
  });

  test('moves adjacent dialogue direction and scenario before A/B lines into the dialogue group', () => {
    const result = segmentExam(examWith([
      block(0, '阅读七选五'),
      block(1, '从下面七个选项中选出五个填入空白处。'),
      ...Array.from({ length: 5 }, (_, index) => block(index + 2, `(${index + 53}) ______`)),
      ...['A. Reading choice one', 'B. Reading choice two', 'C. Reading choice three', 'D. Reading choice four', 'E. Reading choice five', 'F. Reading choice six', 'G. Reading choice seven']
        .map((text, index) => block(index + 7, text)),
      block(14, '请阅读下面对话。'),
      block(15, '(Amy and Ben are talking on the street. A= Amy, B= Ben)'),
      block(16, 'A: Hi, Ben.'),
      block(17, 'B: Hi, Amy.'),
      block(18, '(58) ______'),
      block(19, 'B: At five o’clock.'),
      block(20, '(59) ______'),
      block(21, 'A: That sounds good.'),
      block(22, '(60) ______'),
      block(23, 'B: See you then.'),
      block(24, '(61) ______ (62) ______'),
      ...['A. Dialogue choice one', 'B. Dialogue choice two', 'C. Dialogue choice three', 'D. Dialogue choice four', 'E. Dialogue choice five', 'F. Dialogue choice six', 'G. Dialogue choice seven']
        .map((text, index) => block(index + 25, text)),
      block(32, '六、写作'),
      block(33, 'Please write a short message.'),
    ]));
    const dialogue = result.questions.find((question) => question.subType === 'dialogue_7_of_5');
    expect(dialogue).toMatchObject({ startBlock: 14, endBlock: 32 });
    expect(result.questions.find((question) => question.subType === 'reading_7_of_5')).toMatchObject({ endBlock: 14 });
    expect(result.reviewItems).toEqual([]);
  });

  test('keeps genuine unknown content inside a supported section in review', () => {
    const result = segmentExam(examWith([
      block(0, '一、选择题'),
      block(1, '题目结构混乱，题号无法判断。'),
      block(2, '1. 有题号的问题'),
    ]));
    expect(result.reviewItems).toContainEqual(expect.objectContaining({
      startBlock: 1, endBlock: 2, reason: '内容没有可靠的主问题题号',
    }));
  });

  test('retains the independent answer section after finishing questions', () => {
    const result = segmentExam(examWith([
      block(0, '一、选择题'),
      block(1, '1. 题干'),
      block(2, '参考答案'),
      block(3, '1. A，解析：根据原文可知。'),
    ]));
    expect(result.questions[0]).toMatchObject({ startBlock: 1, endBlock: 2 });
    expect(result.answerBlocks.map((item) => item.index)).toEqual([3]);
  });

  test('does not treat a question sentence as an English section title', () => {
    const result = segmentExam(examWith([
      block(0, '一、解答题'),
      block(1, '1. 请说明阅读理解题的解题步骤'),
      block(2, '继续说明'),
    ]));
    expect(result.questions[0].endBlock).toBe(3);
  });

  test.each([
    '听力',
    '三、英语听力（共 15 小题）',
    '听力部分',
    '听力理解',
    'Listening',
    'Listening Test (30 points)',
    'Listening Comprehension',
    'Listening Comprehension 30 points',
    'Listening, 30 points',
    '听力部分，共两节，满分30分',
    'Listening Comprehension, thirty points',
    '英语听力 共 15 小题',
  ])('recognizes %s as a listening section', (title) => {
    const result = segmentExam(examWith([
      block(0, title),
      block(1, '6. What does the man mean?'),
    ]));

    expect(result.questions[0]).toMatchObject({ sectionTitle: title, sectionType: 'listening' });
  });

  test.each([
    '三、听力原文',
    '录音稿',
    '听力文本',
    'Listening Script',
    'Listening Scripts',
    'Tape Script',
    'Tapescript',
  ])('collects transcript content after %s', (title) => {
    const text = '1. M: Good morning.';
    const result = segmentExam(examWith([
      block(0, '英语听力'),
      block(1, '1. What does the man say?'),
      block(2, title),
      block(3, text),
    ]));

    expect(result.questions).toHaveLength(1);
    expect(result.questions[0].endBlock).toBe(2);
    expect(result.transcriptBlocks.map((item) => item.text)).toEqual([text]);
  });

  test.each([
    ['参考答案', '1. A', '听力原文', 'M: Good morning.'],
    ['听力原文', 'M: Good morning.', '参考答案', '1. A'],
  ])('keeps answer and transcript content separate when %s comes first', (first, firstText, second, secondText) => {
    const result = segmentExam(examWith([
      block(0, '英语听力'),
      block(1, '1. What is the answer?'),
      block(2, first),
      block(3, firstText),
      block(4, second),
      block(5, secondText),
    ]));

    expect(result.questions).toHaveLength(1);
    expect(result.questions[0].endBlock).toBe(2);
    expect(result.answerBlocks.map((item) => item.text)).toEqual(['1. A']);
    expect(result.transcriptBlocks.map((item) => item.text)).toEqual(['M: Good morning.']);
  });

  test('treats 听力材料 as a transcript heading only after the last numbered question', () => {
    const result = segmentExam(examWith([
      block(0, '英语听力'),
      block(1, '1. First question'),
      block(2, '听力材料'),
      block(3, 'Second question', 2),
      block(4, '听力材料'),
      block(5, 'M: Transcript text.'),
    ]));

    expect(result.questions).toHaveLength(2);
    expect(result.questions[1]).toMatchObject({ startBlock: 3, endBlock: 4 });
    expect(result.transcriptBlocks.map((item) => item.index)).toEqual([5]);
  });

  test('keeps a sentence containing a transcript title with its question', () => {
    const result = segmentExam(examWith([
      block(0, '英语听力'),
      block(1, '1. What did the speakers discuss?'),
      block(2, 'Listening Script is the name of the worksheet.'),
    ]));

    expect(result.questions[0]).toMatchObject({ endBlock: 3, sectionType: 'listening' });
    expect(result.transcriptBlocks).toEqual([]);
  });


  test.each([
    ['听力材料', 'M: Good morning.', '参考答案', '1. A'],
    ['参考答案', '1. A', '听力材料', '1. M: Good morning.'],
  ])('separates numbered supplemental content when %s comes first', (first, firstText, second, secondText) => {
    const result = segmentExam(examWith([
      block(0, '英语听力'),
      block(1, '1. What is the answer?'),
      block(2, first),
      block(3, firstText),
      block(4, second),
      block(5, secondText),
    ]));

    expect(result.questions).toHaveLength(1);
    expect(result.questions[0].endBlock).toBe(2);
    expect(result.answerBlocks.map((item) => item.text)).toEqual(['1. A']);
    expect(result.transcriptBlocks.map((item) => item.text)).toEqual([
      first === '听力材料' ? firstText : secondText,
    ]);
  });

  test('keeps a Word-numbered listening stem as a question', () => {
    const result = segmentExam(examWith([
      block(0, 'Listening Comprehension'),
      block(1, 'Listening, speaking, or reading—which skill does the passage emphasize?', 1),
      block(2, 'A. Listening B. Speaking C. Reading'),
    ]));

    expect(result.questions).toHaveLength(1);
    expect(result.questions[0]).toMatchObject({
      originalNumber: '1',
      sectionTitle: 'Listening Comprehension',
      sectionType: 'listening',
      startBlock: 1,
      endBlock: 3,
    });
  });

  test('recognizes plain space after a listening question number', () => {
    const result = segmentExam(examWith([
      block(0, '英语听力'),
      block(1, '1. First question?'),
      block(2, '2 When will the man pick up the woman?'),
      block(3, 'A. At 5:00. B. At 6:00. C. At 7:00.'),
    ]));
    expect(result.questions.map((question) => question.originalNumber)).toEqual(['1', '2']);
  });

  test('attaches a clear choice section instruction to its first question instead of listing it as missing', () => {
    const result = segmentExam(examWith([
      block(0, '二、单项选择'),
      block(1, '请阅读下面各小题，从题中所给的A、B、C、D四个选项中选出可以填入空白处的最佳选'),
      block(2, '项，并在答题卡上将该项涂黑。'),
      block(3, '21. Which answer is correct?'),
      block(4, 'A. One B. Two C. Three D. Four'),
    ]));
    expect(result.questions).toHaveLength(1);
    expect(result.questions[0]).toMatchObject({ originalNumber: '21', startBlock: 1, endBlock: 5 });
    expect(result.reviewItems).toEqual([]);
  });

});
