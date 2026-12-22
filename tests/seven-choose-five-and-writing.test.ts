import JSZip from 'jszip';
import { describe, expect, test } from 'vitest';
import { associateAnswers, parseAnswerBlocks } from '../src/exams/answers';
import { exportCategoryDocx } from '../src/exams/export-docx';
import { importBatch } from '../src/exams/import-batch';
import { isStandaloneBlockQuestionType } from '../src/exams/model';
import { renumberAllTypes } from '../src/exams/renumber';
import { segmentExam } from '../src/exams/segment';
import { extractSevenChooseFiveMetadata } from '../src/exams/seven-choose-five';
import type { Block, ParsedExam } from '../src/exams/model';
import { createDocxFixture } from './helpers/docx-fixture';

const block = (index: number, text: string, kind: 'paragraph' | 'table' = 'paragraph', xml?: string): Block => ({
  index,
  kind,
  text,
  xml: xml ?? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`,
  relationshipIds: [],
  hasFormula: false,
  issues: [],
});

const examWith = (blocks: Block[], fileName = '月考脱敏卷.docx'): ParsedExam => ({
  source: { id: 'paper-1', fileName },
  blocks,
  resources: new Map(),
  issues: [],
});

const upload = (name: string, bytes: Uint8Array) => ({
  name,
  arrayBuffer: async () => new Uint8Array(bytes).buffer,
});

describe('seven_choose_five and writing regression suite', () => {
  test('counts a bare B option line among A-G candidates', () => {
    const result = extractSevenChooseFiveMetadata([
      block(0, '(58) _____ (59) _____ (60) _____ (61) _____ (62) _____'),
      block(1, 'A. One'),
      block(2, 'B There are lots of things to do and to see there.'),
      block(3, 'C. Three'),
      block(4, 'D. Four'),
      block(5, 'E. Five'),
      block(6, 'F. Six'),
      block(7, 'G. Seven'),
    ]);
    expect(result.optionLabels).toEqual(['A', 'B', 'C', 'D', 'E', 'F', 'G']);
    expect(result.issues).toEqual([]);
  });

  test('does not mistake a prose line beginning with A for a missing option', () => {
    const result = extractSevenChooseFiveMetadata([
      block(0, '(58) _____ (59) _____ (60) _____ (61) _____ (62) _____'),
      block(1, 'The passage continues here.'),
      block(2, 'A new approach can save time.'),
      block(3, 'B. Second option'),
      block(4, 'C. Third option'),
      block(5, 'D. Fourth option'),
      block(6, 'E. Fifth option'),
      block(7, 'F. Sixth option'),
      block(8, 'G. Seventh option'),
    ]);
    expect(result.optionLabels).toEqual(['B', 'C', 'D', 'E', 'F', 'G']);
    expect(result.issues).toContain('七选五候选项数量异常（检测到 6 个，预期 7 个），请核对');
  });

  test('recognizes standalone block question types in model guard', () => {
    expect(isStandaloneBlockQuestionType('seven_choose_five')).toBe(true);
    expect(isStandaloneBlockQuestionType('writing')).toBe(true);
    expect(isStandaloneBlockQuestionType('reading')).toBe(false);
  });

  test('handles long headings, 单项填空/单项选择/听力测试, word-bank isolation, and prose false-positive guards', () => {
    const exam = examWith([
      block(0, '一、听力理解（共20分）请听下面5段对话。每段对话后有一小题，从题中所给的A、B、C三个选项中选出最佳选项，并在答题卡上将该项涂黑。听完每段对话后，你都将有5秒钟的时间回答有关小题和阅读下一小题。每段对话读两遍。'),
      block(1, '1. Where are the speakers now?'),
      block(2, '二、单项填空（共8分）请阅读下面各小题，从题中所给的A、B、C、D四个选项中选出可以填入空白处的最佳选项。'),
      block(3, '( )21. Nowadays we have so many choices.'),
      block(4, '三、完形填空。（26 分）'),
      block(5, '29. A. trouble B. joy C. stress D. fear'),
      block(6, 'B) 请先阅读下面的文章，掌握其大意，然后用方框中所给的词的适当形式填空。每个词限用一次。'),
      block(7, '44. iron flower display'),
      block(8, '四、阅读理解（本大题共23小题，每小题2分，共46分）'),
      block(9, 'Listening to classical music also has a very calming effect on heart rate.'),
      block(10, '63. Match the title with each part.'),
      block(11, '请先阅读下面短文，掌握其大意，然后根据短文内容从下面方框内的七个选项中选择五个还原到文中，使短文意思通顺、结构完整。'),
      block(12, 'First paragraph ____73____ and ____74____ and ____75____ and ____76____ and ____77____.'),
      block(13, 'A. First option.\nB. Second option.\nC. Third option.\nD. Fourth option.\nE. Fifth option.\nF. Sixth option.\nG. Seventh option.'),
      block(14, '五、补全对话（共5分）'),
      block(15, '请阅读下面对话，根据对话内容从下面的七个选项中选择五个填入空白处，使对话通顺、合理，意思完整。'),
      block(16, 'A: Hey! ____78____\nB: Hi! ____79____\nA: ____80____\nB: ____81____\nA: ____82____'),
      block(17, 'A. One.\nB. Two.\nC. Three.\nD. Four.\nE. Five.\nF. Six.\nG. Seven.'),
      block(18, '六、书面表达（15分）'),
      block(19, '83. 假设你是李华，请根据以下要点写一篇英语短文。'),
      block(20, '1. Describe at least two rules in your family.'),
      block(21, '2. Explain how these rules could be improved.'),
      block(22, '3. 词数 80-100 词。'),
    ]);

    const segmented = segmentExam(exam);
    const bySection = Object.fromEntries(
      ['listening', 'choice', 'cloze', 'fill', 'unsupported', 'reading', 'seven_choose_five', 'writing'].map((type) => [
        type,
        segmented.questions.filter((q) => q.sectionType === type),
      ]),
    );

    expect(bySection.listening).toHaveLength(1);
    expect(bySection.choice).toHaveLength(1);
    expect(bySection.choice[0].originalNumber).toBe('21');
    expect(bySection.cloze).toHaveLength(1);
    expect(bySection.unsupported).toHaveLength(0);
    expect(bySection.fill).toHaveLength(1);
    expect(bySection.fill[0]).toMatchObject({ isPassageExercise: true, startBlock: 6, endBlock: 8 });
    expect(bySection.reading).toHaveLength(1);
    expect(bySection.reading[0].originalNumber).toBe('63');
    expect(bySection.seven_choose_five).toHaveLength(2);
    expect(bySection.seven_choose_five[0]).toMatchObject({
      subType: 'reading_7_of_5',
      slotNumbers: ['73', '74', '75', '76', '77'],
      issues: [],
    });
    expect(bySection.seven_choose_five[1]).toMatchObject({
      subType: 'dialogue_7_of_5',
      slotNumbers: ['78', '79', '80', '81', '82'],
      issues: [],
    });
    expect(bySection.writing).toHaveLength(1);
    expect(bySection.writing[0]).toMatchObject({
      originalNumber: '83',
      startBlock: 19,
      endBlock: 23,
      issues: [],
    });
  });

  test('does not truncate unnumbered writing when first sentence mentions 阅读理解 A 篇', () => {
    const exam = examWith([
      block(0, '六、书面表达(15 分)'),
      block(1, '阅读理解 A 篇中提供了有关亲子关系讲座的信息，请你根据表格内容写一篇英语短文。'),
      block(2, '写作要点：1. 发生了什么 2. 如何解决', 'table'),
      block(3, '要求：词数 80-120。'),
    ]);

    const segmented = segmentExam(exam);
    expect(segmented.questions).toHaveLength(1);
    expect(segmented.questions[0]).toMatchObject({
      sectionType: 'writing',
      originalNumber: '',
      startBlock: 1,
      endBlock: 4,
      issues: [],
    });
  });

  test('flags incomplete seven_choose_five slots/options and textbox auto-numbered options for review', () => {
    const textboxXml = `<w:p><w:r><w:drawing><w:txbxContent>${Array.from({ length: 7 }, (_, i) => `<w:p><w:r><w:t>Option ${i + 1}</w:t></w:r></w:p>`).join('')}</w:txbxContent></w:drawing></w:r></w:p>`;
    const exam = examWith([
      block(0, '请阅读下面短文，根据短文内容从下面方框内的七个选项中选择五个还原到文中。'),
      block(1, 'Text ____73____ and ____74____ and ____75____.'),
      block(2, 'Option 1 Option 2 Option 3 Option 4 Option 5 Option 6 Option 7', 'paragraph', textboxXml),
    ]);

    const segmented = segmentExam(exam);
    expect(segmented.questions).toHaveLength(1);
    expect(segmented.questions[0].issues).toEqual(
      expect.arrayContaining([
        expect.stringContaining('空位数量异常'),
        expect.stringContaining('文本框自动编号'),
      ]),
    );
  });

  test('matches seven_choose_five slot answers, writing sample essays, and exports docx across multiple files', async () => {
    const paper1 = await createDocxFixture([
      { text: '请先阅读下面短文，掌握其大意，然后根据短文内容从下面方框内的七个选项中选择五个还原到文中。' },
      { text: 'P1 ____73____ ____74____ ____75____ ____76____ ____77____.' },
      { text: 'A. One. B. Two. C. Three. D. Four. E. Five. F. Six. G. Seven.' },
      { text: '六、书面表达（15分）' },
      { text: '83. 假设你是张鹏，请写一封回信，词数 80-120 词。' },
      { text: '参考答案' },
      { text: '73. C' },
      { text: '74. A' },
      { text: '75. B' },
      { text: '76. D' },
      { text: '77. E' },
      { text: '书面表达' },
      { text: 'One possible version:' },
      { text: 'Dear Liu Yu, I support your dream.' },
    ]);
    const paper2 = await createDocxFixture([
      { text: '五、补全对话（共5分）' },
      { text: '请阅读下面对话，根据对话内容从下面的七个选项中选择五个填入空白处。' },
      { text: 'A: Hi! ____78____ B: ____79____ A: ____80____ B: ____81____ A: ____82____' },
      { text: 'A. Alpha. B. Beta. C. Gamma. D. Delta. E. Epsilon. F. Zeta. G. Eta.' },
      { text: '六、书面表达（15分）' },
      { text: '请根据表格提示写一篇关于环保的英语短文，词数 90 词左右。' },
      { text: '参考答案' },
      { text: '78-82 E G B A D' },
      { text: '参考范文' },
      { text: 'Protecting the environment is everyone’s duty.' },
    ]);

    const batch = await importBatch([
      upload('试卷一.docx', paper1),
      upload('试卷二.docx', paper2),
    ]);

    const sevenOfFive = batch.questions.filter((q) => q.type === 'seven_choose_five');
    const writings = batch.questions.filter((q) => q.type === 'writing');
    expect(sevenOfFive.map((q) => q.outputNumber)).toEqual([1, 2]);
    expect(writings.map((q) => q.outputNumber)).toEqual([1, 2]);
    expect(sevenOfFive[0].answerIds).toHaveLength(5);
    expect(sevenOfFive[1].answerIds).toHaveLength(1);
    expect(writings[0].answerId).toBeDefined();
    expect(writings[1].answerId).toBeDefined();

    const exported7of5 = await exportCategoryDocx('seven_choose_five', batch.questions, batch.exams, batch.groups, batch.answers);
    const zip7 = await JSZip.loadAsync(exported7of5.bytes);
    const xml7 = await zip7.file('word/document.xml')!.async('string');
    expect(xml7).toContain('七选五汇总');
    expect(xml7).toContain('七选五 1');
    expect(xml7).toContain('七选五 2（补全对话）');
    expect(xml7).toContain('答案与解析');
    expect(xml7).toContain('73. C');
    expect(xml7).toContain('78-82 E G B A D');

    const exportedWriting = await exportCategoryDocx('writing', batch.questions, batch.exams, batch.groups, batch.answers);
    const zipW = await JSZip.loadAsync(exportedWriting.bytes);
    const xmlW = await zipW.file('word/document.xml')!.async('string');
    expect(xmlW).toContain('作文汇总');
    expect(xmlW).toContain('1. 假设你是张鹏');
    expect(xmlW).toContain('作文 2');
    expect(xmlW).toContain('Dear Liu Yu, I support your dream.');
    expect(xmlW).toContain('Protecting the environment');
  });

  test('renumberAllTypes includes independent sequences for seven_choose_five and writing', () => {
    const result = renumberAllTypes([
      { id: 's1', sourceId: 'p1', originalNumber: '', startBlock: 0, endBlock: 3, issues: [], type: 'seven_choose_five', reason: 'test' },
      { id: 'w1', sourceId: 'p1', originalNumber: '83', startBlock: 4, endBlock: 6, issues: [], type: 'writing', reason: 'test' },
      { id: 's2', sourceId: 'p2', originalNumber: '', startBlock: 0, endBlock: 3, issues: [], type: 'seven_choose_five', reason: 'test' },
    ]);
    expect(result.numberingByType.seven_choose_five?.map((item) => item.value)).toEqual([1, 2]);
    expect(result.numberingByType.writing?.map((item) => item.value)).toEqual([1]);
  });

  test('parseAnswerBlocks and associateAnswers keep writing multi-paragraph sample intact', () => {
    const parsed = parseAnswerBlocks('p1', [
      block(10, '书面表达'),
      block(11, 'One possible version:'),
      block(12, 'Paragraph one.'),
      block(13, 'Paragraph two.'),
    ]);
    expect(parsed).toHaveLength(1);
    expect(parsed[0].text).toContain('Paragraph one.\nParagraph two.');

    const associated = associateAnswers(parsed, [
      { id: 'w1', sourceId: 'p1', originalNumber: '', startBlock: 0, endBlock: 3, issues: [], type: 'writing', reason: 'test' },
    ], []);
    expect(associated.answers[0].questionId).toBe('w1');
    expect(associated.questions[0].answerId).toBe(associated.answers[0].id);
  });
});
