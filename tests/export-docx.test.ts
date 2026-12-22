import JSZip from 'jszip';
import { describe, expect, test } from 'vitest';
import { exportCategoryDocx } from '../src/exams/export-docx';
import { importBatch } from '../src/exams/import-batch';
import { classifyQuestion } from '../src/exams/classify';
import { readDocx } from '../src/exams/read-docx';
import { segmentExam } from '../src/exams/segment';
import { createDocxFixture, source } from './helpers/docx-fixture';

describe('exportCategoryDocx', () => {
  test('remaps colliding image relationships and preserves Office Math', async () => {
    const firstBytes = await createDocxFixture([
      { text: '三、解答题' },
      { text: '求 x', numId: '1', formula: 'x+1=2' },
      { text: '图一', image: { relationshipId: 'rId5', fileName: 'image1.png', bytes: new Uint8Array([1, 1]) } },
    ]);
    const secondBytes = await createDocxFixture([
      { text: '三、解答题' },
      { text: '求 y', numId: '1', formula: 'y-1=2' },
      { text: '图二', image: { relationshipId: 'rId5', fileName: 'image1.png', bytes: new Uint8Array([2, 2]) } },
    ]);
    const first = await readDocx(firstBytes, source('first', '第一卷.docx'));
    const second = await readDocx(secondBytes, source('second', '第二卷.docx'));
    const questions = [first, second].flatMap((exam) =>
      segmentExam(exam).questions.map((item) => classifyQuestion(item, exam.blocks.slice(item.startBlock, item.endBlock))),
    );

    const exported = await exportCategoryDocx('solution', questions, [first, second]);
    const zip = await JSZip.loadAsync(exported.bytes);
    const documentXml = await zip.file('word/document.xml')!.async('string');
    const relationshipXml = await zip.file('word/_rels/document.xml.rels')!.async('string');
    const mediaFiles = Object.keys(zip.files).filter((path) => path.startsWith('word/media/') && !zip.files[path].dir);
    const mediaContents = await Promise.all(mediaFiles.map((path) => zip.file(path)!.async('uint8array')));

    expect(documentXml.match(/<m:oMath(?:\s|>)/g)).toHaveLength(2);
    expect(documentXml).not.toContain('<w:numId');
    expect(mediaFiles).toHaveLength(2);
    expect(mediaContents).toEqual(expect.arrayContaining([new Uint8Array([1, 1]), new Uint8Array([2, 2])]));
    expect(relationshipXml.match(/relationships\/image/g)).toHaveLength(2);
  });

  test('exports each reading passage once, applies new numbers, and appends mapped answers', async () => {
    const bytes = await createDocxFixture([
      { text: '四、阅读理解' },
      { text: 'Passage A' },
      { text: 'Tom lives in Beijing.' },
      { text: '21. Where does Tom live?' },
      { text: 'A. Beijing B. Shanghai C. Tianjin D. Shenzhen' },
      { text: '22. What does Tom like?' },
      { text: 'A. Music B. Art C. Sport D. Books' },
      { text: 'Passage B' },
      { text: 'Lucy likes music.' },
      { text: '23. What does Lucy like?' },
      { text: 'A. Music B. Art C. Sport D. Books' },
      { text: '参考答案' },
      { text: 'Passage A' },
      { text: '21. A 解析：定位第一段。' },
      { text: '22. D' },
      { text: 'Passage B' },
      { text: '23. A 解析：定位第二篇。' },
    ]);
    const result = await importBatch([{
      name: '阅读卷.docx',
      arrayBuffer: async () => new Uint8Array(bytes).buffer,
    }]);

    const exported = await exportCategoryDocx(
      'reading',
      result.questions,
      result.exams,
      result.groups,
      result.answers,
    );
    const zip = await JSZip.loadAsync(exported.bytes);
    const documentXml = await zip.file('word/document.xml')!.async('string');

    expect(documentXml.match(/阅读 1/g)).toHaveLength(2);
    expect(documentXml.match(/阅读 2/g)).toHaveLength(2);
    expect(documentXml.match(/Tom lives in Beijing/g)).toHaveLength(1);
    expect(documentXml).toContain('1. Where does Tom live?');
    expect(documentXml).toContain('3. What does Lucy like?');
    expect(documentXml.indexOf('答案与解析')).toBeGreaterThan(documentXml.indexOf('3. What does Lucy like?'));
    expect(documentXml).toContain('1. A 解析');
    expect(documentXml).not.toContain('<w:numId');
  });

  test('detects and renumbers a reading question whose number is followed by a bare space', async () => {
    const bytes = await createDocxFixture([
      { text: '四、阅读理解' },
      { text: 'Passage A' },
      { text: 'A short article about butterflies.' },
      { text: '67. When do the butterflies lay eggs?' },
      { text: 'A. In spring. B. In summer. C. In autumn. D. In winter.' },
      { text: '68 What’s Paragraph 3 mainly about?' },
      { text: 'A. Fantastic facts. B. The plant. C. Their environment. D. Scientists’ puzzle.' },
      { text: '69. What does “mysteries” mean?' },
      { text: 'A. Clear facts. B. Interesting things. C. Awful things. D. Unknown facts.' },
    ]);
    const result = await importBatch([{
      name: '余干阅读卷.docx',
      arrayBuffer: async () => new Uint8Array(bytes).buffer,
    }]);
    const readingQuestions = result.questions.filter((question) => question.type === 'reading');

    expect(readingQuestions.map((question) => question.originalNumber)).toEqual(['67', '68', '69']);
    expect(readingQuestions.map((question) => question.outputNumber)).toEqual([1, 2, 3]);
    expect(result.reviewItems.some((item) => item.reason === '原卷题号疑似缺失68')).toBe(false);
    const question68 = readingQuestions.find((question) => question.originalNumber === '68')!;
    const question68Block = result.exams[0].blocks[question68.startBlock];
    question68Block.xml = question68Block.xml.replace(
      '<w:t>68 What’s Paragraph 3 mainly about?</w:t>',
      '<w:t>68</w:t></w:r><w:r><w:t xml:space="preserve"> What’s Paragraph 3 mainly about?</w:t>',
    );

    const exported = await exportCategoryDocx(
      'reading',
      result.questions,
      result.exams,
      result.groups,
      result.answers,
    );
    const parsed = await readDocx(exported.bytes, source('reading-export', '阅读汇总.docx'));
    const numberedQuestions = parsed.blocks
      .map((block) => block.text)
      .filter((text) => /^\d+\.\s/.test(text));

    expect(numberedQuestions).toEqual([
      '1. When do the butterflies lay eggs?',
      '2. What’s Paragraph 3 mainly about?',
      '3. What does “mysteries” mean?',
    ]);
  });

  test('exports listening groups with continuous numbers and transcripts after answers', async () => {
    const firstPrompt = '听下面一段对话，回答第6至7题';
    const secondPrompt = '听下面一段独白，回答第12题';
    const first = await createDocxFixture([
      { text: '英语听力' },
      { text: firstPrompt },
      { text: '6. First question' },
      { text: '7. Second question' },
      { text: '参考答案' },
      { text: '6. A' },
      { text: '7. B' },
      { text: '听力原文' },
      { text: firstPrompt },
      { text: 'M: First transcript.' },
      { text: 'W: First reply.' },
    ]);
    const second = await createDocxFixture([
      { text: '英语听力' },
      { text: secondPrompt },
      { text: '12. Third question' },
      { text: '听力原文' },
      { text: secondPrompt },
      { text: 'W: Second transcript.' },
      { kind: 'table', text: 'Second transcript table' },
      { text: '参考答案' },
      { text: '12. C' },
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
      [...result.transcripts].reverse(),
    );
    const zip = await JSZip.loadAsync(exported.bytes);
    const xml = await zip.file('word/document.xml')!.async('string');

    expect(Array.from(xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g), ([, text]) => text)).toEqual([
      '英语听力汇总',
      '听力 1',
      firstPrompt,
      '1. First question',
      '2. Second question',
      '听力 2',
      secondPrompt,
      '3. Third question',
      '答案与解析',
      '听力 1',
      '1. A',
      '2. B',
      '听力 2',
      '3. C',
      '听力原文',
      '听力 1',
      firstPrompt,
      'M: First transcript.',
      'W: First reply.',
      '听力 2',
      secondPrompt,
      'W: Second transcript.',
      'Second transcript table',
    ]);
    expect(xml).toMatch(/<w:p><w:pPr><w:pageBreakBefore\/>(?:(?!<\/w:p>).)*听力原文/);
    expect(xml).toMatch(/<w:tbl(?: [^>]*)?>.*Second transcript table.*<\/w:tbl>/);
    expect(exported.questionCount).toBe(3);
    expect(exported.warnings).toEqual([]);
  });

  test('exports word bank fill as one material group without injecting a number into its prompt', async () => {
    const bytes = await createDocxFixture([
      { text: '四、选词填空' },
      { text: '从方框中所给的词中选最恰当的一个，并用其适当形式填空。' },
      { kind: 'table', text: 'bright | careful | decide' },
      {
        text: '24. The year was 2024. Tom felt ______ about his decision.',
        image: { relationshipId: 'rId5', fileName: 'fill-image.png', bytes: new Uint8Array([3, 5, 8]) },
      },
      { text: '25. He answered ______ and smiled.' },
      { text: '五、阅读理解' },
      { text: '54. What did Tom do?' },
    ]);
    const result = await importBatch([{
      name: '余江英语卷.docx',
      arrayBuffer: async () => new Uint8Array(bytes).buffer,
    }]);
    const fillQuestion = result.questions.find((question) => question.type === 'fill');
    expect(fillQuestion).toMatchObject({ isPassageExercise: true, startBlock: 1, endBlock: 5, outputNumber: 1 });

    const exported = await exportCategoryDocx('fill', result.questions, result.exams, result.groups, result.answers);
    const zip = await JSZip.loadAsync(exported.bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    const text = Array.from(xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g), ([, item]) => item).join('\n');

    expect(exported.questionCount).toBe(1);
    expect(text).toContain('词汇填空 1（余江英语卷.docx）');
    expect(text).toContain('从方框中所给的词中选最恰当的一个，并用其适当形式填空。');
    expect(text).toContain('bright | careful | decide');
    expect(text).toContain('The year was 2024. Tom felt ______ about his decision.');
    expect(text).toContain('He answered ______ and smiled.');
    expect(text).not.toContain('1. 从方框中所给');
    expect(xml).toMatch(/<w:tbl(?: [^>]*)?>.*bright \| careful \| decide.*<\/w:tbl>/);
    const mediaFiles = Object.keys(zip.files).filter((path) => path.startsWith('word/media/') && !zip.files[path].dir);
    expect(mediaFiles).toHaveLength(1);
    expect(await zip.file(mediaFiles[0])!.async('uint8array')).toEqual(new Uint8Array([3, 5, 8]));
    expect(xml).toMatch(/(?:r|ns\d+):embed="rIdImage1"/);
  });
});
