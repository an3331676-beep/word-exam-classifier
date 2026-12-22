import { describe, expect, test, vi } from 'vitest';
import { createExamApp } from '../src/app';
import type { BatchResult } from '../src/exams/model';

const result: BatchResult = {
  exams: [{
    source: { id: 'paper', fileName: '示例卷.docx' },
    blocks: [
      {
        index: 0,
        kind: 'paragraph',
        text: '1. 下列说法正确的是',
        xml: '',
        relationshipIds: [],
        hasFormula: false,
        issues: [],
      },
      {
        index: 1,
        kind: 'paragraph',
        text: 'A. 甲 B. 乙 C. 丙 D. 丁',
        xml: '',
        relationshipIds: [],
        hasFormula: false,
        issues: [],
      },
    ],
    resources: new Map(),
    issues: [],
  }],
  questions: [{
    id: 'q1',
    sourceId: 'paper',
    originalNumber: '1',
    sectionTitle: '一、选择题',
    sectionType: 'choice',
    startBlock: 0,
    endBlock: 2,
    issues: [],
    type: 'choice',
    reason: '依据栏目“一、选择题”',
  }],
  groups: [],
  answers: [],
  transcripts: [],
  numberingByType: {},
  reviewItems: [],
  fileErrors: [],
};

const groupedResult: BatchResult = {
  exams: [{
    source: { id: 'paper', fileName: '英语卷.docx' },
    blocks: [
      { index: 0, kind: 'paragraph', text: 'Passage A', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 1, kind: 'paragraph', text: 'Tom lives in Beijing.', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 2, kind: 'paragraph', text: '21. Where does Tom live?', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 3, kind: 'paragraph', text: '完形填空', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 4, kind: 'paragraph', text: 'I have (1) apple.', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 5, kind: 'paragraph', text: '1. A. a B. an C. the D. /', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 6, kind: 'paragraph', text: '听下面一段对话，回答第6题', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 7, kind: 'paragraph', text: '6. What does the man mean?', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 8, kind: 'paragraph', text: 'M: Good morning.', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
      { index: 9, kind: 'paragraph', text: '7. What does the woman mean?', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
    ],
    resources: new Map(),
    issues: [],
  }],
  questions: [
    { id: 'reading-q', sourceId: 'paper', originalNumber: '21', startBlock: 2, endBlock: 3, issues: [], type: 'reading', reason: '栏目识别', groupId: 'reading-g', outputNumber: 1 },
    { id: 'cloze-q', sourceId: 'paper', originalNumber: '1', startBlock: 5, endBlock: 6, issues: [], type: 'cloze', reason: '栏目识别', groupId: 'cloze-g', outputNumber: 1 },
    { id: 'listening-q', sourceId: 'paper', originalNumber: '6', startBlock: 7, endBlock: 8, issues: [], type: 'listening', reason: '栏目识别', groupId: 'listening-g', outputNumber: 1, answerId: 'listening-a' },
    { id: 'listening-q2', sourceId: 'paper', originalNumber: '7', startBlock: 9, endBlock: 10, issues: [], type: 'listening', reason: '栏目识别', groupId: 'listening-g2', outputNumber: 2 },
  ],
  groups: [
    { id: 'reading-g', sourceId: 'paper', type: 'reading', originalLabel: 'Passage A', materialStartBlock: 0, materialEndBlock: 2, questionIds: ['reading-q'], issues: [] },
    { id: 'cloze-g', sourceId: 'paper', type: 'cloze', originalLabel: '完形 1', materialStartBlock: 3, materialEndBlock: 5, questionIds: ['cloze-q'], issues: [] },
    { id: 'listening-g', sourceId: 'paper', type: 'listening', materialStartBlock: 6, materialEndBlock: 7, questionIds: ['listening-q'], issues: [] },
    { id: 'listening-g2', sourceId: 'paper', type: 'listening', materialStartBlock: 9, materialEndBlock: 9, questionIds: ['listening-q2'], issues: [] },
  ],
  answers: [{ id: 'listening-a', sourceId: 'paper', originalNumber: '6', questionId: 'listening-q', text: '6. A', startBlock: 7, endBlock: 8, issues: [] }],
  transcripts: [{ id: 'listening-t', sourceId: 'paper', startBlock: 8, endBlock: 9, groupId: 'listening-g', issues: [] }],
  numberingByType: {},
  reviewItems: [],
  fileErrors: [],
};

describe('createExamApp', () => {
  test('imports multiple Word files, displays traceable questions and supports manual type changes', async () => {
    const root = document.createElement('main');
    const importDocuments = vi.fn().mockResolvedValue(result);
    createExamApp(root, { importDocuments });

    expect(root.textContent).toContain('添加 Word 试卷');
    const input = root.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { value: [{ name: '示例卷.docx' }], configurable: true });
    input.dispatchEvent(new Event('change'));
    await new Promise((resolve) => setTimeout(resolve, 0));

    expect(importDocuments).toHaveBeenCalledOnce();
    expect(root.querySelector('[data-count="choice"]')?.textContent).toContain('1');
    expect(root.textContent).toContain('示例卷.docx');
    expect(root.textContent).toContain('原题 1');

    const typeSelect = root.querySelector<HTMLSelectElement>('[data-action="type"]')!;
    expect(typeSelect.querySelector('option[value="listening"]')?.textContent).toBe('英语听力');
    typeSelect.value = 'fill';
    typeSelect.dispatchEvent(new Event('change'));
    expect(root.querySelector('[data-count="fill"]')?.textContent).toContain('1');
    expect(root.textContent).toContain('人工调整');
  });

  test('selects one target type and switches parsed groups without importing again', async () => {
    const root = document.createElement('main');
    const importDocuments = vi.fn().mockResolvedValue(groupedResult);
    createExamApp(root, { importDocuments });

    const reading = root.querySelector<HTMLInputElement>('input[value="reading"]')!;
    reading.click();
    expect(reading.checked).toBe(true);
    expect(root.textContent).toContain('提取英语阅读理解');

    const input = root.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { value: [{ name: '英语卷.docx' }], configurable: true });
    input.dispatchEvent(new Event('change'));
    await new Promise((resolve) => setTimeout(resolve, 0));

    expect(importDocuments).toHaveBeenCalledOnce();
    expect(root.textContent).toContain('阅读 1');
    expect(root.textContent).toContain('Tom lives in Beijing.');
    root.querySelector<HTMLInputElement>('input[value="cloze"]')!.click();
    expect(importDocuments).toHaveBeenCalledOnce();
    expect(root.textContent).toContain('完形 1');
    expect(root.textContent).not.toContain('Tom lives in Beijing.');
    root.querySelector<HTMLInputElement>('input[value="listening"]')!.click();
    expect(importDocuments).toHaveBeenCalledOnce();
    expect(root.textContent).toContain('英语听力提取结果');
    expect(root.querySelector('[data-count="listening"] strong')?.textContent).toBe('2');
    expect(root.querySelector('[data-group-id="listening-g"]')?.textContent).toContain('听力 1');
    expect(root.querySelector('[data-group-id="listening-g"]')?.textContent).toContain('听力说明 / 材料');
    expect(root.querySelector('[data-group-id="listening-g"] .transcript-status')?.textContent).toBe('已匹配听力原文');
    expect(root.querySelector('[data-group-id="listening-g2"] .transcript-status')?.textContent).toBe('未匹配听力原文');
    expect(root.querySelector('.transcript-match-summary b')?.textContent).toBe('1 / 2');
    expect(root.querySelector('.question-list')?.textContent).not.toContain('M: Good morning.');

    root.querySelector<HTMLInputElement>('input[value="reading"]')!.click();
    expect(root.querySelector('.transcript-match-summary')).toBeNull();
    expect(root.querySelector('.print-listening-transcripts')).toBeNull();
  });

  test('forwards imported transcripts to the listening Word export', async () => {
    const root = document.createElement('main');
    const exportCategory = vi.fn().mockResolvedValue({ bytes: new Uint8Array(), warnings: [], questionCount: 2 });
    const download = vi.fn();
    createExamApp(root, { importDocuments: async () => groupedResult, exportCategory, download });

    const input = root.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { value: [{ name: '英语卷.docx' }] });
    input.dispatchEvent(new Event('change'));
    await new Promise((resolve) => setTimeout(resolve, 0));
    root.querySelector<HTMLButtonElement>('[data-select-type="listening"]')!.click();
    root.querySelector<HTMLButtonElement>('[data-export="listening"]')!.click();
    await new Promise((resolve) => setTimeout(resolve, 0));

    expect(exportCategory).toHaveBeenCalledWith(
      'listening', groupedResult.questions, groupedResult.exams, groupedResult.groups,
      groupedResult.answers, groupedResult.transcripts,
    );
    expect(download).toHaveBeenCalledWith(expect.any(Blob), '英语听力汇总.docx');
  });

  test('prints listening transcripts after the answer section', async () => {
    const root = document.createElement('main');
    const print = vi.fn(() => {
      const answerSection = root.querySelector('.print-answers');
      expect(answerSection?.textContent).toContain('答案与解析');
      const transcriptSection = answerSection?.nextElementSibling;
      expect(transcriptSection?.className).toBe('print-listening-transcripts');
      expect(transcriptSection?.textContent).toContain('听力 1');
      expect(transcriptSection?.textContent).toContain('M: Good morning.');
      expect(transcriptSection?.textContent).not.toContain('听力 2');
    });
    createExamApp(root, { importDocuments: async () => groupedResult, print });

    const input = root.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { value: [{ name: '英语卷.docx' }] });
    input.dispatchEvent(new Event('change'));
    await new Promise((resolve) => setTimeout(resolve, 0));
    root.querySelector<HTMLButtonElement>('[data-select-type="listening"]')!.click();
    root.querySelector<HTMLButtonElement>('[data-print="listening"]')!.click();

    expect(print).toHaveBeenCalledOnce();
  });

  test('counts review items once, previews source paragraphs, and reports fill groups separately from blanks', async () => {
    const review = {
      id: 'review-1', sourceId: 'paper', startBlock: 0, endBlock: 1, reason: '同一段落同一原因只显示一次',
    };
    const materialResult: BatchResult = {
      ...result,
      exams: [{
        source: { id: 'paper', fileName: '词汇卷.docx' },
        blocks: [
          { index: 0, kind: 'paragraph', text: '从方框内选择适当的词填空', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
          { index: 1, kind: 'table', text: 'word bank: bright, careful', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
          { index: 2, kind: 'paragraph', text: '(24) ______ and (25) ______', xml: '', relationshipIds: [], hasFormula: false, issues: [] },
        ],
        resources: new Map(),
        issues: [],
      }],
      questions: [{
        id: 'fill-group', sourceId: 'paper', originalNumber: '', sectionTitle: '词汇运用', sectionType: 'fill',
        startBlock: 0, endBlock: 3, issues: [], type: 'fill', reason: '依据词库填空指令', isPassageExercise: true,
      }],
      reviewItems: [review, { ...review, id: 'review-duplicate' }],
    };
    const root = document.createElement('main');
    createExamApp(root, { importDocuments: async () => materialResult });
    const input = root.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { value: [{ name: '词汇卷.docx' }] });
    input.dispatchEvent(new Event('change'));
    await new Promise((resolve) => setTimeout(resolve, 0));

    root.querySelector<HTMLButtonElement>('[data-select-type="fill"]')!.click();
    expect(root.querySelector('[data-count="fill"] strong')?.textContent).toBe('1组 / 2空');
    expect(root.querySelector('.review-total strong')?.textContent).toBe('1');
    expect(root.querySelectorAll('.review-item')).toHaveLength(1);
    expect(root.querySelector('.review-item')?.textContent).toContain('词汇卷.docx');
    expect(root.querySelector('.review-preview')?.textContent).toContain('从方框内选择适当的词填空');
    expect(root.querySelector('[data-question-id="fill-group"]')?.textContent).toContain('整段词汇填空 / 材料组');
  });
});
