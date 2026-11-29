import {
  isStandaloneBlockQuestionType,
  type Block,
  type ParsedExam,
  type QuestionDraft,
  type ReviewItem,
  type SectionType,
  type SegmentResult,
  type SevenChooseFiveSubType,
} from './model';
import { detectSevenChooseFiveSubType, extractSevenChooseFiveMetadata } from './seven-choose-five';
import { validateWritingBlocks } from './writing';

interface SectionMatch {
  title: string;
  type: SectionType;
  subType?: SevenChooseFiveSubType;
  isInstruction?: boolean;
}

const MAJOR_PREFIX_RE = /^[一二三四五六七八九十]+\s*[、.:\s]+/;
const SUB_PREFIX_RE = /^(?:[（(][一二三四五六七八九十]+[)）]|[A-D]\s*[)）.]|Section\s+[A-Z]|Part\s+[0-9IVX]+|第[一二三四五]节)\s*/i;

const SECTION_PATTERNS: Array<{ pattern: RegExp; type: SectionType }> = [
  {
    pattern: /^(?:英语)?听力(?:测试|部分|理解|试题)?(?:$|\s*[。\.（(:,、]|\s+(?:(?:共|满分|总分|计)\s*)?[0-9０-９])/,
    type: 'listening',
  },
  {
    pattern: /^Listening(?: Test| Comprehension)?(?:$|\s*[（(:,]|\s+\d+(?:\.\d+)?\s*(?:points?|pts?|marks?|questions?)\b)/i,
    type: 'listening',
  },
  { pattern: /^(?:单项填空|单项选择(?:题)?|(?:单项|多项)?选择题|语法选择)(?:$|[\s。\.（(:，,])/, type: 'choice' },
  { pattern: /^填空题(?:$|[\s。\.（(:，,])/, type: 'fill' },
  { pattern: /^(?:英语)?阅读理解(?:$|[。\.（(:，,]|\s+(?:共|本大题|\d))/, type: 'reading' },
  { pattern: /^Reading Comprehension(?:$|[\s（(:，,])/i, type: 'reading' },
  { pattern: /^(?:英语)?(?:完形|完型)填空(?:$|[\s。\.（(:，,])/, type: 'cloze' },
  { pattern: /^(?:Cloze Test|完形阅读)(?:$|[\s（(:，,])/i, type: 'cloze' },
  { pattern: /^(?:阅读七选五|七选五|补全短文|还原短文|补全对话)(?:$|[\s。\.（(:，,])/, type: 'seven_choose_five' },
  { pattern: /^(?:书面表达|英语写作|写作|作文)(?:$|[。\.（(:，,]|\s+(?:共|本大题|\d))/, type: 'writing' },
  { pattern: /^(?:Writing|Composition)(?:$|[\s.:（(,])/i, type: 'writing' },
  { pattern: /^(?:解答题|计算题|证明题|综合题)(?:$|[\s。\.（(:，,])/, type: 'solution' },
  {
    pattern: /^(?:判断题|实验题|作图题|连线题|阅读题|词汇运用|选词填空|短文填空|语法填空|单词拼写|完成句子|句型转换|翻译题|任务型阅读|阅读表达|阅读回答问题|语音题|连词成句|首字母填空)(?:$|[\s。\.（(:，,])/,
    type: 'unsupported',
  },
];

const SEVEN_OF_FIVE_INSTRUCTION_RE = /(?:从.*(?:七|7)个选项中.*(?:选出?|选择).*(?:五|5)个|七选五)/;
const WORD_BANK_INSTRUCTION_RE = /(?:用方框中所给(?:的)?词的适当形式填空|从方框中选(?:择)?适当的词)/;
const DIALOGUE_LINE_RE = /^[A-Z]\s*(?:\([^)]+\))?\s*[:：]/;
const LISTENING_PROMPT_RE = /^(?:B\)\s*)?请听(?:下面|第)/;

function normalize(text: string): string {
  return text.replaceAll('．', '.').replaceAll('，', ',').replaceAll('：', ':').replace(/\s+/g, ' ').trim();
}

function sectionMatch(block: Block): SectionMatch | undefined {
  const text = normalize(block.text);
  if (!text) return undefined;

  const isMajor = MAJOR_PREFIX_RE.test(text);
  if (isMajor && text.length <= 220) {
    const withoutPrefix = text.replace(MAJOR_PREFIX_RE, '').trim();
    for (const candidate of SECTION_PATTERNS) {
      if (!candidate.pattern.test(withoutPrefix)) continue;
      return {
        title: block.text.trim(),
        type: candidate.type,
        ...(candidate.type === 'seven_choose_five'
          ? { subType: detectSevenChooseFiveSubType(text) }
          : {}),
      };
    }
  }

  if (text.length <= 140) {
    const hasSubPrefix = SUB_PREFIX_RE.test(text);
    const withoutPrefix = hasSubPrefix ? text.replace(SUB_PREFIX_RE, '').trim() : text;
    if (hasSubPrefix || text.length <= 80) {
      for (const candidate of SECTION_PATTERNS) {
        if (!candidate.pattern.test(withoutPrefix)) continue;
        if (candidate.type === 'listening' && block.number?.level === 0 && /[?？]$/.test(text)) continue;
        return {
          title: block.text.trim(),
          type: candidate.type,
          ...(candidate.type === 'seven_choose_five'
            ? { subType: detectSevenChooseFiveSubType(text) }
            : {}),
        };
      }
    }
  }

  if (text.length <= 200) {
    if (SEVEN_OF_FIVE_INSTRUCTION_RE.test(text)) {
      return {
        title: block.text.trim(),
        type: 'seven_choose_five',
        subType: detectSevenChooseFiveSubType(text),
        isInstruction: true,
      };
    }
    if (WORD_BANK_INSTRUCTION_RE.test(text)) {
      return {
        title: block.text.trim(),
        type: 'unsupported',
        isInstruction: true,
      };
    }
  }

  return undefined;
}

function isAnswerHeading(block: Block): boolean {
  const text = normalize(block.text);
  return text.length <= 30 && /^(?:[一二三四五六七八九十]+[、.])?\s*(?:参考答案|答案与解析|试题答案)\s*$/.test(text);
}

function mainQuestionNumber(block: Block): string | undefined {
  if (block.number?.level === 0) return String(block.number.value);
  const text = normalize(block.text);
  const match = text.match(/^(?:[（(]\s*[)）]\s*)?(?:第\s*)?(\d{1,3})(?:\s*题|\s*[.、)]\s*)/);
  return match?.[1];
}

function isStrictTranscriptHeading(block: Block): boolean {
  return /^(?:[一二三四五六七八九十]+\s*[、.]\s*)?(?:听力原文|录音稿|听力文本|Listening Scripts?|Tape ?Script)$/i
    .test(normalize(block.text));
}

function hasLaterMainQuestion(blocks: Block[], startIndex: number): boolean {
  for (let index = startIndex; index < blocks.length; index++) {
    const block = blocks[index];
    if (isAnswerHeading(block) || isStrictTranscriptHeading(block)) break;
    if (mainQuestionNumber(block) !== undefined && !sectionMatch(block)) return true;
  }
  return false;
}

function multipleQuestionMarkers(text: string): boolean {
  const matches = normalize(text).match(/(?:^|\s)(?:[（(]\s*[)）]\s*)?\d{1,3}\s*[.、]\s*\S/g) ?? [];
  return matches.length > 1;
}

function addReview(
  reviewItems: ReviewItem[],
  exam: ParsedExam,
  startBlock: number,
  endBlock: number,
  reason: string,
) {
  reviewItems.push({
    id: `${exam.source.id}:review:${startBlock}:${reviewItems.length}`,
    sourceId: exam.source.id,
    startBlock,
    endBlock,
    reason,
  });
}

export function segmentExam(exam: ParsedExam): SegmentResult {
  const questions: QuestionDraft[] = [];
  const reviewItems: ReviewItem[] = [];
  const answerBlocks: Block[] = [];
  const transcriptBlocks: Block[] = [];
  let section: SectionMatch | undefined;
  let current: QuestionDraft | undefined;
  let unassignedStart: number | undefined;
  let supplementSection: 'answers' | 'transcript' | undefined;
  let pendingStandaloneHeadingBlock: Block | undefined;

  const finalizeStandaloneDraft = (draft: QuestionDraft) => {
    const slice = exam.blocks.slice(draft.startBlock, draft.endBlock);
    if (draft.sectionType === 'seven_choose_five') {
      const meta = extractSevenChooseFiveMetadata(slice, draft.subType);
      draft.subType = meta.subType;
      draft.slotNumbers = meta.slotNumbers;
      draft.optionLabels = meta.optionLabels;
      draft.textboxOptionCount = meta.textboxOptionCount;
      for (const issue of meta.issues) {
        if (!draft.issues.includes(issue)) draft.issues.push(issue);
      }
    } else if (draft.sectionType === 'writing') {
      for (const issue of validateWritingBlocks(slice)) {
        if (!draft.issues.includes(issue)) draft.issues.push(issue);
      }
    }
  };

  const closeCurrent = (endBlock: number) => {
    if (pendingStandaloneHeadingBlock && !current && section && isStandaloneBlockQuestionType(section.type)) {
      const reason = '已识别栏目标题，但未提取到完整题目内容，请核对边界';
      addReview(
        reviewItems,
        exam,
        pendingStandaloneHeadingBlock.index,
        Math.max(pendingStandaloneHeadingBlock.index + 1, endBlock),
        reason,
      );
      pendingStandaloneHeadingBlock = undefined;
      return;
    }
    pendingStandaloneHeadingBlock = undefined;
    if (!current) return;
    current.endBlock = endBlock;
    if (current.sectionType && isStandaloneBlockQuestionType(current.sectionType)) {
      finalizeStandaloneDraft(current);
    }
    questions.push(current);
    current = undefined;
  };

  const closeUnassigned = (endBlock: number) => {
    if (unassignedStart === undefined || unassignedStart >= endBlock) return;
    addReview(reviewItems, exam, unassignedStart, endBlock, '内容没有可靠的主问题题号');
    unassignedStart = undefined;
  };

  const startStandaloneDraft = (block: Block, targetSection: SectionMatch): QuestionDraft => {
    const detectedNumber = targetSection.type === 'writing' ? mainQuestionNumber(block) : undefined;
    const originalNumber = detectedNumber && Number(detectedNumber) >= 30 ? detectedNumber : '';
    return {
      id: `${exam.source.id}:${block.index}`,
      sourceId: exam.source.id,
      originalNumber,
      sectionTitle: targetSection.title,
      sectionType: targetSection.type,
      ...(targetSection.subType ? { subType: targetSection.subType } : {}),
      startBlock: block.index,
      endBlock: block.index + 1,
      issues: [...block.issues],
    };
  };

  for (const block of exam.blocks) {
    const isAmbiguousTranscript = normalize(block.text) === '听力材料'
      && (supplementSection !== undefined || !hasLaterMainQuestion(exam.blocks, block.index + 1));
    const nextSupplement = isAnswerHeading(block) ? 'answers'
      : isStrictTranscriptHeading(block) || isAmbiguousTranscript ? 'transcript'
      : undefined;
    if (nextSupplement) {
      closeCurrent(block.index);
      closeUnassigned(block.index);
      supplementSection = nextSupplement;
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

    const nextSection = sectionMatch(block);
    if (nextSection) {
      if (
        section?.type === 'seven_choose_five'
        && nextSection.type === 'seven_choose_five'
        && nextSection.isInstruction
        && (pendingStandaloneHeadingBlock || (current && current.endBlock - current.startBlock <= 2))
      ) {
        if (nextSection.subType) section = { ...section, subType: nextSection.subType };
        if (!current) {
          current = startStandaloneDraft(block, section);
          pendingStandaloneHeadingBlock = undefined;
        } else {
          current.endBlock = block.index + 1;
          if (nextSection.subType) current.subType = nextSection.subType;
        }
        continue;
      }

      closeCurrent(block.index);
      closeUnassigned(block.index);
      section = nextSection;
      if (nextSection.type === 'seven_choose_five' && nextSection.isInstruction) {
        current = startStandaloneDraft(block, nextSection);
      } else if (isStandaloneBlockQuestionType(nextSection.type)) {
        pendingStandaloneHeadingBlock = block;
      }
      continue;
    }

    const trimmed = block.text.trim();

    if (section?.type === 'choice' && LISTENING_PROMPT_RE.test(trimmed)) {
      addReview(
        reviewItems,
        exam,
        block.index,
        block.index + 1,
        '检测到文档 XML 物理顺序与视觉排版可能不一致，请核对题目归属',
      );
      closeCurrent(block.index);
      closeUnassigned(block.index);
      section = { title: trimmed, type: 'listening' };
      continue;
    }

    if (
      section?.type === 'seven_choose_five'
      && current
      && current.subType === 'reading_7_of_5'
      && DIALOGUE_LINE_RE.test(trimmed)
    ) {
      const soFar = extractSevenChooseFiveMetadata(exam.blocks.slice(current.startBlock, block.index), current.subType);
      if (soFar.optionLabels.length >= 5 || soFar.textboxOptionCount >= 5) {
        addReview(
          reviewItems,
          exam,
          block.index,
          block.index + 1,
          '检测到补全对话正文但缺少前置栏目标题（疑似文档 XML 顺序错位），请核对',
        );
        closeCurrent(block.index);
        section = { title: '补全对话（无前置标题）', type: 'seven_choose_five', subType: 'dialogue_7_of_5' };
        current = startStandaloneDraft(block, section);
        continue;
      }
    }

    if (section && isStandaloneBlockQuestionType(section.type)) {
      if (!trimmed && block.kind === 'paragraph' && block.relationshipIds.length === 0) {
        if (current) current.endBlock = block.index + 1;
        continue;
      }
      if (!current) {
        current = startStandaloneDraft(block, section);
        pendingStandaloneHeadingBlock = undefined;
      } else {
        current.endBlock = block.index + 1;
        current.issues.push(...block.issues);
      }
      continue;
    }

    const number = mainQuestionNumber(block);
    if (number) {
      closeCurrent(block.index);
      closeUnassigned(block.index);
      const issues = [...block.issues];
      if (multipleQuestionMarkers(block.text)) {
        const reason = '同一段落疑似包含多道题';
        issues.push(reason);
        addReview(reviewItems, exam, block.index, block.index + 1, reason);
      }
      current = {
        id: `${exam.source.id}:${block.index}`,
        sourceId: exam.source.id,
        originalNumber: number,
        sectionTitle: section?.title,
        sectionType: section?.type,
        startBlock: block.index,
        endBlock: block.index + 1,
        issues,
      };
      continue;
    }

    if (current) {
      current.endBlock = block.index + 1;
      current.issues.push(...block.issues);
    } else if (block.text || block.relationshipIds.length > 0) {
      unassignedStart ??= block.index;
    }
  }

  closeCurrent(exam.blocks.length);
  closeUnassigned(exam.blocks.length);
  for (const issue of exam.issues) addReview(reviewItems, exam, 0, exam.blocks.length, issue);
  return { questions, reviewItems, answerBlocks, transcriptBlocks };
}
