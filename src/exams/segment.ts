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
  { pattern: /^(?:填空题|选词填空|词汇运用|短文填空|语法填空|单词拼写|首字母填空)(?:$|[\s。\.（(:，,])/, type: 'fill' },
  { pattern: /^(?:英语)?阅读理解(?:$|[。\.（(:，,]|\s+(?:共|本大题|\d))/, type: 'reading' },
  { pattern: /^Reading Comprehension(?:$|[\s（(:，,])/i, type: 'reading' },
  { pattern: /^(?:英语)?(?:完形|完型)填空(?:$|[\s。\.（(:，,])/, type: 'cloze' },
  { pattern: /^(?:Cloze Test|完形阅读)(?:$|[\s（(:，,])/i, type: 'cloze' },
  { pattern: /^(?:阅读七选五|七选五|补全短文|还原短文|补全对话)(?:$|[\s。\.（(:，,])/, type: 'seven_choose_five' },
  { pattern: /^(?:书面表达|英语写作|写作|作文)(?:$|[。\.（(:，,]|\s+(?:共|本大题|\d))/, type: 'writing' },
  { pattern: /^(?:Writing|Composition)(?:$|[\s.:（(,])/i, type: 'writing' },
  { pattern: /^(?:解答题|计算题|证明题|综合题)(?:$|[\s。\.（(:，,])/, type: 'solution' },
  {
    pattern: /^(?:判断题|实验题|作图题|连线题|阅读题|完成句子|句型转换|翻译题|任务型阅读|阅读表达|阅读回答问题|语音题|连词成句)(?:$|[\s。\.（(:，,])/,
    type: 'unsupported',
  },
];

const SEVEN_OF_FIVE_INSTRUCTION_RE = /(?:从.*(?:七|7)个选项中.*(?:选出?|选择).*(?:五|5)个|七选五)/;
const WORD_BANK_INSTRUCTION_RE = /(?:word\s*bank|(?:用|从).{0,24}方框(?:内|中).{0,28}(?:所给|给出|提供)?.{0,12}(?:词|单词|词语).{0,45}(?:适当|正确)形式.{0,16}填空|从方框(?:内|中).{0,35}(?:选(?:择|出)|挑选).{0,35}(?:词|单词|词语)|(?:每(?:个)?词限用一次|每空一词))/i;
const DIALOGUE_LINE_RE = /^[A-Z]\s*(?:\([^)]+\))?\s*[:：]/;
const LISTENING_PROMPT_RE = /^(?:(?:[A-Z]\)\s*)?请(?:先)?听(?:下面|第|短文|对话)|请听音频|每段材料(?:读|播放).{0,12}(?:两|二|\d)遍|此处可播放(?:相关)?音频|(?:listen|you will hear)\b)/i;
const AUDITION_RE = /(?:现在是|现在为|下面是)?(?:试听|试音)(?:时间|题|部分|一下|环节)?/;
const FORMAL_LISTENING_START_RE = /(?:现在开始正式考试|正式考试开始|试听结束|试音结束|听力测试现在开始)/;
const DIALOGUE_PREAMBLE_RE = /(?:补全对话|完成对话|请阅读.{0,12}对话|阅读下面.{0,12}对话|根据.{0,12}对话内容|(?:are|is) talking|talking (?:on|at|about)|[A-Z][a-z]+\s+and\s+[A-Z][a-z]+|\b[A-Z]\s*=\s*[A-Z])/i;
const CHOICE_INSTRUCTION_RE = /(?:请阅读下面各小题|从题中所给的?[A-D、,，、和\s]+(?:选项|答案)|选出(?:最佳|正确)答案)/;
const CHOICE_INSTRUCTION_CONTINUATION_RE = /^(?:项[，,.。]|并在答题卡|上将该项|涂黑|请在答题卡)/;
const PREFACE_INSTRUCTION_RE = /^(?:说明\s*[:：]?|(?:姓名|准考证号|班级|学校)\s*[:：]?|(?:\d{1,3}\s*[.、]\s*)?(?:本试题卷|全卷).{0,40}(?:满分|考试时间|答题卡)|(?:\d{1,3}\s*[.、]\s*)?(?:请按试题序号|答案请写在|答在试题卷))/;

function normalize(text: string): string {
  return text.normalize('NFKC').replaceAll('．', '.').replaceAll('，', ',').replaceAll('：', ':').replace(/\s+/g, ' ').trim();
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
        type: 'fill',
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

function mainQuestionNumber(block: Block, allowBareSpace = false): string | undefined {
  if (block.number?.level === 0) return String(block.number.value);
  const text = normalize(block.text);
  const match = text.match(new RegExp(
    `^(?:[（(]\\s*[)）]\\s*)?(?:第\\s*)?(\\d{1,3})(?:\\s*题|\\s*[.、)]\\s*${allowBareSpace ? '|\\s+(?=[A-Z(])' : ''})`,
  ));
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

function isListeningDescription(block: Block): boolean {
  const text = normalize(block.text);
  return !text || LISTENING_PROMPT_RE.test(text) || FORMAL_LISTENING_START_RE.test(text)
    || /^(?:听力说明|听力材料说明|选项|听完|听独白前|独白读两遍)/.test(text);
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
  let pendingQuestionStartBlock: number | undefined;
  let inAudition = false;
  let auditionExampleAnswered = false;
  let auditionSkippedBlocks = 0;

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

  const closeUnassigned = (endBlock: number, followedByQuestion = false) => {
    if (unassignedStart === undefined || unassignedStart >= endBlock) return;
    const blocks = exam.blocks.slice(unassignedStart, endBlock);
    const isCoverOrExamNote = section === undefined;
    const isPassageMaterial = section?.type === 'reading' || section?.type === 'cloze';
    const isListeningInstruction = section?.type === 'listening' && blocks.every(isListeningDescription);
    const isChoiceInstruction = section?.type === 'choice'
      && blocks.some((block) => CHOICE_INSTRUCTION_RE.test(normalize(block.text)))
      && blocks.every((block) => {
        const text = normalize(block.text);
        return CHOICE_INSTRUCTION_RE.test(text) || CHOICE_INSTRUCTION_CONTINUATION_RE.test(text);
      });
    if (isChoiceInstruction) {
      if (followedByQuestion) {
        pendingQuestionStartBlock = unassignedStart;
      } else {
        addReview(reviewItems, exam, unassignedStart, endBlock, '已识别选择题栏目说明，但未找到后续题目');
      }
    } else if (!isCoverOrExamNote && !isPassageMaterial && !isListeningInstruction) {
      addReview(reviewItems, exam, unassignedStart, endBlock, '内容没有可靠的主问题题号');
    }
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

    if (inAudition) {
      const text = normalize(block.text);
      const nextSection = sectionMatch(block);
      const isAuditionAnswer = /^(?:(?:试听|试音)(?:题)?答案|示例答案|(?:正确)?答案)\s*(?:是|为|[:：])/i.test(text);
      const isUnambiguousFormalStart = FORMAL_LISTENING_START_RE.test(text)
        || LISTENING_PROMPT_RE.test(text)
        || (nextSection !== undefined && nextSection.type !== 'listening');
      const isFormalNumberedQuestion = mainQuestionNumber(block, true) !== undefined
        && (auditionExampleAnswered || auditionSkippedBlocks >= 4);
      if (isUnambiguousFormalStart || isFormalNumberedQuestion) {
        inAudition = false;
        auditionExampleAnswered = false;
        auditionSkippedBlocks = 0;
      } else {
        if (isAuditionAnswer) auditionExampleAnswered = true;
        auditionSkippedBlocks += 1;
        continue;
      }
    }
    if (section?.type === 'listening' && AUDITION_RE.test(normalize(block.text))) {
      closeCurrent(block.index);
      closeUnassigned(block.index);
      inAudition = true;
      auditionExampleAnswered = false;
      auditionSkippedBlocks = 0;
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
      } else if (nextSection.type === 'fill' && nextSection.isInstruction) {
        current = {
          ...startStandaloneDraft(block, nextSection),
          isPassageExercise: true,
        };
      } else if (isStandaloneBlockQuestionType(nextSection.type)) {
        pendingStandaloneHeadingBlock = block;
      }
      continue;
    }

    const trimmed = block.text.trim();

    if (section?.type === 'choice' && LISTENING_PROMPT_RE.test(trimmed)) {
      closeCurrent(block.index);
      closeUnassigned(block.index);
      section = { title: trimmed, type: 'listening' };
      continue;
    }

    if (current?.isPassageExercise) {
      current.endBlock = block.index + 1;
      current.issues.push(...block.issues);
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
        let dialogueStart = block.index;
        while (dialogueStart > current.startBlock) {
          const previous = exam.blocks[dialogueStart - 1];
          if (!DIALOGUE_PREAMBLE_RE.test(normalize(previous.text))) break;
          dialogueStart -= 1;
        }
        if (dialogueStart === block.index) {
          addReview(
            reviewItems,
            exam,
            block.index,
            block.index + 1,
            '检测到补全对话正文但缺少前置场景说明或栏目指令，请核对',
          );
        }
        closeCurrent(dialogueStart);
        section = { title: '补全对话（无前置标题）', type: 'seven_choose_five', subType: 'dialogue_7_of_5' };
        current = startStandaloneDraft(exam.blocks[dialogueStart], section);
        current.endBlock = block.index + 1;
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

    if (!section && PREFACE_INSTRUCTION_RE.test(normalize(block.text))) continue;

    const number = mainQuestionNumber(
      block,
      section?.type === 'listening' || section?.type === 'reading',
    );
    if (number) {
      closeCurrent(block.index);
      closeUnassigned(block.index, true);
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
        startBlock: pendingQuestionStartBlock ?? block.index,
        endBlock: block.index + 1,
        issues,
      };
      pendingQuestionStartBlock = undefined;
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
