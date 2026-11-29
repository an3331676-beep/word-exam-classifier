import { detectPassageLabel } from './group-english';
import { detectListeningGroupMarker } from './listening';
import type {
  AnswerItem,
  Block,
  ClassifiedQuestion,
  QuestionGroup,
  ReviewItem,
  StandaloneBlockQuestionType,
} from './model';

function normalized(value: string | undefined): string {
  return (value ?? '').normalize('NFKC').replace(/\s+/g, ' ').trim().toLowerCase();
}

const WRITING_ANSWER_HEADING_RE =
  /^(?:[一二三四五六七八九十]+[、.\s]*)?(?:书面表达|英语写作|写作|作文|参考范文|范文|One possible version|Possible version)(?:$|[\s:：。（(])/i;
const SEVEN_OF_FIVE_ANSWER_HEADING_RE =
  /^(?:[一二三四五六七八九十]+[、.\s]*)?(?:阅读七选五|七选五|补全短文|还原短文|补全对话)(?:$|[\s:：。（(])/;
const RANGE_ANSWER_RE = /^(\d{1,3})\s*[-–—~～]\s*(\d{1,3})(?:\s*[.、:：)\s]\s*|\s+)(.*)$/;

export function parseAnswerBlocks(sourceId: string, blocks: Block[]): AnswerItem[] {
  const answers: AnswerItem[] = [];
  let activeGroupLabel: string | undefined;
  let activeStandaloneTarget: StandaloneBlockQuestionType | undefined;
  let activeWritingAnswer: AnswerItem | undefined;

  const closeWritingAnswer = () => {
    if (!activeWritingAnswer) return;
    answers.push(activeWritingAnswer);
    activeWritingAnswer = undefined;
  };

  for (const block of blocks) {
    const text = block.text.trim();
    if (!text && block.relationshipIds.length === 0) continue;

    if (WRITING_ANSWER_HEADING_RE.test(text)) {
      closeWritingAnswer();
      activeGroupLabel = undefined;
      activeStandaloneTarget = 'writing';
      const isPureHeading = text.length <= 24 && !/(?:One possible version|Possible version)[:：]\s*\S/i.test(text);
      if (!isPureHeading) {
        activeWritingAnswer = {
          id: `${sourceId}:answer:${block.index}:${answers.length + 1}`,
          sourceId,
          targetSectionType: 'writing',
          text,
          startBlock: block.index,
          endBlock: block.index + 1,
          issues: [...block.issues],
        };
      }
      continue;
    }

    if (SEVEN_OF_FIVE_ANSWER_HEADING_RE.test(text) && text.length <= 40) {
      closeWritingAnswer();
      activeGroupLabel = text;
      activeStandaloneTarget = 'seven_choose_five';
      continue;
    }

    const label = detectPassageLabel(text) ?? detectListeningGroupMarker(text)?.label;
    if (label) {
      closeWritingAnswer();
      activeGroupLabel = label;
      activeStandaloneTarget = undefined;
      continue;
    }

    if (activeStandaloneTarget === 'writing') {
      const match = text.match(/^(\d{1,3})\s*[.、)）]\s*/);
      if (!activeWritingAnswer) {
        activeWritingAnswer = {
          id: `${sourceId}:answer:${block.index}:${answers.length + 1}`,
          sourceId,
          ...(match && Number(match[1]) >= 30 ? { originalNumber: match[1] } : {}),
          targetSectionType: 'writing',
          text,
          startBlock: block.index,
          endBlock: block.index + 1,
          issues: [...block.issues],
        };
      } else {
        activeWritingAnswer.text = `${activeWritingAnswer.text}\n${text}`;
        activeWritingAnswer.endBlock = block.index + 1;
        activeWritingAnswer.issues.push(...block.issues);
      }
      continue;
    }

    const rangeMatch = text.match(RANGE_ANSWER_RE);
    if (rangeMatch) {
      const start = Number(rangeMatch[1]);
      const end = Number(rangeMatch[2]);
      if (end > start && end - start <= 10) {
        answers.push({
          id: `${sourceId}:answer:${block.index}:${answers.length + 1}`,
          sourceId,
          slotRange: [start, end],
          ...(activeStandaloneTarget ? { targetSectionType: activeStandaloneTarget } : {}),
          text,
          startBlock: block.index,
          endBlock: block.index + 1,
          ...(activeGroupLabel ? { groupLabel: activeGroupLabel } : {}),
          issues: [...block.issues],
        });
        continue;
      }
    }

    const match = text.match(/^(\d{1,3})\s*[.、)）]\s*/);
    answers.push({
      id: `${sourceId}:answer:${block.index}:${answers.length + 1}`,
      sourceId,
      ...(match ? { originalNumber: match[1] } : {}),
      ...(activeStandaloneTarget ? { targetSectionType: activeStandaloneTarget } : {}),
      text,
      startBlock: block.index,
      endBlock: block.index + 1,
      ...(activeGroupLabel ? { groupLabel: activeGroupLabel } : {}),
      issues: [...block.issues],
    });
  }

  closeWritingAnswer();

  const byKey = new Map<string, AnswerItem[]>();
  for (const answer of answers) {
    if (!answer.originalNumber) continue;
    const key = `${normalized(answer.groupLabel)}|${answer.originalNumber}`;
    const values = byKey.get(key) ?? [];
    values.push(answer);
    byKey.set(key, values);
  }
  for (const values of byKey.values()) {
    if (values.length < 2) continue;
    for (const answer of values) answer.issues.push('答案编号重复');
  }
  return answers;
}

export function associateAnswers(
  inputAnswers: AnswerItem[],
  inputQuestions: ClassifiedQuestion[],
  groups: QuestionGroup[],
): { answers: AnswerItem[]; questions: ClassifiedQuestion[]; reviewItems: ReviewItem[] } {
  const answers = inputAnswers.map((answer) => ({ ...answer, issues: [...answer.issues] }));
  const questions = inputQuestions.map((question) => ({
    ...question,
    issues: [...question.issues],
    ...(question.answerIds ? { answerIds: [...question.answerIds] } : {}),
  }));
  const groupById = new Map(groups.map((group) => [group.id, group]));
  const numberedExactMatches: Array<{ answer: AnswerItem; candidates: ClassifiedQuestion[] }> = [];
  const labelOnlyMatches: typeof numberedExactMatches = [];
  const remainingAnswers: typeof numberedExactMatches = [];

  const linkMultiAnswer = (answer: AnswerItem, question: ClassifiedQuestion) => {
    answer.questionId = question.id;
    question.answerId ??= answer.id;
    question.answerIds ??= [];
    if (!question.answerIds.includes(answer.id)) question.answerIds.push(answer.id);
  };

  for (const answer of answers) {
    if (answer.issues.includes('答案编号重复')) {
      remainingAnswers.push({ answer, candidates: [] });
      continue;
    }

    if (answer.targetSectionType === 'writing') {
      const writingCandidates = questions.filter(
        (question) => question.sourceId === answer.sourceId
          && question.type === 'writing'
          && (!answer.originalNumber || !question.originalNumber || question.originalNumber === answer.originalNumber),
      );
      if (writingCandidates.length === 1) {
        linkMultiAnswer(answer, writingCandidates[0]);
        continue;
      }
      remainingAnswers.push({ answer, candidates: writingCandidates });
      continue;
    }

    if (answer.slotRange) {
      const [start, end] = answer.slotRange;
      const rangeCandidates = questions.filter((question) => {
        if (question.sourceId !== answer.sourceId || question.type !== 'seven_choose_five') return false;
        const slots = (question.slotNumbers ?? []).map(Number);
        return slots.length > 0 && slots.every((slot) => slot >= start && slot <= end);
      });
      if (rangeCandidates.length === 1) {
        linkMultiAnswer(answer, rangeCandidates[0]);
        continue;
      }
      remainingAnswers.push({ answer, candidates: rangeCandidates });
      continue;
    }

    const candidates = questions.filter(
      (question) => question.sourceId === answer.sourceId
        && (!answer.originalNumber || question.originalNumber === answer.originalNumber),
    );

    if (candidates.length === 0 && answer.originalNumber) {
      const sevenOfFiveCandidates = questions.filter(
        (question) => question.sourceId === answer.sourceId
          && question.type === 'seven_choose_five'
          && (question.slotNumbers ?? []).includes(answer.originalNumber!),
      );
      if (sevenOfFiveCandidates.length === 1) {
        linkMultiAnswer(answer, sevenOfFiveCandidates[0]);
        continue;
      }
    }

    if (!answer.groupLabel) {
      remainingAnswers.push({ answer, candidates });
      continue;
    }

    const expected = normalized(answer.groupLabel);
    const labeledCandidates = candidates.filter((question) => {
      const group = question.groupId ? groupById.get(question.groupId) : undefined;
      return normalized(group?.originalLabel) === expected;
    });
    if (labeledCandidates.length) {
      const matches = answer.originalNumber ? numberedExactMatches : labelOnlyMatches;
      matches.push({ answer, candidates: labeledCandidates });
      continue;
    }

    const canMatchByNumber = answer.originalNumber
      && candidates.length === 1
      && candidates[0].type === 'listening'
      && detectListeningGroupMarker(answer.groupLabel);
    remainingAnswers.push({ answer, candidates: canMatchByNumber ? candidates : [] });
  }

  const matched = new Set<string>(
    questions
      .filter((question) => question.type !== 'seven_choose_five' && Boolean(question.answerId))
      .map((question) => question.id),
  );
  const reviewByAnswer = new Map<AnswerItem, ReviewItem>();
  for (const { answer, candidates } of [...numberedExactMatches, ...labelOnlyMatches, ...remainingAnswers]) {
    const available = candidates.filter((question) => !matched.has(question.id));
    if (available.length === 1 || (!answer.originalNumber && available.length > 0)) {
      const question = available[0];
      answer.questionId = question.id;
      question.answerId = answer.id;
      matched.add(question.id);
      continue;
    }

    const reason = answer.issues.includes('答案编号重复') ? '答案编号重复' : '答案无法唯一关联到小题';
    if (!answer.issues.includes(reason)) answer.issues.push(reason);
    reviewByAnswer.set(answer, {
      id: `${answer.id}:review`,
      sourceId: answer.sourceId,
      startBlock: answer.startBlock,
      endBlock: answer.endBlock,
      reason,
    });
  }
  const reviewItems = answers.map((answer) => reviewByAnswer.get(answer)).filter((item) => item !== undefined);
  return { answers, questions, reviewItems };
}
