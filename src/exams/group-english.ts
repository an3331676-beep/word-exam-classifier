import { isPassageQuestionType } from './model';
import type { ClassifiedQuestion, PassageQuestionType, ParsedExam, QuestionGroup, ReviewItem } from './model';

interface PassageMarker {
  index: number;
  label: string;
}

function normalized(text: string): string {
  return text.normalize('NFKC').replace(/\s+/g, ' ').trim();
}

export function detectPassageLabel(text: string, allowBareLetter = false): string | undefined {
  const value = normalized(text);
  if (value.length > 40) return undefined;
  if (/^(?:Passage|Text)\s+[A-Z0-9一二三四五六七八九十]+(?:\s*[:：.-])?$/i.test(value)) return value;
  if (/^第\s*[一二三四五六七八九十0-9]+\s*篇(?:\s*[:：.-])?$/.test(value)) return value;
  if (/^[A-ZＡ-Ｚ]\s*篇(?:\s*[:：.-])?$/i.test(value)) return value;
  if (allowBareLetter && /^[A-D]$/i.test(value)) return value.toUpperCase();
  return undefined;
}

function findSectionStart(exam: ParsedExam, questions: ClassifiedQuestion[]): number {
  const first = questions[0];
  const title = normalized(first.sectionTitle ?? '');
  if (!title) return first.startBlock;

  let result = first.startBlock;
  for (const block of exam.blocks) {
    if (block.index >= first.startBlock) break;
    if (normalized(block.text) === title) result = block.index;
  }
  return result;
}

function groupType(
  exam: ParsedExam,
  allQuestions: ClassifiedQuestion[],
  type: PassageQuestionType,
  questionById: Map<string, ClassifiedQuestion>,
): QuestionGroup[] {
  const questions = allQuestions
    .filter((question) => question.type === type)
    .sort((a, b) => a.startBlock - b.startBlock);
  if (questions.length === 0) return [];

  const sectionStart = findSectionStart(exam, questions);
  const finalEnd = Math.max(...questions.map((question) => question.endBlock));
  const markers: PassageMarker[] = exam.blocks
    .filter((block) => block.index > sectionStart && block.index <= questions.at(-1)!.startBlock)
    .flatMap((block) => {
      const label = detectPassageLabel(block.text, true);
      return label ? [{ index: block.index, label }] : [];
    });

  const starts: PassageMarker[] = [];
  if (markers.length === 0 || markers[0].index > questions[0].startBlock) {
    starts.push({ index: sectionStart + 1, label: '' });
  }
  starts.push(...markers);

  const groups: QuestionGroup[] = [];
  for (let index = 0; index < starts.length; index += 1) {
    const marker = starts[index];
    const nextStart = starts[index + 1]?.index ?? finalEnd;
    const members = questions.filter((question) => {
      const afterStart = marker.label ? question.startBlock > marker.index : question.startBlock >= marker.index;
      return afterStart && question.startBlock < nextStart;
    });
    if (members.length === 0) continue;

    const id = `${exam.source.id}:${type}:group-${groups.length + 1}`;
    const materialEndBlock = members[0].startBlock;
    const group: QuestionGroup = {
      id,
      sourceId: exam.source.id,
      type,
      ...(marker.label ? { originalLabel: marker.label } : {}),
      materialStartBlock: marker.index,
      materialEndBlock,
      questionIds: members.map((question) => question.id),
      issues: materialEndBlock <= marker.index ? ['未识别到独立的文章正文'] : [],
    };
    groups.push(group);

    for (const member of members) {
      const output = questionById.get(member.id)!;
      output.groupId = id;
      if (output.endBlock > nextStart) output.endBlock = nextStart;
    }
  }

  return groups;
}

function missingReadingNumberReviews(exam: ParsedExam, questions: ClassifiedQuestion[]): ReviewItem[] {
  const numberedQuestions = questions
    .filter((question) => question.sourceId === exam.source.id
      && question.type === 'reading'
      && /^\d{1,3}$/.test(question.originalNumber))
    .sort((a, b) => Number(a.originalNumber) - Number(b.originalNumber));
  const reviewItems: ReviewItem[] = [];

  for (let index = 1; index < numberedQuestions.length; index += 1) {
    const previous = numberedQuestions[index - 1];
    const next = numberedQuestions[index];
    const previousNumber = Number(previous.originalNumber);
    const nextNumber = Number(next.originalNumber);
    if (nextNumber <= previousNumber + 1) continue;

    for (let missingNumber = previousNumber + 1; missingNumber < nextNumber; missingNumber += 1) {
      const previousContextBlock = Math.max(previous.startBlock, previous.endBlock - 1);
      reviewItems.push({
        id: `${exam.source.id}:reading-gap:${previous.id}:${next.id}:${missingNumber}`,
        sourceId: exam.source.id,
        startBlock: Math.min(previousContextBlock, next.startBlock),
        endBlock: Math.max(previous.endBlock, next.startBlock + 1),
        reason: `原卷题号疑似缺失${missingNumber}`,
      });
    }
  }

  return reviewItems;
}

export function groupEnglishQuestions(
  exam: ParsedExam,
  questions: ClassifiedQuestion[],
): { groups: QuestionGroup[]; questions: ClassifiedQuestion[]; reviewItems: ReviewItem[] } {
  const outputQuestions = questions.map((question) => ({ ...question, issues: [...question.issues] }));
  const questionById = new Map(outputQuestions.map((question) => [question.id, question]));
  const passageTypes = outputQuestions
    .map((question) => question.type)
    .filter(isPassageQuestionType);
  const types = [...new Set(passageTypes)];
  const groups = types.flatMap((type) => groupType(exam, outputQuestions, type, questionById));
  const reviewItems = missingReadingNumberReviews(exam, outputQuestions);
  return { groups, questions: outputQuestions, reviewItems };
}
