import type { ClassifiedQuestion, ParsedExam, QuestionGroup, ReviewItem } from './model';

interface QuestionRange {
  start: number;
  end: number;
}

export interface ListeningGroupMarker {
  index: number;
  label: string;
  start?: number;
  end?: number;
}

function normalized(text: string): string {
  return text.normalize('NFKC').replace(/[—–]/g, '-').replace(/\s+/g, ' ').trim();
}

function isListeningDescription(text: string): boolean {
  const value = normalized(text);
  return /^(?:(?:[A-Z]\)\s*)?请(?:先)?听|听力说明|听力材料说明|每段材料(?:读|播放)|此处可播放(?:相关)?音频)/.test(value)
    || /^(?:选项|听完|听独白前|独白读两遍)/.test(value)
    || /(?:试听|试音)(?:时间|题|部分|一下|环节)?/.test(value);
}

function isSeriesListeningDirection(text: string): boolean {
  const value = normalized(text).replace(/^(?:[A-Z][)）]\s*)/i, '');
  return /^(?:请)?听下面\s*[一两二三四五六七八九十0-9]+\s*段(?:材料|对话)/.test(value)
    && /每段(?:材料|对话|独白)/.test(value);
}

function questionRange(text: string): QuestionRange | undefined {
  const match = text.match(/(?:回答|作答|\((?=\s*第))\s*第?\s*(\d{1,3})(?:\s*[至到\-~、,]\s*第?\s*(\d{1,3}))?\s*(?:个小|小)?题/);
  if (!match) return undefined;
  return { start: Number(match[1]), end: Number(match[2] ?? match[1]) };
}

export function detectListeningGroupMarker(text: string, index = -1): ListeningGroupMarker | undefined {
  const trimmed = text.replace(/\s+/g, ' ').trim();
  const inline = trimmed.match(/^(?:第\s*)?[0-9０-９]{1,3}\s*(?:题|[.．、)）])\s*((?:请\s*)?听[^。！？!?]*)/);
  const label = inline?.[1].trimEnd() ?? trimmed;
  const value = normalized(label).replace(/^(?:[A-Z][)）])\s*/i, '');
  if (value.length > 360) return undefined;
  const chinese = /^(?:请\s*)?听\s*(?:下面\s*)?(?:(?:第\s*)?[一两二三四五六七八九十0-9]+\s*段\s*)?(?:对话|独白|材料|短文)/.test(value);
  const english = /^(?:Conversation|Talk|Part)\s+(?:[A-Z0-9一二三四五六七八九十]|[IVXLCDM]+|\d+|one|two|three|four|five|six|seven|eight|nine|ten)(?:\s*[:.-])?$/i.test(value);
  if (!chinese && !english && !/^听力材料[:.]?$/.test(value)) return undefined;
  return { index, label, ...questionRange(value) };
}

interface ListeningSection {
  startBlock: number;
  questions: ClassifiedQuestion[];
}

function listeningSections(exam: ParsedExam, questions: ClassifiedQuestion[]): ListeningSection[] {
  const ordered = [...questions].sort((a, b) => a.startBlock - b.startBlock);
  const titles = new Set(ordered.flatMap((question) => question.sectionTitle ? [normalized(question.sectionTitle)] : []));
  const sections: ListeningSection[] = [];
  let current: ListeningSection | undefined;
  let sectionStart: number | undefined;
  let blockIndex = 0;

  for (const question of ordered) {
    while (blockIndex < exam.blocks.length && exam.blocks[blockIndex].index < question.startBlock) {
      const block = exam.blocks[blockIndex++];
      if (titles.has(normalized(block.text))) {
        current = undefined;
        sectionStart = block.index + 1;
      }
    }

    if (question.type !== 'listening') {
      current = undefined;
      sectionStart = question.endBlock;
      continue;
    }

    if (!current) {
      current = { startBlock: Math.min(sectionStart ?? question.startBlock, question.startBlock), questions: [] };
      sections.push(current);
    }
    current.questions.push(question);
  }

  return sections;
}

function hasRange(marker: ListeningGroupMarker): marker is ListeningGroupMarker & QuestionRange {
  return marker.start !== undefined && marker.end !== undefined;
}

function groupSection(
  exam: ParsedExam,
  section: ListeningSection,
  groups: QuestionGroup[],
  reviewItems: ReviewItem[],
): void {
  const sourceId = exam.source.id;
  const { startBlock: firstSectionBlock, questions: listening } = section;
  const sectionEndBlock = listening.at(-1)!.endBlock;
  const markers = exam.blocks
    .filter((block) => block.index >= firstSectionBlock && block.index < sectionEndBlock)
    .flatMap((block) => {
      const marker = detectListeningGroupMarker(block.text, block.index);
      return marker ? [marker] : [];
    });

  const rangedMarkers = markers.filter(hasRange);
  for (const [index, marker] of rangedMarkers.entries()) {
    for (const earlier of rangedMarkers.slice(0, index)) {
      if (marker.start > earlier.end || earlier.start > marker.end) continue;
      reviewItems.push({
        id: `${sourceId}:listening:range-conflict:${earlier.index}:${marker.index}`,
        sourceId,
        startBlock: earlier.index,
        endBlock: marker.index + 1,
        reason: '听力题组题号范围冲突',
      });
    }
  }

  const addGroup = (
    members: ClassifiedQuestion[],
    materialStartBlock: number,
    materialEndBlock: number,
    label?: string,
  ) => {
    if (!members.length) return;
    const id = `${sourceId}:listening:group-${groups.length + 1}`;
    const materialBlocks = exam.blocks.slice(materialStartBlock, materialEndBlock);
    const hasListeningDescription = materialBlocks.length > 0
      && materialBlocks.every((block) => isListeningDescription(block.text));
    const needsMarkerReview = !label && !hasListeningDescription;
    const issues = needsMarkerReview ? ['未识别到独立的听力材料标记'] : [];
    groups.push({
      id,
      sourceId,
      type: 'listening',
      ...(label ? { originalLabel: label } : {}),
      materialStartBlock,
      materialEndBlock,
      questionIds: members.map((member) => member.id),
      issues,
    });
    for (const member of members) member.groupId = id;
    if (needsMarkerReview) {
      reviewItems.push({
        id: `${id}:review`,
        sourceId,
        startBlock: materialStartBlock,
        endBlock: members.at(-1)!.endBlock,
        reason: issues[0],
      });
    }
  };

  const starts = [{ index: firstSectionBlock, label: '' }, ...markers];
  let pendingDirectionStart: number | undefined;
  for (const [index, marker] of starts.entries()) {
    const nextStart = starts[index + 1]?.index ?? sectionEndBlock;
    const nearby = listening.filter((question) => question.startBlock >= marker.index && question.startBlock < nextStart);
    for (const question of nearby) question.endBlock = Math.min(question.endBlock, nextStart);

    const materialEndBlock = nearby[0]?.startBlock ?? nextStart;
    if (!marker.label) {
      addGroup(nearby, marker.index, materialEndBlock);
      continue;
    }

    const members = hasRange(marker)
      ? nearby.filter((question) => {
          const originalNumber = Number(question.originalNumber);
          return originalNumber >= marker.start && originalNumber <= marker.end;
        })
      : nearby;
    if (members.length === 0) {
      const markerText = exam.blocks[marker.index]?.text ?? '';
      if (!hasRange(marker) && isSeriesListeningDirection(markerText)) {
        pendingDirectionStart ??= marker.index;
        continue;
      }
      reviewItems.push({
        id: `${sourceId}:listening:${hasRange(marker) ? 'unmatched-range' : 'orphan-marker'}:${marker.index}`,
        sourceId,
        startBlock: marker.index,
        endBlock: Math.max(materialEndBlock, marker.index + 1),
        reason: hasRange(marker) ? '听力材料标记的题号范围未匹配到小题' : '听力材料标记后未找到可关联的小题',
      });
    }
    addGroup(members, pendingDirectionStart ?? marker.index, materialEndBlock, marker.label);
    pendingDirectionStart = undefined;

    const unclaimed = nearby.filter((question) => !members.includes(question));
    if (unclaimed.length) addGroup(unclaimed, unclaimed[0].startBlock, unclaimed[0].startBlock);
  }
}

export function groupListeningQuestions(
  exam: ParsedExam,
  inputQuestions: ClassifiedQuestion[],
): {
  groups: QuestionGroup[];
  questions: ClassifiedQuestion[];
  reviewItems: ReviewItem[];
} {
  const questions = inputQuestions.map((question) => ({ ...question, issues: [...question.issues] }));
  const groups: QuestionGroup[] = [];
  const reviewItems: ReviewItem[] = [];

  for (const section of listeningSections(exam, questions)) {
    groupSection(exam, section, groups, reviewItems);
  }

  return { groups, questions, reviewItems };
}
