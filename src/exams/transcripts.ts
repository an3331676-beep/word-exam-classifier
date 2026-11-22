import { detectListeningGroupMarker } from './listening';
import type {
  Block,
  ClassifiedQuestion,
  ListeningTranscript,
  ParsedExam,
  QuestionGroup,
  ReviewItem,
} from './model';

type TranscriptDraft = Omit<ListeningTranscript, 'id'>;

export function parseListeningTranscripts(sourceId: string, blocks: Block[]): ListeningTranscript[] {
  const drafts: TranscriptDraft[] = [];
  let runStart = 0;
  for (const [index, block] of blocks.entries()) {
    if (blocks[index + 1]?.index === block.index + 1) continue;
    drafts.push(...parseTranscriptRun(sourceId, blocks.slice(runStart, index + 1)));
    runStart = index + 1;
  }
  return drafts.map((draft, index) => ({
    ...draft,
    id: `${sourceId}:transcript:${index + 1}`,
  }));
}

function parseTranscriptRun(sourceId: string, blocks: Block[]): TranscriptDraft[] {
  const lastBlock = blocks.at(-1);
  if (!lastBlock) return [];

  const markers = blocks.flatMap((block) => {
    const marker = detectListeningGroupMarker(block.text, block.index);
    return marker ? [marker] : [];
  });
  const endBlock = lastBlock.index + 1;
  const firstMarker = markers[0]?.index ?? endBlock;
  const hasUnmarkedContent = blocks.some((block) => block.index < firstMarker
    && (block.text.trim() || block.relationshipIds.length || block.hasFormula || block.kind === 'table'));
  const starts = !markers.length || hasUnmarkedContent
    ? [{ index: blocks[0].index, label: undefined }, ...markers]
    : markers;

  return starts.map((marker, index) => ({
    sourceId,
    ...(marker.label ? { originalLabel: marker.label } : {}),
    startBlock: marker.index,
    endBlock: starts[index + 1]?.index ?? endBlock,
    issues: marker.label ? [] : ['听力原文缺少题组标记'],
  }));
}

function normalizeLabel(label?: string): string {
  return (label ?? '').normalize('NFKC').replace(/\s+/g, ' ').trim().toLowerCase();
}

function assignUniqueGroups(
  candidates: Map<ListeningTranscript, QuestionGroup[]>,
  claimed: Set<string>,
): void {
  const proposed = new Map<string, ListeningTranscript[]>();
  for (const [transcript, groups] of candidates) {
    if (groups.length !== 1 || claimed.has(groups[0].id)) continue;
    const groupId = groups[0].id;
    const matches = proposed.get(groupId) ?? [];
    matches.push(transcript);
    proposed.set(groupId, matches);
  }

  for (const [groupId, matches] of proposed) {
    if (matches.length !== 1) continue;
    matches[0].groupId = groupId;
    claimed.add(groupId);
  }
}

export function associateListeningTranscripts(
  input: ListeningTranscript[],
  groups: QuestionGroup[],
  questions: ClassifiedQuestion[],
  exams: ParsedExam[],
): { transcripts: ListeningTranscript[]; reviewItems: ReviewItem[] } {
  const transcripts = input.map((item) => {
    const transcript = { ...item, issues: [...item.issues] };
    delete transcript.groupId;
    return transcript;
  });
  const examById = new Map(exams.map((exam) => [exam.source.id, exam]));
  const questionById = new Map(questions.map((question) => [question.id, question]));
  const reviewItems: ReviewItem[] = [];

  for (const sourceId of new Set(transcripts.map((item) => item.sourceId))) {
    const sourceTranscripts = transcripts.filter((item) => item.sourceId === sourceId)
      .sort((a, b) => a.startBlock - b.startBlock);
    const sourceGroups = groups.filter((group) => group.sourceId === sourceId && group.type === 'listening')
      .sort((a, b) => a.materialStartBlock - b.materialStartBlock);
    const exact = new Map<ListeningTranscript, QuestionGroup[]>();
    const ranges = new Map<ListeningTranscript, QuestionGroup[]>();
    const claimed = new Set<string>();

    for (const transcript of sourceTranscripts) {
      const label = normalizeLabel(transcript.originalLabel);
      const matches = label ? sourceGroups.filter((group) => normalizeLabel(group.originalLabel) === label) : [];
      if (matches.length) {
        exact.set(transcript, matches);
        continue;
      }

      const firstText = examById.get(sourceId)?.blocks.find((block) => block.index === transcript.startBlock)?.text;
      const marker = detectListeningGroupMarker(transcript.originalLabel ?? firstText ?? '');
      const { start, end } = marker ?? {};
      if (start === undefined || end === undefined) continue;
      const rangeMatches = sourceGroups.filter((group) => group.questionIds.some((id) => {
        const question = questionById.get(id);
        const number = Number(question?.originalNumber);
        return question?.sourceId === sourceId && number >= start && number <= end;
      }));
      if (rangeMatches.length) ranges.set(transcript, rangeMatches);
    }

    assignUniqueGroups(exact, claimed);
    assignUniqueGroups(ranges, claimed);

    if (sourceTranscripts.length !== sourceGroups.length
      || sourceTranscripts.some((item) => item.issues.length)
      || sourceGroups.some((group) => group.issues.length)) {
      continue;
    }
    for (const [index, transcript] of sourceTranscripts.entries()) {
      const group = sourceGroups[index];
      if (exact.has(transcript) || ranges.has(transcript) || claimed.has(group.id)) continue;
      transcript.groupId = group.id;
      claimed.add(group.id);
    }
  }

  const reason = '听力原文无法唯一关联到题组';
  for (const transcript of transcripts) {
    if (transcript.groupId) continue;
    if (!transcript.issues.includes(reason)) transcript.issues.push(reason);
    reviewItems.push({
      id: `${transcript.id}:review`,
      sourceId: transcript.sourceId,
      startBlock: transcript.startBlock,
      endBlock: transcript.endBlock,
      reason,
    });
  }

  return { transcripts, reviewItems };
}
