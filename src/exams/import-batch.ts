import { associateAnswers, parseAnswerBlocks } from './answers';
import { classifyQuestion } from './classify';
import { groupEnglishQuestions } from './group-english';
import { groupListeningQuestions } from './listening';
import type { BatchResult, ReviewItem, UploadLike } from './model';
import { readDocx } from './read-docx';
import { renumberAllTypes } from './renumber';
import { segmentExam } from './segment';
import { associateListeningTranscripts, parseListeningTranscripts } from './transcripts';

function deduplicateReviewItems(items: ReviewItem[]): ReviewItem[] {
  const seen = new Set<string>();
  return items.filter((item) => {
    const key = JSON.stringify([item.sourceId, item.startBlock, item.endBlock, item.reason]);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

export async function importBatch(files: Iterable<UploadLike>): Promise<BatchResult> {
  const exams: BatchResult['exams'] = [];
  const questions: BatchResult['questions'] = [];
  const groups: BatchResult['groups'] = [];
  const rawAnswers: BatchResult['answers'] = [];
  const rawTranscripts: BatchResult['transcripts'] = [];
  const reviewItems: ReviewItem[] = [];
  const fileErrors: BatchResult['fileErrors'] = [];

  let index = 0;
  for (const file of files) {
    const sourceId = `source-${index + 1}`;
    index += 1;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      fileErrors.push({ fileName: file.name, message: '仅支持 .docx，请先在 Word 中另存为 .docx' });
      continue;
    }
    try {
      const buffer = await file.arrayBuffer();
      const exam = await readDocx(new Uint8Array(buffer), { id: sourceId, fileName: file.name });
      exams.push(exam);
      const segmented = segmentExam(exam);
      rawAnswers.push(...parseAnswerBlocks(exam.source.id, segmented.answerBlocks));
      rawTranscripts.push(...parseListeningTranscripts(exam.source.id, segmented.transcriptBlocks));
      const examQuestions: BatchResult['questions'] = [];
      reviewItems.push(...segmented.reviewItems);
      for (const draft of segmented.questions) {
        const classified = classifyQuestion(draft, exam.blocks.slice(draft.startBlock, draft.endBlock));
        examQuestions.push(classified);
        for (const issue of classified.issues) {
          reviewItems.push({
            id: `${classified.id}:issue:${reviewItems.length}`,
            sourceId: classified.sourceId,
            startBlock: classified.startBlock,
            endBlock: classified.endBlock,
            reason: issue,
          });
        }
        if (classified.type === 'unknown') {
          reviewItems.push({
            id: `${classified.id}:classification`,
            sourceId: classified.sourceId,
            startBlock: classified.startBlock,
            endBlock: classified.endBlock,
            reason: classified.reason,
          });
        }
      }
      const passageGrouped = groupEnglishQuestions(exam, examQuestions);
      reviewItems.push(...passageGrouped.reviewItems);
      const listeningGrouped = groupListeningQuestions(exam, passageGrouped.questions);
      questions.push(...listeningGrouped.questions);
      groups.push(...[...passageGrouped.groups, ...listeningGrouped.groups]
        .sort((a, b) => a.materialStartBlock - b.materialStartBlock));
      reviewItems.push(...listeningGrouped.reviewItems);
    } catch (error) {
      fileErrors.push({
        fileName: file.name,
        message: error instanceof Error ? error.message : '读取失败',
      });
    }
  }

  const numbered = renumberAllTypes(questions);
  const associated = associateAnswers(rawAnswers, numbered.questions, groups);
  const associatedTranscripts = associateListeningTranscripts(rawTranscripts, groups, associated.questions, exams);
  reviewItems.push(...associated.reviewItems, ...associatedTranscripts.reviewItems);
  return {
    exams,
    questions: associated.questions,
    groups,
    answers: associated.answers,
    transcripts: associatedTranscripts.transcripts,
    numberingByType: numbered.numberingByType,
    reviewItems: deduplicateReviewItems(reviewItems),
    fileErrors,
  };
}
