import type { ClassifiedQuestion, EnglishQuestionType, QuestionGroup } from '../exams/model';

export const groupLabels: Record<EnglishQuestionType, string> = {
  reading: '阅读',
  cloze: '完形',
  listening: '听力',
};

function escapeHtml(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

export function renderGroupView(options: {
  group: QuestionGroup;
  groupIndex: number;
  questions: ClassifiedQuestion[];
  hasTranscript?: boolean;
  renderMaterial: () => string;
  renderQuestion: (question: ClassifiedQuestion) => string;
}): string {
  const { group, groupIndex, questions, hasTranscript, renderMaterial, renderQuestion } = options;
  const label = groupLabels[group.type];
  const listening = group.type === 'listening';
  const materialLabel = listening ? '听力说明 / 材料' : '文章材料';
  const transcriptBadge = listening
    ? `<em class="transcript-status">${hasTranscript ? '已匹配听力原文' : '未匹配听力原文'}</em>`
    : '';
  return `<article class="passage-card${listening ? ' passage-listening' : ''}" data-group-id="${escapeHtml(group.id)}">
    <header class="passage-head">
      <div><span>${label} ${groupIndex + 1}</span>${group.originalLabel ? `<small>${escapeHtml(group.originalLabel)}</small>` : ''}</div>
      <div class="passage-details"><b>${questions.length} 个小题</b>${transcriptBadge}</div>
    </header>
    <section class="passage-material">
      <div class="passage-label">${materialLabel}</div>
      ${renderMaterial()}
    </section>
    <div class="passage-question-list">${questions.map(renderQuestion).join('')}</div>
  </article>`;
}
