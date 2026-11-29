import type { Block } from './model';

const MIXED_ANSWER_RE = /(?:参考答案|One possible version|Possible version)/i;

export function validateWritingBlocks(blocks: Block[]): string[] {
  const nonEmpty = blocks.filter((block) => block.text.trim() || block.kind === 'table' || block.relationshipIds.length > 0);
  if (nonEmpty.length === 0) {
    return ['已识别栏目标题，但未提取到完整题目内容，请核对边界'];
  }

  const hasVisualOrTable = nonEmpty.some((block) => block.kind === 'table' || block.relationshipIds.length > 0);
  const fullText = nonEmpty.map((block) => block.text.trim()).join('\n');
  const issues: string[] = [];

  if (fullText.length < 15 && !hasVisualOrTable) {
    issues.push('写作任务边界不够明确，请核对是否遗漏要求或混入其他内容');
  }
  if (MIXED_ANSWER_RE.test(fullText)) {
    issues.push('写作任务边界不够明确，疑似混入参考答案或范文，请核对');
  }
  return issues;
}
