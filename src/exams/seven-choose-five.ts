import type { Block, SevenChooseFiveSubType } from './model';

export interface SevenChooseFiveMetadata {
  subType: SevenChooseFiveSubType;
  slotNumbers: string[];
  optionLabels: string[];
  textboxOptionCount: number;
  issues: string[];
}

const DIALOGUE_HINT_RE = /(?:补全对话|阅读下面对话|根据对话内容|情景交际)/;
const DIALOGUE_LINE_RE = /^[A-Z]\s*(?:\([^)]+\))?\s*[:：]/m;

export function detectSevenChooseFiveSubType(text: string): SevenChooseFiveSubType {
  if (DIALOGUE_HINT_RE.test(text) || DIALOGUE_LINE_RE.test(text)) {
    return 'dialogue_7_of_5';
  }
  return 'reading_7_of_5';
}

function countTextboxParagraphs(xml: string): number {
  const matches = xml.match(/<(?:w:)?txbxContent\b[\s\S]*?<\/(?:w:)?txbxContent>/g);
  if (!matches) return 0;
  let total = 0;
  for (const content of matches) {
    const paragraphs = content.match(/<(?:w:)?p(?:\s|>)/g);
    total += paragraphs?.length ?? 0;
  }
  return total;
}

export function extractSevenChooseFiveMetadata(
  blocks: Block[],
  hintSubType?: SevenChooseFiveSubType,
): SevenChooseFiveMetadata {
  const nonEmptyBlocks = blocks.filter((block) => block.text.trim() || block.relationshipIds.length > 0);
  const fullText = nonEmptyBlocks.map((block) => block.text.trim()).filter(Boolean).join('\n');
  const subType = hintSubType ?? detectSevenChooseFiveSubType(fullText);

  const slotNumbers: string[] = [];
  const addSlot = (value?: string) => {
    if (!value) return;
    if (!slotNumbers.includes(value)) slotNumbers.push(value);
  };

  const explicitSlotRe =
    /(?:_{2,}\s*(\d{1,3})\s*_{2,}|(?:^|[\s:：.])(\d{2,3})\s*_{2,}|[（(](\d{2,3})[)）]|(?:^|\n)[A-Z]\s*(?:\([^)]+\))?\s*[:：][^0-9\n]{0,30}?(\d{2,3})(?=\s|$|[,.!?]))/gm;
  for (const match of fullText.matchAll(explicitSlotRe)) {
    addSlot(match[1] ?? match[2] ?? match[3] ?? match[4]);
  }

  if (slotNumbers.length < 5) {
    for (const match of fullText.matchAll(/(?:^|\s)(\d{2})(?=\s|$|[,.!?])/gm)) {
      const value = Number(match[1]);
      if (value >= 50 && value <= 95) addSlot(match[1]);
    }
  }

  const optionLabels = new Set<string>();
  for (const match of fullText.matchAll(/(?:^|\n|\s)([A-G])\s*[.．、)）]\s*[A-Za-z]/g)) {
    optionLabels.add(match[1]);
  }

  const bareOptionLabels = [...fullText.matchAll(/(?:^|\n)\s*([A-G])\s+[A-Za-z]/g)].map((match) => match[1]);
  const allBareLabels = new Set(bareOptionLabels);
  for (const label of allBareLabels) {
    const letter = label.charCodeAt(0);
    const hasAnchoredNeighbor = optionLabels.has(String.fromCharCode(letter - 1))
      && optionLabels.has(String.fromCharCode(letter + 1));
    if (hasAnchoredNeighbor || allBareLabels.size >= 5) optionLabels.add(label);
  }
  const orderedOptionLabels = [...optionLabels].sort((a, b) => a.localeCompare(b));

  const textboxOptionCount = blocks.reduce((sum, block) => sum + countTextboxParagraphs(block.xml), 0);
  const issues: string[] = [];

  if (nonEmptyBlocks.length <= 2) {
    issues.push('已识别栏目标题，但未提取到完整题目内容，请核对边界');
  }
  if (slotNumbers.length !== 5) {
    issues.push(`七选五空位数量异常（检测到 ${slotNumbers.length} 个，预期 5 个），请核对`);
  }

  const effectiveOptionCount = orderedOptionLabels.length > 0 ? orderedOptionLabels.length : textboxOptionCount;
  if (effectiveOptionCount !== 7) {
    issues.push(`七选五候选项数量异常（检测到 ${effectiveOptionCount} 个，预期 7 个），请核对`);
  } else if (orderedOptionLabels.length === 0 && textboxOptionCount === 7) {
    issues.push('候选项位于文本框自动编号内，请核对 A–G 顺序');
  }

  return {
    subType,
    slotNumbers,
    optionLabels: orderedOptionLabels,
    textboxOptionCount,
    issues,
  };
}
