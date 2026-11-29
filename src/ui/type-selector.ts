import type { ExportQuestionType } from '../exams/model';

export const selectableTypes: Array<{
  value: ExportQuestionType;
  label: string;
  description: string;
}> = [
  { value: 'choice', label: '选择题', description: '提取独立选择题并连续编号' },
  { value: 'fill', label: '填空题', description: '提取独立填空题并连续编号' },
  { value: 'reading', label: '英语阅读理解', description: '保留文章并整理所属小题' },
  { value: 'cloze', label: '英语完形填空', description: '保留完形材料并整理空位小题' },
  { value: 'listening', label: '英语听力', description: '整理对话、独白及所属小题' },
  { value: 'seven_choose_five', label: '七选五', description: '含阅读七选五与补全对话，整体保留' },
  { value: 'writing', label: '作文', description: '完整提取写作任务、要点与图表要求' },
];

export function renderTypeSelector(selected: ExportQuestionType, compact = false): string {
  return `<fieldset class="type-selector${compact ? ' is-compact' : ''}">
    <legend>选择要提取的题型</legend>
    <div class="type-option-grid">
      ${selectableTypes.map((item) => `
        <label class="type-option">
          <input type="radio" name="target-type" value="${item.value}" ${selected === item.value ? 'checked' : ''}/>
          <span><b>${item.label}</b><small>${item.description}</small></span>
        </label>`).join('')}
    </div>
  </fieldset>`;
}
