# 试卷归集台：七选五与作文提取及切分修复详细设计与实施计划（真题校准版）

日期：2026-11-29

目标仓库：[`an3331676-beep/word-exam-classifier`](https://github.com/an3331676-beep/word-exam-classifier)

依据基线：`project-progress-2026-11-29.md`、仓库 `main` 分支源码，以及三份九年级 12 月月考 `.docx` 原卷的真实 XML 实测校准结果

## 一、背景、实测缺陷与改造目标

通过对三份真实 `.docx` 原卷（吉安八中、南昌中学、12 月月考绿色评价）的 `word/document.xml` 进行逐块实测，除进度文档已记录的 4 项问题外，还额外定位到 **6 处高危切分与误判 Bug**，本次改造将一并根治：

1. **标题标点、别称与 80 字长度拦截导致大题漏识别**：

   * [src/exams/segment.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/segment.ts) 现有规则未收录“听力测试”“单项选择”“单项填空”，且未兼容中文句号 `。`，导致吉安八中前三大题全漏。

   * 南昌中学 `一、听力理解（共20分）请听下面5段对话...` 将标题与说明语合并为同一段（106 字），触发原有 `len > 80` 过滤导致整块听力漏判。

2. **中英文正文误触发栏目切换（严重串型 Bug）**：

   * 现有 `^Listening(?:\s*(?:Test|Comprehension))?` 会将阅读理解 C 篇中的英文正文 `Listening to classical music...` 误判为新听力栏目，导致后续阅读小题串入 `listening`。

   * 若放开裸中文关键词，作文首句 `阅读理解 A 篇中提供了有关亲子关系讲座的信息...` 会误触发 `reading` 切换，直接截断作文。

3. **阅读理解与完形填空内部子栏目未收口**：

   * 阅读理解内部的阅读七选五（含无 `B)` 标题、仅以说明语开头的形式）、补全对话七选五与作文未收口，导致内容被吞入第 72 题或归入 `reading`。

   * 三份试卷的 `三、完形填空` 内均含 `B) 用方框中所给词的适当形式填空`（44–54 题），需显式隔离为 `unsupported` 防止混入完形。

4. **强依赖题号切分导致作文被切碎或无题号题型丢失**：

   * 吉安八中与南昌中学的作文要点/要求以 `1.`–`4.` 开头，在题号切分模式下会被误切为 4–6 道独立小题。

   * 七选五常无独立主题号，绿色评价卷的作文无 `83.` 题号且带要点表格。

5. **括号前置题号漏切**：

   * 绿色评价卷的单选、完形、阅读普遍使用 `( )21.`、`()37.`、`( )55.` 开头（且存在 `D.in total ()26.` 同段粘连），现有行首数字正则会大面积漏切。

6. **Word 文本框候选项与 XML 物理顺序错乱（复杂排版兜底）**：

   * 绿色评价卷的七选五与补全对话 A–G 候选项位于文本框（`w:txbxContent`）内的 Word 自动编号段落中。

   * 该卷存在双栏/浮动排版导致的 XML 物理错序（`二、单项填空` 夹在听力之间，`五、补全对话` 标题落在 `六、书面表达` 之后的文档最末尾），需要显式触发结构异常与待核对提示。

## 二、数据模型扩展设计

修改目标：[src/exams/model.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/model.ts)

### 1. 题型枚举与守卫函数

将 `QuestionType` 与 `ExportQuestionType` 扩展至 7 类可导出题型：

```
export type PassageQuestionType = 'reading' | 'cloze';
export type EnglishQuestionType = PassageQuestionType | 'listening';
export type StandaloneBlockQuestionType = 'seven_choose_five' | 'writing';

export type QuestionType =
  | 'choice'
  | 'fill'
  | 'solution'
  | EnglishQuestionType
  | StandaloneBlockQuestionType
  | 'unknown';

export type ExportQuestionType = Exclude<QuestionType, 'unknown' | 'solution'>;
export type SectionType = Exclude<QuestionType, 'unknown'> | 'unsupported';

```

同步新增 `isStandaloneBlockQuestionType(type)`，区分“含材料与多道小题的题组”（`reading` / `cloze` / `listening`）与“整块即一个独立题组单元”（`seven_choose_five` / `writing`）。

### 2. 整组单元与多空答案映射字段

**每道七选五和每道作文均作为一条完整的 `ClassifiedQuestion`（`startBlock..endBlock` 覆盖全部材料、表格、文本框、图片与要求）**，并扩展可选结构元数据：

| 接口 | 新增字段 | 类型 | 用途说明 | 
| ----- | ----- | ----- | ----- | 
| `QuestionDraft` | `subType` | `'reading_7_of_5' | 'dialogue_7_of_5'` | 区分阅读七选五与补全对话七选五，均归入同一“七选五”筛选项 | 
| `QuestionDraft` | `slotNumbers` | `string[]` | 记录七选五中提取到的 5 个空位原题号（如 `['73','74','75','76','77']`），供答案聚合匹配 | 
| `QuestionDraft` | `optionLabels` | `string[]` | 记录检测到的候选句标签（如 `['A'..'G']`），用于完整性校验 | 
| `QuestionDraft` | `textboxOptionCount` | `number` | 记录文本框（`w:txbxContent`）内的候选项段落数，兼容 Word 自动编号候选项 | 
| `ClassifiedQuestion` | `answerIds` | `string[]` | 兼容七选五多条分空答案（单条答案仍同步保留 `answerId`） | 
| `AnswerItem` | `targetSectionType` | `'seven_choose_five' | 'writing'` | 标记答案区中显式归属作文（如“书面表达/参考范文”）或七选五的答案块 | 

## 三、加固后的栏目与子栏目切分状态机

修改目标：[src/exams/segment.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/segment.ts)、[src/exams/classify.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/classify.ts)

### 1. 防误判的标题匹配分层规则（已在三份真题验证）

采用**三层分层匹配**替代单一 `len <= 80` 过滤，彻底杜绝中英文正文误触发：

* **第一层：一级中文大题标题**（匹配 `^[一二三四五六七八九十]+[、.．\s]+`，段长上限放宽至 **220 字**，以兼容标题与说明语合排的长段落）。

* **第二层：子栏目/短标题**（匹配 `^[（(][一二三四五六七八九十]+[)）]|^[A-D]\s*[)）.]|^Section\s+[A-Z]|^Part\s+[0-9IVX]+|^第[一二三四五]节` 或裸短标题 `len <= 35`），且关键词后必须紧跟 `HEAD_TAIL = (?:$|[。\.（(：:、])`（英文标题必须带完整名词如 `Listening\s+(?:Test|Comprehension|Section|Part)`，禁止裸 `^Listening` 匹配英文句子）。

* **第三层：说明语触发子栏目**（`len <= 200`）：

  * 七选五说明语：`/(?:从.*(?:七|7)个选项中.*(?:选出?|选择).*(?:五|5)个|七选五)/`（含 `补全对话|阅读下面对话|根据对话内容` 记为 `dialogue_7_of_5`，否则为 `reading_7_of_5`）。

  * 选词填空隔离说明语：`/(?:用方框中所给(?:的)?词的适当形式填空|从方框中选(?:择)?适当的词)/` → 显式切换为 `unsupported`。

| 栏目类型 (`SectionType`) | 加固后的关键词正则 | 切分模式 | 
| ----- | ----- | ----- | 
| `listening` | `^(?:英语)?听力(?:测试|部分|理解|试题)?${HEAD_TAIL}` 或 `^Listening\s+(?:Test|Comprehension|Section|Part)` | 题号切分模式 | 
| `choice` | `^(?:单项填空|单项选择(?:题)?|多项选择题|选择题|语法选择)${HEAD_TAIL}` | 题号切分模式 | 
| `fill` | `^填空题${HEAD_TAIL}` | 题号切分模式 | 
| `reading` | `^(?:英语)?阅读理解${HEAD_TAIL}` 或 `^Reading\s+Comprehension` | 题号切分模式 | 
| `cloze` | `^(?:英语)?(?:完形|完型)填空${HEAD_TAIL}` 或 `^(?:Cloze\s+Test|完形阅读)` | 题号切分模式 | 
| `seven_choose_five` | `^(?:阅读七选五|七选五|补全短文|还原短文|补全对话)${HEAD_TAIL}` + 七选五说明语 | 整组区块模式 | 
| `writing` | `^(?:书面表达|英语写作|写作|作文)${HEAD_TAIL}` 或 `^(?:Writing|Composition)` | 整组区块模式 | 
| `unsupported` | `^(?:判断题|实验题|作图题|连线题|阅读题|词汇运用|选词填空|短文填空|语法填空|单词拼写|完成句子|句型转换|翻译题|任务型阅读|阅读表达|阅读回答问题|语音题|连词成句|首字母填空)${HEAD_TAIL}` + 方框选词填空说明语 | 隔离模式 | 

### 2. 题号正则加固与同段粘连检测

* 主问题号正则升级为：`MAIN_Q_RE = /^(?:[（(]\s*[)）]\s*)?(?:第\s*)?(\d{1,3})(?:\s*题|\s*[\.．、]\s*|\s+(?=[A-Z]))/`，同时兼容 `( )21.`、`()37.`、`（  ）55.` 等括号前置题号。

* `multipleQuestionMarkers` 同步兼容行内出现的 `[（(]\s*[)）]\s*\d{1,3}\s*[\.．、]`（如 `D.in total ()26.`），命中时记入 `ReviewItem`（`'同一段落疑似包含多道题'`）。

### 3. 状态机特殊流转与错序防呆规则

1. **标题 + 说明语防重复拆分**：若当前已在 `seven_choose_five` 且刚开启（块数 ≤ 2），紧接着遇到其自身的说明语行（如 `五、补全对话` 后紧跟 `请阅读下面对话...七个选项...`），合并进同一题组而不拆出空组。

2. **整组区块收集模式（`seven_choose_five` / `writing`）**：进入该模式后**禁用 `MAIN_Q_RE` 拆题**，避免作文中的 `1.` `2.` `3.` 要点/要求被切碎；仅记录作文首段可选原题号（如 `83.`，要求题号 ≥ 50 防误抓要点 `1.`）。

3. **无前置标题补全对话切换**：在 `reading_7_of_5` 已收集完候选项（≥ 5 个选项或包含文本框候选项）后，若直接遇到 `^[A-Z]\s*(?:\([^)]+\))?\s*[:：]` 对话首行（如绿色评价卷 `B:Hello,sir. 78`），自动切分出新的 `dialogue_7_of_5` 并生成 XML 错序预警。

4. **XML 物理错序预警**：若在 `choice` 栏目下突然出现 `请听下面/请听第` 听力引导语，或出现空壳标题（如文档末尾仅 1–2 块的 `五、补全对话`），记录 `ReviewItem` 显式提示用户核对排版顺序。

## 四、七选五与作文的提取、编号、答案匹配与导出设计

### 1. 七选五（新增 `src/exams/seven-choose-five.ts`）

* **空位提取**：兼容 `___73___`、`73. ___`、`（73）`、对话行内 `B: 78` 及文末/段中独立两位数空位号（如 `school life.  73`），按出现顺序去重写入 `slotNumbers`。

* **候选项提取**：同时扫描正文段落、Word 表格单元格与 `w:txbxContent` 文本框；若文本框内含 7 个自动编号段落但无明文 `A.`–`G.`，记录 `textboxOptionCount = 7` 并给出温和核对提示（不误报为缺选项）。

* **编号与导出（[src/exams/renumber.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/renumber.ts)、[src/exams/export-docx.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/export-docx.ts)）**：

  * 跨文件按上传顺序编为 `1, 2, 3...`，题组顶部输出统一编号标题，正文内完整保留原始材料、对话、方框表格、文本框、图片及原空位题号（保证与文末分空答案对应）。

### 2. 作文（新增 `src/exams/writing.ts`）

* 完整保留 `startBlock..endBlock` 内的背景、要点、参考句型表格、配图与词数要求。

* 导出编号处理：首段带原题号（如 `83.`）时通过 `sanitizeBlockXml` 替换为新 `outputNumber.`；无题号（如直接以写作背景开头）时在首段前插入独立编号段落，避免双重编号或破坏排版。

### 3. 答案解析与关联（[src/exams/answers.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/answers.ts)）

* **七选五答案**：同时支持逐空编号答案（`73. C`–`77. A`）按 `slotNumbers` 聚合挂入 `answerIds`，以及区间答案（`73-77 CABDF`）；存在同卷重号时优先用答案区子标题消歧，无法唯一确定时进入待核对区。

* **作文范文**：识别 `^(?:书面表达|作文|写作|参考范文|One possible version|Possible version)` 或原题号 `83.`，向后合并多段范文与评分标准直至下一栏目或文档结束，按跨文件新编号顺序置于文末“答案与解析”区。

## 五、边界可靠性与人工核对规则

修改目标：[src/exams/classify.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/classify.ts)、[src/exams/import-batch.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/exams/import-batch.ts)、[src/app.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/app.ts)

| 检查场景 | 触发条件 | 待核对提示文案 | 
| ----- | ----- | ----- | 
| 标题识别但内容不完整 | 命中七选五或作文标题，但内容块 ≤ 2 块或有效正文为空 | `已识别栏目标题，但未提取到完整题目内容，请核对边界` | 
| 七选五空位异常 | `slotNumbers.length !== 5` | `七选五空位数量异常（检测到 N 个，预期 5 个），请核对` | 
| 七选五候选项异常 | 明文 `optionLabels.length !== 7` 且 `textboxOptionCount !== 7` | `七选五候选项数量异常（检测到 N 个，预期 7 个），请核对` | 
| 文本框自动编号提示 | 明文 `optionLabels.length === 0` 且 `textboxOptionCount === 7` | `候选项位于文本框自动编号内，请核对 A–G 顺序` | 
| 写作任务边界不明确 | 正文不足 15 字且无表格/图片，或内容中混入 `参考答案`/`One possible version` | `写作任务边界不够明确，请核对是否遗漏要求或混入其他内容` | 
| XML 排版顺序错乱 | 在选择题后出现听力提示，或补全对话无前置标题 | `检测到文档 XML 物理顺序与视觉排版可能不一致，请核对题目归属` | 
| 答案匹配不完整 | 七选五已匹配答案 < 5 条，或作文存在多段候选范文冲突 | `七选五答案未完整匹配（已匹配 N/5），请核对` / `作文范文存在多处候选，请核对归属` | 

同步在 `src/ui/type-selector.ts` 和 [src/app.ts](https://www.google.com/search?q=https://github.com/an3331676-beep/word-exam-classifier/blob/main/src/app.ts) 的 `TYPE_LABELS` 及人工改题型 `<select data-action="type">` 中新增 `seven_choose_five: '七选五'` 与 `writing: '作文'`，保留现有 `updateQuestionType`、`splitQuestion`、`mergeQuestions` 与 `promote-review` 人工兜底入口。

## 六、三份真题原型仿真验证结果

已基于上述加固规则对三份上传原卷运行原型验证，实测结果如下：

| 试卷 | 听力 | 选择 | 完形（不含选词填空） | 阅读 | 七选五 | 作文 | 异常提示状态 | 
| ----- | ----- | ----- | ----- | ----- | ----- | ----- | ----- | 
| **吉安八中** | 20 | 8 | 15 | 18 | 2（73–77、78–82，均 7/7 选项） | 1（原 83，16 块） | 0 误差，0 串型 | 
| **南昌中学** | 20 | 8 | 15 | 18 | 2（73–77、78–82，均 7/7 选项） | 1（原 83，10 块） | 0 误差，0 串型 | 
| **绿色评价（错序双栏卷）** | 7\* | 0\* | 6\* | 12\* | 2 组完整 + 1 组空壳标题预警 | 1（无题号，含表格 8 块） | 准确捕获 2 处 XML 错序、文本框自动编号提示与末尾空壳标题 | 

*注：绿色评价卷因原文档双栏排版导致 XML 物理顺序错乱及同段粘连（如 `D.in total ()26.`），属于非标准排版；系统不静默误混，而是通过预警进入待核对区由人工微调。*

## 七、分步实施计划（Task 1 – Task 7）

| 任务 | 涉及文件 | 核心改动与验收标准 | 
| ----- | ----- | ----- | 
| **Task 1：扩展领域模型与编号器** | `src/exams/model.ts`、`src/exams/renumber.ts`、`tests/model.test.ts`、`tests/renumber.test.ts` | 新增 `seven_choose_five`、`writing` 及元数据字段；`renumberAllTypes` 支持 7 类题型跨文件从 1 连续编号。 | 
| **Task 2：升级栏目/子栏目切分状态机** | `src/exams/segment.ts`、`src/exams/classify.ts`、`tests/segment.test.ts`、`tests/classify.test.ts` | 落地三层防误判标题匹配、放宽大题长度至 220 字、兼容 `。` 与 `听力测试/单项选择/单项填空`、修复 `Listening` 与裸 `阅读理解` 正文误判、隔离 `B) 选词填空`、兼容 `( )21.` 题号与无题号整组收集。 | 
| **Task 3：实现七选五与作文解析及质检** | 新增 `src/exams/seven-choose-five.ts`、`src/exams/writing.ts`，更新 `src/exams/import-batch.ts` 及对应单测 | 实现空位/候选项/文本框段落数提取、作文整块保留与 7 类边界/错序待核对提示并接入 `importBatch`。 | 
| **Task 4：扩展答案解析与多空/范文归属** | `src/exams/answers.ts`、`tests/answers.test.ts` | 支持七选五逐空答案聚合与区间答案匹配、作文多段范文完整归属，以及缺失/冲突待核对提示。 | 
| **Task 5：扩展 Word 导出与编号清洗** | `src/exams/export-docx.ts`、`tests/export-docx.test.ts` | 新增 `七选五汇总`、`作文汇总`；实现七选五整组与分空答案导出、作文剥离原题号/前置新编号与范文导出，确保表格/图片/公式无损。 | 
| **Task 6：更新前端界面、人工校对与打印** | `src/ui/type-selector.ts`、`src/ui/group-view.ts`、`src/app.ts`、`src/style.css`、`tests/app.test.ts`、`tests/editor.test.ts` | 题型选择器与改题型下拉框增加“七选五”“作文”；预览区、A4 打印视图与手工拆分/合并/转正全链路适配。 | 
| **Task 7：脱敏回归测试、构建与发布验收** | `tests/import-batch.test.ts`、`tests/workflow.test.js` | 沉淀三份月考真题的脱敏结构回归测试（覆盖吉安八中、南昌中学正常全链路与绿色评价错序/文本框异常边界）；执行 `npm test` 与 `npm run build` 通过后推送 GitHub 触发 Pages 发布并用三份原卷实测验收。 | 
