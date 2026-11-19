import { describe, expect, test } from 'vitest';
import { isEnglishQuestionType, isPassageQuestionType } from '../src/exams/model';

describe('question type model', () => {
  test('recognizes reading, cloze, and listening as English question types', () => {
    expect(isEnglishQuestionType('reading')).toBe(true);
    expect(isEnglishQuestionType('cloze')).toBe(true);
    expect(isEnglishQuestionType('listening')).toBe(true);
    expect(isEnglishQuestionType('choice')).toBe(false);
  });

  test('recognizes only reading and cloze as passage question types', () => {
    expect(isPassageQuestionType('reading')).toBe(true);
    expect(isPassageQuestionType('cloze')).toBe(true);
    expect(isPassageQuestionType('listening')).toBe(false);
  });
});
