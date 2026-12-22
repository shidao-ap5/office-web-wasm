export const WORD_ZOOM_MIN = 30;
export const WORD_ZOOM_MAX = 300;
export const WORD_ZOOM_STEP = 10;

export interface WordStatusText {
  acceptedText: string;
}

export interface WordDocumentStats {
  words: number;
  characters: number;
  charactersWithSpaces: number;
  cjkCharacters: number;
  latinWords: number;
  paragraphs: number;
}

const EMPTY_STATS: WordDocumentStats = {
  words: 0,
  characters: 0,
  charactersWithSpaces: 0,
  cjkCharacters: 0,
  latinWords: 0,
  paragraphs: 0
};

const CJK_CHAR = /^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]$/u;
const WORD = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]|[\p{L}\p{N}]+(?:['’_-][\p{L}\p{N}]+)*/gu;

export function emptyWordStats(): WordDocumentStats {
  return { ...EMPTY_STATS };
}

export function clampWordZoom(value: number) {
  return Math.min(WORD_ZOOM_MAX, Math.max(WORD_ZOOM_MIN, Math.round(value)));
}

/**
 * Counts like Word's status bar: CJK characters individually and Latin/digit
 * sequences as words. Punctuation and spaces do not inflate the main word count.
 */
export function countWordStats(paragraphs: readonly WordStatusText[]): WordDocumentStats {
  let words = 0;
  let characters = 0;
  let charactersWithSpaces = 0;
  let cjkCharacters = 0;
  let latinWords = 0;
  let paragraphCount = 0;

  for (const paragraph of paragraphs) {
    const text = paragraph.acceptedText ?? '';
    if (text.replace(/\uFFFC/g, '').trim()) paragraphCount++;

    const counted = text.replace(/[\r\n]/g, '').replace(/\uFFFC/g, '');
    for (const char of counted) {
      charactersWithSpaces++;
      if (!/\s/u.test(char)) characters++;
    }

    const matches = text.replace(/\uFFFC/g, ' ').match(WORD) ?? [];
    for (const match of matches) {
      words++;
      if (CJK_CHAR.test(match)) cjkCharacters++;
      else latinWords++;
    }
  }

  return { words, characters, charactersWithSpaces, cjkCharacters, latinWords, paragraphs: paragraphCount };
}

export function formatWordCount(value: number) {
  return value.toLocaleString('zh-CN');
}
