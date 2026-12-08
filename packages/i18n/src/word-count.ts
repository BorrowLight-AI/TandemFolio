// Modified by TandemFolio contributors.
/**
 * Word-parity text statistics.
 *
 * Word's CJK rule: Words = Asian characters (counted one by one, punctuation
 * included) + non-Asian words (whitespace/punct-delimited). The dialog also
 * reports the two addends separately — Chinese users care about the
 * Asian-character figure.
 */

// Han (incl. radicals/compat/ext-B+), kana, hangul, bopomofo, CJK symbols
// and punctuation (U+3001 up: the ideographic space stays whitespace),
// fullwidth forms. The surrogate pair covers CJK Extensions B-H
// (U+20000-U+3134F, high surrogates D840-D8BF); it stops at D8BF so emoji
// (D83C-D83E high surrogates) and the planes 4-16 private-use area and
// variation selectors supplement (D8C0-DBFF) are never counted as Asian chars.
//
// Word also counts four symbols as Asian characters wherever they stand: the
// two-dot leader, the reference mark, prime and double prime (probe: "a" + one
// of them + "b" is three words).
const ASIAN_RE =
  /^(?:[\u1100-\u11ff\u2e80-\u2fdf\u3001-\u303f\u3040-\u30ff\u3100-\u312f\u3130-\u318f\u31c0-\u31ff\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af\uf900-\ufaff\uff01-\uff60\uffe0-\uffe6\u2025\u203b\u2032\u2033]|[\uD840-\uD8BF][\uDC00-\uDFFF])$/

/**
 * Symbols Word counts as Asian characters when they follow one (or follow such
 * a symbol that does): curly quotes, the ellipsis, the middle dot and other
 * East Asian "ambiguous width" marks. After a Latin letter they join its word
 * ("a…b" is one word); after Han each is a character of its own (Han, two
 * ellipses, Han is four). Probed one by one in Word for Mac 16, 2026-11-19;
 * the guillemets, ASCII punctuation and the dashes stay as they are.
 */
const AFTER_ASIAN = new Set([
  ...'\u00b7\u00b0\u00a7\u2122\u00d7\u00b1\u20ac\u2018\u2019\u201c\u201d\u2026\u00b6\u2020\u2030',
  ...'\u00a8\u00b4\u02c6\u02dc\u00a1\u00bf\u2039\u203a',
])

/** zero-width characters: no word of their own, no split ("a" ZWSP "b" is one word) */
const ZERO_WIDTH = new Set(['\u200b', '\ufeff'])

/**
 * Word's non-Asian words (probed against Word for Mac 16, 2026-11-19): any run
 * of characters between whitespace is one word, punctuation and symbols
 * included, so "0.75", "p<0.05", "a/b", "[1]", "&" and a URL each count once.
 * - whitespace: space, tab, line breaks, NBSP and the ideographic space. The
 *   thin, en and other typographic spaces join their neighbours ("a\u2009b" is
 *   one word).
 * - en dash, em dash and the bullet, also as Symbol's private-use U+F0B7,
 *   split words and are not words themselves: "3248–3265" is two words, a
 *   lone "—" none. Other private-use glyphs (Wingdings bullets) are words.
 * - the Unicode hyphen (U+2010) and the arrows split words and are words of
 *   their own: "a→b" is three. The ASCII hyphen joins ("state-of-the-art").
 * Asian characters are counted one by one (asianCharCount) and split the runs
 * around them (a date written 2026, Han "year", 8, Han "month", 2, Han "day"
 * is three non-Asian words and three Asian characters).
 */
// explicit, not \s: JS counts the en/thin/hair spaces as whitespace, Word does not
const WORD_SPACE_RE = /[ \t\n\r\f\v\u00a0\u3000\u2013\u2014\u2022\uf0b7]+/
const OWN_WORD_RE = /([\u2010\u2190-\u21ff])/

/** one pass over the text: the Asian characters, and the rest with them blanked out */
function splitAsian(text: string): { asian: number; rest: string } {
  let asian = 0
  let rest = ''
  let afterAsian = false
  for (const ch of text) {
    if (ZERO_WIDTH.has(ch)) continue
    if (ASIAN_RE.test(ch) || (afterAsian && AFTER_ASIAN.has(ch))) {
      asian++
      rest += ' '
      afterAsian = true
    } else {
      rest += ch
      afterAsian = false
    }
  }
  return { asian, rest }
}

function wordsOf(rest: string): number {
  let n = 0
  for (const run of rest.split(WORD_SPACE_RE)) {
    if (!run) continue
    for (const part of run.split(OWN_WORD_RE)) if (part) n++
  }
  return n
}

export function asianCharCount(text: string): number {
  return splitAsian(text).asian
}

export function nonAsianWordCount(text: string): number {
  return wordsOf(splitAsian(text).rest)
}

/** Word's Words figure: asian chars + non-asian words */
export function countWords(text: string): number {
  const { asian, rest } = splitAsian(text)
  return asian + wordsOf(rest)
}
