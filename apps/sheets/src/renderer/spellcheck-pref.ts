/* Modified by TandemFolio contributors for browser-owned spelling preferences. */
import type { ActiveWorkbook } from './univer-state'
import { parseAddress } from '../domain/cell-address'

const enabledKey = 'tandemfolio.sheets.spelling.enabled'
const dictionaryKey = 'tandemfolio.sheets.spelling.learned'
const listeners = new Set<() => void>()
const ignoredWords = new Set<string>()
const ignoredCells = new Set<string>()
let revision = 0

export function isSpellingWord(word: string): boolean {
  return (
    word.length >= 2 &&
    word.length <= 64 &&
    /^\p{Script=Latin}[\p{Script=Latin}\p{M}]*(?:[’'-][\p{Script=Latin}\p{M}]+)*$/u.test(word)
  )
}

function normalize(word: string) {
  return word.normalize('NFC').replace(/’/g, "'").toLowerCase()
}

function read(key: string) {
  try {
    return globalThis.localStorage.getItem(key)
  } catch {
    return null
  }
}

function write(key: string, value: string) {
  try {
    globalThis.localStorage.setItem(key, value)
    return true
  } catch {
    return false
  }
}

function readDictionary(): Set<string> {
  try {
    const values: unknown = JSON.parse(read(dictionaryKey) ?? '[]')
    return new Set(
      Array.isArray(values)
        ? values
            .slice(-500)
            .filter((word): word is string => typeof word === 'string' && isSpellingWord(word))
            .map(normalize)
        : [],
    )
  } catch {
    return new Set()
  }
}

let enabled = read(enabledKey) !== '0'
let learned = readDictionary()
export const spellingEnabled = () => enabled
export const spellingRevision = () => revision

export function subscribeSpelling(listener: () => void) {
  listeners.add(listener)
  return () => {
    listeners.delete(listener)
  }
}

function changed() {
  revision++
  for (const listener of listeners) listener()
}

if (typeof window !== 'undefined')
  window.addEventListener('storage', (event) => {
    if (event.key !== null && event.key !== enabledKey && event.key !== dictionaryKey) return
    enabled = read(enabledKey) !== '0'
    learned = readDictionary()
    changed()
  })

export function setSpellingEnabled(value: boolean) {
  enabled = value
  const persisted = write(enabledKey, value ? '1' : '0')
  changed()
  return { enabled, persisted }
}

export function learnSpelling(word: string) {
  if (!isSpellingWord(word)) throw new Error('Choose a single word from the spelling review.')
  const key = normalize(word)
  learned.delete(key)
  learned.add(key)
  if (learned.size > 500) learned.delete(learned.values().next().value!)
  const persisted = write(dictionaryKey, JSON.stringify([...learned]))
  changed()
  return { word, persisted }
}

export function isSpellingDismissed(sheetId: string, address: string, word: string) {
  const key = normalize(word)
  return (
    learned.has(key) ||
    ignoredWords.has(key) ||
    ignoredCells.has(JSON.stringify([sheetId, address, key]))
  )
}

export function ignoreSpelling(
  workbook: ActiveWorkbook,
  word: string,
  scope: 'cell' | 'workbook',
  sheet?: string,
  address?: string,
) {
  if (!isSpellingWord(word)) throw new Error('Choose a single word from the spelling review.')
  const key = normalize(word)
  if (scope === 'cell') {
    const worksheet = sheet && workbook.getSheetByName(sheet)
    if (!worksheet || !address)
      throw new Error('Choose a worksheet and cell to ignore this spelling.')
    const { row, column } = parseAddress(address.toUpperCase())
    if (row >= 1_048_576 || column >= 16_384) throw new Error('Invalid Excel cell address.')
    ignoredCells.add(JSON.stringify([worksheet.getSheetId(), address.toUpperCase(), key]))
  } else {
    if (sheet !== undefined || address !== undefined)
      throw new Error('Workbook-wide ignore accepts only the word.')
    ignoredWords.add(key)
  }
  changed()
  return { word, scope }
}

export function clearCellSpellingIgnores() {
  ignoredCells.clear()
  changed()
}

export function resetWorkbookSpelling() {
  ignoredWords.clear()
  clearCellSpellingIgnores()
}
