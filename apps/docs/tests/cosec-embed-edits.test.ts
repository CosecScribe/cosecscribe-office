/**
 * CosecScribe: the minutes assistant's find → replace pairs come from stored
 * Markdown minutes, so markers are dropped and multi-line edits split into one
 * per paragraph before they are tracked in the document.
 */
import { describe, expect, it } from 'vitest'
import { countChanges, plainLine, splitEdit } from '../src/renderer/cosec-embed'

describe('assistant edits for Word', () => {
  it('drops Markdown markers', () => {
    expect(plainLine('## 3. Resolutions')).toBe('3. Resolutions')
    expect(plainLine('- Mrs Adaeze Okafor (Chair)')).toBe('Mrs Adaeze Okafor (Chair)')
    expect(plainLine('2. The directors discussed')).toBe('The directors discussed')
    expect(plainLine('**Resolved** that the budget')).toBe('Resolved that the budget')
  })

  it('splits a multi-line edit into one change per changed line', () => {
    expect(splitEdit({ find: 'One\nTwo\nThree', replace: 'One\nTwo, amended\nThree' })).toEqual([
      { find: 'Two', replace: 'Two, amended' },
    ])
  })

  it('keeps a single-line edit, and gives up when the lines do not pair', () => {
    expect(splitEdit({ find: '**Resolved** that X', replace: 'IT WAS RESOLVED THAT X' })).toEqual([
      { find: 'Resolved that X', replace: 'IT WAS RESOLVED THAT X' },
    ])
    expect(splitEdit({ find: 'A\nB', replace: 'A only' })).toBeNull()
  })
})

describe('counting tracked changes', () => {
  const e = (type: string, blockIndex: number, from: number, to: number) => ({ type, blockIndex, from, to, author: 'a' })
  it('counts a replacement once, and reformatting with rewording once', () => {
    expect(countChanges([e('deletion', 1, 10, 13), e('insertion', 1, 13, 18)])).toBe(1)
    expect(countChanges([e('deletion', 1, 10, 13), e('insertion', 1, 30, 35)])).toBe(2)
    expect(countChanges([e('deletion', 7, 10, 13), e('format', 7, 9, 60), e('deletion', 8, 70, 73), e('format', 8, 69, 120)])).toBe(2)
    expect(countChanges([e('format', 0, 1, 20), e('format', 0, 20, 30), e('format', 2, 40, 50)])).toBe(2)
  })
})
