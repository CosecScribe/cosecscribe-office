/**
 * CosecScribe: the minutes assistant's find → replace pairs come from stored
 * Markdown minutes, so markers are dropped and multi-line edits split into one
 * per paragraph before they are tracked in the document.
 */
import { describe, expect, it } from 'vitest'
import { plainLine, splitEdit } from '../src/renderer/cosec-embed'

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
