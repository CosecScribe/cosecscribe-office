/**
 * CosecScribe: the minutes assistant in Word. The model is scripted; the
 * loop, the docs tools and the editor are real.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { listRevisionEntries } from '../src/renderer/ai/revision-ops'
import { createCosecAgent, createMeetingSkill, type AskModel } from '../src/renderer/cosec-agent'

const liveEditors: Editor[] = []
afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

const text = (t: string) => ({ type: 'text', text: t })
function minutes(): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        { type: 'docHeading', attrs: { docxIndex: null, level: 1 }, content: [text('Minutes of the Board')] },
        { type: 'docParagraph', attrs: { docxIndex: null }, content: [text('Mrs Adaeze Okafor took the chair.')] },
        { type: 'docParagraph', attrs: { docxIndex: null }, content: [text('The dividend of N2.50 was approved.')] },
      ],
    },
  })
  liveEditors.push(editor)
  return editor
}

const access = () => ({ blocks: [], numIdFallback: null })
const TRANSCRIPT = [
  '[00:00:05] Chair: Good morning, I am Adaeze Okafor and I will chair.',
  '[00:04:10] Mr Bello: I propose a dividend of two naira seventy five kobo.',
  '[00:04:30] Mrs Eze: Seconded.',
].join('\n')

describe('the minutes assistant in Word', () => {
  it('offers the document tools and the transcript, not the desktop-only ones', () => {
    const agent = createCosecAgent({ editor: minutes(), access, ask: async () => ({}) })
    const tools = agent.tools()
    for (const name of ['apply_ops', 'replace_blocks', 'insert_content', 'write_document', 'add_comment',
      'set_page_setup', 'set_header_footer', 'define_style', 'search_transcript', 'read_transcript']) {
      expect(tools).toContain(name)
    }
    for (const name of ['web_search', 'generate_image', 'create_document']) expect(tools).not.toContain(name)
  })

  it('runs a Word command at a block', async () => {
    const editor = minutes()
    const ran: Array<[string, string | undefined]> = []
    const { createCommandSkill } = await import('../src/renderer/cosec-agent')
    const skill = createCommandSkill(() => editor, (command, payload) => {
      ran.push([command, payload])
      if (command === 'insert-symbol') editor.commands.insertContent(payload ?? '')
    })
    const run = (input: Record<string, unknown>) =>
      skill.executeTool({ id: 'c', name: 'word_command', input }) as { output: string; isError?: boolean }
    expect(run({ command: 'insert-symbol', value: '§', blockIndex: 1, place: 'start' }).output).toContain('text changed')
    expect(editor.getText()).toContain('§Mrs Adaeze Okafor')
    expect(run({ command: 'page-number', value: 'footer,center' }).output).toContain('ran')
    expect(ran).toEqual([['insert-symbol', '§'], ['page-number', 'footer,center']])
    expect(run({ command: 'print' }).isError).toBe(true)
    expect(run({ command: 'undo', blockIndex: 9 }).isError).toBe(true)
  })

  it('checks the transcript, then changes the document as tracked changes', async () => {
    const editor = minutes()
    const requests: Parameters<AskModel>[0][] = []
    const replies = [
      { toolCalls: [{ id: 'a', name: 'search_transcript', input: { query: 'dividend' } }] },
      {
        toolCalls: [{
          id: 'b',
          name: 'apply_ops',
          input: { ops: [
            { op: 'findReplace', find: 'N2.50', replace: 'N2.75' },
            { op: 'setFont', target: { nodeType: 'docHeading' }, bold: true, color: '#0D1B2A' },
          ] },
        }],
      },
      { text: 'The dividend now reads N2.75, as Mr Bello proposed at 00:04:10.' },
    ]
    const agent = createCosecAgent({
      editor,
      access,
      ask: async (request) => {
        requests.push(JSON.parse(JSON.stringify(request)))
        return replies[requests.length - 1] ?? { text: 'Done.' }
      },
    })
    agent.setMeeting({ title: 'Board meeting', transcript: TRANSCRIPT })
    const result = await agent.run('Check the dividend against the transcript', 'CosecScribe assistant')

    expect(result.error).toBeUndefined()
    expect(result.text).toContain('N2.75')
    expect(result.changed).toBe(true)
    expect(result.steps.map((s) => s.name)).toEqual(['search_transcript', 'apply_ops'])
    expect(result.steps.every((s) => !s.isError)).toBe(true)
    // the model saw the matching line, and the minutes as context
    const toolTurn = (requests[1]!.messages as Array<{ role: string; results?: Array<{ output: string }> }>).at(-1)!
    expect(toolTurn.results![0]!.output).toContain('2| [00:04:10] Mr Bello')
    expect(JSON.stringify(requests[0]!.messages)).toContain('Minutes of the Board')
    expect(requests[0]!.system).toContain('CosecScribe minutes assistant')
    // tracked, under the assistant's name
    const revisions = listRevisionEntries(editor.state.doc)
    expect(revisions.length).toBeGreaterThan(0)
    expect(editor.getText()).toContain('N2.75')
  })

  it('reports the app’s error and stays usable', async () => {
    let fail = true
    const agent = createCosecAgent({
      editor: minutes(),
      access,
      ask: async () => {
        if (fail) throw new Error('Sign in again.')
        return { text: 'Three paragraphs.' }
      },
    })
    const failed = await agent.run('How long is it?', 'CosecScribe assistant')
    expect(failed.error).toContain('Sign in again.')
    fail = false
    expect((await agent.run('How long is it?', 'CosecScribe assistant')).text).toBe('Three paragraphs.')
  })
})

describe('the transcript tools', () => {
  const skill = createMeetingSkill(() => ({ title: 'Board', transcript: TRANSCRIPT }))
  const call = (name: string, input: Record<string, unknown>) =>
    skill.executeTool({ id: 'x', name, input }) as { output: string; isError?: boolean }

  it('finds lines with every word, with context', () => {
    const out = call('search_transcript', { query: 'DIVIDEND naira' }).output
    expect(out).toContain('2| [00:04:10] Mr Bello')
    expect(out).toContain('3| [00:04:30] Mrs Eze: Seconded.')
    expect(call('search_transcript', { query: 'bonus shares' }).output).toContain('No line contains')
  })

  it('reads a range', () => {
    const out = call('read_transcript', { from: 2, to: 2 }).output
    expect(out).toContain('2| [00:04:10]')
    expect(out).not.toContain('1| ')
    expect(out).toContain('(lines 3–3 follow)')
  })
})

describe('a tracked replacement marks only what changed', () => {
  const apply = (found: string, hunks: Array<{ from: number; to: number; text: string }>): string =>
    [...hunks].reverse().reduce((text, h) => text.slice(0, h.from) + h.text + text.slice(h.to), found)

  it('changes whole words and nothing around them', async () => {
    const { changedWords } = await import('../src/renderer/ai/ops')
    expect(changedWords('1. The board reviewed', 'The board reviewed')).toEqual([{ from: 0, to: 3, text: '' }])
    expect(changedWords('dividend of N2.50 was', 'dividend of N2.75 was')).toEqual([{ from: 12, to: 17, text: 'N2.75' }])
    expect(changedWords('same', 'same')).toEqual([])
    expect(changedWords('Mr Bello spoke', 'Mr Tunde Bello spoke')).toEqual([{ from: 3, to: 3, text: 'Tunde ' }])
    for (const [found, replace] of [
      ['The dividend of N2.50 was approved.', 'A final dividend of N2.75 was approved by the board.'],
      ['The board approved the budget', 'IT WAS RESOLVED THAT the revised budget be approved'],
      ['one two three', ''],
      ['', 'one two'],
    ] as const) {
      expect(apply(found, changedWords(found, replace))).toBe(replace)
    }
  })

  it('strikes the changed words, not the sentence', async () => {
    const { executeOps } = await import('../src/renderer/ai/ops')
    const editor = minutes()
    const out = executeOps(editor, [{ op: 'findReplace', find: 'The dividend of N2.50 was', replace: 'A dividend of N2.75 was' }], {
      track: { author: 'CosecScribe assistant' }, source: 'ai', markAi: false,
    })
    expect(out.ok).toBe(true)
    const texts = listRevisionEntries(editor.state.doc).map((r) => `${r.type}:${r.text}`).sort()
    expect(texts).toEqual(['deletion:N2.50', 'deletion:The', 'insertion:A', 'insertion:N2.75'])
  })
})

describe('the streamed reply', () => {
  it('shows the words once, as they arrive', async () => {
    const { createAppTransport } = await import('../src/renderer/cosec-agent')
    const run = (ask: AskModel) =>
      new Promise<string[]>((resolve) => {
        const deltas: string[] = []
        createAppTransport(ask).stream({ system: '', messages: [], tools: [] } as never, {
          onDelta: (text: string) => deltas.push(text),
          onToolCall: () => undefined,
          onDone: () => resolve(deltas),
          onError: () => resolve(['error']),
        } as never)
      })
    // streamed in pieces: the whole reply at the end adds nothing
    expect(
      await run(async (_request, onDelta) => {
        onDelta?.('The dividend ')
        onDelta?.('reads N2.75.')
        return { text: 'The dividend reads N2.75.' }
      }),
    ).toEqual(['The dividend ', 'reads N2.75.'])
    // not streamed: the reply arrives whole
    expect(await run(async () => ({ text: 'Done.' }))).toEqual(['Done.'])
    // a stream cut short: the rest follows
    expect(
      await run(async (_request, onDelta) => {
        onDelta?.('Done')
        return { text: 'Done. Two changes.' }
      }),
    ).toEqual(['Done', '. Two changes.'])
  })
})
