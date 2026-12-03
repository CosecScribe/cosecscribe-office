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
