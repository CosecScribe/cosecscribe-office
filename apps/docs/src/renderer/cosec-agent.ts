/**
 * CosecScribe minutes assistant, working in Word. Added by CosecScribe (this
 * file is not part of upstream GenOffice; Apache-2.0, see the repository
 * LICENSE and NOTICE).
 *
 * Inside the CosecScribe app the editor's own AI pane (ai/AiPanel.tsx) runs on
 * the pieces below: the model through the app, the meeting's transcript, the
 * ribbon commands, and the editor's document tools. `createCosecAgent` is the
 * same assistant without a pane, for the app to drive directly. One request
 * runs GenOffice's own agent loop over the docs skill — every document tool
 * the editor's AI has (read, write, format, tables, styles, page setup,
 * headers and footers, comments, notes, tracked changes) — plus the meeting's
 * transcript, so facts are checked against what was said.
 *
 * The model is reached through the app, which holds the sign-in: each turn is
 * posted to the `cosecModel` message handler and the reply comes back as
 *   { text, toolCalls: [{ id, name, input }], stopReason }
 * Progress goes to the `cosecAssistant` handler as { type: 'step', label }.
 */
import type { Editor } from '@tiptap/core'
import type { Block } from '@genoffice/docx-engine'
import {
  AgentLoop,
  composeSkills,
  streamText,
  type AgentSkill,
  type AgentToolCall,
  type AgentTransport,
  type ToolExecution,
} from '@genoffice/agent-core'
import { cosecHandlers, tellCosecApp } from './cosec-host'
import { createDocsSkill } from './ai/docs-skill'
import { buildDocWriterRequest, DOC_MAX_CHARS, extractFragment } from './ai/doc-writer'
import { blockRangePositions, findNumId, type NumIds } from './ai/protocol'
import type { AiNotesAccess } from './ai/note-ops'
import type { AiPageSetupAccess } from './ai/page-setup'
import type { AiCommentsAccess, AiDocExtras, AiHeaderFooterAccess } from './ai/tools'

/** What the editor's own AI panel is handed by the app; the assistant needs the same. */
export interface CosecAgentAccess {
  comments?: AiCommentsAccess | undefined
  hf?: AiHeaderFooterAccess | undefined
  pageSetup?: AiPageSetupAccess | undefined
  extras?: AiDocExtras | undefined
  notes?: AiNotesAccess | undefined
  blocks: Block[]
  numIdFallback: NumIds | null
}

export interface CosecMeeting {
  title: string
  /** one line per turn: "[00:12:05] Speaker: what was said" */
  transcript: string
}

export interface CosecAgentStep {
  name: string
  summary: string
  isError: boolean
}

export interface CosecAgentResult {
  text: string
  error?: string
  cancelled: boolean
  /** tools that ran, in order */
  steps: CosecAgentStep[]
  /** whether the document was changed */
  changed: boolean
}

export interface CosecAgent {
  setMeeting: (meeting: CosecMeeting) => void
  run: (instruction: string, author: string) => Promise<CosecAgentResult>
  stop: () => void
  /** forget the conversation (another document was opened) */
  reset: () => void
  busy: () => boolean
  /** names of the tools the assistant can call */
  tools: () => string[]
}

/** Tools of the editor's AI that need its desktop bridge (web, image services, new files). */
const NOT_IN_THE_APP = new Set([
  'web_search',
  'image_search',
  'analyze_media',
  'generate_image',
  'insert_image',
  'insert_picture',
  'create_document',
  'generate_mindmap',
])

export const COSEC_AUTHOR = 'CosecScribe assistant'

export const COSEC_INTRO = [
  'You are the CosecScribe minutes assistant. You work inside Word, on the minutes of a meeting, for a company secretary.',
  'The document open in the editor is the minutes. The meeting transcript is available through search_transcript and read_transcript.',
  '- Facts (names, titles and roles, dates, figures, who proposed and seconded, what was resolved) come from the transcript, the minutes and what the secretary tells you. Check the transcript before you change a fact, and say so when it disagrees.',
  '- Never invent and never guess. When a fact is not in the transcript, the minutes or what the secretary told you, leave that place blank in the document (an empty cell, or no entry) and say in your reply what is missing. Do not write a likely value, a placeholder, or an assumption such as "Director" for someone whose role was never stated.',
  '- Do the work yourself with the tools: wording, structure, formatting, tables, numbering, styles, page setup, headers and footers, comments. Do not tell the secretary how to do it by hand.',
  '- Your edits are recorded as tracked changes that the secretary accepts or rejects. Do not accept or reject changes unless asked.',
  '- Keep the house style of the minutes (headings, numbering, fonts) unless asked to change it.',
  '- Reply in plain text, no Markdown. After changing the document: one to three short sentences on what you changed. When asked a question, or for a summary, answer it in full in short paragraphs. Only claim what the tools actually did.',
  '- When the request needs tools, call them straight away without writing anything first. Write only once, at the end: your reply.',
  '- Speak as a colleague would: name the section or quote the words. Never mention block numbers, tool names, ops or anything else about how you work.',
].join('\n')

const handlers = cosecHandlers
const notify = tellCosecApp

interface ModelReply {
  text?: string
  toolCalls?: AgentToolCall[]
  stopReason?: string
}

/** One model turn through the app. Rejects with the app's error text. */
export type AskModel = (
  request: { system: string; messages: unknown[]; tools: unknown[] },
  /** the reply's words as they are written, when the app streams */
  onDelta?: (text: string) => void,
) => Promise<ModelReply>

type DeltaWindow = { __cosecDelta?: (id: string, text: string) => void }
const deltaListeners = new Map<string, (text: string) => void>()
let streamSeq = 0

/** The app streams the reply: words arrive through `window.__cosecDelta(id, text)`, the whole reply at the end. */
const askThroughApp: AskModel = async (request, onDelta) => {
  const handler = handlers()?.cosecModel
  if (!handler) throw new Error('The assistant is not available here.')
  if (!onDelta) return ((await handler.postMessage(request)) ?? {}) as ModelReply
  const stream = `s${++streamSeq}`
  deltaListeners.set(stream, onDelta)
  ;(window as unknown as DeltaWindow).__cosecDelta = (id, text) => deltaListeners.get(id)?.(text)
  try {
    return ((await handler.postMessage({ ...request, stream })) ?? {}) as ModelReply
  } finally {
    deltaListeners.delete(stream)
  }
}

/** The meeting the app last handed over (its title and transcript). */
let currentMeeting: CosecMeeting | null = null
export const cosecMeeting = {
  get: (): CosecMeeting | null => currentMeeting,
  set: (meeting: CosecMeeting | null): void => {
    currentMeeting = meeting
  },
}

/** A skill without the tools that need the editor's desktop bridge. */
export function withoutDesktopTools(skill: AgentSkill): AgentSkill {
  return {
    id: skill.id,
    get systemPrompt() {
      return skill.systemPrompt
    },
    get tools() {
      return skill.tools.filter((tool) => !NOT_IN_THE_APP.has(tool.name))
    },
    buildContext: () => skill.buildContext?.() ?? '',
    executeTool: (call, signal) =>
      NOT_IN_THE_APP.has(call.name)
        ? { summary: call.name, output: `${call.name} is not available in this app.`, isError: true }
        : skill.executeTool(call, signal),
  }
}

/** The assistant's comments carry its name, not the name of the person at the Mac. */
export function assistantComments(
  comments: AiCommentsAccess | undefined,
  author: string = COSEC_AUTHOR,
): AiCommentsAccess | undefined {
  const add = comments?.add
  return comments && add
    ? { ...comments, add: (range, text, meta) => add(range, text, { author, initials: 'CA', ...meta }) }
    : comments
}

/** Model turns through the app, which holds the sign-in. */
export function createCosecTransport(): AgentTransport {
  return createAppTransport(askThroughApp)
}

export function createAppTransport(ask: AskModel): AgentTransport {
  return {
    stream(request, callbacks) {
      let over = false
      const end = (finish: () => void): void => {
        if (over) return
        over = true
        finish()
      }
      // words shown as they arrive; whatever of the reply was not streamed follows at the end
      let streamed = ''
      const onDelta = (text: string): void => {
        if (over || !text) return
        streamed += text
        callbacks.onDelta(text)
      }
      void ask({ system: request.system, messages: request.messages, tools: request.tools }, onDelta).then(
        (reply) =>
          end(() => {
            const text = reply.text ?? ''
            if (!streamed) {
              if (text) callbacks.onDelta(text)
            } else if (text.startsWith(streamed) && text.length > streamed.length) {
              callbacks.onDelta(text.slice(streamed.length))
            }
            for (const call of reply.toolCalls ?? []) callbacks.onToolCall(call)
            if (reply.stopReason) callbacks.onStopReason?.(reply.stopReason)
            callbacks.onDone()
          }),
        (err: unknown) =>
          end(() => callbacks.onError(err instanceof Error ? err.message : String(err))),
      )
      return { cancel: () => end(() => callbacks.onDone()) }
    },
  }
}

const SEARCH_MAX = 12
const READ_MAX_LINES = 120

/** The transcript as a skill: search by words, read by line range. */
export function createMeetingSkill(getMeeting: () => CosecMeeting | null): AgentSkill {
  const lines = (): string[] => (getMeeting()?.transcript ?? '').split('\n').filter((l) => l.trim())
  const numbered = (all: string[], from: number, to: number): string =>
    all
      .slice(from, to)
      .map((line, i) => `${from + i + 1}| ${line}`)
      .join('\n')
  const done = (summary: string, output: string): ToolExecution => ({ summary, output })
  return {
    id: 'meeting',
    systemPrompt:
      '# Meeting transcript\n' +
      'search_transcript finds the lines where something was said; read_transcript reads a range of lines. ' +
      'Line numbers are stable. Quote a speaker or time briefly when you rely on the transcript.',
    tools: [
      {
        name: 'search_transcript',
        description:
          'Find transcript lines containing the given words (case-insensitive; every word must appear in the line). Returns matching lines with their line numbers and one line of context either side.',
        inputSchema: {
          type: 'object',
          properties: {
            query: { type: 'string', description: 'words to look for, e.g. a name, a figure, "dividend"' },
          },
          required: ['query'],
        },
      },
      {
        name: 'read_transcript',
        description: `Read transcript lines from..to (1-based, inclusive; at most ${READ_MAX_LINES} lines a call). Omit both to read from the start.`,
        inputSchema: {
          type: 'object',
          properties: {
            from: { type: 'number', description: 'first line, 1-based' },
            to: { type: 'number', description: 'last line, inclusive' },
          },
        },
      },
    ],
    buildContext: () => {
      const meeting = getMeeting()
      if (!meeting) return ''
      const count = lines().length
      return `Meeting: ${meeting.title || 'Untitled'}\nTranscript: ${count} line${count === 1 ? '' : 's'}${count ? ' (search_transcript / read_transcript)' : ' (none available)'}`
    },
    executeTool: (call) => {
      const all = lines()
      if (call.name === 'search_transcript') {
        const words = String(call.input.query ?? '')
          .toLowerCase()
          .split(/\s+/)
          .filter(Boolean)
        if (!words.length) return { summary: 'Search the transcript', output: 'query is required', isError: true }
        const hits: number[] = []
        all.forEach((line, i) => {
          const lower = line.toLowerCase()
          if (words.every((w) => lower.includes(w))) hits.push(i)
        })
        const label = `Searched the transcript for “${words.join(' ')}”`
        if (!hits.length) return done(label, `No line contains: ${words.join(' ')}. Try fewer or different words.`)
        const shown = hits
          .slice(0, SEARCH_MAX)
          .map((i) => numbered(all, Math.max(0, i - 1), Math.min(all.length, i + 2)))
          .join('\n--\n')
        const more = hits.length > SEARCH_MAX ? `\n(${hits.length - SEARCH_MAX} more matches; narrow the query)` : ''
        return done(label, shown + more)
      }
      const from = Math.max(1, Math.floor(Number(call.input.from) || 1))
      const asked = Math.floor(Number(call.input.to) || from + READ_MAX_LINES - 1)
      const to = Math.min(all.length, asked, from + READ_MAX_LINES - 1)
      if (from > all.length) return done('Read the transcript', `The transcript has ${all.length} lines.`)
      const tail = to < all.length ? `\n(lines ${to + 1}–${all.length} follow)` : '\n(end of transcript)'
      return done(`Read the transcript, lines ${from}–${to}`, numbered(all, from - 1, to) + tail)
    },
  }
}

/**
 * Word's own commands, the ones on the ribbon that the document tools do not
 * already cover and that need no dialog: name → what it does (and its value).
 */
export const WORD_COMMANDS: Record<string, string> = {
  'insert-page-break': 'page break at the place given',
  'insert-blank-page': 'blank page at the place given',
  'insert-column-break': 'column break at the place given',
  'insert-horizontal-line': 'horizontal rule at the place given',
  'insert-toc': 'table of contents from the headings, at the place given',
  'update-toc': 'refresh the table of contents (entries and page numbers)',
  'update-index': 'refresh the index',
  'insert-field': 'a live field at the place given; value: the field code, e.g. "PAGE", "NUMPAGES", "DATE \\@ \"d MMMM yyyy\""',
  'insert-symbol': 'a symbol at the place given; value: the character, e.g. "§", "©", "₦", "✓"',
  'page-number': 'page numbers; value: "footer,center" (header|footer, then left|center|right|inside|outside)',
  'page-number-remove': 'remove the page numbers',
  'remove-header-footer': 'clear a header or footer; value: "header" or "footer"',
  'remove-cover-page': 'remove the cover page',
  'page-orientation': 'value: "portrait" or "landscape"',
  'page-columns': 'lay the text out in columns; value: how many, e.g. "2"',
  'page-color': 'page background; value: a hex colour like "#FFFFFF", or "none"',
  'change-case': 'case of the blocks given; value: "upper", "lower", "title", "sentence" or "toggle"',
  'clear-formatting': 'strip direct formatting from the blocks given',
  'table-autofit-contents': 'fit the table at the place given to its contents',
  'table-autofit-window': 'fit the table at the place given to the page width',
  'table-distribute-rows': 'make the rows of the table at the place given the same height',
  'table-distribute-columns': 'make the columns of the table at the place given the same width',
  'table-repeat-header': 'repeat the first row of the table at the place given on every page (toggles)',
  'table-delete-table': 'delete the table at the place given',
  undo: 'undo the last edit',
  redo: 'redo',
}

const WORD_COMMAND_TOOL = 'word_command'

/** The ribbon as a skill: one tool that runs a Word command at a block. */
export function createCommandSkill(
  getEditor: () => Editor,
  run: (command: string, payload?: string) => void,
): AgentSkill {
  const list = Object.entries(WORD_COMMANDS)
    .map(([name, what]) => `- ${name}: ${what}`)
    .join('\n')
  return {
    id: 'word-commands',
    systemPrompt:
      "# Word's own commands\n" +
      `${WORD_COMMAND_TOOL} runs a ribbon command. Use it for what the document tools above do not do (breaks, table of contents, page numbers, fields, columns, case, table fitting, undo). ` +
      'A command works where the caret is: give blockIndex (and endBlockIndex for a range) from the block list; "start" or "end" puts the caret before or after that block\'s text, "select" selects the blocks. ' +
      'These edits apply at once and are not tracked changes.\n' +
      list,
    tools: [
      {
        name: WORD_COMMAND_TOOL,
        description: `Run one of Word's ribbon commands (see "Word's own commands" in the system prompt): ${Object.keys(WORD_COMMANDS).join(', ')}.`,
        inputSchema: {
          type: 'object',
          properties: {
            command: { type: 'string', enum: Object.keys(WORD_COMMANDS) },
            value: { type: 'string', description: 'the value the command takes, when it takes one' },
            blockIndex: { type: 'number', description: 'the block the command acts at (from the block list)' },
            endBlockIndex: { type: 'number', description: 'last block of a range (with place "select")' },
            place: { type: 'string', enum: ['start', 'end', 'select'], description: 'where in the block; default "end"' },
          },
          required: ['command'],
        },
      },
    ],
    executeTool: (call) => {
      const editor = getEditor()
      const command = String(call.input.command ?? '')
      const what = WORD_COMMANDS[command]
      const summary = `Word: ${command.replace(/-/g, ' ')}`
      if (!what) {
        return { summary, isError: true, output: `Unknown command "${command}". Commands: ${Object.keys(WORD_COMMANDS).join(', ')}` }
      }
      const count = editor.state.doc.childCount
      const start = call.input.blockIndex === undefined ? null : Math.floor(Number(call.input.blockIndex))
      if (start !== null) {
        const end = call.input.endBlockIndex === undefined ? start : Math.floor(Number(call.input.endBlockIndex))
        if (!(start >= 0 && end >= start && end < count)) {
          return { summary, isError: true, output: `blockIndex must be 0–${count - 1} (endBlockIndex not before it).` }
        }
        const { from, to } = blockRangePositions(editor, start, end)
        const place = call.input.place === 'start' || call.input.place === 'select' ? call.input.place : 'end'
        if (place === 'select') editor.commands.setTextSelection({ from: from + 1, to: to - 1 })
        else editor.commands.setTextSelection(place === 'start' ? from + 1 : to - 1)
      }
      const before = editor.state.doc
      const value = call.input.value === undefined ? undefined : String(call.input.value)
      try {
        run(command, value === 'none' && command === 'page-color' ? '' : value)
      } catch (err) {
        return { summary, isError: true, output: `${command} failed: ${err instanceof Error ? err.message : String(err)}` }
      }
      const edited = !editor.state.doc.eq(before)
      return {
        summary,
        mutated: true,
        output: edited
          ? `${command}: done, the document text changed. Call get_document_context for the new block list.`
          : `${command}: ran. The document text is the same (page-level settings do not show in the block list; if text should have changed, the caret was probably in the wrong place).`,
      }
    },
  }
}

export function createCosecAgent(deps: {
  editor: Editor
  access: () => CosecAgentAccess | null
  /** runs a ribbon command (the app's runCommand) */
  run?: (command: string, payload?: string) => void
  ask?: AskModel
}): CosecAgent {
  const { editor } = deps
  const transport = createAppTransport(deps.ask ?? askThroughApp)
  let meeting: CosecMeeting | null = currentMeeting
  let author = COSEC_AUTHOR
  let steps: CosecAgentStep[] = []
  let changed = false
  let settle: ((result: CosecAgentResult) => void) | null = null

  const numIds = (): NumIds => {
    const access = deps.access()
    const blocks = access?.blocks ?? []
    return {
      bullet: findNumId(blocks, 'bullet') ?? access?.numIdFallback?.bullet ?? null,
      ordered: findNumId(blocks, 'ordered') ?? access?.numIdFallback?.ordered ?? null,
    }
  }

  const docs = createDocsSkill(
    () => editor,
    numIds,
    () => ({ author }),
    () => assistantComments(deps.access()?.comments, author),
    () => deps.access()?.hf,
    () => false,
    () => ({
      // long-form writing: its own tool-less turn whose reply is the fragment
      write: async (spec, onProgress, signal) => {
        const { system, user } = buildDocWriterRequest(spec, '')
        const outcome = await streamText({
          transport,
          system,
          user,
          ...(signal ? { signal } : {}),
          maxChars: DOC_MAX_CHARS,
          extract: (raw) => ({ text: extractFragment(raw) }),
          onProgress,
        })
        if (outcome.status === 'complete') return { ok: true, html: outcome.text }
        if (outcome.status === 'empty') return { ok: false, error: outcome.error }
        return { ok: true, html: outcome.text, truncated: true }
      },
    }),
    () => deps.access()?.pageSetup,
    () => deps.access()?.extras,
    () => deps.access()?.notes,
    () => false,
  )
  const docsInApp = withoutDesktopTools(docs)

  const commands = deps.run ? [createCommandSkill(() => editor, deps.run)] : []
  const skills = [createMeetingSkill(() => meeting), docsInApp, ...commands]

  const finish = (result: Omit<CosecAgentResult, 'steps' | 'changed'>): void => {
    const done = settle
    settle = null
    done?.({ ...result, steps, changed })
  }

  const loop = new AgentLoop<unknown>({
    transport,
    skill: composeSkills('minutes', COSEC_INTRO, skills),
    maxTurns: 30,
    captureSnapshot: () => editor.getJSON(),
    events: {
      onToolStart: (call) => notify({ type: 'step', label: call.name.replace(/[_-]+/g, ' '), running: true }),
      onToolExecuted: ({ call, execution }) => {
        steps.push({ name: call.name, summary: execution.summary, isError: execution.isError === true })
        if (execution.mutated) changed = true
        notify({ type: 'step', label: execution.summary, running: false })
      },
      onDone: (result) => finish({ text: result.text, cancelled: result.cancelled }),
      onError: (error) => finish({ text: '', error, cancelled: false }),
    },
  })

  return {
    setMeeting: (next) => {
      if (meeting && (meeting.title !== next.title || meeting.transcript !== next.transcript)) loop.reset()
      meeting = next
      currentMeeting = next
    },
    run: (instruction, by) =>
      new Promise((resolve) => {
        if (loop.busy || !instruction.trim()) {
          resolve({ text: '', error: 'The assistant is still working.', cancelled: false, steps: [], changed: false })
          return
        }
        author = by || author
        steps = []
        changed = false
        settle = resolve
        loop.run(instruction.trim())
      }),
    stop: () => loop.cancel(),
    reset: () => {
      loop.reset()
      finish({ text: '', cancelled: true })
    },
    busy: () => loop.busy,
    tools: () => skills.flatMap((skill) => skill.tools).map((tool) => tool.name),
  }
}
