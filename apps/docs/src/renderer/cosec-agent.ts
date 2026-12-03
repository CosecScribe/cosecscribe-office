/**
 * CosecScribe minutes assistant, working in Word. Added by CosecScribe (this
 * file is not part of upstream GenOffice; Apache-2.0, see the repository
 * LICENSE and NOTICE).
 *
 * The Mac app's assistant panel is native; the work happens here. One request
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
import { createDocsSkill } from './ai/docs-skill'
import { buildDocWriterRequest, DOC_MAX_CHARS, extractFragment } from './ai/doc-writer'
import { findNumId, type NumIds } from './ai/protocol'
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

const INTRO = [
  'You are the CosecScribe minutes assistant. You work inside Word, on the minutes of a meeting, for a company secretary.',
  'The document open in the editor is the minutes. The meeting transcript is available through search_transcript and read_transcript.',
  '- Facts (names, dates, figures, who proposed and seconded, what was resolved) come from the transcript, the minutes and what the secretary tells you. Check the transcript before you change a fact, and say so when it disagrees. Never invent.',
  '- Do the work yourself with the tools: wording, structure, formatting, tables, numbering, styles, page setup, headers and footers, comments. Do not tell the secretary how to do it by hand.',
  '- Your edits are recorded as tracked changes that the secretary accepts or rejects. Do not accept or reject changes unless asked.',
  '- Keep the house style of the minutes (headings, numbering, fonts) unless asked to change it.',
  '- Reply in plain text, no Markdown, in one to three short sentences: what you changed or the answer. Only claim what the tools actually did.',
].join('\n')

type Handlers = Record<
  string,
  { postMessage: (m: unknown) => Promise<unknown> | void } | undefined
>

function handlers(): Handlers | undefined {
  return (window as unknown as { webkit?: { messageHandlers?: Handlers } }).webkit?.messageHandlers
}

function notify(message: Record<string, unknown>): void {
  try {
    void handlers()?.cosecAssistant?.postMessage(message)
  } catch {
    // no app listening (tests, a browser)
  }
}

interface ModelReply {
  text?: string
  toolCalls?: AgentToolCall[]
  stopReason?: string
}

/** One model turn through the app. Rejects with the app's error text. */
export type AskModel = (request: {
  system: string
  messages: unknown[]
  tools: unknown[]
}) => Promise<ModelReply>

const askThroughApp: AskModel = async (request) => {
  const handler = handlers()?.cosecModel
  if (!handler) throw new Error('The assistant is not available here.')
  return ((await handler.postMessage(request)) ?? {}) as ModelReply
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
      void ask({ system: request.system, messages: request.messages, tools: request.tools }).then(
        (reply) =>
          end(() => {
            if (reply.text) callbacks.onDelta(reply.text)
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

export function createCosecAgent(deps: {
  editor: Editor
  access: () => CosecAgentAccess | null
  ask?: AskModel
}): CosecAgent {
  const { editor } = deps
  const transport = createAppTransport(deps.ask ?? askThroughApp)
  let meeting: CosecMeeting | null = null
  let author = 'CosecScribe assistant'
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
    () => deps.access()?.comments,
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
  // the docs skill without what needs the desktop bridge
  const docsInApp: AgentSkill = {
    id: docs.id,
    get systemPrompt() {
      return docs.systemPrompt
    },
    get tools() {
      return docs.tools.filter((tool) => !NOT_IN_THE_APP.has(tool.name))
    },
    buildContext: () => docs.buildContext?.() ?? '',
    executeTool: (call, signal) =>
      NOT_IN_THE_APP.has(call.name)
        ? { summary: call.name, output: `${call.name} is not available in this app.`, isError: true }
        : docs.executeTool(call, signal),
  }

  const finish = (result: Omit<CosecAgentResult, 'steps' | 'changed'>): void => {
    const done = settle
    settle = null
    done?.({ ...result, steps, changed })
  }

  const loop = new AgentLoop<unknown>({
    transport,
    skill: composeSkills('minutes', INTRO, [createMeetingSkill(() => meeting), docsInApp]),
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
    tools: () => [...createMeetingSkill(() => meeting).tools, ...docsInApp.tools].map((tool) => tool.name),
  }
}
