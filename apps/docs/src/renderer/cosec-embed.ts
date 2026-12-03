/**
 * CosecScribe embedding hook. Added by CosecScribe (this file is not part of
 * upstream GenOffice; Apache-2.0, see the repository LICENSE and NOTICE).
 *
 * When the editor runs inside the CosecScribe Mac app (a WKWebView, not
 * Electron), the app drives it through `window.cosecDocs`:
 *   run(command, payload)  any named command (`ActionCommandId`): 'bold', 'align-center', 'accept-revision', …
 *   markdown()             the document as Markdown, the way CosecScribe stores minutes
 *   html()                 the editor's HTML
 *   dirty()                whether there are edits not yet saved
 * and, for the minutes assistant beside Word:
 *   text()                 the document as plain text, one paragraph a line (what the assistant reads)
 *   applyEdits(edits, author)  find → replace pairs, recorded as tracked changes under `author`
 *   changes()              how many tracked changes are waiting
 *   resolveAll(action)     accept or reject every tracked change
 *   nextChange()           go to the next tracked change
 *   setAssistant(on)       show the "Ask the assistant" pill on a selection; a click posts
 *                          { type: 'ask', text } to the app's `cosecAssistant` message handler
 *   agent                  the assistant itself, with every document tool (see cosec-agent.ts)
 */
import type { Editor } from '@tiptap/core'
import type { ActionCommandId } from '../shared/commands'
import { createCosecAgent, type CosecAgent, type CosecAgentAccess } from './cosec-agent'
import { executeOps } from './ai/ops'
import { listRevisionEntries } from './ai/revision-ops'
import { documentToMarkdown } from './export-markdown'
import { waitForFullContent } from './phased-content'

export interface AssistantEdit {
  find: string
  replace: string
}

export interface CosecDocs {
  run: (command: string, payload?: string) => void
  markdown: () => Promise<string>
  html: () => string
  dirty: () => boolean
  text: () => string
  applyEdits: (edits: AssistantEdit[], author: string) => { applied: number; missed: number }
  changes: () => number
  resolveAll: (action: 'accept' | 'reject') => void
  nextChange: () => void
  setAssistant: (on: boolean) => void
  agent: CosecAgent
}

/** Markdown the assistant may echo back from stored minutes: emphasis, headings, list markers. */
export function plainLine(line: string): string {
  const heading = /^\s{0,3}#{1,6}\s+/
  // a heading's own number ("## 3. Resolutions") is text in the document; a list item's is not
  const text = heading.test(line) ? line.replace(heading, '') : line.replace(/^\s*(?:[-*•]|\d+[.)])\s+/, '')
  return text.replace(/\*\*|__/g, '').trim()
}

/** One find → replace becomes one per changed line, so each stays inside a paragraph. */
export function splitEdit(edit: AssistantEdit): AssistantEdit[] | null {
  const finds = edit.find.split('\n').map(plainLine)
  const replaces = edit.replace.split('\n').map(plainLine)
  if (finds.length === 1) {
    return finds[0] ? [{ find: finds[0], replace: replaces.filter(Boolean).join(' ') }] : null
  }
  if (finds.length !== replaces.length) return null
  const pairs = finds
    .map((find, i) => ({ find, replace: replaces[i]! }))
    .filter((p) => p.find && p.find !== p.replace)
  return pairs.length ? pairs : null
}

/**
 * Tracked changes as a person counts them: a word struck and its replacement
 * are one change, and reformatting a paragraph that was also reworded is part
 * of that change.
 */
export function countChanges(
  entries: Array<{ type: string; blockIndex: number; from: number; to: number; author: string }>,
): number {
  const isText = (type: string): boolean => type === 'insertion' || type === 'deletion'
  const text = entries.filter((e) => isText(e.type)).sort((a, b) => a.from - b.from)
  let count = 0
  let last: (typeof text)[number] | null = null
  for (const e of text) {
    if (!(last && e.from <= last.to && e.author === last.author && e.blockIndex === last.blockIndex)) count++
    last = last && e.from <= last.to ? { ...e, to: Math.max(e.to, last.to) } : e
  }
  const reworded = new Set(text.map((e) => e.blockIndex))
  const reformatted = new Set(entries.filter((e) => !isText(e.type) && !reworded.has(e.blockIndex)).map((e) => e.blockIndex))
  return count + reformatted.size
}

export function installCosecEmbed(deps: {
  editor: Editor
  run: (command: ActionCommandId, payload?: string) => void
  dirty: () => boolean
  access: () => CosecAgentAccess | null
}): () => void {
  const { editor } = deps
  const agent = createCosecAgent({
    editor,
    access: deps.access,
    run: (command, payload) => deps.run(command as ActionCommandId, payload),
  })
  const pill = createAskPill(editor)
  const api: CosecDocs = {
    run: (command, payload) => deps.run(command as ActionCommandId, payload),
    markdown: async () => {
      await waitForFullContent()
      return documentToMarkdown(editor, { skipTableOfContents: true }).markdown
    },
    html: () => editor.getHTML(),
    dirty: deps.dirty,
    text: () => editor.state.doc.textBetween(0, editor.state.doc.content.size, '\n', '\n'),
    applyEdits: (edits, author) => {
      let applied = 0
      let missed = 0
      for (const edit of edits) {
        const pairs = splitEdit(edit)
        if (!pairs) {
          missed++
          continue
        }
        let changed = 0
        for (const p of pairs) {
          const out = executeOps(editor, [{ op: 'findReplace', find: p.find, replace: p.replace }], {
            track: { author },
            source: 'ai',
            markAi: false,
          })
          if (out.ok) changed += out.results.filter((r) => r.changed > 0).length
        }
        if (changed > 0) applied++
        else missed++
      }
      return { applied, missed }
    },
    changes: () => countChanges(listRevisionEntries(editor.state.doc)),
    resolveAll: (action) => deps.run(action === 'accept' ? 'accept-revision' : 'reject-revision', 'all'),
    nextChange: () => deps.run('revision-next'),
    setAssistant: (on) => pill.enable(on),
    agent,
  }
  const w = window as unknown as { cosecDocs?: CosecDocs }
  w.cosecDocs = api
  return () => {
    pill.destroy()
    agent.reset()
    if (w.cosecDocs === api) delete w.cosecDocs
  }
}

type MessageHandlers = Record<string, { postMessage: (m: unknown) => void } | undefined>

/** The "Ask the assistant" pill under a selection (Mac-WordAssistantSelection). */
function createAskPill(editor: Editor) {
  let enabled = false
  const el = document.createElement('button')
  el.type = 'button'
  el.className = 'cosec-ask-pill'
  el.textContent = '✦ Ask the assistant'
  el.style.cssText =
    'position:fixed;z-index:80;display:none;height:32px;padding:0 13px;border:0;border-radius:16px;' +
    'background:#0D1B2A;color:#fff;font:600 13px Figtree,-apple-system,system-ui,sans-serif;' +
    'box-shadow:0 8px 20px rgba(13,27,42,.25);cursor:pointer'
  document.body.appendChild(el)

  const selected = () => {
    const { from, to, empty } = editor.state.selection
    return empty ? '' : editor.state.doc.textBetween(from, to, '\n', '\n').trim()
  }
  const hide = () => {
    el.style.display = 'none'
  }
  const place = ({ transaction }: { transaction?: { docChanged: boolean } } = {}) => {
    // only a selection the person makes: an edit that moves the selection hides the pill
    if (!enabled || transaction?.docChanged || selected().length < 3) return hide()
    const end = editor.view.coordsAtPos(editor.state.selection.to)
    el.style.display = 'block'
    el.style.left = `${Math.max(8, Math.min(end.left - 60, window.innerWidth - 190))}px`
    el.style.top = `${Math.min(end.bottom + 8, window.innerHeight - 44)}px`
  }
  el.addEventListener('mousedown', (e) => e.preventDefault()) // keep the selection
  el.addEventListener('click', () => {
    const text = selected()
    const handlers = (window as unknown as { webkit?: { messageHandlers?: MessageHandlers } }).webkit?.messageHandlers
    if (text) handlers?.cosecAssistant?.postMessage({ type: 'ask', text })
    hide()
  })
  const onScroll = () => hide()
  editor.on('selectionUpdate', place)
  document.addEventListener('scroll', onScroll, true)
  return {
    enable(on: boolean) {
      enabled = on
      if (!on) hide()
    },
    destroy() {
      editor.off('selectionUpdate', place)
      document.removeEventListener('scroll', onScroll, true)
      el.remove()
    },
  }
}
