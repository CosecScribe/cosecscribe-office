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
 */
import type { Editor } from '@tiptap/core'
import type { ActionCommandId } from '../shared/commands'
import { documentToMarkdown } from './export-markdown'
import { waitForFullContent } from './phased-content'

export interface CosecDocs {
  run: (command: string, payload?: string) => void
  markdown: () => Promise<string>
  html: () => string
  dirty: () => boolean
}

export function installCosecEmbed(deps: {
  editor: Editor
  run: (command: ActionCommandId, payload?: string) => void
  dirty: () => boolean
}): () => void {
  const api: CosecDocs = {
    run: (command, payload) => deps.run(command as ActionCommandId, payload),
    markdown: async () => {
      await waitForFullContent()
      return documentToMarkdown(deps.editor).markdown
    },
    html: () => deps.editor.getHTML(),
    dirty: deps.dirty,
  }
  const w = window as unknown as { cosecDocs?: CosecDocs }
  w.cosecDocs = api
  return () => {
    if (w.cosecDocs === api) delete w.cosecDocs
  }
}
