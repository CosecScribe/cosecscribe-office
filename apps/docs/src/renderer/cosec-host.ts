/**
 * Whether the editor is running inside the CosecScribe app, and how it talks
 * to it. Added by CosecScribe (this file is not part of upstream GenOffice;
 * Apache-2.0, see the repository LICENSE and NOTICE).
 *
 * Inside the app the editor's AI is the CosecScribe minutes assistant: the
 * editor's own AI pane (ai/AiPanel.tsx), the ribbon's AI buttons and the
 * right-click AI actions all run on the pieces in cosec-agent.ts, in
 * CosecScribe's colours (cosec-theme.css).
 */
type Handler = { postMessage: (m: unknown) => Promise<unknown> | void }
export type CosecHandlers = Record<string, Handler | undefined>

export function cosecHandlers(): CosecHandlers | undefined {
  if (typeof window === 'undefined') return undefined
  return (window as unknown as { webkit?: { messageHandlers?: CosecHandlers } }).webkit
    ?.messageHandlers
}

/** True inside the CosecScribe app (it registers the `cosecModel` handler the assistant's model turns go through). */
export function isCosecHost(): boolean {
  return Boolean(cosecHandlers()?.cosecModel)
}

/** Tell the app something about the assistant: { type: 'ask' | 'step' | 'panel', … }. */
export function tellCosecApp(message: Record<string, unknown>): void {
  try {
    void cosecHandlers()?.cosecAssistant?.postMessage(message)
  } catch {
    // no app listening (tests, a browser)
  }
}
