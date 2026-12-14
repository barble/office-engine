/**
 * A DOCX editor with no view, for applying a room's shared history where nobody looks at the document: a server's
 * `compact` (snapshots, the arbiter's fingerprint). DOCX edits are made by the editor (its model, then the paragraphs
 * it writes to the worker): a history is applied by one, as on every collaborator's copy.
 */
import type { DocumentClient } from '../core/worker/client'
import { DocxEditor, type DocState } from '../react/docx/DocxEditor'
import { getHost, registerHost } from './hosts'
import type { DocxHost } from './docx'

/** the client's DOCX editor host: the one a view registered, or a new one with no view, on the document as read */
export async function docxHost(client: DocumentClient): Promise<DocxHost> {
  const have = getHost<DocxHost>(client, 'docx')
  if (have) return have
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  const offBlocks = client.on('docx:blocks', (b) => st.blocks.push(...b))
  let offDone = () => {}
  const done = new Promise<void>((resolve) => (offDone = client.on('docx:done', () => resolve())))
  void client.call('docx.start')
  await done
  offBlocks()
  offDone()
  const host: DocxHost = { editor: new DocxEditor(client, st, () => {}), st }
  registerHost(client, 'docx', host)
  return host
}

/** once every paragraph the editor changed is written to the worker: what it saves, and its fingerprint, are whole */
export async function docxWritten(host: DocxHost): Promise<void> {
  while (host.editor.busy) await new Promise((r) => setTimeout(r, 5))
}
