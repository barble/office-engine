/**
 * Server-side snapshots: replays shared history onto a document headlessly, exactly the way a
 * collaborator applies it, so the result can be saved as the room's new base file.
 *
 * A DOCX room keeps the uploaded file as its base: its operations name paragraphs and runs as the
 * upload has them (ids given in reading order, source runs), which a file saved from a snapshot does
 * not keep. Its snapshot is the upload and the operations that bring it there (`init`, see
 * `docxInit`): a DOCX history is applied to the uploaded file, with the `init` of the snapshot it
 * starts from, by an editor with no view when none is registered. What it saves is the document at
 * `seq`, for a download (the version history), not for joining.
 *
 *   const client = await DocumentClient.open(from.init ? uploadFile : snapshotFile, { worker: false })
 *   const snap = await compact(client, { from: snapshotMeta, batches })
 *   const file = await client.call('save')        // store it, then hub.snapshot(room, snap)
 */
import type { DocumentClient } from '../core/worker/client'
import type { DocxOp } from './docx'
import { docxHost, docxWritten } from './docx-host'
import { docxInit } from './docx-snapshot'
import { startCollab } from './index'
import type { Batch, ClientMsg, HubMsg, Snapshot } from './protocol'
import type { Transport, TransportStatus } from './transport'

export interface CompactOptions {
  /** the snapshot `client` was opened from (default: the original upload, seq 0); one with `init`: the upload */
  from?: Snapshot
  /** batches to apply: every batch after `from.seq`, in order (older ones are ignored) */
  batches: Batch[]
  /** canonical batches kept as the new snapshot's context (default 1000) */
  window?: number
  /**
   * Opens another copy of the file `client` was opened on (a DOCX room's upload). The snapshot's `init` is applied to
   * it, and must give the document `client` reached (the same fingerprint): compact throws otherwise, and there is no
   * snapshot rather than one whose copies would differ from the room's. Pass it whenever the snapshot is to be joined
   * from; without it a DOCX `init` is not checked.
   */
  fresh?: () => Promise<DocumentClient>
}

/** feeds a stored log to a session as if a hub had sent it */
class ReplayTransport implements Transport {
  onMessage?: (msg: HubMsg) => void
  onStatus?: (s: TransportStatus) => void

  constructor(private welcome: HubMsg) {}

  connect() {
    queueMicrotask(() => this.onStatus?.('open'))
  }

  send(msg: ClientMsg) {
    if (msg.t === 'hello') queueMicrotask(() => this.onMessage?.(this.welcome))
  }

  close() {}
}

/**
 * Applies `batches` to `client` (opened on the file of snapshot `from`, or the upload for one that
 * has `init`) and returns the snapshot it now holds: for a DOCX document, with the `init` that
 * brings the upload there. Save the document afterwards with `client.call('save')`.
 */
export async function compact(client: DocumentClient, opts: CompactOptions): Promise<Snapshot> {
  // (DOCX edits are applied by an editor: the view's, or one with no view)
  const host = client.kind === 'docx' ? await docxHost(client) : undefined
  const from: Snapshot = opts.from ?? { seq: 0, ctx: [] }
  // DOCX operations name paragraphs and their runs as the uploaded file has them: a file saved from a snapshot has
  // others, and the history after it would land elsewhere
  if (client.kind === 'docx' && from.seq > 0 && !from.init) throw new Error('compact: a DOCX history is applied to the uploaded file, with the `init` of the snapshot it starts from')
  const batches = opts.batches.filter((b) => b.seq > from.seq).sort((a, b) => a.seq - b.seq)
  batches.forEach((b, i) => {
    if (b.seq !== from.seq + i + 1) throw new Error(`compact: batch ${from.seq + i + 1} is missing`)
  })
  const seq = from.seq + batches.length
  // (the upload as read: what the new `init` changes, and the fingerprint a copy that joins checks its file against)
  const initial = host?.st.blocks.slice()
  let origin = from.origin
  if (host && origin === undefined) {
    await docxWritten(host)
    origin = (await client.direct('collab.digest')) ?? undefined
  }
  const init = from.init ? { init: from.init, ...(from.origin !== undefined ? { origin: from.origin } : {}) } : {}
  // site 0 is never assigned by a hub: every batch is someone else's
  const transport = new ReplayTransport({ t: 'welcome', site: 0, seq, from: from.seq, log: batches, peers: [], ctx: from.ctx, ...init })
  const collab = startCollab(client, { transport, room: '', user: { name: 'compact' }, base: from.seq })
  try {
    await new Promise<void>((resolve, reject) => {
      const check = () => {
        if (collab.status === 'live') resolve()
        else if (collab.status === 'error') reject(new Error(collab.session.error ?? 'compact failed'))
      }
      collab.on('status', check)
      check()
    })
    await collab.session.idle()
    if (host) await docxWritten(host)
    if (collab.session.rev !== seq) throw new Error(`compact: stopped at ${collab.session.rev} of ${seq}`)
    const snap: Snapshot = { seq, ctx: collab.session.context(opts.window ?? 1000) }
    if (host) {
      const ops = [...(from.init ?? []), ...batches.flatMap((b) => (Array.isArray(b.ops) ? b.ops : []))] as DocxOp[]
      snap.init = docxInit(initial!, host.st.blocks, ops)
      if (origin !== undefined) snap.origin = origin
      if (opts.fresh) await checkInit(client, snap, opts.fresh)
    }
    return snap
  } finally {
    collab.close()
  }
}

/** a snapshot's `init`, applied to a fresh copy of the upload (as a copy that joins applies it), gives the document */
async function checkInit(client: DocumentClient, snap: Snapshot, fresh: () => Promise<DocumentClient>) {
  const copy = await fresh()
  try {
    await compact(copy, { from: { seq: snap.seq, ctx: [], init: snap.init, ...(snap.origin !== undefined ? { origin: snap.origin } : {}) }, batches: [], window: 0 })
    const [want, got] = await Promise.all([client.direct('collab.digest'), copy.direct('collab.digest')])
    if (want !== got) throw new Error(`compact: the snapshot's init gives another document (fingerprint ${got}, the history's ${want})`)
  } finally {
    copy.destroy()
  }
}
