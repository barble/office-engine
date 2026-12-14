/**
 * Save marks: what saving a workbook goes by besides the model, which cells, rows and sections of a sheet are written
 * again from the model (the rest keeping the bytes of the file), and whether the calculation chain goes. Two copies of
 * a workbook that hold the same model save the same bytes only if they hold the same marks too.
 *
 * Marks only grow, until the workbook is saved. Undoing an operation puts the model back as it was before it; in
 * collaboration that is not enough: an operation of one's own that is still pending is taken back to put one of
 * somebody else's before it, and may then be dropped (or come back changed). Its marks must go with it, or the copy
 * that tried it saves other bytes than a copy that never had it (a cell of the file's `<t>y</t>` written again as
 * `<t xml:space="preserve">y</t>`, a calculation chain dropped). They must not go further: a remote operation that
 * commuted with the pending one was applied on top of it, and stays when the pending one is taken back; what it
 * marked stays too, even where the pending one had marked first (a column width each: one `<cols>` to write).
 *
 * So each mark set while an operation that may be taken back runs is owned by it (`MarkOwner`), and goes when the
 * last operation that owns it is taken back, unless it is also needed by what is not taken back: it was there before
 * them, or a remote operation (or anything else) set it since. An operation sequenced by the hub is never taken back:
 * what it owns is then the workbook's for good.
 */

/** where the marks of a sheet (or of the editor) tell what is set on them */
export interface MarkHolder {
  log?: MarkTracker
}

/** a set of save marks (cell keys, rows): what is added to it is told to its holder's tracker */
export class MarkSet extends Set<number> {
  constructor(private holder: MarkHolder) {
    super()
  }

  override add(x: number): this {
    // (the holder is set once `super()` is done: a set made with no values adds none before)
    this.holder?.log?.touch(this, x, this.has(x))
    return super.add(x)
  }
}

/** save marks that are flags (bits), told to their holder's tracker when set */
export class MarkFlags {
  private bits = 0
  constructor(private holder: MarkHolder) {}

  has(bit: number): boolean {
    return (this.bits & bit) !== 0
  }

  set(bit: number, on: boolean) {
    if (!on) {
      this.bits &= ~bit
      return
    }
    this.holder.log?.touch(this, bit, this.has(bit))
    this.bits |= bit
  }
}

/** an operation that may be taken back, and the marks it set */
export interface MarkOwner {
  touched: [MarkSet | MarkFlags, number][]
}

interface Owned {
  owners: Set<MarkOwner>
  /** needed by what is not taken back: there before its owners, or set since by something else */
  base: boolean
}

export class MarkTracker {
  private owned = new Map<MarkSet | MarkFlags, Map<number, Owned>>()
  /** what is told now: an operation's marks, those a taking back adds (`fresh`), or anything else's */
  private mode: MarkOwner | { fresh: [MarkSet | MarkFlags, number][] } | null = null

  /** whether an operation's marks are being told now */
  get busy(): boolean {
    return this.mode !== null
  }

  touch(on: MarkSet | MarkFlags, key: number, present: boolean) {
    const m = this.mode
    if (m === null || 'fresh' in m) {
      if (m && !present) m.fresh.push([on, key])
      else if (!m) {
        // a remote operation, or anything else: what it marks stays, whoever else owns it
        const o = this.owned.get(on)?.get(key)
        if (o) o.base = true
      }
      return
    }
    let byKey = this.owned.get(on)
    if (!byKey) this.owned.set(on, (byKey = new Map()))
    let o = byKey.get(key)
    if (!o) byKey.set(key, (o = { owners: new Set(), base: present }))
    if (!o.owners.has(m)) {
      o.owners.add(m)
      m.touched.push([on, key])
    }
  }

  /** the marks set from now on are `owner`'s (null: nobody's, they stay) */
  run(owner: MarkOwner | null) {
    this.mode = owner
  }

  /**
   * `owner` was taken back (`reverted`: its change was undone, and `undo` undid it, whatever that marked anew going
   * too), or is the workbook's for good (sequenced by the hub, or no longer to be taken back).
   */
  release(owner: MarkOwner, reverted: boolean, undo?: () => void) {
    if (reverted && undo) {
      // (marks that taking it back adds were not there before it, nor since: what they mark is as the file has it)
      const fresh: [MarkSet | MarkFlags, number][] = []
      this.mode = { fresh }
      try {
        undo()
      } finally {
        this.mode = null
      }
      for (const [on, key] of fresh) if (!this.owned.get(on)?.has(key)) unset(on, key)
    }
    for (const [on, key] of owner.touched) {
      const byKey = this.owned.get(on)
      const o = byKey?.get(key)
      if (!o) continue
      o.owners.delete(owner)
      if (!reverted) o.base = true
      if (o.owners.size) continue
      byKey!.delete(key)
      if (!byKey!.size) this.owned.delete(on)
      if (!o.base) unset(on, key)
    }
    owner.touched = []
  }
}

function unset(on: MarkSet | MarkFlags, key: number) {
  if (on instanceof MarkSet) on.delete(key)
  else on.set(key, false)
}
