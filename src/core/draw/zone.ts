/** Time zones by their IANA names ("Europe/Berlin"), for the dates a header or a field prints. */

/** the name of a time zone as the runtime knows it; a RangeError that says so for one it does not */
export function checkTimeZone(name: unknown): string {
  if (typeof name !== 'string' || !name.trim()) throw new RangeError('`timeZone` is an IANA time zone name such as Europe/Berlin')
  try {
    return new Intl.DateTimeFormat('en-US', { timeZone: name.trim() }).resolvedOptions().timeZone
  } catch {
    throw new RangeError(`Unknown time zone “${name}”: give an IANA name such as Europe/Berlin`)
  }
}

const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']

/** an instant whose "local" parts (the getters a picture of a date reads) are those of a time zone */
class ZonedDate extends Date {
  constructor(
    t: number,
    private parts: Record<string, number>,
  ) {
    super(t)
  }
  override getFullYear() {
    return this.parts.year
  }
  override getMonth() {
    return this.parts.month - 1
  }
  override getDate() {
    return this.parts.day
  }
  override getDay() {
    return this.parts.weekday
  }
  override getHours() {
    return this.parts.hour
  }
  override getMinutes() {
    return this.parts.minute
  }
  override getSeconds() {
    return this.parts.second
  }
}

/** `date` as it reads in `timeZone` (a name `checkTimeZone` has passed) */
export function inTimeZone(date: Date, timeZone: string): Date {
  const parts: Record<string, number> = {}
  const f = new Intl.DateTimeFormat('en-US', { timeZone, hourCycle: 'h23', year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric', second: 'numeric', weekday: 'short' })
  for (const p of f.formatToParts(date)) {
    if (p.type === 'weekday') parts.weekday = Math.max(0, WEEKDAYS.indexOf(p.value))
    else if (p.type !== 'literal') parts[p.type] = Number(p.value) % (p.type === 'hour' ? 24 : Infinity)
  }
  return new ZonedDate(date.getTime(), parts)
}
