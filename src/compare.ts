export class InputError extends Error {}
export type Value = string | number | boolean | null | { iso: string }
export type Row = { line: number; values: Value[]; padded?: number[] }
export type Table = { headers: string[]; rows: Row[] }
export const statuses = ['Modified', 'Added', 'Removed', 'Matched'] as const
export type Status = (typeof statuses)[number]
export type Entry = { id: string; status: Status; a?: Row; b?: Row; changes: string[] }
export const literal = (v: Value) => (v === null ? '' : typeof v === 'object' ? v.iso : v)
export const canonical = (v: Value) =>
  typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(literal(v))
const comparable = (v: Value) => canonical(v).replace(/\r\n/g, '\n')

export function schema(a: Table, b: Table) {
  const shared = a.headers.filter((h) => b.headers.includes(h))
  return {
    shared,
    onlyA: a.headers.filter((h) => !shared.includes(h)),
    onlyB: b.headers.filter((h) => !shared.includes(h)),
  }
}
export function indexRows(table: Table, key: string, file: string) {
  const col = table.headers.indexOf(key)
  const map = new Map<string, Row>()
  for (const row of table.rows) {
    const v = row.values[col]
    const where = `File ${file}, row ${row.line}`
    if (v === null || v === undefined || canonical(v).trim() === '')
      throw new InputError(`${where}: missing key. Fill every key or select another column.`)
    if (typeof v !== 'number' && typeof v !== 'string')
      throw new InputError(`${where}: use text or whole-number IDs.`)
    if (
      typeof v === 'number' &&
      (!Number.isSafeInteger(v) || Math.abs(v) >= 1e15 || row.padded?.includes(col))
    )
      throw new InputError(
        `${where}: formatted or unsafe numeric key. Export the original IDs as text.`,
      )
    const id = String(v).trim()
    const previous = map.get(id)
    if (previous)
      throw new InputError(
        `File ${file}, rows ${previous.line} and ${row.line}: duplicate key “${id.slice(0, 50)}”. Use unique IDs.`,
      )
    map.set(id, row)
  }
  return map
}
export function compare(a: Table, b: Table, key: string) {
  const columns = schema(a, b)
  const fields = columns.shared
    .filter((h) => h !== key)
    .map((name) => ({ name, left: a.headers.indexOf(name), right: b.headers.indexOf(name) }))
  if (!columns.shared.includes(key) || !fields.length)
    throw new InputError('Use a shared key and at least one shared value column.')
  const A = indexRows(a, key, 'A'),
    B = indexRows(b, key, 'B')
  const entries: Entry[] = []
  const counts = { Matched: 0, Modified: 0, Added: 0, Removed: 0 }
  let changed = 0
  for (const [id, row] of A) {
    const other = B.get(id)
    const changes = other
      ? fields
          .filter((f) => comparable(row.values[f.left]) !== comparable(other.values[f.right]))
          .map((f) => f.name)
      : []
    const status = !other ? 'Removed' : changes.length ? 'Modified' : 'Matched'
    entries.push({ id, status, a: row, b: other, changes })
    counts[status]++
    changed += changes.length
  }
  for (const [id, row] of B)
    if (!A.has(id)) {
      entries.push({ id, status: 'Added', b: row, changes: [] })
      counts.Added++
    }
  const { Matched, Modified, Added, Removed } = counts
  if (
    Matched + Modified + Removed !== a.rows.length ||
    Matched + Modified + Added !== b.rows.length ||
    entries.length !== Matched + Modified + Removed + Added
  )
    throw new InputError('Incomplete comparison. Check the input tables.')
  return { entries, counts, changed, fields, key, columns }
}
export type Result = ReturnType<typeof compare>
