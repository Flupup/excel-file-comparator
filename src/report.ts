import * as XLSX from 'xlsx'
import { InputError, literal, statuses, type Result } from './compare'
type Scalar = string | number | boolean
export function report(result: Result): ArrayBuffer {
  const { counts, key, changed, fields, entries, columns } = result
  const book = XLSX.utils.book_new()
  let cells = 0,
    chars = 0
  function add(name: string, labels: string[], rows: Iterable<Scalar[]>) {
    const ws: XLSX.WorkSheet = {}
    const widths = labels.map(() => 12)
    let r = 0
    function append(values: Scalar[]) {
      values.forEach((v, c) => {
        // SheetJS applies the cell limit to the escaped shared string.
        const stored = typeof v === 'string' ? v.replace(/_(?=x[0-9a-f]{4}_)/gi, '_x005F_') : v
        const size = String(stored).length
        if (size > 32767)
          throw new InputError(
            'A report cell exceeds 32,767 characters after Excel escaping. Shorten the value or header.',
          )
        chars += size
        if (++cells > 1600000 || chars > 16000000)
          throw new InputError(
            'Report exceeds 1.6 million cells or 16 million characters. Split the input.',
          )
        widths[c] = Math.min(48, Math.max(widths[c], size + 3))
        ws[XLSX.utils.encode_cell({ r, c })] = {
          v: stored,
          t: typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : 's',
        }
      })
      r++
    }
    append(labels)
    for (const row of rows) append(row)
    ws['!ref'] = XLSX.utils.encode_range({ r: 0, c: 0 }, { r: r - 1, c: labels.length - 1 })
    ws['!autofilter'] = { ref: ws['!ref'] }
    ws['!cols'] = widths.map((wch) => ({ wch }))
    XLSX.utils.book_append_sheet(book, ws, name)
  }
  add(
    'Summary',
    ['Metric', 'Value'],
    [
      ['File A rows', entries.length - counts.Added],
      ['File B rows', entries.length - counts.Removed],
      ['Unique records', entries.length],
      ['Key', key],
      ...statuses.map((s) => [s, counts[s]]),
      ['Changed fields', changed],
      ...fields.map((f) => ['Compared', f.name]),
      ...columns.onlyA.map((h) => ['Excluded A', h]),
      ...columns.onlyB.map((h) => ['Excluded B', h]),
    ],
  )
  function* records() {
    for (const { id, status, a, b, changes } of entries)
      yield [
        id,
        status,
        a?.line ?? '',
        b?.line ?? '',
        changes.length,
        ...fields.flatMap((f) => [
          a ? literal(a.values[f.left]) : '',
          b ? literal(b.values[f.right]) : '',
        ]),
      ]
  }
  add(
    'Records',
    [
      'Key',
      'Status',
      'A row',
      'B row',
      'Changed fields',
      ...fields.flatMap((f) => ['Original · ' + f.name, 'Updated · ' + f.name]),
    ],
    records(),
  )
  function* differences() {
    for (const { id, a, b, changes } of entries) {
      if (!a || !b || !changes.length) continue
      const names = new Set(changes)
      for (const f of fields)
        if (names.has(f.name))
          yield [id, f.name, literal(a.values[f.left]), literal(b.values[f.right])]
    }
  }
  add('Changes', ['Key', 'Field', 'Original', 'Updated'], differences())
  return XLSX.write(book, { bookType: 'xlsx', type: 'array', compression: true, bookSST: true })
}
