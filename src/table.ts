import { InputError, canonical, type Row, type Table } from './compare'
export function limits(rows: number, cols: number) {
  if (rows > 10000 || cols > 100 || rows * cols > 200000)
    throw new InputError(
      'Reduce the range to 10,000 data rows, 100 columns and 200,000 data cells or fewer.',
    )
}
export function table(rows: Row[]): Table {
  const first = rows.shift()
  if (!first) throw new InputError('No headers found. Include a header row.')
  const headers = first.values.map((v) => canonical(v).trim())
  if (headers.includes('') || new Set(headers).size !== headers.length)
    throw new InputError('Give each column a unique, non-blank header.')
  return { headers, rows }
}
