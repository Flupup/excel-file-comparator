import Papa from 'papaparse'
import { InputError, type Row, type Table } from './compare'
import { workbook } from './workbook'
import { limits, table } from './table'
export type Loaded = Table & { sheets?: string[]; sheet?: string; delimiter?: string }
export function csv(source: string, choice = ''): Loaded {
  const text = source.replace(/^\uFEFF/, '')
  // eslint-disable-next-line no-control-regex
  if (/[\x00-\x08\x0B\x0C\x0E-\x1F]/u.test(text))
    throw new InputError('Use a UTF-8 text CSV without binary data.')
  const delimiter =
    choice ||
    Papa.parse<string[]>(text, {
      preview: 10,
      delimitersToGuess: [',', ';', '\t'],
      dynamicTyping: false,
    }).meta.delimiter
  // Papa accepts some stray quotes. Validate field boundaries and cap the rectangle first.
  let quoted = false,
    start = true,
    closed = false,
    width = 1,
    row = 1
  for (let i = 0; i < text.length; i++) {
    const c = text[i]
    if (quoted) {
      if (c === '"') {
        if (text[i + 1] === '"') i++
        else {
          quoted = false
          closed = true
        }
      }
    } else if (c === delimiter || c === '\n' || c === '\r') {
      if (c === delimiter) {
        width++
        limits(0, width)
      } else {
        if (c === '\r' && text[i + 1] === '\n') i++
        row++
        width = 1
      }
      start = true
      closed = false
    } else {
      if (closed || (c === '"' && !start))
        throw new InputError('Check quoting or delimiter at CSV row ' + row + '.')
      quoted = c === '"'
      start = false
    }
  }
  if (quoted) throw new InputError('Close the quoted field at CSV row ' + row + '.')
  const rows: Row[] = []
  let line = 0
  Papa.parse<string[]>(text, {
    delimiter,
    dynamicTyping: false,
    step(result) {
      line++
      if (result.errors.length) throw new InputError('Check CSV syntax at row ' + line + '.')
      const values = result.data
      if (values.every((v) => v === '')) return
      if (rows.length && values.length !== rows[0].values.length)
        throw new InputError(
          'Inconsistent field count at row ' + line + '. Check the delimiter and missing fields.',
        )
      limits(line - (rows[0]?.line ?? line), values.length)
      rows.push({ line, values })
    },
  })
  return { ...table(rows), delimiter }
}
export async function read(file: File, option = ''): Promise<Loaded> {
  if (file.size > 5 * 1024 * 1024) throw new InputError('Choose a file up to 5 MiB.')
  if (!/\.(csv|xlsx)$/i.test(file.name))
    throw new InputError('Choose a UTF-8 CSV or a standard XLSX file.')
  const bytes = new Uint8Array(await file.arrayBuffer())
  if (/\.xlsx$/i.test(file.name)) return workbook(bytes, option)
  try {
    return csv(new TextDecoder('utf-8', { fatal: true }).decode(bytes), option)
  } catch (e) {
    if (e instanceof InputError) throw e
    throw new InputError('Save the file as UTF-8 CSV and check its syntax.')
  }
}
