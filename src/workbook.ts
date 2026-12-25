import * as XLSX from 'xlsx'
import { Unzip, UnzipInflate, zipSync, unzipSync } from 'fflate'
import { InputError, type Row, type Value } from './compare'
import type { Loaded } from './read'
import { table, limits } from './table'

export class SheetError extends InputError {
  constructor(
    message: string,
    public sheets: string[],
    public sheet: string,
  ) {
    super(message)
  }
}
const invalid = 'Choose a valid, unencrypted XLSX workbook without macros.'

// SheetJS converts explicit dates to JS Dates, which can roll impossible dates into
// the next month. Keep invalid dates invalid until the user selects their sheet.
function validateDateCells(part: Uint8Array) {
  const xml = new TextDecoder('utf-8', { fatal: true }).decode(part)
  const dateCell = /(<(?:\w+:)?c\b[^>]*?\st\s*=\s*["']d["'][^>]*>\s*<(?:\w+:)?v\b[^>]*>)([^<]*)/g
  const checked = xml.replace(dateCell, (cell, start: string, raw: string) => {
    const iso = /^(\d{4}-\d\d-\d\d)(?:T(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d(?:\.\d{1,3})?)?Z?)?$/
    const day = iso.exec(raw)?.[1]
    const date = new Date(day + 'T00:00:00Z')
    if (!day || !Number.isFinite(date.getTime()) || date.toISOString().slice(0, 10) !== day)
      return start + 'Invalid Date'
    return cell
  })
  return checked === xml ? part : new TextEncoder().encode(checked)
}

// Repack only the bytes that passed the streaming budget. Do not trust ZIP size metadata.
function bounded(bytes: Uint8Array) {
  if (bytes[0] !== 80 || bytes[1] !== 75 || bytes[2] !== 3 || bytes[3] !== 4)
    throw new InputError(invalid)
  // Validate the central directory without expanding any members.
  let members = 0
  unzipSync(bytes, {
    filter: (entry) => {
      if (++members > 500 || entry.originalSize > 32 * 1024 * 1024)
        throw new InputError('Use at most 500 archive entries and 32 MiB expanded.')
      return false
    },
  })
  const parts: Record<string, Uint8Array> = Object.create(null)
  let total = 0,
    count = 0,
    finished = 0
  const archive = new Unzip((file) => {
    if (
      ++count > 500 ||
      file.name.includes('..') ||
      /vbaProject|macrosheet|\.bin$/i.test(file.name)
    )
      throw new InputError(invalid + ' Limit: 500 archive entries.')
    const chunks: Uint8Array[] = []
    let length = 0
    file.ondata = (error, data, final) => {
      if (error) throw new InputError(invalid)
      total += data.length
      if (total > 32 * 1024 * 1024)
        throw new InputError('Workbook expands beyond 32 MiB. Export a smaller workbook.')
      chunks.push(data)
      length += data.length
      if (final) {
        const part = new Uint8Array(length)
        let offset = 0
        for (const chunk of chunks) {
          part.set(chunk, offset)
          offset += chunk.length
        }
        if (Object.hasOwn(parts, file.name)) throw new InputError(invalid)
        parts[file.name] = /^xl\/worksheets\/[^/]+\.xml$/i.test(file.name)
          ? validateDateCells(part)
          : part
        finished++
      }
    }
    file.start()
  })
  archive.register(UnzipInflate)
  for (let i = 0; i < bytes.length; i += 8192)
    archive.push(bytes.subarray(i, i + 8192), i + 8192 >= bytes.length)
  const types = new TextDecoder().decode(parts['[Content_Types].xml'])
  if (
    count !== members ||
    count !== finished ||
    !types.includes('spreadsheetml.sheet.main+xml') ||
    /<Override[^>]*(macroEnabled|vbaProject)/i.test(types) ||
    !parts['xl/workbook.xml']
  )
    throw new InputError(invalid)
  return zipSync(parts, { level: 0 })
}
function value(cell: XLSX.CellObject, addr: string, epoch: boolean, serial: () => unknown): Value {
  if (cell.f !== undefined || cell.F || cell.t === 'e')
    throw new InputError(addr + ': formulas or errors found. Export values only.')
  if (cell.t === 'z' || cell.v == null) return null
  if (typeof cell.v === 'string' || typeof cell.v === 'boolean') return cell.v
  const format = String(cell.z || '')
  const formatted = XLSX.SSF.is_date(format)
  if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) {
    // With cellDates enabled SheetJS leaves the fictitious 1900 leap day numeric.
    if (formatted) throw new InputError(addr + ': invalid Excel date. Use ISO text.')
    return cell.v
  }
  if (cell.t !== 'd' || !(cell.v instanceof Date))
    throw new InputError(addr + ': unsupported value. Export as text.')
  let date = cell.v
  // SheetJS truncates fractional milliseconds when converting serials to Dates.
  // Round the original time fraction so whole seconds do not lose a millisecond.
  if (formatted && Number.isFinite(date.getTime())) {
    const n = serial()
    if (typeof n !== 'number' || !Number.isFinite(n) || (!epoch && Math.floor(n) === 60))
      throw new InputError(addr + ': invalid Excel date. Use ISO text.')
    const day = Math.floor(n)
    const origin = epoch ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, day < 60 ? 31 : 30)
    date = new Date(origin + day * 86400000 + Math.round((n - day) * 86400000))
  }
  if (
    !Number.isFinite(date.getTime()) ||
    date.getUTCFullYear() < (epoch ? 1904 : 1900) ||
    date.getUTCFullYear() > 9999 ||
    (formatted && (!/[yd]/i.test(format) || /\[[hms]+\]/i.test(format)))
  )
    throw new InputError(addr + ': invalid or ambiguous date or time. Use ISO text.')
  return {
    iso: date
      .toISOString()
      .replace(/T00:00:00\.000Z$/, '')
      .replace(/(\.000)?Z$/, ''),
  }
}
export function workbook(bytes: Uint8Array, option = ''): Loaded {
  let sheets: string[] = [],
    sheet = ''
  try {
    const archive = bounded(bytes)
    const options: XLSX.ParsingOptions = {
      type: 'array',
      cellDates: true,
      cellNF: true,
      cellHTML: false,
      cellText: false,
      sheetStubs: true,
      cellFormula: true,
    }
    const book = XLSX.read(archive, options)
    sheets = book.SheetNames.filter((_, i) => !book.Workbook?.Sheets?.[i]?.Hidden)
    if (!sheets.length) throw new InputError('Unhide a worksheet first.')
    sheet = option || sheets[0]
    if (!sheets.includes(sheet)) throw new InputError('Choose a visible worksheet.')
    const ws = book.Sheets[sheet]
    if (!ws?.['!ref']) throw new InputError('Select a sheet with a header row.')
    if (ws['!merges']?.length) throw new InputError('Unmerge cells before comparing this sheet.')
    const { s, e } = XLSX.utils.decode_range(ws['!ref'])
    if (
      ![s.r, s.c, e.r, e.c].every(Number.isSafeInteger) ||
      s.r < 0 ||
      s.c < 0 ||
      e.r < s.r ||
      e.c < s.c ||
      e.c >= 16384 ||
      e.r >= 1048576
    )
      throw new InputError('Invalid worksheet dimensions.')
    limits(e.r - s.r, e.c - s.c + 1)
    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!')) continue
      const { r, c } = XLSX.utils.decode_cell(addr)
      if (r < s.r || r > e.r || c < s.c || c > e.c)
        throw new InputError('Values outside the worksheet range. Re-export the sheet.')
    }
    // Only date-formatted cells need a second view of the selected sheet.
    let raw: XLSX.WorkSheet | undefined
    function serial(addr: string): unknown {
      raw ??= XLSX.read(archive, { ...options, sheets: [sheet], cellDates: false }).Sheets[sheet]
      return raw[addr]?.v
    }
    const epoch = !!book.Workbook?.WBProps?.date1904
    const rows: Row[] = []
    for (let r = s.r; r <= e.r; r++) {
      const values: Value[] = [],
        padded: number[] = []
      for (let c = s.c; c <= e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c }),
          cell = ws[addr]
        const v = cell ? value(cell, addr, epoch, () => serial(addr)) : null
        if (typeof v === 'number' && cell.z && cell.z !== 'General' && cell.z !== '0')
          padded.push(c - s.c)
        values.push(v)
      }
      if (values.some((v) => v !== null && v !== '')) rows.push({ line: r + 1, values, padded })
    }
    return { ...table(rows), sheets, sheet }
  } catch (e) {
    throw new SheetError(e instanceof InputError ? e.message : invalid, sheets, sheet)
  }
}
