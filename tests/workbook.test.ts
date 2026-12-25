import { zipSync, unzipSync, strFromU8, strToU8 } from 'fflate'
import { expect, it } from 'vitest'
import * as X from 'xlsx'
import { workbook } from '../src/workbook'
import { compare, InputError } from '../src/compare'
import { csv } from '../src/read'
import { report } from '../src/report'
import { samples } from '../src/sample'
function fixture(edit: (ws: X.WorkSheet) => void = () => {}, epoch = false) {
  const book = X.utils.book_new()
  for (const name of ['Hidden', 'Inventory', 'Other']) {
    const ws = X.utils.aoa_to_sheet([
      ['ID', 'Value'],
      [1, name],
    ])
    if (name === 'Inventory') edit(ws)
    X.utils.book_append_sheet(book, ws, name)
  }
  book.Workbook = {
    WBProps: { date1904: epoch },
    Sheets: book.SheetNames.map((name, i) => ({ name, Hidden: i ? 0 : 1 })),
  }
  return new Uint8Array(X.write(book, { type: 'array', bookType: 'xlsx', compression: true }))
}
// Write the actual XML cell so the fixture cannot turn into a numeric date on save.
function explicitDate(iso: string, general = false, epoch = false) {
  const parts = unzipSync(fixture(undefined, epoch))
  const path = 'xl/worksheets/sheet2.xml'
  const cell = '<c r="B2" t="d"' + (general ? ' s="0"' : '') + '><v>' + iso + '</v></c>'
  parts[path] = strToU8(strFromU8(parts[path]).replace(/<c r="B2"[^>]*>.*?<\/c>/, cell))
  const bytes = zipSync(parts)
  expect(strFromU8(unzipSync(bytes)[path])).toContain(cell)
  return bytes
}
it('keeps explicit General dates distinct from ordinary numbers and rejects date keys', () => {
  const t = workbook(explicitDate('1970-01-01', true))
  const numeric = workbook(
    fixture((ws) => {
      ws.B2 = { t: 'n', v: 25569, z: 'General' }
    }),
  )
  expect(numeric.rows[0].values).toEqual([1, 25569])
  expect(compare(t, numeric, 'ID').counts.Modified).toBe(1)
  expect(compare(t, csv('ID,Value\n1,1970-01-01'), 'ID').counts.Matched).toBe(1)
  expect(() => compare(t, t, 'Value')).toThrow(/text or whole-number/)
})
it('preserves unformatted calendar dates and datetimes across workbook epochs', () => {
  for (const epoch of [false, true]) {
    const day = workbook(explicitDate('2024-02-29T00:00:00', false, epoch))
    const time = workbook(explicitDate('2024-02-29T23:59:59.123', false, epoch))
    expect(day.rows[0].values[1]).toEqual({ iso: '2024-02-29' })
    expect(time.rows[0].values[1]).toEqual({ iso: '2024-02-29T23:59:59.123' })
    expect(compare(day, time, 'ID').counts.Modified).toBe(1)
  }
})
it('rejects impossible dates, offsets and ambiguous explicit times', () => {
  for (const bad of [
    '1900-02-29',
    '2023-02-29',
    '2024-13-01',
    '12:30:00',
    '2024-01-01T00:30:00+07:00',
    '2024-02-01T24:15:00',
    'invalid',
  ]) {
    expect(() => workbook(explicitDate(bad))).toThrow(/date/i)
  }
})
it('handles both sides of the Excel leap day and the 1904 origin', () => {
  function serial(n: number, epoch = false, z = 'yyyy-mm-dd') {
    return workbook(
      fixture((ws) => {
        ws.B2 = { t: 'n', v: n, z }
      }, epoch),
    ).rows[0].values[1]
  }
  expect(serial(59)).toEqual({ iso: '1900-02-28' })
  expect(serial(61)).toEqual({ iso: '1900-03-01' })
  expect(serial(0, true)).toEqual({ iso: '1904-01-01' })
  expect(serial(60, true)).toEqual({ iso: '1904-03-01' })
  expect(serial(2958465)).toEqual({ iso: '9999-12-31' })
  expect(() => serial(2958466)).toThrow(/date/)
  for (const n of [0, 60, 60.5, -1]) expect(() => serial(n)).toThrow(/date/)
  expect(() => serial(1.5, false, 'hh:mm')).toThrow(/time/)
})
it('rounds numeric timestamps to milliseconds before comparing with explicit dates', () => {
  for (const epoch of [false, true]) {
    const day = epoch ? 43830 : 45292
    for (const [ms, time] of [
      [7000, '00:00:07'],
      [1001, '00:00:01.001'],
      [86399999, '23:59:59.999'],
    ] as const) {
      const t = workbook(fixture((ws) => {
        ws.B2 = { t: 'n', v: day + ms / 86400000, z: 'yyyy-mm-dd hh:mm:ss.000' }
      }, epoch))
      const iso = '2024-01-01T' + time
      expect(t.rows[0].values[1]).toEqual({ iso })
      expect(compare(t, workbook(explicitDate(iso + 'Z', false, epoch)), 'ID').counts.Matched).toBe(1)
    }
  }
})
it('compares multiline CSV and XLSX text without changing parsed values', () => {
  const a = csv('ID,Value\r\n1,"a\r\nb"')
  const b = workbook(
    fixture((ws) => {
      ws.B2 = { t: 's', v: 'a\nb' }
    }),
  )
  const r = compare(a, b, 'ID')
  expect(r.counts.Matched).toBe(1)
  expect(r.entries[0].a?.values[1]).toBe('a\r\nb')
  expect(r.entries[0].b?.values[1]).toBe('a\nb')
  const strings = strFromU8(unzipSync(new Uint8Array(report(r)))['xl/sharedStrings.xml'])
  expect(strings).toContain('a_x000d_\nb')
  expect(strings).toContain('a\nb')
})
it('compares the selected visible sheet against CSV and includes hidden rows', () => {
  const input = fixture((ws) => {
    ws['!rows'] = [{}, { hidden: true }]
  })
  const t = workbook(input)
  expect(t.sheets).toEqual(['Inventory', 'Other'])
  expect(compare(t, csv('Value,ID\nInventory,1'), 'ID').counts.Matched).toBe(1)
  expect(workbook(input, 'Other').rows[0].values[1]).toBe('Other')
  expect(() => workbook(input, 'Hidden')).toThrow(/visible worksheet/)
})
it.each([
  [false, 25569, '1970-01-01'],
  [true, 24107.5, '1970-01-01T12:00:00'],
  [false, 1, '1900-01-01'],
] as const)('reads the workbook date epoch %s and serial %s', (epoch, n, iso) => {
  const t = workbook(
    fixture((ws) => {
      ws.B2 = { t: 'n', v: n, z: 'yyyy-mm-dd hh:mm:ss' }
    }, epoch),
  )
  expect(t.rows[0].values[1]).toEqual({ iso })
})
it('rejects malformed inputs, merged cells, errors, formulas and excessive dimensions', () => {
  expect(() => workbook(new Uint8Array([1, 2, 3]))).toThrow(/valid, unencrypted/)
  expect(() =>
    workbook(
      fixture((ws) => {
        ws['!merges'] = [X.utils.decode_range('A1:B1')]
      }),
    ),
  ).toThrow(/Unmerge/)
  for (const cell of [
    { t: 'n', f: '1+1' },
    { t: 'n', v: 2, f: '1+1' },
    { t: 'e', v: 7 },
  ])
    expect(() =>
      workbook(
        fixture((ws) => {
          ws.B2 = cell
        }),
      ),
    ).toThrow(/values only/)
  expect(() =>
    workbook(
      fixture((ws) => {
        ws['!ref'] = 'A1:B10002'
      }),
    ),
  ).toThrow(/10,000/)
})
it('rejects a truncated archive or a renamed macro workbook', () => {
  const bytes = fixture()
  expect(() => workbook(bytes.slice(0, -32))).toThrow(/valid, unencrypted/)
  const parts = unzipSync(bytes)
  parts['xl/vbaProject.bin'] = new Uint8Array(1)
  expect(() => workbook(zipSync(parts))).toThrow(/macros/)
})
it('rejects unsafe numeric IDs, zero padding and unsupported key types', () => {
  for (const cell of [
    { t: 'n', v: 1, z: '000' },
    { t: 'n', v: 1e15 },
    { t: 'b', v: false },
  ]) {
    const t = workbook(
      fixture((ws) => {
        ws.A2 = cell
      }),
    )
    expect(() => compare(t, t, 'ID')).toThrow(/text/)
  }
})
it('exports all categories, source rows and one row per changed field', () => {
  const result = compare(csv(samples[0]), csv(samples[1]), 'SKU')
  const { Sheets: s, SheetNames: n } = X.read(report(result))
  expect(n).toEqual(['Summary', 'Records', 'Changes'])
  expect(s.Summary.B10.v).toBe(3)
  expect(s.Records.A2).toMatchObject({ t: 's', v: '001' })
  expect(X.utils.sheet_to_json(s.Records, { header: 1 })).toContainEqual([
    '005',
    'Modified',
    6,
    5,
    2,
    'Marker',
    'Marker',
    'East',
    'North',
    '18',
    '20',
  ])
  expect(X.utils.sheet_to_json(s.Changes, { header: 1 })).toEqual([
    ['Key', 'Field', 'Original', 'Updated'],
    ['002', 'Quantity', '45', '42'],
    ['005', 'Warehouse', 'East', 'North'],
    ['005', 'Quantity', '18', '20'],
  ])
  expect(Array.from('234567', (i) => s.Records['B' + i].v)).toEqual([
    'Matched',
    'Modified',
    'Removed',
    'Matched',
    'Modified',
    'Added',
  ])
})
it('writes literal text including formula prefixes and retains negative numbers', () => {
  const a = csv('ID,=header\n+key,A')
  const b = csv('ID,=header\n+key,B')
  for (const v of [
    '_x0041_',
    '&amp;',
    '=1+1',
    '+1',
    '-1',
    '@name',
    '\t=1',
    '\r=2',
    'https://example.org',
    '<b>text</b>',
  ]) {
    a.rows[0].values[1] = v
    b.rows[0].values[1] = -42
    const { Records, Changes } = X.read(report(compare(a, b, 'ID'))).Sheets
    for (const cell of [Records.A2, Records.F2, Changes.B2, Changes.C2]) {
      expect(cell.t).toBe('s')
      expect(cell.f).toBeUndefined()
      expect(cell.l).toBeUndefined()
    }
    expect(Changes.C2.v).toBe(v)
    expect(Records.G2).toMatchObject({ t: 'n', v: -42 })
  }
})
it('stops before truncating an oversized report cell', () => {
  const t = csv('ID,V\n1,' + 'x'.repeat(32768))
  expect(() => report(compare(t, t, 'ID'))).toThrow(/32,767/)
})
it('checks the final shared string size and round-trips literal escapes at the boundary', () => {
  const t = csv('ID,V\n001,test')
  for (const value of [
    'x'.repeat(32766),
    'x'.repeat(32767),
    '🔑' + 'x'.repeat(32752) + '_x0041_',
    '_x005F__x000D_',
  ]) {
    t.rows[0].values[1] = value
    const { Records } = X.read(report(compare(t, t, 'ID'))).Sheets
    expect(Records.F2.v === value).toBe(true)
    expect(Records.G2.t).toBe('s')
  }
  t.rows[0].values[1] = 'x'.repeat(32755) + '_x0041_'
  const exportTooLong = () => report(compare(t, t, 'ID'))
  expect(exportTooLong).toThrow(InputError)
  expect(exportTooLong).toThrow(/32,767/)
})
