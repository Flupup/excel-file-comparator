import { it, expect } from 'vitest'
import { compare, canonical, schema, type Value } from '../src/compare'
import { csv, read } from '../src/read'
import { samples } from '../src/sample'
const [a, b] = samples.map((s) => csv(s))
const result = compare(a, b, 'SKU')
it('aligns the reordered inventory and counts each ID once', () => {
  expect(result.counts).toEqual({ Matched: 2, Modified: 2, Removed: 1, Added: 1 })
  expect(result.entries.map((e) => [e.id, e.status])).toEqual([
    ['001', 'Matched'],
    ['002', 'Modified'],
    ['003', 'Removed'],
    ['004', 'Matched'],
    ['005', 'Modified'],
    ['006', 'Added'],
  ])
  expect(result.changed).toBe(3)
  expect(
    result.entries.flatMap((e) =>
      result.fields
        .filter((f) => e.changes.includes(f.name))
        .map((f) => [e.id, f.name, e.a?.values[f.left], e.b?.values[f.right]]),
    ),
  ).toEqual([
    ['002', 'Quantity', '45', '42'],
    ['005', 'Warehouse', 'East', 'North'],
    ['005', 'Quantity', '18', '20'],
  ])
})
it('ignores order and handles either empty side', () => {
  const empty = csv('SKU,Product')
  expect(compare(a, { ...a, rows: [...a.rows].reverse() }, 'SKU').counts.Matched).toBe(5)
  expect(compare(a, empty, 'SKU').counts.Removed).toBe(5)
  expect(compare(empty, a, 'SKU').counts.Added).toBe(5)
  expect(compare(empty, empty, 'SKU').entries).toEqual([])
})
it('trims only key boundaries and treats a key change as removal and addition', () => {
  const x = csv(' ID ,V\n x ,1\na b,2\n001,3')
  const y = csv('ID,V\nx,1\na  b,2\n1,3')
  expect(compare(x, y, 'ID').counts).toEqual({ Matched: 1, Modified: 0, Removed: 2, Added: 2 })
})
it('preserves source references when skipping blanks', () => {
  const t = csv('ID,V\n1,A\n\n 1 ,B')
  expect(() => compare(t, t, 'ID')).toThrow(/rows 2 and 4/)
  expect(() => compare(csv('ID,V\n ,a'), t, 'ID')).toThrow(/missing key/)
})
it('rejects duplicates in B even when A is valid', () => {
  expect(() => compare(csv('ID,V\n1,A'), csv('ID,V\n1,B\n 1 ,C'), 'ID')).toThrow(
    /File B, rows 2 and 3: duplicate key/,
  )
})
it('equates only CRLF and LF inside non-key text', () => {
  const a = csv('ID,V\r\n1,"A\r\nB"')
  const other = (v: string) => csv('ID,V\n1,"' + v + '"')
  expect(compare(a, other('A\nB'), 'ID').counts.Matched).toBe(1)
  expect(compare(a, a, 'ID').counts.Matched).toBe(1)
  for (const v of ['A\nC', 'A\n\nB', ' A\nB', 'A\nB ', 'A  \nB', 'a\nB', 'AB', 'A\rB']) {
    expect(compare(a, other(v), 'ID').counts.Modified).toBe(1)
  }
  expect(compare(a, other('A\nB'), 'V').counts).toEqual({
    Added: 1,
    Removed: 1,
    Matched: 0,
    Modified: 0,
  })
})
it('identifies excluded columns and requires a value column', () => {
  const t = csv('SKU,Product,Notes\n001,Notebook,new')
  expect(schema(a, t)).toEqual({
    shared: ['SKU', 'Product'],
    onlyA: ['Warehouse', 'Quantity'],
    onlyB: ['Notes'],
  })
  expect(compare(a, t, 'SKU').counts.Matched).toBe(1)
  expect(() => compare(a, csv('SKU,Other'), 'SKU')).toThrow(/shared value column/)
  expect(() => compare(a, t, 'Notes')).toThrow(/shared key/)
})
it('treats object property names and Unicode as ordinary values', () => {
  const t = csv('__proto__,constructor\nconstructor,鉛筆\n__proto__,🔑')
  expect(compare(t, t, '__proto__').counts.Matched).toBe(2)
})
it('keeps text exact and compares underlying values', () => {
  const check = (v: Value, w: Value) => canonical(v) === canonical(w)
  expect(check('', null)).toBe(true)
  expect(check(42, '42')).toBe(true)
  for (const [v, w] of [
    [0, null],
    [false, ''],
    [false, 0],
    [42, '042'],
    [42, '42.00'],
    ['x', 'X'],
    ['a', 'a '],
    [1.001, 1.002],
  ] as const)
    expect(check(v, w)).toBe(false)
})
it('reads BOM, CRLF, embedded newlines, Unicode and escaped quotes', () => {
  const t = csv('\uFEFFID,Name\r\n001,"A, ""B""\r\né"\r\n')
  expect(t.rows[0].values).toEqual(['001', 'A, "B"\r\né'])
  expect(csv('ID;Name\n1;=2').rows[0].values).toEqual(['1', '=2'])
  expect(csv('ID\tName\n1\tX').delimiter).toBe('\t')
})
it.each([
  ['ID, ID ', /unique, non-blank header/],
  ['ID,,Name', /unique, non-blank header/],
  ['A,B\n1', /field count at row 2/],
  ['A,B\n1,2,3', /field count at row 2/],
  ['A,B\n1,"x', /quoted field at CSV row 2/],
  ['A,B\n1,a"b', /quoting or delimiter at CSV row 2/],
  ['', /No headers/],
] as const)('rejects malformed CSV %j', (s, reason) => expect(() => csv(s)).toThrow(reason))
it('counts the full rectangle including empty rows and rejects excess width', () => {
  const wide = Array.from({ length: 101 }, (_, i) => 'h' + i)
  expect(() => csv(wide.join(','))).toThrow(/100 columns/)
  expect(() => csv(wide.slice(1).join(',') + '\n'.repeat(2001) + wide.slice(1).join(','))).toThrow(
    /200,000/,
  )
})
it('blocks unsupported file formats, invalid UTF-8 and large files', async () => {
  await expect(read(new File(['a'], 'a.xls'))).rejects.toThrow(/standard XLSX/)
  await expect(read(new File([new Uint8Array([255])], 'a.csv'))).rejects.toThrow(/UTF-8/)
  await expect(read(new File([new Uint8Array(5242881)], 'a.csv'))).rejects.toThrow(/5 MiB/)
})
