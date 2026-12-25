import { Buffer } from 'node:buffer'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import process from 'node:process'
import { chromium } from 'playwright-core'
import { preview } from 'vite'
import fs from 'node:fs'
import * as X from 'xlsx'
import assert from 'node:assert/strict'

function verifyReport(bytes) {
  const book = X.read(bytes)
  assert.deepEqual(book.SheetNames, ['Summary', 'Records', 'Changes'])
  const { Summary, Records, Changes } = book.Sheets
  const rows = (sheet) => X.utils.sheet_to_json(sheet, { header: 1 })
  assert.deepEqual(rows(Summary).slice(1, 10), [
    ['File A rows', 5],
    ['File B rows', 5],
    ['Unique records', 6],
    ['Key', 'SKU'],
    ['Modified', 2],
    ['Added', 1],
    ['Removed', 1],
    ['Matched', 2],
    ['Changed fields', 3],
  ])
  assert.equal(Records['!ref'], 'A1:K7')
  assert.deepEqual(
    rows(Records)
      .slice(1)
      .map((row) => row.slice(0, 2)),
    [
      ['001', 'Matched'],
      ['002', 'Modified'],
      ['003', 'Removed'],
      ['004', 'Matched'],
      ['005', 'Modified'],
      ['006', 'Added'],
    ],
  )
  assert.deepEqual(rows(Changes).slice(1), [
    ['002', 'Quantity', '45', '42'],
    ['005', 'Warehouse', 'East', 'North'],
    ['005', 'Quantity', '18', '20'],
  ])
  assert(
    !book.Props?.Author && !book.Props?.LastAuthor && !book.Props?.Company,
    'Unexpected author metadata',
  )
  const parts = unzipSync(bytes)
  assert(!Object.keys(parts).some((p) => /externalLinks|vbaProject|docProps\/custom/i.test(p)))
  for (const [name, part] of Object.entries(parts)) {
    if (name.endsWith('.rels')) {
      const xml = strFromU8(part)
      assert(!/TargetMode="External"|\/hyperlink/i.test(xml), 'Unexpected external relationship')
      for (const [, target] of xml.matchAll(/Target="([^"]+)"/g)) {
        assert(
          Object.hasOwn(parts, (name === '_rels/.rels' ? '' : 'xl/') + target),
          'Unexpected relationship target',
        )
      }
    }
    if (name.startsWith('docProps/'))
      assert(
        !/file:|[a-z]:\\|@|\.csv|\.xlsx/i.test(strFromU8(part)),
        'Unexpected document property',
      )
  }
}

function inventoryWorkbook() {
  const wb = X.utils.book_new()
  for (const name of ['Stock List', 'Stock  List', 'Stock List ']) {
    X.utils.book_append_sheet(
      wb,
      X.utils.aoa_to_sheet([
        ['Item ID', 'Item  ID', 'Date', 'Description'],
        ['A', 'B', 'date placeholder', name === 'Stock List' ? 'Old' : 'Line 1\nLine 2'],
      ]),
      name,
    )
  }
  const parts = unzipSync(X.write(wb, { type: 'buffer' }))
  for (const path of ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']) {
    const xml = strFromU8(parts[path]).replace(
      /<c r="C2"[^>]*>.*?<\/c>/,
      '<c r="C2" t="d"><v>2024-02-29</v></c>',
    )
    assert(xml.includes('t="d"'))
    parts[path] = strToU8(xml)
  }
  return {
    name: 'stock.xlsx',
    mimeType: 'application/octet-stream',
    buffer: Buffer.from(zipSync(parts)),
  }
}

async function verifyLicenses(page, url) {
  await page.locator('footer summary').click()
  for (const [label, path] of [
    ['MIT', 'LICENSE'],
    ['Third-party notices', 'THIRD_PARTY_NOTICES.md'],
  ]) {
    const link = page.getByRole('link', { name: label, exact: true })
    assert.equal(await link.evaluate((a) => a.href), url + path)
    const response = await page.request.get(url + path)
    assert(response.ok())
    const text = await response.text()
    assert(text === fs.readFileSync(path, 'utf8'), 'Distribution license differs from source')
    if (path === 'LICENSE') assert.match(text, /^MIT License\s+Copyright \(c\) 2026 Ricky Kosasih/)
    else {
      const apache = fs.readFileSync('node_modules/xlsx/LICENSE', 'utf8').trim()
      const normalize = (s) => s.trim().replace(/\s+/g, ' ')
      const attribution = apache.slice(apache.lastIndexOf('Copyright (C)'))
      const block = text
        .split('SheetJS Community Edition -- https://sheetjs.com/')[1]
        ?.split(/Apache License\r?\n/)[0]
      assert(block && normalize(block) === normalize(attribution), 'Incomplete SheetJS attribution')
      assert(normalize(text).includes(normalize(apache)), 'Incomplete Apache license')
    }
  }
}

const base = '/excel-file-comparator/'
const server = await preview({ base, preview: { host: '127.0.0.1', port: 0, open: false } })
let browser
try {
  browser = await chromium.launch({ channel: 'msedge', headless: true })
  for (const width of [1440, 375]) {
    const page = await browser.newPage({ viewport: { width, height: 900 } })
    page.setDefaultTimeout(4500)
    const url = 'http://127.0.0.1:' + server.httpServer.address().port + base
    const errors = []
    const expected = new Set([
      url,
      ...fs.readdirSync('dist/assets').map((name) => url + 'assets/' + name),
    ])
    const loaded = new Set()
    let requests = 0
    page.on('console', (m) => {
      if (m.type() === 'error') errors.push(m.type())
    })
    page.on('pageerror', (e) => errors.push(e.name))
    page.context().on('request', (r) => {
      const staticGet = r.method() === 'GET' && r.postDataBuffer() === null
      // Edge opens its own internal download UI in this browser context.
      if (staticGet && r.url().startsWith('edge://')) return
      requests++
      if (!staticGet || !expected.has(r.url())) errors.push('Unexpected network request')
      else loaded.add(r.url())
    })
    page.on('requestfailed', () => errors.push('Asset request failed'))
    page.on('response', (response) => {
      if (!response.ok()) errors.push('Unsuccessful asset response')
    })
    const by = (name) => page.getByRole('button', { name, exact: true }),
      click = (name) => by(name).click(),
      key = page.getByRole('combobox', { name: 'Unique key', exact: true }),
      count = async (n) =>
        page
          .locator('.tools')
          .getByText(n + ' of 6 records', { exact: true })
          .waitFor(),
      details = async (id, fields) => {
        await click('Inspect ' + id)
        const body = page.locator('tr.active + tr .detail tbody')
        await body.waitFor()
        const actual = await body
          .locator('tr')
          .evaluateAll((rows) => rows.map((row) => Array.from(row.cells, (c) => c.textContent)))
        assert(
          JSON.stringify(actual) === JSON.stringify(fields),
          'Unexpected fields or values in expanded record',
        )
      }
    const check = async () =>
      assert(
        await page.evaluate(
          () => globalThis.document.documentElement.scrollWidth <= globalThis.innerWidth,
        ),
      )
    await page.goto(url)
    await check()
    await page.keyboard.press('Tab')
    assert(
      await page.evaluate(
        () =>
          globalThis.getComputedStyle(globalThis.document.activeElement).outlineStyle === 'solid',
      ),
    )
    await click('Try sample data')
    await count(4)
    assert.equal(
      await page.locator('section [role=status]').innerText(),
      '6 unique records · 4 with differences · 3 changed fields',
    )
    for (const name of ['Matched 2', 'Modified 2', 'Added 1', 'Removed 1']) await by(name).waitFor()
    await details('005', [
      ['Warehouse', 'East', 'North'],
      ['Quantity', '18', '20'],
    ])
    await check()
    if (process.argv.includes('--capture'))
      await page.screenshot({
        path: width === 1440 ? '.tmp/result.png' : '.tmp/mobile.png',
        fullPage: true,
      })
    await page.getByRole('searchbox').fill('002')
    await count(1)
    await details('002', [['Quantity', '45', '42']])
    await click('Modified 2')
    await count(1)
    const download = page.waitForEvent('download')
    await click('Export full report')
    const dl = await download
    assert.equal(dl.suggestedFilename(), 'comparison-report.xlsx')
    verifyReport(fs.readFileSync(await dl.path()))
    await page.getByRole('searchbox').fill('')
    await click('Added 1')
    await count(1)
    await by('Inspect 006').waitFor()
    await click('All')
    await count(6)
    await click('Edit inputs')
    assert.equal(await by('Export full report').count(), 0)
    assert.equal(await key.inputValue(), 'SKU')
    await key.selectOption('Warehouse')
    await page
      .getByRole('alert')
      .filter({ hasText: 'File A, rows 2 and 4: duplicate key' })
      .waitFor()
    assert(await by('Compare files').isDisabled())
    await click('Start over')
    const file = async (i, s) => page.locator('input[type=file]').nth(i).setInputFiles(csvFile(s))
    const csvFile = (s) => ({ name: 'test.csv', mimeType: 'text/csv', buffer: Buffer.from(s) })
    const A = 'File A · Original',
      B = 'File B · Updated'
    const combo = (name) => page.getByRole('combobox', { name, exact: true })
    const focused = async (button) => {
      await button.waitFor()
      await page.waitForFunction(
        (element) => element === globalThis.document.activeElement,
        await button.elementHandle(),
      )
    }
    const pick = async (action, side, input) => {
      const button = by(action + ' ' + side)
      await page.locator('main > [role=status]').waitFor({ state: 'hidden' })
      await button.focus()
      const picker = page.waitForEvent('filechooser')
      await button.press('Enter')
      await (await picker).setFiles(input)
      await focused(by('Replace ' + side))
    }
    await pick('Choose file for', A, csvFile('ID,V\n1,<img src=x onerror=alert(1)>'))
    await page.getByRole('cell', { name: '<img src=x onerror=alert(1)>', exact: true }).waitFor()
    assert.equal(await page.locator('img').count(), 0)
    await combo('Delimiter for ' + A).selectOption(',')
    await focused(combo('Delimiter for ' + A))
    await pick('Choose file for', B, csvFile('ID,V\n1,a\n 1 ,b'))
    await combo('Delimiter for ' + B).waitFor()
    await page
      .getByRole('alert')
      .filter({ hasText: 'File B, rows 2 and 3: duplicate key' })
      .waitFor()
    assert(await by('Compare files').isDisabled())
    await by('Remove ' + B).press('Space')
    await focused(by('Choose file for ' + B))
    assert(
      await by('Choose file for ' + B).evaluate(
        (el) => globalThis.getComputedStyle(el).outlineStyle === 'solid',
      ),
    )
    await pick(
      'Replace',
      A,
      csvFile(' Item ID ,Item  ID,Date,Description\r\nA,B,2024-02-29,"Line 1\r\nLine 2"'),
    )
    await pick('Choose file for', B, inventoryWorkbook())
    const sheets = combo('Worksheet for ' + B)
    assert.equal(await sheets.inputValue(), 'Stock List')
    assert.equal(await key.inputValue(), '')
    await key.selectOption('Item ID')
    await click('Compare files')
    await details('A', [['Description', 'Line 1\r\nLine 2', 'Old']])
    await click('Edit inputs')
    await sheets.press('ArrowDown')
    await focused(sheets)
    assert.equal(await sheets.inputValue(), 'Stock  List')
    assert.equal(await key.inputValue(), '')
    for (const [dropdown, names] of [
      [sheets, ['Stock List', 'Stock␠␠List', 'Stock List␠']],
      [key, ['Select column', 'Item ID', 'Item␠␠ID', 'Date', 'Description']],
    ]) {
      const labels = await dropdown.locator('option').allTextContents()
      assert.deepEqual(labels, names)
      assert.equal(new Set(labels.map((name) => name.replace(/\s+/g, ' '))).size, labels.length)
    }
    await key.press('ArrowDown')
    await key.press('ArrowDown')
    assert.equal(await key.inputValue(), 'Item  ID')
    await click('Compare files')
    await page.locator('section').getByText('All records match.', { exact: true }).waitFor()
    await by('Inspect B').waitFor()
    await click('Edit inputs')
    await pick('Replace', B, csvFile('Item ID,Date\nX,2024-03-01'))
    assert.equal(await key.inputValue(), 'Item ID')
    assert.equal(await sheets.count(), 0)
    assert.equal(await by('Export full report').count(), 0)
    await by('Remove ' + A).press('Enter')
    await focused(by('Choose file for ' + A))
    await click('Start over')
    assert.equal(await by('Export full report').count(), 0)
    await check()
    await file(0, 'ID,V,OnlyA\n' + Array.from({ length: 52 }, (_, i) => i + ',zero,x').join('\n'))
    await page.locator('.slot p').filter({ hasText: '52 data rows' }).waitFor()
    await file(1, 'ID,V\n0,zero')
    const ack = page.getByRole('checkbox', { name: /I agree/ })
    await ack.waitFor()
    assert(await by('Compare files').isDisabled())
    await ack.check()
    await click('Compare files')
    await click('Next')
    await details('51', [['V', 'zero', 'Missing record']])
    await click('Start over')
    await verifyLicenses(page, url)
    // Hold real worker replies so reset and stale delivery have deterministic ordering.
    await page.evaluate(() => {
      const Native = globalThis.Worker
      globalThis.pending = []
      globalThis.Worker = class extends Native {
        postMessage(data) {
          const deliver = this.onmessage
          this.onmessage = (event) => globalThis.pending.push(() => deliver(event))
          super.postMessage(data)
        }
      }
    })
    await click('Try sample data')
    await page.waitForFunction(() => globalThis.pending.length === 1)
    await click('Cancel and reset')
    await file(0, 'ID,V\n1,current')
    await page.waitForFunction(() => globalThis.pending.length === 2)
    await page.evaluate(() => globalThis.pending.shift()())
    await by('Cancel and reset').waitFor()
    assert.equal(await by('Export full report').count(), 0)
    await page.evaluate(() => globalThis.pending.shift()())
    await page.getByRole('cell', { name: 'current', exact: true }).waitFor()
    await click('Start over')
    assert.equal(await by('Export full report').count(), 0)
    assert(
      await page.evaluate(
        async () =>
          !globalThis.localStorage.length &&
          !globalThis.sessionStorage.length &&
          !globalThis.document.cookie &&
          !(await globalThis.caches.keys()).length &&
          !(await globalThis.indexedDB.databases()).length &&
          !(await globalThis.navigator.serviceWorker.getRegistrations()).length,
      ),
    )
    assert.equal((await page.context().cookies()).length, 0)
    assert.deepEqual([...new Set(errors)], [])
    assert.equal(loaded.size, expected.size, 'Missing production assets')
    process.stdout.write(['PASS', width, requests, 'requests'].join(' ') + '\n')
    await page.close()
  }
} finally {
  await browser?.close()
  await server.close()
}
