import { useEffect, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import { compare, indexRows, schema, type Result } from './compare'
import type { Loaded } from './read'
import type { Task, Reply } from './worker'
import { Display, Results } from './Results'
import { samples } from './sample'
import './style.css'

type Slot = {
  file?: File
  table?: Loaded
  error?: string
  sheets?: string[]
  sheet?: string
  choice?: string
}
function optionLabel(name: string) {
  return name
    .replace(/^ +| {2,}| $/g, (spaces) => '␠'.repeat(spaces.length))
    .replace(/\t/g, '⇥')
    .replace(/\r?\n/g, '↵')
}
function save(blob: Blob, name: string) {
  const a = document.createElement('a')
  a.href = URL.createObjectURL(blob)
  a.download = name
  a.click()
  setTimeout(() => URL.revokeObjectURL(a.href), 1500)
}
function Input({
  slot: s,
  i,
  load,
  busy,
}: {
  slot: Slot
  i: number
  load: (file?: File, choice?: string) => void
  busy: boolean
}) {
  const picker = useRef<HTMLInputElement>(null)
  const fileAction = useRef<HTMLButtonElement>(null)
  const selector = useRef<HTMLSelectElement>(null)
  const restore = useRef<'action' | 'selector' | null>(null)
  useEffect(() => {
    if (busy || !restore.current) return
    const target =
      restore.current === 'selector' ? (selector.current ?? fileAction.current) : fileAction.current
    target?.focus()
    restore.current = null
  }, [busy, s])
  function changeFile(file?: File, choice?: string) {
    restore.current = choice === undefined ? 'action' : 'selector'
    load(file, choice)
  }
  const [drag, highlight] = useState(false)
  const label = i ? 'File B · Updated' : 'File A · Original'
  const { file, table: t } = s
  return (
    <section
      className={'panel slot ' + (drag ? 'drag' : '')}
      onDragOver={(e) => {
        e.preventDefault()
        highlight(true)
      }}
      onDragLeave={() => highlight(false)}
      onDrop={(e) => {
        e.preventDefault()
        highlight(false)
        if (!busy && e.dataTransfer.files.length) changeFile(e.dataTransfer.files[0])
      }}
    >
      <h2>{label}</h2>
      <input
        hidden
        ref={picker}
        type="file"
        aria-label={label}
        accept=".csv,.xlsx"
        onChange={(e) => {
          if (!busy && e.target.files?.length) changeFile(e.target.files[0])
          e.target.value = ''
        }}
      />
      {!file ? (
        <div className="drop">
          <svg viewBox="0 0 32 32">
            <path d="M6 3h13l7 7v19H6zM18 3v8h8M16 24V14m-5 5 5-5 5 5" />
          </svg>
          <b>Drop a spreadsheet here</b>
          <small>XLSX or UTF-8 CSV · Up to 5 MiB</small>
          <button
            ref={fileAction}
            aria-label={'Choose file for ' + label}
            disabled={busy}
            onClick={() => picker.current?.click()}
          >
            Choose file
          </button>
        </div>
      ) : (
        <>
          <div className="bar">
            <b>{file.name}</b>
            <div className="actions">
              <button
                ref={fileAction}
                aria-label={'Replace ' + label}
                disabled={busy}
                onClick={() => picker.current?.click()}
              >
                Replace
              </button>
              <button aria-label={'Remove ' + label} disabled={busy} onClick={() => changeFile()}>
                Remove
              </button>
            </div>
          </div>
          {/\.csv$/i.test(file.name) && (
            <label>
              Delimiter{' '}
              <select
                ref={selector}
                aria-label={'Delimiter for ' + label}
                disabled={busy}
                value={s.choice || ''}
                onChange={(e) => changeFile(file, e.target.value)}
              >
                <option value="">
                  Auto{' '}
                  {t?.delimiter &&
                    '· ' + { ',': 'Comma', ';': 'Semicolon', '\t': 'Tab' }[t.delimiter]}
                </option>
                <option value=",">Comma</option>
                <option value=";">Semicolon</option>
                <option value={'\t'}>Tab</option>
              </select>
            </label>
          )}
          {!!s.sheets?.length && (
            <label>
              Worksheet{' '}
              <select
                ref={selector}
                aria-label={'Worksheet for ' + label}
                disabled={busy}
                value={s.sheet}
                onChange={(e) => changeFile(file, e.target.value)}
              >
                {s.sheets.map((h) => (
                  <option key={h} value={h}>
                    {optionLabel(h)}
                  </option>
                ))}
              </select>
            </label>
          )}
          {s.error && <p role="alert">{s.error}</p>}
          {t && (
            <>
              <p>
                {t.rows.length} data rows · {t.headers.length} columns
              </p>
              <div className="scroll">
                <table>
                  <thead>
                    <tr>
                      {t.headers.map((h) => (
                        <th key={h}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {t.rows.slice(0, 3).map((row) => (
                      <tr key={row.line}>
                        {row.values.map((v, j) => (
                          <td key={j}>
                            <Display value={v} />
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </>
      )}
    </section>
  )
}
function App() {
  const [slots, set] = useState<Slot[]>([{}, {}])
  const [key, choose] = useState('')
  const [ack, accept] = useState(false)
  const [result, show] = useState<Result>()
  const [busy, mark] = useState('')
  const [error, warn] = useState('')
  const worker = useRef<Worker | null>(null)
  const timeout = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const [a, b] = slots.map((s) => s.table)
  const columns = a && b ? schema(a, b) : null
  const excluded = columns && columns.onlyA.length + columns.onlyB.length > 0
  const loaded = slots.some((s) => s.file)
  function clear() {
    show(undefined)
    warn('')
    accept(false)
    choose('')
  }
  function reset() {
    clearTimeout(timeout.current)
    worker.current?.terminate()
    worker.current = null
    mark('')
    clear()
    set([{}, {}])
  }
  function run(data: Task, message: string, done: (reply: Reply) => void) {
    warn('')
    mark(message)
    const w = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' })
    worker.current = w
    timeout.current = setTimeout(
      () => finish({ kind: 'error', error: 'Time limit reached. Try a smaller file.' }),
      30000,
    )
    function finish(reply: Reply) {
      w.terminate()
      if (worker.current !== w) return
      clearTimeout(timeout.current)
      worker.current = null
      mark('')
      if (reply.kind !== 'error' && reply.kind !== data.kind)
        return warn('Unexpected worker response. Try again.')
      done(reply)
    }
    w.onmessage = (e: MessageEvent<Reply>) => finish(e.data)
    w.onerror = (e) => {
      e.preventDefault()
      finish({ kind: 'error', error: 'Worker failed. Check browser support or reduce file size.' })
    }
    w.postMessage(data)
  }
  function load(i: number, file?: File, choice = '') {
    clear()
    const next = [...slots]
    next[i] = { file, choice }
    set(next)
    if (file)
      run({ kind: 'read', file, option: choice }, 'Reading file…', (reply) => {
        if (reply.kind === 'error') {
          set(
            next.map((slot, j) =>
              i === j
                ? { file, choice, error: reply.error, sheets: reply.sheets, sheet: reply.sheet }
                : slot,
            ),
          )
          return
        }
        if (reply.kind !== 'read') return
        const t = reply.table
        const updated = [...next]
        updated[i] = {
          file,
          choice,
          table: t,
          sheets: t.sheets,
          sheet: t.sheet,
        }
        set(updated)
        const [left, right] = updated.map((s) => s.table)
        if (left && right) {
          const ids = schema(left, right).shared.filter((h) => /^(sku|id|.*[ _-]id)$/i.test(h))
          if (ids.length === 1) choose(ids[0])
        }
      })
  }
  function demo() {
    const files: [File, File] = [
      new File([samples[0]], 'original.csv'),
      new File([samples[1]], 'updated.csv'),
    ]
    run({ kind: 'demo', files }, 'Comparing inventory…', (reply) => {
      if (reply.kind === 'error') return warn(reply.error)
      if (reply.kind !== 'demo') return
      set(files.map((file, i) => ({ file, table: reply.tables[i] })))
      choose('SKU')
      show(reply.result)
    })
  }
  let issue = ''
  if (columns && a && b && !result) {
    if (columns.shared.length < 2)
      issue = 'Include a shared key and at least one shared value column.'
    else if (key)
      try {
        indexRows(a, key, 'A')
        indexRows(b, key, 'B')
      } catch (e) {
        issue = e instanceof Error ? e.message : 'Check your unique key.'
      }
  }
  return (
    <>
      <header>
        <div className="wrap bar">
          <div className="brand">
            <svg viewBox="0 0 32 32">
              <path d="M5 7h14v18H5zM5 13h14M11 13v12M23 11l4 4-4 4M27 15h-5" />
            </svg>
            Excel File Comparator
          </div>
          <details>
            <summary>How it works</summary>
            <div className="panel help">
              Choose two trusted files and a unique ID. Rows align by trimmed ID, regardless of
              order. Only shared data values are compared. Hidden and filtered rows are included on
              the selected sheet. Use values only, without merges, formulas or errors.
              <p>
                Per file: 5 MiB, 10,000 data rows, 100 columns, 200,000 cells. Compressed workbooks
                can still exhaust memory. Avoid confidential files on public demos.
              </p>
              {samples.map((s, i) => (
                <button
                  className="link"
                  key={i}
                  onClick={() => save(new Blob([s]), i ? 'updated.csv' : 'original.csv')}
                >
                  Download sample {i ? 'B' : 'A'}
                </button>
              ))}
            </div>
          </details>
        </div>
      </header>
      <main className="wrap">
        <div className="bar context">
          <span>
            {result ? (
              <>
                {' '}
                <b>{slots[0].file?.name}</b> → <b>{slots[1].file?.name}</b> · Key <b>{key}</b>
              </>
            ) : (
              'Compare two spreadsheets by ID and see exactly what changed.'
            )}
          </span>
          {(loaded || busy) && (
            <button className="link" onClick={reset}>
              {busy ? 'Cancel and reset' : 'Start over'}
            </button>
          )}
        </div>
        {busy && <p role="status">{busy}</p>}
        {error && <p role="alert">{error}</p>}
        {result ? (
          <Results
            result={result}
            edit={() => {
              show(undefined)
              warn('')
            }}
            busy={!!busy}
            download={() =>
              run({ kind: 'export', result }, 'Preparing full report…', (r) => {
                if (r.kind === 'error') warn(r.error)
                if (r.kind === 'export') save(new Blob([r.bytes]), 'comparison-report.xlsx')
              })
            }
          />
        ) : (
          <>
            <div className="inputs">
              {slots.map((s, i) => (
                <Input key={i} slot={s} i={i} busy={!!busy} load={(f, c) => load(i, f, c)} />
              ))}
            </div>
            {!loaded && (
              <div className="sample">
                <button disabled={!!busy} className="primary" onClick={demo}>
                  Try sample data <span aria-hidden>→</span>
                </button>{' '}
                Explore a fictional inventory comparison.
              </div>
            )}
            {columns && a && b && (
              <div className="panel settings">
                <label>
                  Unique key{' '}
                  <select disabled={!!busy} value={key} onChange={(e) => choose(e.target.value)}>
                    <option value="">Select column</option>
                    {columns.shared.map((h) => (
                      <option key={h} value={h}>
                        {optionLabel(h)}
                      </option>
                    ))}
                  </select>
                </label>
                {issue && <p role="alert">{issue}</p>}
                <p>Shared columns · {columns.shared.join(', ')}</p>
                <p>
                  Excluded from A · {columns.onlyA.join(', ') || 'None'}
                  <br />
                  Excluded from B · {columns.onlyB.join(', ') || 'None'}
                </p>
                {excluded && (
                  <label>
                    <input
                      type="checkbox"
                      checked={ack}
                      onChange={(e) => accept(e.target.checked)}
                    />{' '}
                    I agree to exclude columns found in only one file.
                  </label>
                )}
                <small>
                  Use text IDs for leading zeros and long numbers. Excel may lose precision beyond
                  15 digits.
                </small>
                <button
                  className="primary"
                  disabled={!!busy || !key || !!issue || (!!excluded && !ack)}
                  onClick={() => show(compare(a, b, key))}
                >
                  Compare files
                </button>
              </div>
            )}
          </>
        )}
        <footer className="bar">
          <span>Files are processed in this browser.</span>
          <details>
            <summary>Licenses</summary>
            <a href="./LICENSE">MIT</a> · <a href="./THIRD_PARTY_NOTICES.md">Third-party notices</a>
          </details>
        </footer>
      </main>
    </>
  )
}
createRoot(document.getElementById('root')!).render(<App />)
