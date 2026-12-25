import { Fragment, useState } from 'react'
import { canonical, statuses, type Result, type Value } from './compare'
export function Display({ value }: { value?: Value }) {
  if (value === undefined) return <em>Missing record</em>
  return canonical(value) === '' ? (
    <em>Empty cell</em>
  ) : (
    <span className="value">{canonical(value)}</span>
  )
}
export function Results({
  result: r,
  download,
  edit,
  busy,
}: {
  result: Result
  download: () => void
  edit: () => void
  busy: boolean
}) {
  const { entries, counts, fields, key } = r
  const diff = entries.length - counts.Matched
  const [filter, setFilter] = useState(diff ? 'Differences' : 'All')
  const [q, search] = useState('')
  const [page, go] = useState(0)
  const [open, expand] = useState('')
  const shown = entries.filter(
    (e) =>
      (filter === 'All' ||
        filter === e.status ||
        (filter === 'Differences' && e.status !== 'Matched')) &&
      e.id.toLowerCase().includes(q.toLowerCase()),
  )
  function select(f: string) {
    setFilter(f)
    go(0)
    expand('')
  }
  return (
    <section aria-label="Comparison results">
      <div className="bar">
        <div>
          <h1>Comparison results</h1>
          <p role="status">
            {entries.length
              ? `${entries.length} unique records · ${diff} with differences · ${r.changed} changed fields`
              : 'Both tables are empty.'}
          </p>
        </div>
        <div className="actions">
          <button disabled={busy} onClick={edit}>
            Edit inputs
          </button>
          <button className="primary" disabled={busy} onClick={download}>
            <svg viewBox="0 0 24 24">
              <path d="M12 3v12m-5-5 5 5 5-5M4 15v5h16v-5" />
            </svg>
            Export full report
          </button>
        </div>
      </div>
      <div className="metrics">
        {statuses.map((s) => (
          <button key={s} aria-pressed={filter === s} onClick={() => select(s)}>
            <span className={'dot ' + s} />
            {s}
            <strong>{counts[s]}</strong>
          </button>
        ))}
      </div>
      <div className="panel">
        <div className="bar tools">
          <div className="actions">
            {['Differences', 'All'].map((s) => (
              <button key={s} aria-pressed={filter === s} onClick={() => select(s)}>
                {s}
              </button>
            ))}
            <small aria-live="polite">
              {shown.length} of {entries.length} records
            </small>
          </div>
          <input
            type="search"
            spellCheck={false}
            autoComplete="off"
            aria-label="Search by key"
            value={q}
            placeholder={'Search by ' + key}
            onChange={(e) => {
              search(e.target.value)
              go(0)
            }}
          />
        </div>
        {!diff && entries.length > 0 && <p className="notice">All records match.</p>}
        {shown.length ? (
          <div className="scroll">
            <table>
              <thead>
                <tr>
                  <th>Status</th>
                  <th>{key}</th>
                  <th>Changed fields</th>
                  <th>Details</th>
                </tr>
              </thead>
              <tbody>
                {shown.slice(page * 50, page * 50 + 50).map((e) => {
                  const active = open === e.id
                  return (
                    <Fragment key={e.id}>
                      <tr className={active ? 'active' : ''}>
                        <td>
                          <span className={'pill ' + e.status}>{e.status}</span>
                        </td>
                        <td className="value">
                          <b>{e.id}</b>
                        </td>
                        <td>
                          {e.changes.join(', ') ||
                            (e.status === 'Matched' ? 'None' : e.a ? 'Only in A' : 'Only in B')}
                        </td>
                        <td>
                          <button
                            className="link"
                            aria-expanded={active}
                            aria-label={(active ? 'Hide ' : 'Inspect ') + e.id}
                            onClick={() => expand(active ? '' : e.id)}
                          >
                            {active ? 'Hide' : 'Inspect'}
                            <svg viewBox="0 0 20 20">
                              <path d={active ? 'M5 12l5-5 5 5' : 'M5 8l5 5 5-5'} />
                            </svg>
                          </button>
                        </td>
                      </tr>
                      {active && (
                        <tr>
                          <td colSpan={4} className="detail">
                            <table>
                              <thead>
                                <tr>
                                  <th>Field</th>
                                  <th>Original {e.a && '· row ' + e.a.line}</th>
                                  <th>Updated {e.b && '· row ' + e.b.line}</th>
                                </tr>
                              </thead>
                              <tbody>
                                {fields
                                  .filter((f) => !e.changes.length || e.changes.includes(f.name))
                                  .map((f) => (
                                    <tr key={f.name}>
                                      <td>{f.name}</td>
                                      <td>
                                        <Display value={e.a?.values[f.left]} />
                                      </td>
                                      <td className={e.changes.length ? 'new' : ''}>
                                        <Display value={e.b?.values[f.right]} />
                                      </td>
                                    </tr>
                                  ))}
                              </tbody>
                            </table>
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  )
                })}
              </tbody>
            </table>
          </div>
        ) : (
          <p className="notice">
            {entries.length
              ? 'No matching records. Try All or clear your search.'
              : 'No records to display.'}
          </p>
        )}
        {shown.length > 50 && (
          <div className="bar tools">
            <button disabled={!page} onClick={() => go(page - 1)}>
              Previous
            </button>
            Page {page + 1} of {Math.ceil(shown.length / 50)}
            <button disabled={(page + 1) * 50 >= shown.length} onClick={() => go(page + 1)}>
              Next
            </button>
          </div>
        )}
      </div>
    </section>
  )
}
