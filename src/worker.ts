import { InputError, type Result, compare } from './compare'
import { read, type Loaded } from './read'
import { SheetError } from './workbook'
import { report } from './report'

export type Task =
  | { kind: 'read'; file: File; option: string }
  | { kind: 'export'; result: Result }
  | { kind: 'demo'; files: [File, File] }

export type Reply =
  | { kind: 'read'; table: Loaded }
  | { kind: 'export'; bytes: ArrayBuffer }
  | { kind: 'demo'; tables: [Loaded, Loaded]; result: Result }
  | { kind: 'error'; error: string; sheets?: string[]; sheet?: string }

async function perform(data: Task): Promise<Reply> {
  try {
    switch (data.kind) {
      case 'export':
        return { kind: 'export', bytes: report(data.result) }
      case 'demo': {
        const tables = await Promise.all([read(data.files[0]), read(data.files[1])])
        return { kind: 'demo', tables, result: compare(tables[0], tables[1], 'SKU') }
      }
      case 'read':
        return { kind: 'read', table: await read(data.file, data.option) }
    }
  } catch (e) {
    return {
      kind: 'error',
      error:
        e instanceof InputError ? e.message : 'Processing failed. Try smaller, values-only files.',
      sheets: e instanceof SheetError ? e.sheets : undefined,
      sheet: e instanceof SheetError ? e.sheet : undefined,
    }
  }
}
self.onmessage = async ({ data }: MessageEvent<Task>) => {
  const reply = await perform(data)
  self.postMessage(reply, { transfer: reply.kind === 'export' ? [reply.bytes] : [] })
}
