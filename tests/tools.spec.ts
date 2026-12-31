import { existsSync, mkdtempSync, readFileSync, rmdirSync, unlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import type { HelperLike } from '../src/helper-client.js'
import { formatOpened, formatStatus } from '../src/format.js'
import { formulasOf, latexToOmml } from '../src/omml.js'
import { DEFAULTS, resolveConfig } from '../src/settings.js'
import { appOf, createTools } from '../src/tools.js'

interface Call { cmd: string; args: Record<string, unknown> }

function setup(reply: (cmd: string, args: Record<string, unknown>) => unknown, vision = true, settings = DEFAULTS) {
  const calls: Call[] = []
  const helper: HelperLike = {
    async call<T>(cmd: string, args: Record<string, unknown> = {}) { calls.push({ cmd, args }); return reply(cmd, args) as T },
    onEvent: () => () => {},
    dispose() {},
  }
  const tools = createTools({
    helper,
    settings: () => settings,
    async saveImage(_data, name) { return { attachmentId: 'a1', mediaType: 'image/png', bytes: 3, width: 10, height: 20, name } as never },
    vision: async () => vision,
  })
  const run = async (name: string, args: Record<string, unknown>) => {
    const tool = tools.find(item => item.name === name)!
    return await (tool.execute as (args: unknown, exec: unknown) => Promise<{ text: string; image?: unknown }>)(args, {})
  }
  return { calls, run, tools }
}

describe('the office suite', () => {
  it('is Microsoft Office or WPS as set, and left to the helper otherwise', () => {
    expect(resolveConfig({}).suite).toBe('auto')
    expect(resolveConfig({ suite: { get: () => 'wps' } }).suite).toBe('wps')
    expect(resolveConfig({ suite: 'libre' }).suite).toBe('auto')
  })

  it('names the WPS apps and says what is missing there', () => {
    const doc = { app: 'word' as const, suite: 'wps', name: 'a.docx', path: 'C:\\a.docx', saved: true, active: true, how: 'opened' as const }
    expect(formatOpened(doc)).toContain('WPS Writer')
    expect(formatOpened(doc)).not.toContain('picture')
    expect(formatOpened({ ...doc, app: 'ppt' })).toContain('picture')
    expect(formatOpened({ ...doc, suite: undefined })).not.toContain('WPS')
    const status = formatStatus([
      { app: 'word', suite: 'office', installed: false, running: false, documents: [] },
      { app: 'excel', suite: 'wps', installed: true, running: true, documents: [{ app: 'excel', suite: 'wps', name: 'b.xlsx', path: 'C:\\b.xlsx', saved: false, active: true }] },
    ])
    expect(status).toContain('Word: not installed')
    expect(status).toContain('WPS Spreadsheets:')
  })
})

describe('formulas for WPS', () => {
  it('writes LaTeX as OMML: fractions, scripts, roots, sums with what they apply to', () => {
    expect(latexToOmml('\\frac{a}{b}', false)).toMatch(/^<m:oMath><m:f><m:num>.*a.*<\/m:num><m:den>.*b.*<\/m:den><\/m:f><\/m:oMath>$/)
    expect(latexToOmml('x^2_i', false)).toContain('<m:sSubSup>')
    expect(latexToOmml('\\sqrt[3]{x}', false)).toMatch(/<m:rad><m:deg>.*3.*<\/m:deg>/)
    const sum = latexToOmml('\\sum_{i=1}^{n} x_i = 1', true)!
    expect(sum).toContain('<m:chr m:val="∑"/><m:limLoc m:val="undOvr"/>')
    expect(sum).toMatch(/<m:e><m:sSub>.*<\/m:sSub><\/m:e><\/m:nary><m:r>/)
    expect(latexToOmml('\\sum_{i=1}^{n} x_i', false)).toContain('<m:limLoc m:val="subSup"/>')
    expect(latexToOmml('\\hat y + \\bar x', false)).toMatch(/<m:acc>.*<m:bar>/)
  })

  it('writes brackets, matrices and cases', () => {
    expect(latexToOmml('\\left(\\frac{a}{b}\\right)', false)).toContain('<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr>')
    expect(latexToOmml('\\begin{pmatrix}a&b\\\\c&d\\end{pmatrix}', false)!.match(/<m:mr>/g)).toHaveLength(2)
    expect(latexToOmml('f=\\begin{cases}1,&x>0\\\\0,&x\\le 0\\end{cases}', true)).toContain('<m:begChr m:val="{"/><m:endChr m:val=""/>')
    expect(latexToOmml('a < b \\& c', false)).toContain('&lt;')
  })

  it('gives nothing for what cannot be read, and collects the formulas of a batch once each', () => {
    expect(latexToOmml('\\frac{a}{', false)).toBeUndefined()
    const found = formulasOf([{ op: 'insert_paragraphs', items: ['inline $x^2$ and $x^2$ again', { text: '$$E = mc^2 \\tag{1}$$' }, 'no formula, price $5'] }])
    expect(Object.keys(found).sort()).toEqual(['d:E = mc^2', 'i:x^2'])
    // A formula card gives its formula in a field of its own, without dollar signs.
    expect(Object.keys(formulasOf([{ op: 'slide', kind: 'formula', formulas: [{ latex: '\\frac{a}{b}', label: 'x' }, { latex: '$y^2$' }] }])).sort()).toEqual(['d:\\frac{a}{b}', 'd:y^2'])
  })
})

describe('which app a call is about', () => {
  it('is told from the file extension, or said outright', () => {
    expect(appOf({ doc: 'C:\\a\\报告.DOCX' })).toBe('word')
    expect(appOf({ path: 'C:\\a\\b.xlsx' })).toBe('excel')
    expect(appOf({ doc: '演示文稿1', app: 'ppt' })).toBe('ppt')
  })
  it('asks when it cannot tell', () => {
    expect(() => appOf({ doc: '文档1' })).toThrow(/which app/)
    expect(() => appOf({ app: 'visio' })).toThrow(/word, excel or ppt/)
  })
})

describe('office tools', () => {
  it('closes only documents it opened itself, and not over unsaved changes', async () => {
    let saved = false
    const { calls, run } = setup(cmd => {
      if (cmd === 'open') return { app: 'word', name: 'mine.docx', path: 'C:\\t\\mine.docx', saved: true, active: true, how: 'created' }
      if (cmd === 'status') return [{ app: 'word', installed: true, running: true, documents: [{ app: 'word', name: 'mine.docx', path: 'C:\\t\\mine.docx', saved, active: true }] }]
      return 'closed'
    })
    await expect(run('office_close', { doc: 'C:\\t\\theirs.docx' })).rejects.toThrow(/leave closing it to the user/)
    await run('office_open', { path: 'C:\\t\\mine.docx' })
    await expect(run('office_close', {})).rejects.toThrow(/unsaved changes/)
    saved = true
    expect((await run('office_close', {})).text).toBe('Closed mine.docx.')
    expect(calls.at(-1)).toEqual({ cmd: 'close', args: { app: 'word', doc: 'C:\\t\\mine.docx', save: false } })
    await expect(run('office_close', { doc: 'C:\\t\\mine.docx' })).rejects.toThrow(/leave closing/)
  })

  it('registers the tools', () => {
    expect(setup(() => null).tools.map(tool => tool.name)).toEqual(['office_open', 'office_status', 'office_read', 'office_edit', 'office_help', 'office_render', 'office_save', 'office_close'])
  })

  it('opens by path and reports how', async () => {
    const { calls, run } = setup(() => ({ app: 'word', name: 'a.docx', path: 'C:\\t\\a.docx', saved: true, active: true, how: 'created' }))
    const result = await run('office_open', { path: 'C:\\t\\a.docx' })
    expect(calls[0]).toEqual({ cmd: 'open', args: { app: 'word', path: 'C:\\t\\a.docx', show: true, follow: true, typing: true, card: true } })
    expect(result.text.split('\n')[0]).toBe('Created C:\\t\\a.docx in Word (saved, active).')
    await expect(run('office_open', { path: 'relative.docx' })).rejects.toThrow(/absolute/)
  })


  it.each(['', ' \t '])('opens without a template when it is blank (%j)', async template => {
    const path = 'C:\\t\\existing.docx'
    const { calls, run } = setup(() => ({ app: 'word', name: 'existing.docx', path, saved: true, active: true, how: 'opened' }))
    const opened = await run('office_open', { path, template })
    expect(calls[0]).toMatchObject({ cmd: 'open', args: { app: 'word', path } })
    expect(calls[0]!.args).not.toHaveProperty('template')
    expect(opened.text).toContain('Opened')
  })

  it('treats a blank open path as omitted, but still requires a destination when copying a template', async () => {
    const { calls, run } = setup(() => ({ app: 'word', name: 'Document1', saved: false, active: true, how: 'created' }))
    await run('office_open', { path: '', app: 'word' })
    expect(calls[0]).toMatchObject({ cmd: 'open', args: { app: 'word' } })
    expect(calls[0]!.args).not.toHaveProperty('path')
    await expect(run('office_open', { path: '', template: 'C:\\t\\source.docx' })).rejects.toThrow(/With template, give path/)
    await expect(run('office_open', { path: 'C:\\t\\new.docx', template: 'relative.docx' })).rejects.toThrow(/template must be an absolute path/)
    expect(calls).toHaveLength(1)
  })

  it('refuses to overwrite an existing template-copy destination and explains template mode', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'dsh-office-issue-8-'))
    const path = join(dir, 'existing.docx')
    try {
      writeFileSync(path, 'untouched')
      const { calls, run } = setup(() => null)
      await expect(run('office_open', { path, template: join(dir, 'source.docx') })).rejects.toThrow(/With template, path is where the copy is saved/)
      expect(readFileSync(path, 'utf8')).toBe('untouched')
      expect(calls).toEqual([])
    } finally {
      if (existsSync(path)) unlinkSync(path)
      rmdirSync(dir)
    }
  })

  it.each(['', ' \t '])('saves in place and keeps the current document when the save path is blank (%j)', async path => {
    const doc = 'C:\\t\\existing.docx'
    const { calls, run } = setup(cmd => {
      if (cmd === 'open') return { app: 'word', name: 'existing.docx', path: doc, saved: true, active: true, how: 'opened' }
      if (cmd === 'save') return { path: 'C:\\t\\canonical.docx', bytes: 5 }
      return { paragraphs: 1, tables: 0, items: [] }
    })
    await run('office_open', { path: doc })
    await expect(run('office_save', { path: 'relative.docx' })).rejects.toThrow(/path must be an absolute path/)
    const saved = await run('office_save', { path })
    expect(calls[1]).toEqual({ cmd: 'save', args: { app: 'word', doc } })
    expect(saved.text).not.toContain('The open document is now this file.')
    await run('office_read', {})
    expect(calls[2]).toEqual({ cmd: 'read', args: { app: 'word', doc } })
  })
  it('hands over the operations of an app once, when it is first used, and again on request', async () => {
    const { run, tools } = setup(cmd => cmd === 'open'
      ? { app: 'word', name: 'a.docx', path: 'C:\\t\\a.docx', saved: true, active: true, how: 'created' }
      : { paragraphs: [], total: 0, tables: 0, pages: 1 })
    // The description sent with every request names no single operation's fields.
    const edit = tools.find(tool => tool.name === 'office_edit')!
    expect(edit.description).not.toContain('insert_table {')
    expect(edit.description.length).toBeLessThan(1500)
    const first = await run('office_open', { path: 'C:\\t\\a.docx' })
    expect(first.text).toContain('insert_paragraphs {')
    expect(first.text).not.toContain('add_smartart')
    const again = await run('office_open', { path: 'C:\\t\\a.docx' })
    expect(again.text).not.toContain('insert_paragraphs {')
    const help = await run('office_help', { app: 'ppt' })
    expect(help.text).toContain('add_smartart {')
    expect(help.text).toContain('slide {kind')
    expect(help.text).toContain('canvas {')
    expect(help.text).toContain('code {')
    expect(help.text).toContain('edge {')
    expect(help.text).toContain('type: scatter')
    expect(help.text).toContain('#RRGGBB')
    const sheets = await run('office_help', { app: 'excel' })
    expect(sheets.text).toContain('pivot {')
    expect((await run('office_help', { app: 'word' })).text).toContain('insert_diagram {')
    expect((await run('office_help', { app: 'word' })).text).toContain('insert_object {')
    expect((await run('office_help', { app: 'ppt' })).text).toContain('grid {title, rows')
    expect((await run('office_help', { app: 'ppt' })).text).toContain('layout?: focus|side|stack')
    expect((await run('office_help', { app: 'ppt' })).text).toContain('chrome?: plain|beamer')
    expect(sheets.text).toContain('clean {')
  })

  it('passes a batch to the helper and reports where it stopped', async () => {
    const ops = [{ op: 'set_text', para: 2, expect: '旧', text: '新' }, { op: 'replace_text', find: 'a', replace: 'b' }, { op: 'delete_range', para: 9 }]
    const { calls, run } = setup(() => ({ done: ['paragraph 2 rewritten'], total: 3, failed: { index: 1, op: 'replace_text', code: 'NOT_FOUND', error: 'The text "a" does not occur in the document.' } }))
    const result = await run('office_edit', { doc: 'C:\\t\\a.docx', ops })
    expect(calls[0]).toEqual({ cmd: 'edit', args: { app: 'word', doc: 'C:\\t\\a.docx', ops, follow: true, typing: true, card: true, silent: false } })
    expect(result.text).toContain('Stopped at operation 2 (replace_text): The text "a" does not occur')
    expect(result.text).toContain('1. paragraph 2 rewritten')
    expect(result.text).toContain('The 1 operation(s) after it did not run.')
    await expect(run('office_edit', { doc: 'a.docx', ops: [] })).rejects.toThrow(/non-empty/)
  })

  it('names the app from the document, not from a save-as path', async () => {
    const { calls, run } = setup(() => ({ path: 'C:\\t\\a.pdf', bytes: 1234 }))
    const result = await run('office_save', { doc: 'a.docx', path: 'C:\\t\\a.pdf' })
    expect(calls[0]!.args).toEqual({ app: 'word', doc: 'a.docx', path: 'C:\\t\\a.pdf' })
    expect(result.text).toBe('Saved C:\\t\\a.pdf (1234 bytes).')
  })

  it('keeps working on the new file after a save-as', async () => {
    const { calls, run } = setup(cmd => cmd === 'save' ? { path: 'C:\\t\\new.docx', bytes: 5 } : { paragraphs: 1, tables: 0, items: [] })
    const saved = await run('office_save', { doc: 'C:\\t\\template.docx', path: 'C:\\t\\new.docx' })
    expect(saved.text).toContain('The open document is now this file.')
    await run('office_read', {})
    expect(calls[1]!.args).toEqual({ app: 'word', doc: 'C:\\t\\new.docx' })
  })

  it('works in the background in silent mode: no window, no card, text at once; the window on request', async () => {
    const { calls, run } = setup(cmd => {
      if (cmd === 'open') return { app: 'word', name: 'a.docx', path: 'C:\\t\\a.docx', saved: true, active: false, how: 'created', background: true }
      if (cmd === 'edit') return { done: ['formatted'], total: 1 }
      return null
    }, true, { ...DEFAULTS, silent: true })
    const opened = await run('office_open', { path: 'C:\\t\\a.docx' })
    expect(calls[0]).toEqual({ cmd: 'open', args: { app: 'word', path: 'C:\\t\\a.docx', silent: true, show: false } })
    expect(opened.text).toContain('in the background, no window')
    expect(opened.text).toContain('Silent mode is on')
    expect((await run('office_open', { path: 'C:\\t\\a.docx' })).text).not.toContain('Silent mode is on')
    await run('office_edit', { doc: 'C:\\t\\a.docx', ops: [{ op: 'format_text', para: 1, bold: true }] })
    expect(calls.at(-1)!.args).toMatchObject({ silent: true, card: false })
    await run('office_open', { path: 'C:\\t\\a.docx', show: true })
    expect(calls.at(-1)!.args).toMatchObject({ show: true })
    expect(calls.at(-1)!.args.silent).toBeUndefined()
  })

  it('takes "page" for the slide of a deck, also when the arguments cannot be written to', async () => {
    const { calls, run } = setup((cmd, args) => {
      if (cmd === 'render') { writeFileSync(String(args.out), 'png'); return { what: 'slide 5', width: 1100, height: 619 } }
      return null
    })
    const shown = await run('office_render', Object.freeze({ doc: 'C:\t\a.pptx', page: 5 })) as { text: string }
    expect(shown.text).toContain('slide 5')
    expect(calls.filter(call => call.cmd === 'render')).toHaveLength(1)
  })

  it('shows the pages on save when the model edited after it last looked', async () => {
    const { calls, run } = setup((cmd, args) => {
      if (cmd === 'edit') return { done: ['formatted'], total: 1 }
      if (cmd === 'save') return { path: 'C:\\t\\a.docx', bytes: 7 }
      if (cmd === 'render') {
        writeFileSync(String(args.out), 'png')
        const from = Number(args.from), last = Math.min(8, Number(args.to))
        return { what: `pages ${from}–${last} of 8`, total: 8, width: 1962, height: 1900 }
      }
      return null
    })
    await run('office_edit', { doc: 'C:\\t\\a.docx', ops: [{ op: 'format_text', para: 1, bold: true }] })
    const first = await run('office_save', {}) as { text: string; image?: unknown; more?: unknown[] }
    expect(first.text).toContain('Final check')
    expect(first.text).toContain('pages 1–6 of 8')
    expect(first.text).toContain('pages 7–8 of 8')
    expect(first.image).toBeDefined()
    expect(first.more).toHaveLength(1)
    // Eight pages arrive as two tiled pictures, not eight.
    expect(calls.filter(call => call.cmd === 'render').map(call => [call.args.sheet, call.args.from, call.args.to])).toEqual([[true, 1, 6], [true, 7, 12]])
    // Nothing changed since: a second save is just a save.
    const second = await run('office_save', {})
    expect(second.text).toBe('Saved C:\\t\\a.docx (7 bytes).')
  })

  it('pictures several pages in one call and stops at the last page', async () => {
    let page = 0
    const { calls, run } = setup((cmd, args) => {
      if (cmd !== 'render') return null
      if (++page > 2) throw new Error('There is no page 3 (the document has 2).')
      writeFileSync(String(args.out), 'png')
      return { what: `page ${page} of 2`, unsaved: true, width: 10, height: 20 }
    })
    const result = await run('office_render', { doc: 'a.docx', page: 1, to: 4 }).catch(error => ({ text: String(error) }))
    expect(result.text.match(/Unsaved Word changes/g)).toHaveLength(1)
    // Once the first picture says how many pages there are, pages past the end are not asked for.
    expect(calls.map(call => call.args.page)).toEqual([1, 2])
    expect(result.text).toMatch(/page 1 of 2[\s\S]*page 2 of 2/)
  })

  it('works on the document last opened when a call names none', async () => {
    const { calls, run } = setup(cmd => cmd === 'open' ? { app: 'excel', name: 'b.xlsx', path: 'C:\\t\\b.xlsx', saved: true, active: true, how: 'opened' } : { path: 'C:\\t\\b.xlsx', bytes: 9 })
    await expect(run('office_save', {})).rejects.toThrow(/office_open first/)
    await run('office_open', { path: 'C:\\t\\b.xlsx' })
    await run('office_save', {})
    expect(calls[1]).toEqual({ cmd: 'save', args: { app: 'excel', doc: 'C:\\t\\b.xlsx' } })
    await run('office_save', { doc: 'other.docx' })
    await run('office_save', {})
    expect(calls[3]!.args).toEqual({ app: 'word', doc: 'other.docx' })
  })

  it('does not render for a model that cannot see images', async () => {
    const { calls, run } = setup(() => null, false)
    const result = await run('office_render', { doc: 'a.pptx', slide: 1 })
    expect(calls).toEqual([])
    expect(result.text).toMatch(/cannot view images/)
  })

  it('needs a slide number for PowerPoint', async () => {
    await expect(setup(() => null).run('office_render', { doc: 'a.pptx' })).rejects.toThrow(/slide is required/)
  })
})
