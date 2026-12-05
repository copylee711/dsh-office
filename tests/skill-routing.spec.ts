import { afterEach, describe, expect, it, vi } from 'vitest'
import { HelperClient } from '../src/helper-client.js'
import { apply, type Config } from '../src/index.js'

type Decision = { kind: 'accept' | 'block'; content?: { type: string; text: string }[] }
type Listener = (
  exec: { name: string; arguments: { name: string }; agent: { session: { id: string } } },
  result: { isError: boolean; content: { type: string; text: string }[] },
  next: () => Promise<Decision>,
) => Promise<Decision>

function setup(installed: string[], config: Config = {}, toolsVisible = true) {
  const listeners = new Map<string, Listener>()
  const registered = new Map<string, unknown>()
  const status = vi.spyOn(HelperClient.prototype, 'call')
    .mockResolvedValue(installed.map(app => ({ app, installed: true })))
  const platform = Object.getOwnPropertyDescriptor(process, 'platform')!
  try {
    Object.defineProperty(process, 'platform', { ...platform, value: 'win32' })
    apply({
      logger: { warn: vi.fn() },
      effect: (run: () => unknown) => run(),
      inject: vi.fn(),
      on: (name: string, listener: Listener) => listeners.set(name, listener),
      tools: {
        register: (tool: { name: string }) => registered.set(tool.name, tool),
        get: (name: string) => toolsVisible ? registered.get(name) : undefined,
      },
    } as never, config)
  } finally {
    Object.defineProperty(process, 'platform', platform)
  }

  const original = [{ type: 'text', text: 'Use document_render, document_convert and document_recalculate.\nSpreadsheet editing instructions.' }]
  const delegate: Decision = { kind: 'accept' }
  const next = vi.fn(async () => delegate)
  const skill = (name: string, isError = false) => listeners.get('tools/post-execute')!(
    { name: 'skill', arguments: { name }, agent: { session: { id: 'test-session' } } },
    { isError, content: original },
    next,
  )
  return { delegate, next, original, skill, status }
}

afterEach(() => { vi.restoreAllMocks() })

describe('Office skill routing through the plugin entry point', () => {
  it('adds guidance for the installed editor and keeps the unified skill content intact', async () => {
    const { original, skill } = setup(['word', 'excel'])
    const result = await skill('office')
    expect(result.content?.[0]?.text).toContain('For live Word editing, use office_open')
    expect(result.content?.[0]?.text).not.toContain('PowerPoint')
    expect(result.content?.slice(1)).toEqual(original)
    expect((await skill('office')).content?.slice(1)).toEqual(original)
  })

  it('leaves a spreadsheet-only installation on the host workflow', async () => {
    const { delegate, skill } = setup(['excel'])
    expect(await skill('office')).toBe(delegate)
  })

  it('preserves a downstream block and prepends to downstream replacement text', async () => {
    const { skill, next } = setup(['ppt'])
    const blocked = { kind: 'block' } as const
    next.mockResolvedValueOnce(blocked)
    expect(await skill('office')).toBe(blocked)
    const replacement = [{ type: 'text', text: 'Host-adjusted office skill.' }]
    next.mockResolvedValueOnce({ kind: 'accept', content: replacement })
    const result = await skill('office')
    expect(result.content?.[0]?.text).toContain('PowerPoint editing')
    expect(result.content?.slice(1)).toEqual(replacement)
  })

  it('skips helper detection when disabled, unavailable to the session, or already failed', async () => {
    const disabled = setup(['word'], { preferLive: false })
    expect(await disabled.skill('office')).toBe(disabled.delegate)
    expect(disabled.status).not.toHaveBeenCalled()
    vi.restoreAllMocks()
    const hidden = setup(['word'], {}, false)
    expect(await hidden.skill('office')).toBe(hidden.delegate)
    expect(hidden.status).not.toHaveBeenCalled()
    vi.restoreAllMocks()
    const failed = setup(['word'])
    expect(await failed.skill('office', true)).toBe(failed.delegate)
    expect(failed.status).not.toHaveBeenCalled()
  })

  it('keeps the first-load redirect for legacy Word and PPT skills and lets Excel through', async () => {
    const { delegate, skill } = setup(['word', 'ppt'])
    expect((await skill('office-docx')).content?.[0]?.text).toContain('Microsoft Word')
    expect(await skill('office-docx')).toBe(delegate)
    expect((await skill('office-pptx')).content?.[0]?.text).toContain('Microsoft PowerPoint')
    expect(await skill('office-xlsx')).toBe(delegate)
  })
})
