import { expect, mock, test } from 'bun:test'

const calls: { url: string; headers: Record<string, string> }[] = []
const stored = new Map<string, string>()
const bundleStore = { get: (name: string, dflt = '') => stored.get(name) ?? dflt }

mock.module('openagentd', () => ({
  bundle: null,
  credentialStore: () => bundleStore,
  defineTool: (tool: unknown) => tool,
  fetch: async (url: string, init: { headers?: Record<string, string> } = {}) => {
    calls.push({ url, headers: init.headers ?? {} })
    return new Response(JSON.stringify({ data: [{ id: 'cc/claude-sonnet' }] }), { status: 200 })
  },
  fs: {}, log: { debug() {}, warn() {} }, settings: () => ({}),
  ValueError: class ValueError extends Error {},
}))

const { default: plugin } = await import('../dev.openagentd/plugin.ts')

test('discoverModels checks the credentials being tried, not only saved ones', async () => {
  calls.length = 0
  stored.clear()
  const tried = { get: (name: string, dflt = '') => ({ OMNIROUTE_BASE_URL: 'http://192.168.1.209:20128', OMNIROUTE_API_KEY: 'tried-key' })[name] ?? dflt }
  const models = await plugin.provider.discoverModels!(tried)
  expect(models).toEqual(['cc/claude-sonnet'])
  expect(calls[0]).toEqual({ url: 'http://192.168.1.209:20128/v1/models?prefix=alias&kind=chat', headers: { Authorization: 'Bearer tried-key', Accept: 'application/json' } })
})
