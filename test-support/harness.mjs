// Starts the real server over stdio against the fake Graph in fake-graph.mjs and returns an MCP client for it.
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const here = dirname(fileURLToPath(import.meta.url));

export async function startServer({ log, env = {} } = {}) {
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: ['--import', pathToFileURL(join(here, 'fake-graph.mjs')).href, join(here, '..', 'src', 'server.js')],
    env: {
      ...(process.env.TMPDIR && { TMPDIR: process.env.TMPDIR }),
      ...(process.env.TEMP && { TEMP: process.env.TEMP }),
      ...(process.env.TMP && { TMP: process.env.TMP }),
      ...(log && { FAKE_GRAPH_LOG: log }),
      ...env,
    },
  });
  const client = new Client({ name: 'teams-nav-test', version: '0.0.0' });
  await client.connect(transport);
  return {
    client,
    close: () => client.close(),
    requests: async () => (log ? (await readFile(log, 'utf-8').catch(() => '')).split('\n').filter(Boolean).map(l => JSON.parse(l)) : []),
  };
}
