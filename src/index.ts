import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { createServer } from './server.js';

async function main() {
  const { server, bridge } = await createServer();

  const transport = new StdioServerTransport();
  await server.connect(transport);

  const shutdown = () => {
    bridge.stop();
    process.exit(0);
  };

  process.on('SIGINT', shutdown);
  process.on('SIGTERM', shutdown);
}

main().catch((err) => {
  // eslint-disable-next-line no-console
  console.error('Fatal error starting outlook-mcp:', err);
  process.exit(1);
});
