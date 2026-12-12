import type { ServerRouteContext } from './route-context';

export function registerMcpRoutes({ app, hub, requireAuth }: ServerRouteContext): void {
  // Real MCP Tool RPC endpoint used by both multi-session stdio MCP attach clients & live MCP tool runner
  app.post('/api/mcp/call', requireAuth, async (req, res) => {
    try {
      const tool = String(req.body?.tool || '');
      const args =
        req.body?.args && typeof req.body.args === 'object'
          ? (req.body.args as Record<string, unknown>)
          : {};
      const result = await hub.executeMcpTool(tool, args);
      res.json({ tool, result });
    } catch (err) {
      res.status(400).json({
        error: err instanceof Error ? err.message : 'Błąd wywołania narzędzia MCP.',
      });
    }
  });

}
