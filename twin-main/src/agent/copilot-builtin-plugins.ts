import { execFile } from 'node:child_process';
import { dirname, isAbsolute } from 'node:path';
import { promisify } from 'node:util';
import { z } from 'zod';
import { getLogger } from '../log.js';

const execFileAsync = promisify(execFile);
const log = getLogger('copilot-builtin-plugins');
const inventorySchema = z.object({ mcpServers: z.record(z.string(), z.unknown()) });
const builtinPluginSchema = z.object({
  source: z.literal('builtin'),
  env: z.object({ COPILOT_PLUGIN_ROOT: z.string().refine(isAbsolute) }),
});

export function builtinPluginDirectories(inventory: unknown): string[] {
  const { mcpServers } = inventorySchema.parse(inventory);
  const directories: string[] = [];
  // User/workspace servers must never become trusted host plugins.
  for (const pluginName of ['browser-use', 'computer-use'] as const) {
    const plugin = mcpServers[pluginName];
    if (!plugin || typeof plugin !== 'object' || !('source' in plugin) || plugin.source !== 'builtin') continue;
    const schema = builtinPluginSchema.extend({ sourcePlugin: z.literal(pluginName) });
    directories.push(schema.parse(plugin).env.COPILOT_PLUGIN_ROOT);
  }
  return directories;
}

export async function discoverBuiltinPluginDirectories(cliPath: string): Promise<string[]> {
  try {
    // Let this exact CLI resolve its assets; do not guess a versioned cache path.
    const args = ['--no-auto-update', 'mcp', 'list', '--json'];
    const isJs = cliPath.endsWith('.js');
    const { stdout } = await execFileAsync(isJs ? process.execPath : cliPath, isJs ? [cliPath, ...args] : args, {
      cwd: dirname(cliPath),
      windowsHide: true,
      timeout: 20_000,
      maxBuffer: 1024 * 1024,
    });
    const directories = builtinPluginDirectories(JSON.parse(stdout));
    log.info('Native plugin discovery completed', { registered: directories.length > 0, count: directories.length });
    return directories;
  } catch (error) {
    // Older CLIs may not expose this inventory; keep unrelated sessions usable.
    // Inventory output can contain MCP credentials, so never log the payload.
    const reason = error instanceof SyntaxError ? 'invalid-json'
      : error instanceof z.ZodError ? 'invalid-inventory' : 'command-failed';
    log.warn('Native plugin discovery failed; Browser Use and Computer Use may be unavailable. Check this CLI with mcp list --json.', { cliPath, reason });
    return [];
  }
}
