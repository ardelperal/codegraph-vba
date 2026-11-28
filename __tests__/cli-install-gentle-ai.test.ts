/**
 * Issue #332 (E2): a plain `install` must report an instruction file that
 * gentle-ai manages as skipped, never as "Updated", and keep its bytes.
 *
 * Runs the built CLI (dist/) against a fixture HOME in a temp dir; HOME,
 * USERPROFILE, APPDATA and XDG_CONFIG_HOME are overridden, so no real agent
 * config is read or written. Requires `npm run build` first.
 */

import { it, expect } from 'vitest';
import { execFileSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const BIN = path.resolve(__dirname, '../dist/bin/codegraph.js');
const HAS_BUILD = fs.existsSync(BIN);
if (!HAS_BUILD) {
  console.warn(`cli-install-gentle-ai: skipped — ${BIN} is missing; run \`npm run build\` first.`);
}

it.skipIf(!HAS_BUILD)('install reports a gentle-ai-managed CLAUDE.md as skipped, not Updated, and keeps its bytes', () => {
  const home = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-332-cli-'));
  try {
    const f = path.join(home, '.claude', 'CLAUDE.md');
    fs.mkdirSync(path.dirname(f), { recursive: true });
    const body = '# mine\r\nkeep  \n<!-- gentle-ai:codegraph-guidance -->\nx\n<!-- /gentle-ai:codegraph-guidance -->\n';
    fs.writeFileSync(f, body);
    const out = execFileSync(process.execPath, [BIN, 'install', '--target', 'claude', '--location', 'global', '--yes'], {
      encoding: 'utf-8',
      cwd: home,
      env: {
        ...process.env,
        HOME: home,
        USERPROFILE: home,
        APPDATA: path.join(home, 'AppData', 'Roaming'),
        XDG_CONFIG_HOME: path.join(home, '.config'),
        CODEGRAPH_WASM_RELAUNCHED: '1',
        CODEGRAPH_TELEMETRY: '0',
      },
    });
    expect(fs.readFileSync(f, 'utf-8')).toBe(body);
    expect(out).not.toMatch(/Updated \S*CLAUDE\.md/);
    expect(out).toMatch(/CLAUDE\.md.*gentle-ai|gentle-ai.*CLAUDE\.md/);
  } finally {
    fs.rmSync(home, { recursive: true, force: true });
  }
}, 60000);
