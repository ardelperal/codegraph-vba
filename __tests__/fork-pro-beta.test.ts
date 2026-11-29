/**
 * VBA fork: upstream's CodeGraph Pro beta signup is disabled
 * (src/installer/fork-pro-beta.ts). `codegraph install` and `codegraph upgrade`
 * must never show the invitation and never contact getcodegraph.com, even on a
 * real terminal of a machine that has never answered.
 */
import { describe, it, expect, afterEach, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { FORK_DISABLES_PRO_BETA, offerProBetaUnlessForkDisabled } from '../src/installer/fork-pro-beta';

const ROOT = path.resolve(__dirname, '..');
const read = (rel: string) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

/** A call or import of upstream's offer/submit, or its endpoint (comments may name them). */
const UPSTREAM_OFFER_USE =
  /\b(?:maybeOfferBetaSignup|submitBetaSignup)\s*\(|import\s*\{[^}]*\b(?:maybeOfferBetaSignup|submitBetaSignup|BETA_SIGNUP_ENDPOINT)\b|getcodegraph\.com\/api\/waitlist/;

const ttyState = { stdin: process.stdin.isTTY, stdout: process.stdout.isTTY };

afterEach(() => {
  vi.unstubAllGlobals();
  process.stdin.isTTY = ttyState.stdin;
  process.stdout.isTTY = ttyState.stdout;
});

describe('fork: Pro beta signup is disabled', () => {
  it('the single fork switch is on', () => {
    expect(FORK_DISABLES_PRO_BETA).toBe(true);
  });

  it.each(['cli-install', 'cli-upgrade'] as const)(
    'the %s hook never runs the offer and never calls fetch',
    async (source) => {
      const offer = vi.fn(async () => {});
      const fetchSpy = vi.fn(async () => new Response('{}', { status: 200 }));
      vi.stubGlobal('fetch', fetchSpy);
      await offerProBetaUnlessForkDisabled(source, offer);
      expect(offer).not.toHaveBeenCalled();
      expect(fetchSpy).not.toHaveBeenCalled();
    },
  );

  it('on a real terminal of a machine that never answered, nothing is asked, stored or sent', async () => {
    // The home dir is the per-file sandbox (setup-home-sandbox.ts): no
    // ~/.codegraph/beta-signup.json, so upstream's gate alone WOULD offer.
    const choice = path.join(os.homedir(), '.codegraph', 'beta-signup.json');
    expect(fs.existsSync(choice)).toBe(false);
    process.stdin.isTTY = true;
    process.stdout.isTTY = true;
    const fetchSpy = vi.fn(async () => new Response('{}', { status: 200 }));
    vi.stubGlobal('fetch', fetchSpy);

    await offerProBetaUnlessForkDisabled('cli-install');
    await offerProBetaUnlessForkDisabled('cli-upgrade');

    expect(fetchSpy).not.toHaveBeenCalled();
    expect(fs.existsSync(choice)).toBe(false);
  });

  it('install and upgrade reach the offer only through the fork gate', () => {
    for (const rel of ['src/installer/index.ts', 'src/bin/codegraph.ts']) {
      const src = read(rel);
      expect(src, rel).not.toMatch(UPSTREAM_OFFER_USE);
      expect(src, rel).toMatch(/offerProBetaUnlessForkDisabled\('cli-(install|upgrade)'\)/);
    }
  });

  it('no other source file calls the upstream offer or posts to the waitlist', () => {
    const offenders: string[] = [];
    const walk = (dir: string) => {
      for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) walk(full);
        else if (/\.ts$/.test(entry.name)) {
          const rel = path.relative(ROOT, full).split(path.sep).join('/');
          if (rel === 'src/installer/beta-signup.ts' || rel === 'src/installer/fork-pro-beta.ts') continue;
          const src = fs.readFileSync(full, 'utf8');
          if (UPSTREAM_OFFER_USE.test(src)) offenders.push(rel);
        }
      }
    };
    walk(path.join(ROOT, 'src'));
    expect(offenders).toEqual([]);
  });
});
