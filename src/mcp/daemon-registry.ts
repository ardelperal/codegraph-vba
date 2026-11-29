/**
 * Global daemon registry + stop/list control — the discovery layer behind
 * `codegraph list` and `codegraph stop [--all]`.
 *
 * Every per-project daemon already writes an authoritative lockfile at
 * `<root>/.codegraph/daemon.pid`. That's enough to stop ONE daemon you can name,
 * but there's no central place to find them ALL — which `list` and `stop --all`
 * need. So each daemon also drops a tiny record under `~/.codegraph/daemons/` on
 * start and removes it on graceful shutdown.
 *
 * The registry is a DISCOVERY index, never a source of truth: the live pid is.
 * A SIGKILL'd daemon can't remove its own record, so readers prune any record
 * whose pid is dead (`isProcessAlive`). Every write/read is best-effort — a
 * registry hiccup must never break the daemon or a command; worst case `list`
 * momentarily misses or over-lists one, which the next liveness prune corrects.
 *
 * Cross-platform by construction: only files + `process.kill(pid, signal)`,
 * which behave consistently on macOS/Linux (real signals) and Windows (mapped to
 * TerminateProcess). Validated live on all three.
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import * as crypto from 'crypto';
import * as net from 'net';
import { canonicalProjectRoot } from '../directory';
import {
  getDaemonLifecyclePath,
  getDaemonReleaseLeasePath,
  getDaemonReleaseRecoveryPath,
  getDaemonPidPath,
  getDaemonSocketCandidates,
  decodeLockInfo,
  canProbeDaemonIdentity,
  probeDaemonIdentity,
  type DaemonLockInfo,
} from './daemon-paths';
import {
  getWriterPidPath,
  readWriterLock,
  releaseWriterLock,
  swapWriterLock,
  tryAcquireWriterLock,
  writerLockHeldMessage,
  type WriterLockInfo,
} from './writer-lock';
import { classifyLockHolder, describeProcess } from './process-identity';
import { isOlderRelease } from './version';
import { WORKER_START_SETTLE_MS } from '../worker-teardown';

export interface DaemonRecord {
  /** Realpath'd project root the daemon serves. */
  root: string;
  pid: number;
  version: string;
  socketPath: string;
  /** Epoch ms when the daemon bound its socket. */
  startedAt: number;
}

/**
 * `~/.codegraph/daemons` — GLOBAL, keyed off the home install dir. (The
 * `CODEGRAPH_DIR` env var only renames the per-project index dir, not this.)
 */
export function getRegistryDir(): string {
  return path.join(os.homedir(), '.codegraph', 'daemons');
}

/**
 * One record per project, so it is keyed the same way the daemon socket is:
 * over {@link canonicalProjectRoot}, not a raw `path.resolve` — otherwise the
 * same project spelled with another drive-letter case files two records, and
 * `list` over-lists while `stop --all` misses one.
 */
function recordPath(root: string): string {
  // Loaded here, not at the top: every CLI command loads this file (see daemon-paths.ts).
  const { createHash } = require('crypto') as typeof import('crypto');
  const hash = createHash('sha256').update(canonicalProjectRoot(root)).digest('hex').slice(0, 16);
  return path.join(getRegistryDir(), `${hash}.json`);
}

/**
 * Is `pid` a live process? `kill(pid, 0)` sends no signal — it just probes:
 * ESRCH ⇒ dead, EPERM ⇒ alive but not ours (still alive). Same liveness check
 * the PPID watchdog (#277) and daemon lock arbitration use.
 */
export function isProcessAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'EPERM';
  }
}

/** Best-effort: record this daemon so `list`/`stop --all` can find it. */
export function registerDaemon(rec: DaemonRecord): void {
  try {
    fs.mkdirSync(getRegistryDir(), { recursive: true });
    fs.writeFileSync(recordPath(rec.root), JSON.stringify(rec, null, 2) + '\n', { mode: 0o600 });
  } catch {
    /* best-effort — list's liveness prune tolerates a missing record */
  }
}

/**
 * Best-effort: drop this daemon's record on graceful shutdown. With `pid`, a
 * record that names another daemon is left alone: one record per project, and
 * a daemon that finds another has taken its project over must not hide the
 * live one from `list` and `stop --all` on its way out (#3245).
 */
export function deregisterDaemon(root: string, pid?: number): void {
  const file = recordPath(root);
  try {
    if (pid !== undefined) {
      let named: unknown;
      try { named = (JSON.parse(fs.readFileSync(file, 'utf8')) as { pid?: unknown } | null)?.pid; } catch { named = undefined; }
      if (typeof named === 'number' && named !== pid) return;
    }
    fs.unlinkSync(file);
  } catch {
    /* already gone */
  }
}

/**
 * All registered daemons whose process is still alive, newest first. Dead/garbage
 * records are deleted as a side effect (self-healing) unless `prune` is false.
 */
export function listDaemons(opts: { prune?: boolean } = {}): DaemonRecord[] {
  const prune = opts.prune ?? true;
  const dir = getRegistryDir();
  let files: string[];
  try {
    files = fs.readdirSync(dir).filter((f) => f.endsWith('.json'));
  } catch {
    return []; // no registry dir yet
  }

  const live: DaemonRecord[] = [];
  for (const file of files) {
    const full = path.join(dir, file);
    let rec: DaemonRecord | null = null;
    try {
      rec = JSON.parse(fs.readFileSync(full, 'utf8')) as DaemonRecord;
    } catch {
      rec = null;
    }
    const valid = rec && typeof rec.pid === 'number' && typeof rec.root === 'string';
    if (valid && isProcessAlive(rec!.pid)) {
      live.push(rec!);
    } else if (prune) {
      try { fs.unlinkSync(full); } catch { /* ignore */ }
    }
  }
  return live.sort((a, b) => b.startedAt - a.startedAt);
}

/**
 * Registry entries whose socket hello proves the recorded process is the
 * daemon. Used by every user-facing list/stop-all path so a reused PID cannot
 * appear as a phantom running daemon (#1553).
 */
export async function listVerifiedDaemons(opts: { prune?: boolean } = {}): Promise<DaemonRecord[]> {
  const prune = opts.prune ?? true;
  const candidates = listDaemons({ prune });
  const checks = await Promise.all(candidates.map(async (rec) => ({
    rec,
    verified: await probeDaemonIdentity(rec),
  })));
  const verified: DaemonRecord[] = [];
  for (const check of checks) {
    if (check.verified) verified.push(check.rec);
    else if (prune) deregisterDaemon(check.rec.root);
  }
  return verified;
}

/** Remove stale artifacts while holding the project writer slot exclusively. */
function cleanupDaemonArtifacts(
  root: string,
  expectedLockContents: string | null,
): boolean {
  // A daemon owns writer.pid before binding or relocating its socket. Claiming
  // the writer slot therefore freezes every legitimate daemon artifact writer
  // while we compare the inspected lock snapshot and clean it up.
  if (readWriterLock(root)?.pid === process.pid) return false;
  const claim = tryAcquireWriterLock(root, 'cleanup');
  if (claim.kind === 'taken') return false;

  try {
    return removeDaemonArtifacts(root, expectedLockContents);
  } finally {
    releaseWriterLock(root);
  }
}

/** The removal behind {@link cleanupDaemonArtifacts}, for a caller already holding the writer slot. */
function removeDaemonArtifacts(root: string, expectedLockContents: string | null): boolean {
  const pidPath = getDaemonPidPath(root);
  if (expectedLockContents === null) {
    if (fs.existsSync(pidPath)) return false;
  } else {
    try {
      if (fs.readFileSync(pidPath, 'utf8') !== expectedLockContents) return false;
    } catch {
      return false;
    }
  }
  // POSIX sockets are real files; Windows named pipes vanish with the process.
  // Sweep every candidate before releasing daemon.pid, so no successor can
  // acquire the lock and bind a socket that this cleanup then removes.
  if (process.platform !== 'win32') {
    for (const candidate of getDaemonSocketCandidates(root)) {
      try { fs.unlinkSync(candidate); } catch { /* gone */ }
    }
  }
  deregisterDaemon(root);
  try { fs.unlinkSync(pidPath); } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'ENOENT') return false;
  }
  return true;
}

/** Remove daemon artifacts only when no matching daemon answers the socket hello. */
export async function clearStaleDaemonArtifacts(root: string): Promise<boolean> {
  const pidPath = getDaemonPidPath(root);
  const hadArtifacts = fs.existsSync(pidPath) || (
    process.platform !== 'win32' && getDaemonSocketCandidates(root).some((p) => fs.existsSync(p))
  );
  if (!hadArtifacts) return false;
  let info: DaemonLockInfo | null = null;
  let lockContents: string | null = null;
  try {
    lockContents = fs.readFileSync(pidPath, 'utf8');
    info = decodeLockInfo(lockContents);
  } catch { /* missing/corrupt */ }
  if (info && isProcessAlive(info.pid)) {
    if (canProbeDaemonIdentity(info)) {
      if (await probeDaemonIdentity(info)) return false;
    } else if (!await holderIsForeign(info.pid)) {
      // A live legacy holder has no socket path to probe. That is inconclusive,
      // not proof of PID reuse, so preserve its lock rather than risk two
      // writers, unless the OS shows the process isn't a CodeGraph server.
      return false;
    }
  }
  return cleanupDaemonArtifacts(root, lockContents);
}

/**
 * Whether the OS shows that the live process `pid` can't be a CodeGraph daemon
 * (#2770): its command line is not a CodeGraph MCP server's. A lock naming it
 * is stale, as one naming a dead process is. A process the OS won't describe
 * is never counted, and neither is this one.
 */
async function holderIsForeign(pid: number): Promise<boolean> {
  if (pid === process.pid) return false;
  return classifyLockHolder(await describeProcess(pid)) === 'other';
}

/**
 * Clear the lock of a live holder that {@link holderIsForeign} rules out as a
 * daemon, the way a dead holder's is cleared, never signalling it. Resolves
 * null when the holder may be a daemon.
 */
async function clearForeignHolder(root: string, pid: number, lockContents: string | null): Promise<StopResult | null> {
  if (!await holderIsForeign(pid)) return null;
  const removed = cleanupDaemonArtifacts(root, lockContents);
  return { root, pid, outcome: removed ? 'not-running' : 'unverified' };
}

const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

/** How long `stopDaemonAt` gives a daemon to exit on SIGTERM before looking closer. */
const DAEMON_TERM_WAIT_MS = 3_000;

/**
 * How much longer `stopDaemonAt` waits for a daemon that is partway through its
 * own shutdown: it has stopped answering its socket (or let go of its lock) but
 * not yet exited. That shutdown waits up to {@link WORKER_START_SETTLE_MS} for a
 * query worker still starting up before it exits, so this covers that plus the
 * rest of the shutdown (#2311).
 */
const DAEMON_SHUTDOWN_GRACE_MS = WORKER_START_SETTLE_MS + 2_000;

async function waitForDeath(pid: number, timeoutMs: number): Promise<boolean> {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (!isProcessAlive(pid)) return true;
    await sleep(100);
  }
  return !isProcessAlive(pid);
}

export interface StopResult {
  root: string;
  pid: number | null;
  /**
   * Upstream `stopDaemonAt`: 'term' graceful, 'kill' force, 'still-running'
   * refused, 'not-running' stale, 'no-daemon' absent, 'unverified' preserved.
   * Fork `releaseDaemonAt` (#234): 'released', 'not-running', 'no-daemon',
   * 'identity-mismatch', 'unreachable', 'termination-failed'.
   */
  outcome:
    | 'term' | 'kill' | 'still-running' | 'not-running' | 'no-daemon' | 'unverified'
    | 'released' | 'identity-mismatch' | 'unreachable' | 'termination-failed';
  /** The daemon's version as its lock recorded it, when the stop got that far. */
  version?: string;
  /** Fork release protocol: why a release did not complete. */
  failure?: string;
}

/**
 * Stop the daemon serving `root`: SIGTERM, wait, then SIGKILL if it won't go,
 * then sweep its artifacts. `root` must be realpath'd (match how the daemon
 * keys its socket/lockfile). Resolves the pid from the authoritative lockfile,
 * falling back to the registry. Rebuild callers preserve unverified live locks
 * instead of interpreting a failed probe as permission to discard the database.
 * A daemon still finishing its own shutdown is waited for, up to
 * `shutdownGraceMs` more (default {@link DAEMON_SHUTDOWN_GRACE_MS}; tests
 * shorten it), before it is reported `still-running`.
 */
export async function stopDaemonAt(
  root: string,
  options: { preserveUnverified?: boolean; shutdownGraceMs?: number } = {},
): Promise<StopResult> {
  let pid: number | null = null;
  let identity: DaemonLockInfo | null = null;
  let lockContents: string | null = null;
  try {
    lockContents = fs.readFileSync(getDaemonPidPath(root), 'utf8');
    identity = decodeLockInfo(lockContents);
    pid = identity?.pid ?? null;
  } catch {
    /* no lockfile */
  }
  if (pid == null) {
    const rec = listDaemons({ prune: false }).find(
      (r) => canonicalProjectRoot(r.root) === canonicalProjectRoot(root)
    );
    pid = rec?.pid ?? null;
    if (rec) identity = rec;
  }

  if (pid == null) {
    cleanupDaemonArtifacts(root, lockContents);
    return { root, pid: null, outcome: 'no-daemon' };
  }
  if (!isProcessAlive(pid)) {
    const removed = cleanupDaemonArtifacts(root, lockContents);
    return { root, pid, outcome: removed ? 'not-running' : 'unverified' };
  }
  // Never signal a process merely because it reused a stale daemon PID. The
  // daemon's immediate hello is the process-identity proof (#1553). A holder
  // the OS shows is no CodeGraph server is no daemon either: its lock is
  // stale, and is cleared without signalling it (#2770).
  if (!identity || !canProbeDaemonIdentity(identity)) {
    return await clearForeignHolder(root, pid, lockContents) ?? { root, pid, outcome: 'unverified' };
  }
  if (!await probeDaemonIdentity(identity)) {
    if (options.preserveUnverified) {
      return await clearForeignHolder(root, pid, lockContents) ?? { root, pid, outcome: 'unverified' };
    }
    const removed = cleanupDaemonArtifacts(root, lockContents);
    return { root, pid, outcome: removed ? 'not-running' : 'unverified' };
  }
  return stopVerifiedDaemon(root, identity, lockContents, options.shutdownGraceMs);
}

/** The OS command that stops process `pid`, for advice text. */
function stopCommand(pid: number, force = false): string {
  if (process.platform === 'win32') return `taskkill /PID ${pid} /F`;
  return force ? `kill -9 ${pid}` : `kill ${pid}`;
}

/**
 * What `codegraph index` reports when {@link stopDaemonAt} left the project's
 * daemon lock in place (outcome `unverified` or `still-running`): the process
 * that holds it, what that process is, and a command that clears it (#2770).
 */
export async function daemonStopFailureMessage(root: string, result: StopResult): Promise<string> {
  const retry = 'then retry `codegraph index`';
  if (result.outcome === 'still-running' && result.pid !== null) {
    return `The CodeGraph daemon serving this project (process ${result.pid}) did not exit when asked to stop. ` +
      `Stop it with \`${stopCommand(result.pid, true)}\`, ${retry}.`;
  }
  const lockPath = getDaemonPidPath(root);
  let holder: number | null = null;
  try {
    const current = decodeLockInfo(fs.readFileSync(lockPath, 'utf8'));
    if (current && isProcessAlive(current.pid)) holder = current.pid;
  } catch { /* no lock now */ }
  if (holder !== null && result.pid !== null && holder !== result.pid) {
    return `A new CodeGraph daemon (process ${holder}) started for this project while \`codegraph index\` was stopping the old one; ` +
      'retry `codegraph index`.';
  }
  const kind = holder === null ? null : classifyLockHolder(await describeProcess(holder));
  if (holder !== null && kind === 'codegraph-server') {
    return `Process ${holder} runs a CodeGraph server (\`codegraph serve --mcp\`) and holds this project's daemon lock, ` +
      'but did not answer as its daemon, so it was left running. It is probably an older or stuck CodeGraph daemon: ' +
      `stop it with \`${stopCommand(holder)}\`, ${retry}.`;
  }
  if (holder !== null && kind === 'unknown') {
    return `Process ${holder} holds this project's daemon lock (${lockPath}) but did not answer as a CodeGraph daemon, ` +
      'and CodeGraph could not tell what it is, so it was left running. ' +
      `If it is a CodeGraph server, stop it with \`${stopCommand(holder)}\`; if it is not, delete ${lockPath}. ` +
      'Then retry `codegraph index`.';
  }
  // The daemon lock names no daemon: no live process, or one that is not
  // CodeGraph. Such a lock is only cleared while holding the project's writer
  // lock, so that is what kept it.
  const writer = readWriterLock(root);
  const writerPath = getWriterPidPath(root);
  if (writer && writer.pid > 0 && writer.pid !== process.pid && isProcessAlive(writer.pid)) {
    if (writer.pid === holder) {
      return `The project's writer lock (${writerPath}) names process ${holder}, which is not a CodeGraph process, ` +
        `so it is stale: delete ${writerPath}, ${retry}.`;
    }
    return writerLockHeldMessage(writer, writerPath);
  }
  if (holder !== null) {
    return `Process ${holder} is not a CodeGraph process, so this project's daemon lock is stale, but it could not be removed: ` +
      `delete ${lockPath}, ${retry}.`;
  }
  return 'The project\'s CodeGraph daemon changed while `codegraph index` was stopping it; retry `codegraph index`.';
}

/**
 * The signalling half of a stop, for a daemon whose socket hello just proved
 * `identity` against the lock read as `lockContents`: SIGTERM, wait, SIGKILL
 * only one that still answers, then sweep its artifacts.
 */
async function stopVerifiedDaemon(
  root: string,
  identity: DaemonLockInfo,
  lockContents: string | null,
  shutdownGraceMs = DAEMON_SHUTDOWN_GRACE_MS,
): Promise<StopResult> {
  const { pid, version } = identity;
  // Identity probing awaits I/O: never act on a superseded ownership record.
  const sameLock = (): boolean => {
    try { return fs.readFileSync(getDaemonPidPath(root), 'utf8') === lockContents; }
    catch { return lockContents === null; }
  };
  if (!sameLock()) return { root, pid, outcome: 'unverified', version };

  // POSIX: SIGTERM runs the daemon's graceful shutdown. Windows: TerminateProcess
  // (no graceful path), so we always sweep artifacts ourselves below.
  try { process.kill(pid, 'SIGTERM'); } catch { /* raced to exit */ }
  let outcome: StopResult['outcome'] = 'term';
  if (!(await waitForDeath(pid, DAEMON_TERM_WAIT_MS))) {
    // Re-prove identity before escalating; the old PID may have been reused.
    if (sameLock() && await probeDaemonIdentity(identity) && sameLock()) {
      try { process.kill(pid, 'SIGKILL'); } catch { /* raced to exit */ }
      if (!(await waitForDeath(pid, 2000))) {
        return { root, pid, outcome: 'still-running', version };
      }
      outcome = 'kill';
    } else {
      // No longer answering its socket, or no longer holding the lock it held
      // when it was signalled: a daemon partway through its own shutdown, which
      // closes the socket first and can then wait on a query worker still
      // starting up before it releases the lock and exits (#2311). On Windows,
      // where SIGTERM is TerminateProcess, this is a termination still settling.
      // Its identity can't be re-proven without the socket, so signal nothing
      // more; just wait, bounded, for the PID to go. One that outlives the
      // wait is reported, as before.
      if (!(await waitForDeath(pid, shutdownGraceMs))) {
        return { root, pid, outcome: 'still-running', version };
      }
    }
  }
  // Compares the lock with the one we signalled, so a successor's is kept.
  cleanupDaemonArtifacts(root, lockContents);
  return { root, pid, outcome, version };
}

/**
 * Stop the daemon serving `root` when it runs an older CodeGraph release than
 * `version`, so the caller can start one from its own install (#2335). A
 * daemon keeps running the code it started with: one that outlived an upgrade
 * goes on loading grammars from files the upgrade removed, while it holds the
 * project's writer lock and file watcher. Only a daemon whose lock records an
 * older release ({@link isOlderRelease}) and whose socket hello confirms that
 * lock is signalled, exactly as {@link stopDaemonAt} would; one of the same, a
 * newer or an unknown version is never touched, so two installs cannot take
 * turns stopping each other's daemon.
 *
 * The project's writer slot never falls free on the way: before the signal,
 * this process takes it over from the old daemon (mode `handover`), and the
 * caller hands it on to the daemon it starts, which takes it over in turn
 * ({@link swapWriterLock}). The old daemon's sessions serve themselves
 * in-process the moment it goes, and one that found the slot free would claim
 * it as their writer — with the code of an install the upgrade removed — and
 * keep the new daemon from starting. When the old daemon is not stopped, the
 * slot goes back to it.
 *
 * Resolves null when the lock names no older daemon (there is none, or another
 * launcher already replaced it) or the slot could not be taken (another
 * launcher holds it to replace the same daemon). Otherwise says what became of
 * the daemon: `term` or `kill` when it was stopped, and this process now holds
 * the slot for its successor (release it with {@link releaseWriterLock} once
 * that one has taken over or failed); `not-running` when it had already exited
 * (its successor clears the stale lock); `unverified` or `still-running` when
 * it is still there.
 */
export async function stopOlderDaemon(
  root: string,
  version: string,
  options: { shutdownGraceMs?: number } = {},
): Promise<StopResult | null> {
  let lockContents: string;
  try {
    lockContents = fs.readFileSync(getDaemonPidPath(root), 'utf8');
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return null;
    return { root, pid: null, outcome: 'unverified' };
  }
  const identity = decodeLockInfo(lockContents);
  if (!identity) return { root, pid: null, outcome: 'unverified' };
  if (!isOlderRelease(identity.version, version)) return null;
  const { pid } = identity;
  if (!isProcessAlive(pid)) return { root, pid, outcome: 'not-running', version: identity.version };
  // The hello must name this pid and version (#1553): a reused pid is no daemon.
  if (!canProbeDaemonIdentity(identity) || !await probeDaemonIdentity(identity)) {
    return { root, pid, outcome: 'unverified', version: identity.version };
  }
  const slot = takeWriterSlotFrom(root, pid);
  if (!slot) return null;
  const result = await stopVerifiedDaemon(root, identity, lockContents, options.shutdownGraceMs);
  if (result.outcome === 'term' || result.outcome === 'kill') {
    // The stop's own sweep needs the slot this process now holds: clear what
    // the old daemon left (all of it on Windows, where the stop is
    // TerminateProcess), so its successor starts on a clean lock.
    removeDaemonArtifacts(root, lockContents);
  } else {
    slot.giveBack();
  }
  return result;
}

/**
 * Take the project's writer slot from the daemon `pid` this process is about
 * to stop (see {@link stopOlderDaemon}), whether the record is that daemon's,
 * stale, or absent. Returns how to give it back to that daemon, or null when
 * the slot could not be taken: another live process holds it (another
 * launcher replacing the same daemon), or the swap lost a race.
 */
function takeWriterSlotFrom(root: string, pid: number): { giveBack(): void } | null {
  const previous = readWriterLock(root);
  if (previous && previous.pid !== pid && previous.pid !== process.pid && isProcessAlive(previous.pid)) return null;
  const claim: WriterLockInfo = { pid: process.pid, mode: 'handover', startedAt: Date.now(), ready: false };
  const held = previous
    ? swapWriterLock(root, previous.pid, claim)
    : tryAcquireWriterLock(root, 'handover').kind === 'acquired';
  if (!held) return null;
  return {
    giveBack: () => {
      if (previous?.pid === pid) swapWriterLock(root, process.pid, previous);
      else releaseWriterLock(root);
    },
  };
}

// ---------------------------------------------------------------------------
// Fork (#234): project-scoped daemon release — `codegraph-vba daemon stop
// --path <root>` and the MCP release tool. An authenticated control request
// over the daemon socket, a root-scoped release lease and a short lifecycle
// arbiter shared with daemon startup, so no successor starts mid-release.
// ---------------------------------------------------------------------------

function sameGeneration(actual: Partial<ExpectedDaemon> | null, expected: ExpectedDaemon): boolean {
  return Boolean(actual) && actual!.pid === expected.pid && actual!.startedAt === expected.startedAt &&
    actual!.socketPath === expected.socketPath;
}

/** Delete only artifacts that still belong to the stopped daemon generation. */
function cleanupReleasedDaemonArtifacts(root: string, expected: ExpectedDaemon, beforeDelete?: () => void): void {
  let lock: ReturnType<typeof decodeLockInfo> = null;
  let registry: DaemonRecord | null = null;
  try { lock = decodeLockInfo(fs.readFileSync(getDaemonPidPath(root), 'utf8')); } catch { /* gone */ }
  try { registry = JSON.parse(fs.readFileSync(recordPath(root), 'utf8')) as DaemonRecord; } catch { /* gone */ }

  const lockMatches = sameGeneration(lock, expected);
  const registryMatches = sameGeneration(registry, expected);
  const successorExists = Boolean(lock && !lockMatches) || Boolean(registry && !registryMatches);
  beforeDelete?.();

  if (lockMatches) {
    try { fs.unlinkSync(getDaemonPidPath(root)); } catch { /* raced */ }
  }
  if (registryMatches) {
    try { fs.unlinkSync(recordPath(root)); } catch { /* raced */ }
  }
  // A successor can reuse the stable socket path. Never unlink it when either
  // authoritative ownership record has already advanced to a new generation.
  if (!successorExists && process.platform !== 'win32' && expected.socketPath) {
    try { fs.unlinkSync(expected.socketPath); } catch { /* gone */ }
  }
}


export interface ExpectedDaemon {
  root: string;
  pid: number;
  version: string;
  socketPath: string;
  startedAt: number;
}

export interface DaemonReleaseDeps {
  isAlive?: (pid: number) => boolean;
  waitForDeath?: (pid: number, timeoutMs: number) => Promise<boolean>;
  requestControl?: (expected: ExpectedDaemon) => Promise<'releasing' | 'identity-mismatch' | 'unreachable'>;
  beforeArtifactDelete?: () => void;
  leaseLinkSync?: typeof fs.linkSync;
  afterLifecycleAcquired?: () => void;
  afterReleaseLeasePublished?: (expected: ExpectedDaemon) => void;
}

export const DAEMON_RELEASE_LEASE_TTL_MS = 30_000;
const DAEMON_RELEASE_HEARTBEAT_MS = 5_000;
const DAEMON_LIFECYCLE_TTL_MS = 30_000;

export interface DaemonLifecycleLock { token: string; ownerPid: number; createdAt: number; expiresAt: number }

function lifecycleArtifacts(root: string): string[] {
  const fixed = getDaemonLifecyclePath(root);
  const dir = path.dirname(fixed);
  const prefix = path.basename(fixed);
  try { return fs.readdirSync(dir).filter((name) => name === prefix || name.startsWith(`${prefix}.claim.`)).map((name) => path.join(dir, name)); }
  catch { return []; }
}

function cleanupExpiredLifecycleArtifacts(root: string, now: number): void {
  const fixed = getDaemonLifecyclePath(root);
  for (const artifact of lifecycleArtifacts(root)) {
    let expiresAt: number;
    try {
      const value = JSON.parse(fs.readFileSync(artifact, 'utf8')) as Partial<DaemonLifecycleLock>;
      expiresAt = typeof value.expiresAt === 'number' ? value.expiresAt : fs.statSync(artifact).mtimeMs + DAEMON_LIFECYCLE_TTL_MS;
    } catch {
      try { expiresAt = fs.statSync(artifact).mtimeMs + DAEMON_LIFECYCLE_TTL_MS; } catch { continue; }
    }
    if (expiresAt > now) continue;
    if (artifact === fixed) {
      const claim = `${fixed}.claim.${crypto.randomUUID()}`;
      try { fs.renameSync(fixed, claim); } catch { continue; }
      try { fs.unlinkSync(claim); } catch { /* gone */ }
    } else {
      try { fs.unlinkSync(artifact); } catch { /* gone */ }
    }
  }
}

/** Atomically acquire the shared startup/release publication arbiter. */
export function tryAcquireDaemonLifecycleLock(
  root: string,
  options: { now?: number; linkSync?: typeof fs.linkSync } = {},
): DaemonLifecycleLock | null {
  const now = options.now ?? Date.now();
  cleanupExpiredLifecycleArtifacts(root, now);
  if (lifecycleArtifacts(root).length !== 0) return null;
  const fixed = getDaemonLifecyclePath(root);
  const lock: DaemonLifecycleLock = { token: crypto.randomUUID(), ownerPid: process.pid, createdAt: now, expiresAt: now + DAEMON_LIFECYCLE_TTL_MS };
  const tmp = `${fixed}.${lock.token}.tmp`;
  try {
    fs.writeFileSync(tmp, JSON.stringify(lock), { mode: 0o600 });
    try { (options.linkSync ?? fs.linkSync)(tmp, fixed); } catch (err) {
      const code = (err as NodeJS.ErrnoException).code;
      if (code === 'EEXIST') return null;
      if (code !== 'EPERM' && code !== 'ENOTSUP' && code !== 'EXDEV') throw err;
      let fd: number;
      try { fd = fs.openSync(fixed, 'wx', 0o600); } catch (openErr) {
        if ((openErr as NodeJS.ErrnoException).code === 'EEXIST') return null;
        throw openErr;
      }
      try { fs.writeSync(fd, JSON.stringify(lock)); fs.fsyncSync(fd); } finally { fs.closeSync(fd); }
    }
  } finally {
    try { fs.unlinkSync(tmp); } catch { /* gone */ }
  }
  return lock;
}

export function releaseDaemonLifecycleLock(root: string, lock: DaemonLifecycleLock): void {
  const fixed = getDaemonLifecyclePath(root);
  try {
    const current = JSON.parse(fs.readFileSync(fixed, 'utf8')) as Partial<DaemonLifecycleLock>;
    if (current.token === lock.token) fs.unlinkSync(fixed);
  } catch { /* gone */ }
}

export interface DaemonReleaseLease {
  token: string;
  ownerPid: number;
  createdAt: number;
  heartbeatAt: number;
  expiresAt: number;
  generation: Pick<ExpectedDaemon, 'pid' | 'startedAt' | 'socketPath'>;
}

function decodeReleaseLease(raw: string): DaemonReleaseLease | null {
  try {
    const value = JSON.parse(raw) as Partial<DaemonReleaseLease>;
    if (typeof value.token !== 'string' || typeof value.ownerPid !== 'number' ||
        typeof value.createdAt !== 'number' || typeof value.heartbeatAt !== 'number' ||
        typeof value.expiresAt !== 'number' || !value.generation ||
        typeof value.generation.pid !== 'number' || typeof value.generation.startedAt !== 'number' ||
        typeof value.generation.socketPath !== 'string') return null;
    return value as DaemonReleaseLease;
  } catch { return null; }
}

interface RecoveryMarker { token: string; createdAt: number; expiresAt: number }

function recoveryArtifacts(root: string): string[] {
  const markerPath = getDaemonReleaseRecoveryPath(root);
  const dir = path.dirname(markerPath);
  const prefix = path.basename(markerPath);
  try { return fs.readdirSync(dir).filter((name) => name === prefix || name.startsWith(`${prefix}.claim.`)).map((name) => path.join(dir, name)); }
  catch { return []; }
}

/** Recover marker/claim files left by a crashed stale-recovery owner. */
function cleanupExpiredRecoveryArtifacts(root: string, now: number): void {
  const markerPath = getDaemonReleaseRecoveryPath(root);
  for (const artifact of recoveryArtifacts(root)) {
    let expiresAt = 0;
    try {
      const raw = JSON.parse(fs.readFileSync(artifact, 'utf8')) as Partial<RecoveryMarker & DaemonReleaseLease>;
      expiresAt = typeof raw.expiresAt === 'number' ? raw.expiresAt : fs.statSync(artifact).mtimeMs + DAEMON_RELEASE_LEASE_TTL_MS;
    } catch {
      try { expiresAt = fs.statSync(artifact).mtimeMs + DAEMON_RELEASE_LEASE_TTL_MS; } catch { continue; }
    }
    if (expiresAt > now) continue;
    if (artifact === markerPath) {
      const claim = `${markerPath}.claim.marker-${crypto.randomUUID()}`;
      try { fs.renameSync(markerPath, claim); } catch { continue; }
      try { fs.unlinkSync(claim); } catch { /* gone */ }
    } else {
      // Claims are immutable token-specific generations; deleting the expired
      // claim cannot target a newly-created fixed marker or lease.
      try { fs.unlinkSync(artifact); } catch { /* gone */ }
    }
  }
}

function acquireRecoveryMarker(root: string, now: number): RecoveryMarker | null {
  cleanupExpiredRecoveryArtifacts(root, now);
  if (recoveryArtifacts(root).length !== 0) return null;
  const markerPath = getDaemonReleaseRecoveryPath(root);
  const marker: RecoveryMarker = { token: crypto.randomUUID(), createdAt: now, expiresAt: now + DAEMON_RELEASE_LEASE_TTL_MS };
  try { fs.writeFileSync(markerPath, JSON.stringify(marker), { flag: 'wx', mode: 0o600 }); }
  catch { return null; }
  return marker;
}

function releaseRecoveryMarker(root: string, marker: RecoveryMarker): void {
  const markerPath = getDaemonReleaseRecoveryPath(root);
  try {
    const current = JSON.parse(fs.readFileSync(markerPath, 'utf8')) as Partial<RecoveryMarker>;
    if (current.token === marker.token) fs.unlinkSync(markerPath);
  } catch { /* gone or replaced */ }
}

/** Recover one expired immutable lease generation under an exclusive marker. */
function recoverStaleReleaseLease(root: string, now: number, afterRead?: () => void): boolean {
  const leasePath = getDaemonReleaseLeasePath(root);
  let current: DaemonReleaseLease | null = null;
  let modifiedAt = now;
  try {
    current = decodeReleaseLease(fs.readFileSync(leasePath, 'utf8'));
    modifiedAt = fs.statSync(leasePath).mtimeMs;
  } catch { return true; }
  // Fallback exclusive-create can be observed while its complete body is being
  // written. Fail closed for one full TTL; a crashed partial write then expires.
  const expired = current ? current.expiresAt <= now : modifiedAt + DAEMON_RELEASE_LEASE_TTL_MS <= now;
  if (!expired) return false;
  afterRead?.();

  const marker = acquireRecoveryMarker(root, now);
  if (!marker) return false;
  const claimPath = `${getDaemonReleaseRecoveryPath(root)}.claim.lease-${current?.token ?? crypto.randomUUID()}`;
  try {
    try { fs.renameSync(leasePath, claimPath); } catch { return true; }
    let claimed: DaemonReleaseLease | null = null;
    let claimExpiry = now + DAEMON_RELEASE_LEASE_TTL_MS;
    try {
      claimed = decodeReleaseLease(fs.readFileSync(claimPath, 'utf8'));
      claimExpiry = claimed?.expiresAt ?? fs.statSync(claimPath).mtimeMs + DAEMON_RELEASE_LEASE_TTL_MS;
    } catch { /* fail closed below */ }

    if (claimExpiry > now) {
      // Heartbeat won after our preliminary expired read. Keep its renewed
      // generation authoritative; the marker blocks startup during restoration.
      if (fs.existsSync(leasePath)) {
        const fixed = decodeReleaseLease(fs.readFileSync(leasePath, 'utf8'));
        if (fixed && fixed.token === claimed?.token && fixed.expiresAt >= claimExpiry) {
          try { fs.unlinkSync(claimPath); } catch { /* gone */ }
          return false;
        }
        return false;
      }
      fs.renameSync(claimPath, leasePath);
      return false;
    }
    try { fs.unlinkSync(claimPath); } catch { /* gone */ }
    return true;
  } finally {
    releaseRecoveryMarker(root, marker);
  }
}

/** True while intentional release exclusively owns this root's lifecycle. */
export function hasActiveDaemonReleaseLease(
  root: string,
  now: number = Date.now(),
  hooks: { afterRecoveryRead?: () => void } = {},
): boolean {
  const leasePath = getDaemonReleaseLeasePath(root);
  cleanupExpiredRecoveryArtifacts(root, now);
  if (recoveryArtifacts(root).length !== 0) return true;
  if (!fs.existsSync(leasePath)) return false;
  return !recoverStaleReleaseLease(root, now, hooks.afterRecoveryRead);
}

/** Atomically claim release/cleanup ownership for one daemon generation. */
export function tryAcquireDaemonReleaseLease(
  root: string,
  expected: ExpectedDaemon,
  options: { now?: number; linkSync?: typeof fs.linkSync } = {},
): DaemonReleaseLease | null {
  const now = options.now ?? Date.now();
  if (hasActiveDaemonReleaseLease(root, now)) return null;
  const leasePath = getDaemonReleaseLeasePath(root);
  const lease: DaemonReleaseLease = {
    token: crypto.randomUUID(),
    ownerPid: process.pid,
    createdAt: now,
    heartbeatAt: now,
    expiresAt: now + DAEMON_RELEASE_LEASE_TTL_MS,
    generation: { pid: expected.pid, startedAt: expected.startedAt, socketPath: expected.socketPath },
  };
  // Publish a fully-written immutable record in one atomic exclusive link, the
  // same primitive used by daemon.pid. No observer can see an empty lease.
  const tmpPath = `${leasePath}.${lease.token}.tmp`;
  try {
    fs.writeFileSync(tmpPath, JSON.stringify(lease, null, 2) + '\n', { mode: 0o600 });
    try { (options.linkSync ?? fs.linkSync)(tmpPath, leasePath); } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'EEXIST') return null;
      // Mirror daemon.pid's portable fallback for filesystems without hard
      // links. O_EXCL keeps acquisition exclusive; readers fail closed while
      // the complete body is written through the owning descriptor.
      let fd: number;
      try { fd = fs.openSync(leasePath, 'wx', 0o600); } catch (openErr) {
        if ((openErr as NodeJS.ErrnoException).code === 'EEXIST') return null;
        throw openErr;
      }
      try {
        fs.writeSync(fd, JSON.stringify(lease, null, 2) + '\n');
        fs.fsyncSync(fd);
      } finally {
        fs.closeSync(fd);
      }
    }
  } finally {
    try { fs.unlinkSync(tmpPath); } catch { /* gone */ }
  }
  return lease;
}

/** Publish a complete renewed generation atomically under the recovery marker. */
export function refreshDaemonReleaseLease(root: string, lease: DaemonReleaseLease, now: number = Date.now()): boolean {
  const leasePath = getDaemonReleaseLeasePath(root);
  const marker = acquireRecoveryMarker(root, now);
  if (!marker) return false;
  const tmpPath = `${leasePath}.${lease.token}.heartbeat.tmp`;
  try {
    const current = decodeReleaseLease(fs.readFileSync(leasePath, 'utf8'));
    if (current?.token !== lease.token) return false;
    lease.heartbeatAt = now;
    lease.expiresAt = now + DAEMON_RELEASE_LEASE_TTL_MS;
    fs.writeFileSync(tmpPath, JSON.stringify(lease, null, 2) + '\n', { mode: 0o600 });
    fs.renameSync(tmpPath, leasePath);
    return true;
  } finally {
    try { fs.unlinkSync(tmpPath); } catch { /* published or gone */ }
    releaseRecoveryMarker(root, marker);
  }
}

function releaseDaemonReleaseLease(root: string, lease: DaemonReleaseLease): void {
  const leasePath = getDaemonReleaseLeasePath(root);
  let current: DaemonReleaseLease | null = null;
  try { current = decodeReleaseLease(fs.readFileSync(leasePath, 'utf8')); } catch { return; }
  if (current?.token !== lease.token) return;
  try { fs.unlinkSync(leasePath); } catch { /* gone */ }
}

/** Resolve an explicit project root to the same canonical form daemons use. */
export function canonicalDaemonRoot(root: string): string {
  return fs.realpathSync(path.resolve(root));
}

/** Stable map/set key for aliases of the same canonical root. */
export function canonicalDaemonRootKey(root: string): string {
  const canonical = canonicalDaemonRoot(root);
  return process.platform === 'win32' ? canonical.toLowerCase() : canonical;
}

/** Project-scoped, idempotent release contract shared by CLI and MCP. */
export async function releaseDaemonAt(root: string, deps: DaemonReleaseDeps = {}): Promise<StopResult> {
  return releaseDaemonGeneration(canonicalDaemonRoot(root), deps);
}

/**
 * Release the daemon serving `root` through its authenticated socket handshake,
 * wait for confirmed process death, then sweep ownership artifacts. Never sends
 * a signal based only on pidfile/registry liveness. `root` must be realpath'd.
 * (Fork #234; before the v1.6.5 sync this was the fork's `stopDaemonAt`.
 * Upstream's signal-based `stopDaemonAt` above serves the picker, `stop --all`,
 * index rebuilds and upgrades.)
 */
async function releaseDaemonGeneration(root: string, deps: DaemonReleaseDeps = {}): Promise<StopResult> {
  let lifecycle: DaemonLifecycleLock | null = null;
  for (let attempt = 0; attempt < 100 && !lifecycle; attempt++) {
    lifecycle = tryAcquireDaemonLifecycleLock(root);
    if (!lifecycle) await sleep(10);
  }
  if (!lifecycle) {
    return { root, pid: null, outcome: 'unreachable', failure: 'Project lifecycle arbitration is busy.' };
  }
  let expected: ExpectedDaemon | null = null;
  let lease: DaemonReleaseLease | null = null;
  try {
    deps.afterLifecycleAcquired?.();
    try {
      const info = decodeLockInfo(fs.readFileSync(getDaemonPidPath(root), 'utf8'));
      if (info) expected = { root, ...info };
    } catch { /* no lockfile */ }
    if (!expected) {
      const rec = listDaemons({ prune: false }).find((r) => path.resolve(r.root) === path.resolve(root));
      if (rec) expected = { ...rec, root };
    }
    if (!expected) return { root, pid: null, outcome: 'no-daemon' };
    lease = tryAcquireDaemonReleaseLease(root, expected, { linkSync: deps.leaseLinkSync });
    if (!lease) return { root, pid: expected.pid, outcome: 'unreachable', failure: 'A project release is already in progress.' };
    deps.afterReleaseLeasePublished?.(expected);
  } finally {
    releaseDaemonLifecycleLock(root, lifecycle);
  }

  const alive = deps.isAlive ?? isProcessAlive;
  const heartbeat = setInterval(() => refreshDaemonReleaseLease(root, lease), DAEMON_RELEASE_HEARTBEAT_MS);
  heartbeat.unref?.();
  try {
    if (!alive(expected.pid)) {
      cleanupReleasedDaemonArtifacts(root, expected, deps.beforeArtifactDelete);
      return { root, pid: expected.pid, outcome: 'not-running' };
    }

    const control = await (deps.requestControl ?? requestDaemonRelease)(expected);
    if (control !== 'releasing') {
      return {
        root,
        pid: expected.pid,
        outcome: control,
        failure: control === 'identity-mismatch'
          ? 'The reachable process did not prove ownership of this canonical root and daemon generation.'
          : 'The daemon control socket could not be reached; no process was signalled.',
      };
    }
    const died = await (deps.waitForDeath ?? waitForDeath)(expected.pid, 5000);
    if (!died) {
      return {
        root,
        pid: expected.pid,
        outcome: 'termination-failed',
        failure: 'The daemon accepted release but did not terminate before the timeout; ownership artifacts were preserved.',
      };
    }
    cleanupReleasedDaemonArtifacts(root, expected, deps.beforeArtifactDelete);
    return { root, pid: expected.pid, outcome: 'released' };
  } finally {
    clearInterval(heartbeat);
    releaseDaemonReleaseLease(root, lease);
  }
}

export async function requestDaemonRelease(
  expected: ExpectedDaemon,
): Promise<'releasing' | 'identity-mismatch' | 'unreachable'> {
  const candidates = [expected.socketPath, ...getDaemonSocketCandidates(expected.root)]
    .filter((value, index, all) => Boolean(value) && all.indexOf(value) === index);
  for (const socketPath of candidates) {
    const result = await requestReleaseAtSocket(socketPath, expected);
    if (result !== 'unreachable') return result;
  }
  return 'unreachable';
}

function requestReleaseAtSocket(
  socketPath: string,
  expected: ExpectedDaemon,
): Promise<'releasing' | 'identity-mismatch' | 'unreachable'> {
  return new Promise((resolve) => {
    const socket = net.createConnection(socketPath);
    socket.setEncoding('utf8');
    let buffer = '';
    let phase: 'hello' | 'response' = 'hello';
    let settled = false;
    const finish = (result: 'releasing' | 'identity-mismatch' | 'unreachable') => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      socket.destroy();
      resolve(result);
    };
    const timer = setTimeout(() => finish('unreachable'), 1500);
    timer.unref?.();
    socket.on('error', () => finish('unreachable'));
    socket.on('close', () => finish('unreachable'));
    socket.on('data', (chunk: string) => {
      buffer += chunk;
      let newline: number;
      while ((newline = buffer.indexOf('\n')) !== -1) {
        const line = buffer.slice(0, newline);
        buffer = buffer.slice(newline + 1);
        let value: Record<string, unknown>;
        try { value = JSON.parse(line) as Record<string, unknown>; } catch { finish('identity-mismatch'); return; }
        if (phase === 'hello') {
          const verified =
            value.protocol === 1 && value.pid === expected.pid &&
            value.codegraph === expected.version && value.root === expected.root &&
            value.startedAt === expected.startedAt && value.socketPath === expected.socketPath;
          if (!verified) { finish('identity-mismatch'); return; }
          phase = 'response';
          socket.write(JSON.stringify({
            codegraph_control: 1,
            action: 'release',
            root: expected.root,
            pid: expected.pid,
            startedAt: expected.startedAt,
          }) + '\n');
        } else {
          finish(value.codegraph_control === 1 && value.outcome === 'releasing' ? 'releasing' : 'identity-mismatch');
          return;
        }
      }
    });
  });
}

/** Stop every registered, live daemon. */
export async function stopAllDaemons(): Promise<StopResult[]> {
  const results: StopResult[] = [];
  for (const rec of await listVerifiedDaemons()) {
    results.push(await stopDaemonAt(rec.root));
  }
  return results;
}
