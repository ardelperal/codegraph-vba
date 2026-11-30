/**
 * Issue #345: VBA receiver typing for the post-extraction call-stub resolver.
 *
 * The logic is upstream's VB.NET receiver typing (`vbnet-receivers.ts`),
 * ported to what the VBA extractor records instead of re-reading source: a
 * typed receiver's member is that type's own member or nothing of the
 * project's, and a chain is typed link by link (`a.Hijo.IDCalc` is
 * `IDCalc` of whatever `Hijo` of `a`'s type returns).
 *
 * The extractor types what one file can see (locals, parameters, fields,
 * same-file getters). What needs the whole project is stamped on the stub
 * node and answered here from the graph:
 *
 *  - `receiverHead: 'global'` — a name the caller's file never declares. It
 *    is typed only when exactly one standard module (`.bas`) declares a
 *    `Public` / `Global` scalar variable of that name with a project type.
 *  - `receiverHead: 'factory'` — an `Object` / `Variant` local last `Set`
 *    from a factory of another file: typed by the declared return type of the
 *    one `Public` `Function` / `Property Get` of that name in a standard
 *    module (narrowed to `receiverModule` when the call was qualified).
 *  - `receiverChain` — the hops between the head and the member, each typed
 *    by the one `Property Get` / `Function` or `Public` field of that name on
 *    the current type.
 *
 * Every step fails closed: zero or several candidates, a primitive, an
 * `Object`/`Variant`, a qualified library type or an array types nothing,
 * and the stub is declined exactly as an unknown receiver always was. Types
 * and members match by exact name, the same rule the existing typed-stub
 * lookup (`qualifiedName` equality) applies.
 */
import { QueryBuilder } from '../db/queries';
import type { Node } from '../types';
import { PRIMITIVE_TYPES } from '../extraction/vba/constants';

/** A usable receiver type: a bare, non-primitive type name. */
function projectTypeName(type: unknown): string | null {
  if (typeof type !== 'string') return null;
  const t = type.trim();
  if (!t || t.includes('.') || PRIMITIVE_TYPES.has(t.toLowerCase())) return null;
  return t;
}

function isStandardModuleFile(filePath: string): boolean {
  return filePath.toLowerCase().endsWith('.bas');
}

function isRealVba(n: Node): boolean {
  return n.language === 'vba' && n.metadata?.stub !== true;
}

/** A getter a chain or a factory can read: a `Function` or a `Property Get`. */
function isGetter(n: Node): boolean {
  if (n.kind !== 'function') return false;
  const accessor = n.metadata?.accessor;
  if (accessor !== undefined) return accessor === 'get';
  return n.metadata?.procKind === 'function';
}

function takesArguments(n: Node): boolean {
  const params = n.metadata?.params;
  return Array.isArray(params) && params.length > 0;
}

/**
 * Per-pass typing of VBA receivers. Every answer is memoised for one
 * `resolveVbaCallStubs` pass: the graph does not change underneath it except
 * for stub deletions, which never alter a real declaration.
 */
export class VbaReceiverTyper {
  private globals = new Map<string, string | null>();
  private factories = new Map<string, string | null>();
  private hops = new Map<string, string | null>();
  private moduleFiles = new Map<string, Set<string>>();

  constructor(private readonly queries: QueryBuilder) {}

  /** The project type of the one `Public` standard-module variable `name`. */
  typeOfGlobal(name: string): string | null {
    const key = name.toLowerCase();
    const memo = this.globals.get(key);
    if (memo !== undefined) return memo;
    const candidates = this.queries
      .getNodesByLowerName(key)
      .filter(
        (n) =>
          n.kind === 'variable' &&
          isRealVba(n) &&
          n.visibility === 'public' &&
          isStandardModuleFile(n.filePath),
      );
    let type: string | null = null;
    if (candidates.length === 1) {
      const v = candidates[0]!;
      type = v.metadata?.isArray === true ? null : projectTypeName(v.metadata?.declaredType);
    }
    this.globals.set(key, type);
    return type;
  }

  /** The return type of the one public standard-module factory `name` (in `module`). */
  typeOfFactory(name: string, module?: string): string | null {
    const key = `${(module ?? '').toLowerCase()}\0${name.toLowerCase()}`;
    const memo = this.factories.get(key);
    if (memo !== undefined) return memo;
    const files = module ? this.filesOfModule(module) : null;
    const candidates = this.queries
      .getNodesByLowerName(name.toLowerCase())
      .filter(
        (n) =>
          isRealVba(n) &&
          isGetter(n) &&
          n.visibility === 'public' &&
          isStandardModuleFile(n.filePath) &&
          (files === null || files.has(n.filePath)),
      );
    const type = candidates.length === 1 ? projectTypeName(candidates[0]!.metadata?.returnType) : null;
    this.factories.set(key, type);
    return type;
  }

  /**
   * The type `type.hop` evaluates to: the return type of its one getter, or
   * the declared type of its one public field. `hop` ends in `()` when the
   * source passed arguments, which only a getter with parameters accepts.
   */
  typeOfHop(type: string, hop: string): string | null {
    const key = `${type}\0${hop}`;
    const memo = this.hops.get(key);
    if (memo !== undefined) return memo;
    const withArgs = hop.endsWith('()');
    const name = withArgs ? hop.slice(0, -2) : hop;
    const candidates = this.queries
      .getNodesByQualifiedNameExact(`${type}.${name}`)
      .filter((n) => isRealVba(n) && (isGetter(n) || (n.kind === 'variable' && n.visibility === 'public')));
    let result: string | null = null;
    if (candidates.length === 1) {
      const n = candidates[0]!;
      if (n.kind === 'variable') {
        result = withArgs || n.metadata?.isArray === true ? null : projectTypeName(n.metadata?.declaredType);
      } else if (!withArgs || takesArguments(n)) {
        result = projectTypeName(n.metadata?.returnType);
      }
    }
    this.hops.set(key, result);
    return result;
  }

  /**
   * The type a stub's receiver evaluates to, walking its head and hops, or
   * null. `receiverType` is the head the extractor wrote (a type, a variable
   * or a factory name).
   */
  receiverTypeOf(stub: Node, receiverType: string): string | null {
    const meta = stub.metadata ?? {};
    let type: string | null;
    if (meta.receiverHead === 'global') type = this.typeOfGlobal(receiverType);
    else if (meta.receiverHead === 'factory') {
      type = this.typeOfFactory(
        receiverType,
        typeof meta.receiverModule === 'string' ? meta.receiverModule : undefined,
      );
    } else type = projectTypeName(receiverType);
    const chain = Array.isArray(meta.receiverChain) ? meta.receiverChain : [];
    for (const hop of chain) {
      if (type === null || typeof hop !== 'string') return null;
      type = this.typeOfHop(type, hop);
    }
    return type;
  }

  private filesOfModule(module: string): Set<string> {
    const key = module.toLowerCase();
    let files = this.moduleFiles.get(key);
    if (!files) {
      files = new Set(
        this.queries
          .getNodesByLowerName(key)
          .filter((n) => n.kind === 'module' && n.language === 'vba')
          .map((n) => n.filePath),
      );
      this.moduleFiles.set(key, files);
    }
    return files;
  }
}

/**
 * Whether a stub's receiver must be typed by `VbaReceiverTyper` (a global or
 * factory head, or a chain) rather than by its `qualifiedName` alone.
 */
export function isVbaTypedReceiverStub(stub: Node): boolean {
  const meta = stub.metadata;
  return (
    meta?.receiverHead === 'global' ||
    meta?.receiverHead === 'factory' ||
    (Array.isArray(meta?.receiverChain) && meta.receiverChain.length > 0)
  );
}
