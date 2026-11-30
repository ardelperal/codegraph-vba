# VBA call-stub resolver — `repointDecision` semantics (shipped in v1.7.0)

This document is the canonical reference for the post-extraction stub resolver
introduced in [#110](https://github.com/ardelperal/codegraph-vba/issues/110) and
shipped in v1.7.0. It supersedes the original round-5 prompt acceptance
criterion (`stub_true_count < 500`) — see [#115](https://github.com/ardelperal/codegraph-vba/issues/115).

## TL;DR

| `metadata.repointDecision` | `metadata.stub` | Meaning | Consumer action |
|---|---|---|---|
| `reponted-to-real` | `false` | The synthetic function node was repointed to a real `nodes.id`. This was the original goal of round-4. | None — treat as a normal call edge. |
| `declined-runtime` | `true` | The receiver is a known runtime object (`DAO.*`, `fso.*`, `ListBox.*`, `Collection.*`, `err.*`, `VBA.*`, `Application.*`, `Screen.*`, `DoCmd.*`, `CurrentDb.*`, `Forms`, `Reports`, `Debug`, `Modules`, `References`, `CommandBars`, `SysCmd`, `CreateObject`, `GetObject`, `Fields`). It can never link to user code. **Since #245 this bucket is empty in practice** — see "What #245 changed". | Filter OUT — noise. |
| `declined-ambiguous` | `true` | The qualified name resolves to multiple real `nodes.id` candidates (e.g. two classes named `DAO` in different modules). Repointing would be unsafe. | Investigate — flag for manual review. |
| `declined-not-found` | `true` | The qualified name doesn't match any real `nodes.id` — this is a genuinely missing callee. | Filter IN — actionable signal. |

## Why the criterion shifted

The original round-5 prompt expected the resolver to **repoint** every
`stub=true` edge whose target exists in `nodes`, reducing the global
`stub=true` count from ~5000 to <500. In practice that wasn't possible
because runtime-object stubs (`DAO.Execute`, `fso.GetFileName`, etc.) have
no user-code target at all — they're not "found", they're "impossible".

So the shipped fix (v1.7.0) instead **annotates** each stub with the
diagnostic `repointDecision` field. The `stub=true` count was unchanged
(~5000 in `gestion_riesgos`), but the actionable noise collapses to
`repointDecision='declined-not-found'` (~451 in `gestion_riesgos`).

Issue #245 then removed the runtime-object stubs at the source — see
"What #245 changed" below — so the `stub=true` count itself drops sharply
while `declined-not-found` stays exactly where it was.

## Consumer-side filter (the actual contract)

```sql
-- What consumer-side lints SHOULD use, per round-5 shipped semantics:
SELECT json_extract(e.metadata, '$.receiverType') || '.' ||
       json_extract(e.metadata, '$.member') AS qualified,
       COUNT(*) AS n
FROM edges e
WHERE e.kind='calls'
  AND json_extract(e.metadata, '$.synthesizedBy')='vba-name-resolution'
  AND json_extract(e.metadata, '$.repointDecision') = 'declined-not-found'
GROUP BY qualified ORDER BY n DESC;
-- This is the genuine-missing-callees list. Round-5's "<500 total" gate is
-- replaced by "<500 declined-not-found" (per the actual round-5 final design).
```

```sql
-- Diagnostic / verification query — should show a clean distribution:
SELECT json_extract(e.metadata, '$.repointDecision') AS decision,
       json_extract(e.metadata, '$.stub') AS stub,
       COUNT(*) AS n
FROM edges e
WHERE e.kind='calls'
  AND json_extract(e.metadata, '$.synthesizedBy')='vba-name-resolution'
GROUP BY decision, stub ORDER BY n DESC;
-- Expected shape on a healthy codebase (post-#245):
--   reponted-to-real, false → largest bucket; previously-stubbed, now linked
--   declined-not-found, true → small bucket (genuine typos / missing callees)
--   declined-ambiguous, true → rare; investigate manually
--   declined-runtime, true  → ~0; the extractor no longer creates these stubs
```

## What #245 changed

`declined-runtime` used to be the largest bucket in the query above. It was
annotating stub nodes that should never have existed: on the reference corpus
6,132 of 9,972 VBA `function` nodes were synthetic call stubs, and about 70% of
those named a VBA/Access runtime member. Edge consumers could filter them on
`repointDecision`; symbol search, `codegraph query` results and node counts
could not.

The extractor now refuses to synthesize the node. Two allowlists that had
drifted apart — the resolver's `RUNTIME_OBJECTS` and the extractor's
`RUNTIME_RECEIVER_BLACKLIST` — are derived from one literal in
`src/extraction/vba/runtime-objects.ts`, and the qualified-call sweep gates
node creation on `isRuntimeObject(receiverType)`.

Consumer impact:

- **`unresolved_refs` is unchanged.** This removed nodes, not references, so
  every `reference_kind` count and the `declined-runtime` classification of
  unresolved references (see
  [`docs/vba-reference-kinds.md`](vba-reference-kinds.md)) is byte-identical.
- **`edges.kind='calls'` loses exactly one edge per removed stub** — 8,322 →
  3,787 on the reference corpus. Any consumer SQL joining stub call edges to
  runtime members returns fewer rows; the `declined-not-found` query above,
  which is the actual contract, is unaffected.
- **Real procedure counts are unchanged** (3,840 on the reference corpus).
  The discriminator is `metadata.stub === true`; declarations never carry it.
- **A user class named after a runtime object is no longer call-linked
  through that name.** VBA extraction is per-file, so it cannot know a
  `DAO.cls` exists elsewhere when it parses `DAO.Execute`; the stub the
  resolver's shadow bypass (FR-2.1) needed is gone before the resolver runs.
  This is the trade the extractor had already made for the fourteen
  `RUNTIME_RECEIVER_BLACKLIST` names — a class named `DoCmd` or `Application`
  was never linked either — now extended to the rest of the canonical set.

## What #334 changed

- **Member-access stubs.** A read or write of a member of a typed project-class receiver (`obj.Prop`, `.Prop` inside `With`, `Set obj.Prop = o`) produces a stub with node `metadata.access` = `get`, `let` or `set`. Its edge has `synthesizedBy: 'vba-member-access'` and the same `access`.
- **Accessor narrowing.** Step 1 (exact `qualifiedName`) keeps only the candidates that match the access: `get` accepts a `Property Get` or a plain `Sub`/`Function`, while `let` and `set` accept only their own accessor. A `Property Get` and `Property Let` with the same name are therefore no longer `declined-ambiguous`.
- **No dangling member stubs.** A member-access stub that ends `declined-not-found` (a public field, an unknown member) is deleted together with its edges, instead of staying `stub:true`. `declined-ambiguous` member stubs are kept and stamped as before.
- **Receiver typing.** Typed parameters (`ByRef a As Anexo`) now type their receiver, so `a.Member` and `With a` produce class-qualified stubs. A receiver whose type cannot be deduced never becomes a class-qualified stub; its `With` members stay `member-with` unresolved references.
- **Known limitation (resolved in #346).** On an incremental `codegraph sync`, a member-access stub deleted as `declined-not-found` was not re-created when the accessor was added to the class later without re-extracting the caller file. See "What #346 changed": the access is now kept as a `failed` reference and the sync links it.

## What #346 changed

- **Case-insensitive lookup.** VBA ignores case, so both steps of the resolver (exact `qualifiedName`, then the `.bas`-qualified fallback) retry without case when the exact form finds nothing: `a.idcalc` links to `Anexo.IDCalc`, and a call on a variable declared `As EXPEDIENTE` reaches the members of the class `Expediente`. A target the exact lookup reached is reached the same way; two or more case-insensitive candidates still end `declined-ambiguous`.
- **Parked member accesses.** When a member-access stub ends `declined-not-found` and its receiver is a class the project declares, the stub and its edges are still deleted, but each caller's access is kept as an `unresolved_refs` row: `reference_kind = 'calls'`, `status = 'failed'`, `reference_name = '<Class>.<Member>'`, `name_tail = '<Member>'` and `metadata = { synthesizedBy: 'vba-member-access', receiverType, member, access }`. There is one row per caller, member and accessor. Not parked: library types the project does not declare (`Recordset`, `Control`, `Form`), and members the class declares as a field or constant.
- **Sync retry.** The incremental sync's failed-reference retry also looks VBA rows up by their tail without case, so it finds `codigo` when a changed file declares `Codigo`. A parked member access resolves only through the strategy above, including accessor narrowing, never through generic name matching. The edge it creates carries the same metadata as a repointed stub edge (`synthesizedBy: 'vba-member-access'`, `access`, `stub: false`, `repointDecision: 'reponted-to-real'`). The row is kept, so a later edit that moves the accessor re-links it.
- **Saved-query names** (`OpenRecordset("qrypendientes")`) re-link the same way when the query is added later in another case.
- **Generic name matching is unchanged.** A bare call `hacerAlgo` still links to `HacerAlgo` only where a full index would, and a sync gives the same answer as a full index.

## What #345 changed

Receiver typing ported from upstream's VB.NET logic: a typed receiver's member is that type's own member or nothing of the project's, link by link. The `repointDecision` vocabulary and the consumer filter above are unchanged; every new field is additive.

- **New stub shapes.** A member access whose receiver the caller's file cannot type alone gets a stub that names what to type it by. Node and edge `metadata` carry:
  - `receiverHead: 'global'` — a name the file never declares (only in an `Option Explicit` file, and never a parameter or local of the procedure). Typed when exactly one standard module (`.bas`) declares a `Public`/`Global` non-array variable of that name with a project type.
  - `receiverHead: 'factory'` (+ `receiverModule` when written `Module.Factory`) — an `Object`/`Variant` local last `Set` from a factory of another file. Typed by the declared return type of the one `Public` `Function`/`Property Get` of that name in a standard module. Any other `Set` of the variable clears the binding.
  - `receiverChain` — the hops between the head and the member (`a.Hijo.IDCalc` → `receiverType: 'Anexo'`, `receiverChain: ['Hijo']`). Each hop is typed by the one `Property Get`/`Function` or `Public` field of that name on the current type; a hop written with arguments (`Items(1)`) only matches a getter that takes parameters.
  The stub's `qualifiedName` is the written chain (`Anexo.Hijo.IDCalc`, `gObj.Member`), so it never matches a real node by name.
- **Extraction-side typing.** Shapes one file can type need no resolver help and produce the #334 stub `${type}.${member}`: `Me.Field.Member` (a module-level field), `Me.Prop.Member` and a receiver-less `Prop.Member` (a same-file `Property Get`/`Function` with a project return type; the getter itself also gets its `get` edge), `With Me.Prop`, and `With .Hijo` nested in a typed `With`.
- **Resolution.** The receiver is typed through the graph, then only `${type}.${member}` is looked up, with the #334 accessor narrowing. One candidate → `reponted-to-real`, with `resolvedReceiverType` added to the edge metadata. An untypeable receiver (zero or several declarations, a primitive, `Object`/`Variant`, a qualified library type, an array) or no member → `declined-not-found`, which deletes a member-access stub exactly as #334 does. Several members → `declined-ambiguous`.
- **Calls on globals.** A paren or statement call stub on an undeclared receiver is flagged `undeclaredReceiver: true`. Only when the name lookup ends `declined-not-found` is it retried as a global variable; on success it is repointed with `resolvedReceiverType`, otherwise it keeps its original decision.
- **Not covered: `For Each`.** VBA's `Collection`/`Dictionary` carry no element type, so a `For Each` loop variable is typed only by its own declaration (`Dim x As C`), never guessed from the collection. A call on a function result written with arguments as the chain head (`Factory(1).Member`) is not typed either.
- **Names match exactly.** Types and members are compared by exact name, the rule the existing typed-stub lookup already applies; a receiver declared `As EXPEDIENTE` does not reach a class named `Expediente`.
- **Known limitation.** Same as #334: on an incremental `codegraph sync`, a stub deleted because a global, factory or hop could not be typed is not re-created when that declaration appears later in another file. Run `codegraph index` (or touch the caller file).

## Migration from the round-5 prompt

| Round-5 prompt expected | Round-5 actual (shipped) | Consumer SQL change |
|---|---|---|
| `stub=true AND stub_true_count < 500` | `repointDecision='declined-not-found'` count <500 | Replace `WHERE stub=true` with `WHERE repointDecision='declined-not-found'`. |
| `declared_targets = 0` | `declared_targets = ~0`; runtime noise is gone from `nodes` entirely (#245) | OK; nothing to filter. |
| `stub=true` filter for "missing callee" | `declined-not-found` filter | Switch the bucket. |

## Reference

- Issue #110 — original specification
- PR #113 — shipped implementation
- src/resolution/index.ts:resolveVbaCallStubs — producer side
- src/extraction/vba/runtime-objects.ts — runtime-object allowlist source (re-exported by src/resolution/vba-runtime-objects.ts)
- src/extraction/vba/calls.ts — the stub-node gate (#245)
- server-instructions.ts (MCP) — AI-facing summary (same values, terser)

## See also

- [`docs/vba-reference-kinds.md`](vba-reference-kinds.md) — the full 7-kind `reference_kind` taxonomy that gates whether a row becomes `declined-runtime` here.