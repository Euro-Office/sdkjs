# PDF form-script sandbox isolation — design decision

Status: **draft, not yet implemented.** Flagging for discussion before further
work, per the project's own policy on complex/multi-subsystem changes.

## The bug (confirmed, see `pdf/test/sandbox-escape.test.cjs`)

`EvalScript` (`pdf/src/forms/formActions.js`) runs form-trigger scripts via
`Function.apply(...).bind(...)`, which does not isolate them: sloppy-mode
`this`, the `.constructor` chain, and indirect `eval` all recover the real
host `window`. Confirmed in a browser PoC (`window.alert(window.location.href)`
fired from inside a Calculate action) and in the Node regression test, which
fails against current `main` on all three escape techniques.

## Why this needs a real isolation primitive, not a smarter shim

Every variant of "shadow more globals by name" fails the same way: a script
only needs **one** live function reference crossing into its scope (any of
them — `console.println`, `AFSimple_Calculate`, anything) to reach
`<thatFunction>.constructor("return this")()`. The fix has to stop passing
live host objects/functions across the boundary at all, which means the
script needs to run in an actual separate JS realm — not the same realm with
some names hidden.

The only standard, well-supported separate-realm primitive available to
client-side JS in all the browsers this SDK targets is a **dedicated Worker**.
A Worker has no `window`, no DOM, and no synchronous reference back to the
parent's objects — the only channel is `postMessage` (structured clone:
functions can't cross it even by accident, which is exactly the property we
want). A sandboxed iframe without `allow-same-origin` is the other commonly
suggested option, but cross-browser guarantees around whether such a frame is
same-process (and thus whether anything resembling synchronous access is even
theoretically possible) are not something I can verify without dedicated
cross-browser testing, and the literature on this technique is inconsistent.
**Recommendation: Worker, not iframe** — it's the primitive explicitly
designed for this, with no ambiguity about isolation guarantees.

## The real decision: Worker means async, and several call sites are sync today

A Worker's only communication channel is `postMessage`, which is inherently
asynchronous. `EvalScript`/`RunScript` are called synchronously today, and
callers read the mutated `event` object immediately after the call returns:

| Call site | Trigger | What happens with the sync result |
|---|---|---|
| `pdf/src/document.js:3048` (`DoCalculateFields`) | Calculate | reads `event` to decide `SetNeedRecalc`/commit, on every field recalculation |
| `pdf/src/forms/text.js:1989` | Keystroke | reads `event.value`/`selStart`/`selEnd` to update the field **inline, on every keypress** |
| `pdf/src/forms/text.js:2007` (`DoValidateAction`) | Validate | reads `event.rc` synchronously to decide whether to accept the committed value |
| `pdf/src/forms/text.js:1912` | (format/other) | fire-and-forget today |

The Keystroke path is the one that matters most for feel: it runs on every
keystroke in a field with a Keystroke action, and today it updates the
rendered character synchronously, same frame. Moving script execution to a
Worker means this becomes a `postMessage` round-trip per keystroke — visible
typing lag unless carefully mitigated (optimistic local echo + correction, or
debouncing), which is itself new UX design work, not just a refactor.

Two ways to resolve this, with real tradeoffs — **this is the decision that
needs sign-off before implementation proceeds past the boundary primitive
below:**

1. **Convert the call sites to async** (`RunScript`/`EvalScript` return a
   Promise; `DoCalculateFields`, `DoKeystrokeAction`, `DoValidateAction`, and
   their own callers become `async`/await it). Lower deployment risk (no new
   infrastructure requirements), but it's a real multi-file refactor through
   interaction-critical code, and the Keystroke-path latency needs an actual
   UX decision, not just a code change.
2. **Keep it synchronous via `SharedArrayBuffer` + `Atomics.wait`** (the
   Worker blocks the main thread's wait on a shared buffer until the worker
   posts its result). Avoids the UX/refactor problem entirely, but
   `SharedArrayBuffer` requires the page to be served with
   `Cross-Origin-Opener-Policy: same-origin` and
   `Cross-Origin-Embedder-Policy: require-corp` (or `credentialless`)
   site-wide. I don't know whether Euro-Office's various embedding scenarios
   (WOPI, iframe embedding in Nextcloud Files, third-party integrations)
   tolerate those headers — that's a deployment question for whoever owns
   that surface, not something I can answer from here.

I'd lean toward (1) as the lower-risk default, but this is a product call as
much as a security one, so I'm flagging it rather than picking it unilaterally.

## What's implemented so far

Nothing yet beyond the regression test. Next concrete steps, in order:

1. Confirm the async-vs-COOP/COEP decision (above).
2. Build the Worker-side script + host-side message protocol — this part is
   environment-independent enough to design and unit-test in Node right now
   (the safety property we need — "only JSON-serializable values cross the
   boundary" — doesn't require a real browser Worker to verify; it's a
   property of the message protocol's own design).
3. Wire it into `EvalScript`'s call sites per the decision in step 1.
4. Verify in a real browser (`eo.sh` + Playwright) that: (a) the escape test's
   three techniques are now contained, (b) the legitimate PDF form API
   (Calculate/Keystroke/Validate/Format) still works end-to-end, including
   the Keystroke UX if async was chosen.

---

## Update: third option evaluated — SES (Hardened JavaScript), empirically tested

Reconsidered the Worker-vs-SharedArrayBuffer framing above; it was a false
dilemma. A third primitive exists: **SES Compartments** (`ses` npm package,
v2.3.0 tested), which run untrusted code in a controlled global **synchronously,
in-realm** — no Worker, no async, no COOP/COEP headers.

Tested against the same escape set as `sandbox-escape.test.cjs` (scratchpad
experiment, not committed):

| mode | escapes contained | legitimate API |
|---|---|---|
| `lockdown()` + `Compartment` | **4/4** (incl. both `.constructor("return this")()` variants) | works |
| `Compartment` alone, no `lockdown()` | **2/4** — constructor-chain escapes still reach host | works |

**Key finding: `lockdown()` is required, not optional.** Without it, any
passed-in function's `.constructor` is still the host's real `Function`, which
evaluates `"return this"` in the host realm. `lockdown()` replaces the Function
constructor so compartment code can't escape that way. So the synchronous-win of
SES comes bundled with `lockdown()`'s cost.

**`lockdown()`'s cost is the open risk.** It freezes all global intrinsics
(`Object.prototype`, `Array.prototype`, etc.) process-wide. A rough grep of this
SDK shows substantial direct manipulation of built-in prototypes (hundreds of
matches; some are false positives, but the pattern is real and pervasive). If
the editor mutates built-ins at runtime, `lockdown()` will break it. `lockdown`
offers `overrideTaming` / `domainTaming` knobs that tolerate the common
"assign-over-an-inherited-property" pattern, but wholesale method replacement
would still fail.

## Revised decision (still needs sign-off)

Two viable primitives, each with one real cost:

- **SES + lockdown** — synchronous, no call-site refactor, no header changes.
  Cost: must verify `lockdown()` doesn't break the editor (load the full editor
  with `lockdown()` applied and exercise it; tune `overrideTaming`). Risk is
  concentrated in one yes/no compatibility question that can be tested early.
- **Worker** — no intrinsic freezing, no editor-wide compatibility risk. Cost:
  `EvalScript`/`RunScript` call sites become async (Calculate, and especially
  Keystroke which fires per-keypress and updates the field inline), which is a
  refactor through interaction-critical code plus a typing-latency UX question.

Recommendation: **spend a short spike testing `lockdown()` compatibility with a
running editor first.** If it loads and runs clean (or with bounded
`overrideTaming` tuning), SES is clearly the lower-total-cost path. If
`lockdown()` breaks the editor, fall back to the Worker + async-call-site path.
Either way the primitive is decided by one early, cheap test rather than by
committing to a large refactor up front.

Not yet implemented beyond the scratchpad containment experiment above.

---

## Update 2: lockdown() compatibility spike — partial result

Ran the spike (does the editor survive `lockdown()`), two findings, one blocked.

**1. The SDK-side risk is LOW — earlier "pervasive mutation" claim was wrong.**
The hundreds-of-matches figure above was a bad-regex artifact: it tail-matched
the fork's own classes (`COleObject`, `DrawingCopyObject`, `ApiOleObject`, …)
whose names merely end in "Object"/"Array". With a correct word-boundary, the
genuine writes to *built-in* prototypes number **4 total**, all non-issues for
SES: one is a test file (`common/libfont/test/shaper.js`, not shipped), three
are IE-only `Promise` polyfills (`*_ie.js`, dead in modern browsers, and SES
doesn't target IE). The editor's main runtime path does **not** mutate built-in
prototypes — the single biggest lockdown-breaker is absent.

**2. Node-level containment reconfirmed:** `lockdown()`+`Compartment` contains
4/4 escapes; `Compartment` alone 2/4. `lockdown()` runs cleanly in Node.

**3. Browser runtime test BLOCKED (environment, not editor).** Injecting the
SES shim + `lockdown()` ahead of the editor bundle via Playwright's init-script
hook: `lockdown()` throws during its own intrinsic-repair —
`TypeError: Cannot delete property 'arguments' of function TextEncoder()` —
*before* reaching any SDK code. Confirmed on `about:blank` in the same browser
with no editor present, so it is a SES-2.3.0-vs-this-Chromium-build issue
(Playwright's bundled Chromium), not an editor incompatibility. The baseline
(no lockdown) editor load is clean (API up, 9 canvases, 0 errors), so the
harness is otherwise sound.

**Consequence:** the decisive "editor runs under a fully-applied `lockdown()`"
test still has not been performed — it needs a real browser where SES
`lockdown()` completes (or a newer/patched SES, or resolving the TextEncoder
intrinsic quirk). Static analysis points favorably (no built-in mutation in the
runtime path), but that is not a substitute for the runtime confirmation, which
remains the gating step before committing to SES over the Worker fallback.
Do not treat SES as validated for this editor yet.

---

## Update 3: lockdown() runtime spike completed in a working browser — SES rejected

Found a browser where SES initializes: system Chromium 153 (Playwright's bundled
Chromium is too old — its `TextEncoder` intrinsic broke SES startup; irrelevant
to the real question). Ran the real editor with `lockdown()` applied before the
bundle. Results:

| lockdown config | editor loads? | failure |
|---|---|---|
| default | **no** | `SyntaxError: Strict mode code may not include a with statement` — SES's safe-eval taming forbids `with`; the SDK uses `with` in runtime dynamic eval (formula/template engines) |
| `evalTaming:'unsafeEval'` | **no** | `TypeError: Cannot assign to read only property 'constructor'` — the SDK assigns `.constructor` on objects inheriting from a now-frozen intrinsic (standard `Child.prototype.constructor = Child` idiom); default `overrideTaming` doesn't cover it |

Each mitigation revealed the next break — the signature of retrofitting SES
onto a large codebase not written for it. Meanwhile Node containment stayed 4/4
under both configs, so SES *can* isolate the form scripts; the problem is purely
that the global hardening it requires is too invasive for this editor.

**Why this is decisive, not just more tuning needed:** full `lockdown()` is
**required** for containment (Update 2: Compartment-alone gets only 2/4, because
any host-backed API function we must expose leaks the host realm via its
`.constructor`). So there is no "lighter SES" that both contains the escape and
leaves the editor's intrinsics alone — the two requirements are in direct
conflict for this codebase.

## Decision: Worker, not SES

The Worker approach structurally avoids the whole problem: no host
objects/functions cross into the worker (only structured-clone messages), so
there is no `.constructor` to leak and **zero** modification to the editor's own
global environment. Its cost — making the `RunScript`/`EvalScript` call sites
async (notably the per-keystroke path) — is bounded, local to the form-script
feature, and carries no risk to unrelated editor features. SES's cost (making
the entire editor lockdown-clean, then regression-testing that global intrinsic
freezing didn't break formulas/templates/etc.) is open-ended and high-blast-
radius for a security fix that must not introduce regressions.

Recommend proceeding with the Worker design (Update 1). SES remains
theoretically usable only if someone wants synchronous execution badly enough to
make the whole editor lockdown-clean — not worth it on this evidence.

---

## Update 4: starting the Worker implementation inverted the recommendation

Began the Worker implementation and immediately hit a structural fact I had not
accounted for when choosing Worker over SES. Reading the real API surface
`EvalScript` exposes:

- The 17 `AF*` functions (`AscPDF.Api.Functions`) each reach the live document
  via the **ambient global** `editor.getDocumentRenderer().doc` — not via their
  arguments (confirmed in `pdf/src/forms/apiFunctions.js`, every function does
  `let oDoc = editor.getDocumentRenderer().doc`).
- `this` is an `ApiDocument` wrapping the live `CPDFDoc`; `getField` etc. walk
  the live widget graph on the main thread.
- Scripts call all of this **synchronously** (`event.value = AFSimple_Calculate(...)`).

Consequence for each approach:

- **Worker** cannot carry these functions (they need the main-thread live doc),
  so every API call must RPC synchronously main-thread ↔ worker. Synchronous
  worker→main calls require **SharedArrayBuffer + Atomics**, i.e. **COOP/COEP
  headers site-wide** (the same deployment constraint flagged earlier, with real
  WOPI / Nextcloud-iframe embedding questions), **plus** a full RPC-proxy layer
  for the entire API. Async can't substitute — it would break every existing
  PDF's synchronous scripts.
- **SES** runs the script in a Compartment in the **same thread**, so the
  `AF*`/`ApiDocument` functions keep their closures over the live `editor` and
  work synchronously with no proxy and no headers. Its only blocker is making
  the editor tolerate `lockdown()` (Update 3 found `with`→`evalTaming:'unsafeEval'`
  works, and a `.constructor`-on-frozen-intrinsic issue that is likely tunable via
  `overrideTaming`; not exhausted).

**This reverses Update 3's "choose Worker".** The Worker path is the heavier of
the two here, not the lighter one.

### The real decision (needs a human/team call — do not build yet)

| option | sync? | editor-wide risk | infra constraint | new code |
|---|---|---|---|---|
| **A. Worker + SAB + COOP/COEP + RPC proxy** | yes (via SAB) | none (intrinsics untouched) | **COOP/COEP sitewide** | full API RPC proxy + SAB plumbing |
| **A'. Worker + async + reimplement AF*/getField pure over a field snapshot** | n/a (pure in-worker) | none | none | **reimplement ~17 AF* fns + field model** in-worker (upstream-divergence/maintenance cost); only works if real scripts never need live mid-exec host state beyond field values |
| **B. SES Compartment + make editor lockdown-clean** | yes (same realm) | **yes** (global intrinsic freeze; needs regression pass on formulas/etc.) | none | lockdown config + fixing each editor break it surfaces |

No free option. My honest lean is **A' or B over A** (A carries both a big
refactor and a deployment constraint). A' avoids all infra risk but duplicates
upstream logic; B reuses everything and stays synchronous but has editor-wide
blast radius. This is a genuine architecture fork with large effort and, for A,
deployment implications — exactly the kind of decision AGENTS.md says to settle
with the team before implementation. Paused here for that decision.

---

## Update 5: SES (option B) is NOT viable — lockdown() strips the SDK's prototype extensions

Pursued option B (SES + make editor lockdown-clean). Found a fundamental,
non-tunable dealbreaker, proven in isolation (`ses-experiment/strip.mjs`):

```
String.prototype.getUnicodeIterator = function(){...};   // before lockdown: function
lockdown({...});
''.getUnicodeIterator                                     // after lockdown: undefined
```

`lockdown()` does not merely freeze intrinsics — it **deletes** any property not
in SES's audited whitelist of standard intrinsics, as a hardening measure. There
is no supported option to permit non-standard additions.

The Euro-Office/ONLYOFFICE SDK extends built-in prototypes (confirmed:
`String.prototype.getUnicodeIterator`, installed by an async font/unicode chunk
and called throughout core text layout — e.g. width measurement; also
`String.prototype.fromUtf8` and others). lockdown strips them, so the editor
breaks the moment it does text work after lockdown (`this.Text.getUnicodeIterator
is not a function`), regardless of warm-up/ordering — because the methods are
deleted, not just frozen.

Browser-spike trajectory (system Chromium 153, where SES initializes):
- early lockdown (before bundle): editor never loads (prototype installs blocked).
- **late** lockdown (after editor init): editor loads and survives basic API,
  but first text op fails — lockdown deleted `getUnicodeIterator`.
- warm-up then late lockdown: `getUnicodeIterator` present before lockdown
  (typeof === 'function'), **still** fails after — proving deletion, not timing.

Making the editor lockdown-clean would require removing EVERY built-in-prototype
extension SDK-wide (a large, cross-cutting refactor of core text/font internals,
maintained against every upstream merge) or forking SES to whitelist them
(owning SES's security model). Neither is acceptable for this fix.

**Conclusion: SES/option B rejected on hard evidence.** The remaining viable
options are Worker-based (A / A'). Recommend **A'** (Worker + async, with the
~17 AF* functions and the getField/field surface reimplemented as pure
worker-side code over a field snapshot): it needs no SharedArrayBuffer/COOP-COEP
(unlike A) and no global intrinsic hardening (unlike B), and it sidesteps the
ambient-doc coupling (Update 4) precisely because the worker-side API is a pure
reimplementation over marshalled field state rather than the live doc. Its cost
is reimplementing/maintaining that bounded API surface in the worker, and it is
valid only if real form scripts never need live host state beyond field values
(the exposed surface — event, color, AF*, console, getField — suggests they do
not, but this must be confirmed against the realistic script corpus).

---

## Update 6: A' implementation started — sandbox core landed and tested

Building option A' (Worker + async + snapshot-backed pure API). First increment
committed:

- `pdf/src/forms/sandbox/formScriptSandbox.js` — worker-agnostic sandbox core.
  Runs an untrusted script against a *snapshot* of field state with a controlled
  global (shadowed host/worker capability names + the form API), reimplements the
  self-contained API over the snapshot (`AFSimple_Calculate`, `event`, `getField`
  read/write with read-only enforcement), and collects writes for the host to
  apply. No live-doc access.
- `pdf/test/form-sandbox.test.cjs` — 8 passing tests: AF calc correctness, event
  round-trip, getField read/write, read-only rejection, controlled-surface
  (window/fetch/importScripts/Function/eval all `undefined` to the script),
  unsupported-fn reporting, and **worker-boundary isolation** (an escaping script
  run inside a real `worker_threads` Worker cannot reach a main-thread object).

Design confirmed along the way: each `AF*` function is a thin doc-glue wrapper
over a PURE core (`FormatNumberValue`/`FormatPercentValue`/`FormatDateValue` in
apiFunctions.js). `AFSimple_Calculate` needs only `extractNumber` (copied) + the
snapshot, so it is fully reimplemented. The format/keystroke functions additionally
need AscCommon's number/date/time format engine (`g_aCultureInfos`,
`getFormatCells`, `oNumFormatCache`, `c_oAscNumFormatType`); they are currently
stubbed to throw `SandboxUnsupported` so the host can detect and refuse rather
than silently misformat.

### Remaining work (scoped)
1. Bundle AscCommon's (pure) number/date/time format engine into the worker and
   port the format/keystroke `AF*` wrappers over the snapshot. **Open risk to
   validate:** that this engine bundles without pulling in the live editor.
2. Thin Worker wrapper (`formScriptSandbox.worker.js`): `postMessage` ↔ `runFormScript`.
3. Host async runner: snapshot the live doc's fields → post → await → apply writes
   (+ event) back to the live doc.
4. Convert the synchronous call sites to async and route through the runner:
   `DoCalculateFields` (document.js), `DoKeystrokeAction`/`DoValidateAction`
   (text.js), and `CActionRunScript.RunScript` / `EvalScript` (formActions.js).
5. Build/serve the worker file; set `worker-src`/CSP; verify in a real browser
   Worker via eo.sh that the PoC PDF's escape now reaches only the barren worker
   realm (not `window.location`).
6. Policy for `SandboxUnsupported` until step 1 lands (refuse / fall back) — must
   not reopen the hole for format-using scripts.

---

## Update 7: real-browser Worker isolation VERIFIED; worker realm hardened

Verified in system Chromium 153 (serving the real `formScriptSandbox.js` +
`formScriptSandbox.worker.js`): the PoC's exact escape technique
(`(function(){return this})()` and `AFSimple_Calculate.constructor("return this")()`)
run inside the Worker reaches only a `DedicatedWorkerGlobalScope`:

| probe | result |
|---|---|
| bare `window` identifier | undefined (shadowed) |
| escaped global type | `[object DedicatedWorkerGlobalScope]` |
| `reached.window` / `.document` / `.alert` | all **undefined** |
| `reached.location` | the worker script URL (not the host page) |
| `reached.XMLHttpRequest` | **undefined** after realm hardening (was `function`) |

So the PoC's `window.alert(window.location.href)` is structurally impossible —
there is no window, document, or alert, and the editor/session is unreachable.
The browser test also surfaced that the worker realm, being same-origin with the
document server, retained network capability (`XMLHttpRequest`); the worker bridge
now neutralizes `XMLHttpRequest/fetch/WebSocket/EventSource/importScripts/Worker`
on `self` after loading the core, so an escaped script has neither editor access
nor network. Re-verified: fully contained.

This closes the core security question for A': the Worker boundary contains the
demonstrated escape in a real browser. 13 unit tests + this browser check pass.

---

## Update 8: integration glue landed + wiring guide (call-site conversion pending build validation)

Added `pdf/src/forms/sandbox/formScriptBridge.js` — the editor glue connecting the
live `CPDFDoc` to the Worker runner: `snapshotDoc` (live widgets -> snapshot),
`serializeEvent`, `applyPlan` (field writes + event + replay AF* intents via the
real `AscPDF.Api.Functions`), and the async `runScriptIsolated(oDoc, srcFieldName,
script, oEvent)`. The three sandbox modules (core, host, bridge) are added to
`configs/word.json` so they bundle; the worker file is served separately (not
bundled).

### What is DONE and verified
- Isolation machinery (core + worker + host) — 13 unit tests.
- Real-browser Worker containment of the PoC escape (Update 7).
- Integration glue written, syntax-checked, bundle config updated.

### Remaining: call-site conversion (NOT done here — needs a running editor build)
`EvalScript`/`RunScript` are synchronous; the Worker is async. These must become
async and `await` `runScriptIsolated`:

1. `CActionRunScript.prototype.RunScript` (formActions.js): replace the
   `EvalScript(this.script, oDoc, oEvent)` body with
   `await AscPDF.FormScriptBridge.runScriptIsolated(oDoc, oField.GetFullName(), this.script, oEvent)`;
   make the method `async` (return `Promise<oEvent>`).
2. `CPDFDoc.prototype.DoCalculateFields` (document.js ~3028): `await` each
   `oActionRunScript.RunScript()`; make the method `async`. Its callers (the
   recalc flow) must handle the returned Promise.
3. `CTextField.prototype.DoKeystrokeAction` / `DoValidateAction` (text.js ~1989,
   ~2007): `await` the `RunScript(...)`; make async; propagate to the keystroke/
   validate commit flow.

This conversion touches interaction-critical paths (per-keystroke validation,
calculation-on-commit) and MUST be validated in a running editor (`eo.sh build
<name> sdkjs`, then exercise typing, calculation, and the PoC PDF) before merge.
It was deliberately NOT applied blind, because an unvalidated async refactor of
these paths risks subtle typing/commit regressions only visible at runtime.

### Fail-closed policy
The runner rejects on timeout with no fallback to the old unsafe `EvalScript`
(verified by test). On rejection the call sites should treat the event as
unchanged (equivalent to a script that did nothing) rather than running it
unsandboxed.

### Build/serve note
`formScriptSandbox.js` and `formScriptSandbox.worker.js` must both be served at a
known path; `formScriptBridge.js` resolves the worker URL via
`AscPDF.getFormSandboxWorkerUrl()` (to be set by the editor shell) or the relative
default. The worker response needs no special CSP, but a `connect-src 'none'`
worker CSP would be belt-and-suspenders on top of the realm hardening already in
the bridge.

---

## Update 9: END-TO-END VALIDATED in a running editor (patched sdkjs deployed via docker cp)

Deployed the patched `word/sdk-all.js` into the running `eo-poc` container
(`docker cp`, no image rebuild, DocumentServer checkout untouched) and A/B tested
the actual PoC escape through the real `RunScript`->`EvalScript` path:

| bundle | sandbox | PoC escape script | window.alert |
|---|---|---|---|
| ORIGINAL (unpatched) | absent | ran via EvalScript | **FIRED** — leaked the editor's real `location.href` |
| PATCHED | present | ran via the SAME path | **NONE — contained in the worker** |

Same script, same code path, same field; the only variable is the patch. Also
verified the benign write-back cycle end-to-end: a sandboxed
`this.getField("out").value = "SANDBOX_OK_42"` round-tripped through the Worker
and updated the live field.

### Integration used for the deploy
- `EvalScript` (formActions.js) now dispatches the script to the Worker via
  `AscPDF.FormScriptBridge.runScriptIsolated` instead of `Function.apply`; the
  old unsafe path is removed from the bundle (verified: 0 `aArgsNamesToDelete`).
- The Worker is spawned from an embedded source **Blob**
  (`formScriptSandboxWorkerBlob.js`) — no separate served file / CSP-file concern.

### Honest scope of THIS deployed build
This is a **security-demonstration** integration: `EvalScript` is fire-and-forget
(results apply asynchronously when the Worker replies). It fully contains the
escape and applies field writes correctly, but behaviors that depend on the
script's effect *synchronously* — per-keystroke validation rejecting input,
Validate blocking a commit, live Format-on-type — are not synchronously correct
in this build. The production-correct version still needs the async call-site
conversion (Update 8): `RunScript`/`DoCalculateFields`/`DoKeystrokeAction`/
`DoValidateAction` made `async` and awaited, so those synchronous-dependent
behaviors are preserved. That conversion is the remaining work; the isolation
mechanism and wiring are now proven in the real editor.

Rollback: the container holds `sdk-all.js.orig` next to the patched file.
