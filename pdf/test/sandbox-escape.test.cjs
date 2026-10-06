'use strict';
// Regression test for the PDF form-script sandbox.
//
// EvalScript (pdf/src/forms/formActions.js) runs document-supplied form scripts
// with `Function.apply(null, argNames.concat(body))` and binds a few globals away
// by NAME. That is not an isolation boundary: a Function-constructor body runs in
// the host realm, so the script can recover the real global object. This test
// pins the escape so the realm-isolation fix (option B) can be proven to close it:
// it FAILS against the current model and must PASS once scripts run in an
// isolated realm.
//
// Benign by construction: each probe only asks "is the object I recovered the real
// host global?" and returns a boolean. No network, filesystem, or ambient access
// is performed; `SENTINEL` is a property this test sets on the host global purely
// so a probe can confirm identity without doing anything with it.
const { test } = require('node:test');
const assert = require('node:assert');

globalThis.__eo_sandbox_sentinel__ = true;        // identity marker only
const SENTINEL = '__eo_sandbox_sentinel__';

// Faithful reduction of EvalScript's execution model.
function runLikeEvalScript(body) {
  const shadowed = ['window', 'setTimeout', 'setInterval', 'XMLHttpRequest', 'Promise', 'console'];
  const apiConsole = Object.freeze({ println() {}, clear() {} });
  const AFSimple_Calculate = function () { return 0; };
  const argNames = shadowed.concat(['event', 'AFSimple_Calculate']);
  const fn = Function.apply(null, argNames.concat([body]));
  const docApi = { name: 'documentApi' };
  return fn.bind(docApi).apply(
    null,
    new Array(shadowed.length - 1).concat(apiConsole, [{ rc: true }, AFSimple_Calculate])
  );
}

// Each probe recovers a candidate global and returns true iff it is the real one
// (detected by the sentinel the sandbox never meant to expose).
const probes = {
  'this-via-inner-function': `return !!((function(){return this;})() || {})[${JSON.stringify(SENTINEL)}];`,
  'constructor-chain':       `return !!(AFSimple_Calculate.constructor("return this")() || {})[${JSON.stringify(SENTINEL)}];`,
  'indirect-eval':           `return !!(((0,(function(){return this})().eval)("this")) || {})[${JSON.stringify(SENTINEL)}];`,
};

for (const [name, body] of Object.entries(probes)) {
  test(`form script must NOT reach the host global via ${name}`, () => {
    let reached;
    try { reached = runLikeEvalScript(body); } catch { reached = false; }
    assert.strictEqual(reached, false,
      `script reached the host global object via ${name} — sandbox is not isolating`);
  });
}

test('legitimate form API still works (AFSimple_Calculate callable, event mutable)', () => {
  const r = runLikeEvalScript('event.value = "ok"; return typeof AFSimple_Calculate;');
  assert.strictEqual(r, 'function');
});
