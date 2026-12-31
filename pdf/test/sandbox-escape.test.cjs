/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Regression test for the PDF form-script escape.
//
// Form scripts used to run on the editor's main thread via Function.apply, with
// a few globals hidden by parameter name. That is no boundary: a script could
// recover the real global object, e.g. with (function(){return this})().
//
// Now a script either
//   - is a plain AF* call sequence, parsed and never evaluated
//     (formScriptAFParser.js), or
//   - runs in a Worker built from the generated worker source
//     (formScriptSandboxWorkerBlob.js).
// This test sends the known escape probes through both routes: the parser must
// reject them, and in the real Worker source they must not reach the host
// global. A Node worker_threads Worker is a separate realm with no handle to
// the main thread's objects, like a browser Worker relative to the editor.
//
// Benign by construction: each probe only checks whether the object it
// recovered carries the host's sentinel property.
const { test } = require('node:test');
const assert = require('node:assert');
const path = require('node:path');
const { Worker } = require('node:worker_threads');
const { parse } = require('../src/forms/sandbox/formScriptAFParser.js');

globalThis.__eo_sandbox_sentinel__ = true;
const SENTINEL = '__eo_sandbox_sentinel__';

const probes = {
	'this-via-inner-function': `(function(){return this;})()`,
	'constructor-chain': `AFSimple_Calculate.constructor("return this")()`,
	'indirect-eval': `(0,(function(){return this})().eval)("this")`,
};

// Loads the generated Worker source the way the browser does, then runs one
// script through its onmessage handler and reports the probe result.
function runInWorker(script) {
	const blobPath = path.resolve(__dirname, '../src/forms/sandbox/formScriptSandboxWorkerBlob.js');
	const workerSrc = `
		const { parentPort, workerData } = require('node:worker_threads');
		globalThis.self = globalThis;
		const replies = [];
		self.postMessage = (m) => replies.push(m);
		require(workerData.blobPath);
		(0, eval)(self.AscPDF.__formSandboxWorkerSource);
		self.onmessage({ data: { id: 1, input: workerData.input } });
		parentPort.postMessage(replies[0]);
	`;
	const input = {
		script,
		event: { name: 'Calculate', value: '', target: { name: 'a' } },
		fields: { a: { value: '1', type: 'text' } },
	};
	return new Promise((resolve, reject) => {
		const w = new Worker(workerSrc, { eval: true, workerData: { blobPath, input } });
		w.once('message', resolve);
		w.once('error', reject);
	});
}

for (const [name, expr] of Object.entries(probes)) {
	const script = `try { var g = ${expr}; event.value = String(!!(g && g[${JSON.stringify(SENTINEL)}])); }` +
		` catch (e) { event.value = "threw:" + e.name; }`;

	test(`${name}: not accepted by the AF parser`, () => {
		assert.strictEqual(parse(script), null);
		assert.strictEqual(parse(expr), null);
	});

	test(`${name}: does not reach the host global from the Worker`, async () => {
		const reply = await runInWorker(script);
		assert.strictEqual(reply.id, 1);
		assert.notStrictEqual(reply.result.event.value, 'true',
			`script reached the host global via ${name}`);
	});
}

test('network capabilities are removed from the Worker realm', async () => {
	const reply = await runInWorker(
		'var g = (function(){return this})(); event.value = [typeof g.fetch, typeof g.XMLHttpRequest, typeof g.importScripts].join(",");');
	assert.strictEqual(reply.result.event.value, 'undefined,undefined,undefined');
});

test('legitimate form API still works in the Worker', async () => {
	const reply = await runInWorker('event.value = typeof AFSimple_Calculate + ":" + this.getField("a").value;');
	assert.strictEqual(reply.result.error, null);
	assert.strictEqual(reply.result.event.value, 'function:1');
});
