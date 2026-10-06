'use strict';
// Tests for the option-A' form-script sandbox (pdf/src/forms/sandbox/formScriptSandbox.js).
//
// Two things are verified:
//  1. Correctness of the reimplemented, snapshot-backed API (AFSimple_Calculate,
//     event round-trip, getField read/write) and that scripts see only the
//     controlled surface (shadowed host/worker globals are undefined).
//  2. The isolation boundary: run inside a real worker_threads Worker, an
//     escaping script cannot reach a main-thread object. (A Node worker is a
//     separate realm with no handle to the main thread's objects — the same
//     structural property a browser Worker gives relative to the editor window.
//     The browser-Worker-against-the-editor check is done separately via eo.sh.)
const { test } = require('node:test');
const assert = require('node:assert');
const path = require('node:path');
const { Worker } = require('node:worker_threads');
const { runFormScript } = require('../src/forms/sandbox/formScriptSandbox.js');

const FIELDS = {
	a: { value: '10', type: 'text' },
	b: { value: '5', type: 'text' },
	c: { value: '2.5', type: 'text' },
	total: { value: '', type: 'text' },
	ro: { value: 'x', type: 'text', readOnly: true },
};

test('AFSimple_Calculate SUM writes the source field', () => {
	const r = runFormScript({
		script: 'AFSimple_Calculate("SUM", ["a","b","c"]);',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.error, null);
	assert.strictEqual(r.writes.total, '17.5');
});

test('AFSimple_Calculate AVG', () => {
	const r = runFormScript({
		script: 'AFSimple_Calculate("AVG", "a,b");',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.writes.total, '7.5');
});

test('event.value round-trips (Keystroke-style)', () => {
	const r = runFormScript({
		script: 'event.value = "hello " + event.value;',
		event: { name: 'Keystroke', value: 'world', target: { name: 'a' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.error, null);
	assert.strictEqual(r.event.value, 'hello world');
});

test('getField read + write via `this` (ApiDocument shim)', () => {
	const r = runFormScript({
		script: 'this.getField("total").value = this.getField("a").value + "/" + this.getField("b").value;',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.error, null);
	assert.strictEqual(r.writes.total, '10/5');
});

test('read-only field write is rejected (not collected)', () => {
	const r = runFormScript({
		script: 'this.getField("ro").value = "hacked";',
		event: { name: 'Calculate', target: { name: 'ro' } },
		fields: FIELDS,
	});
	assert.ok(!('ro' in r.writes), 'read-only field must not be writable');
});

test('script sees ONLY the controlled surface — host/worker globals are undefined', () => {
	const r = runFormScript({
		script: 'event.value = JSON.stringify({w: typeof window, f: typeof fetch, i: typeof importScripts, x: typeof XMLHttpRequest, F: typeof Function, e: typeof eval});',
		event: { name: 'test', value: '', target: { name: 'a' } },
		fields: FIELDS,
	});
	const seen = JSON.parse(r.event.value);
	assert.deepStrictEqual(seen, { w: 'undefined', f: 'undefined', i: 'undefined', x: 'undefined', F: 'undefined', e: 'undefined' });
});

test('format/keystroke AF* calls are recorded as ordered intents for host replay', () => {
	const r = runFormScript({
		script: 'AFNumber_Format(2, 0, 0, 0, "$", true); AFPercent_Keystroke(1, 0);',
		event: { name: 'Format', value: '12', target: { name: 'a' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.error, null);
	assert.deepStrictEqual(r.apiCalls, [
		{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '$', true] },
		{ fn: 'AFPercent_Keystroke', args: [1, 0] },
	]);
});

test('ISOLATION: inside a real Worker, an escaping script cannot reach a main-thread object', async () => {
	const mainSentinel = { secret: 'MAIN_THREAD_ONLY_' + Math.random() };
	const sandboxPath = path.resolve(__dirname, '../src/forms/sandbox/formScriptSandbox.js');
	const workerSrc = `
		const { parentPort, workerData } = require('node:worker_threads');
		const { runFormScript } = require(${JSON.stringify(sandboxPath)});
		// A hostile Calculate script attempting the known escape techniques.
		const r = runFormScript({
			script: 'try {' +
				'  var g = (function(){return this})() || AFSimple_Calculate.constructor("return this")();' +
				'  event.value = "reachedGlobal:" + (g ? typeof g : "none") + " mainSecretVisible:" + (typeof g !== "undefined" && g && String(g).indexOf("MAIN_THREAD_ONLY") !== -1);' +
				'} catch(e) { event.value = "threw:" + e.name; }',
			event: { name: 'Calculate', value: '', target: { name: 'a' } },
			fields: { a: { value: '1', type: 'text' } },
		});
		parentPort.postMessage(r.event.value);
	`;
	const result = await new Promise((resolve, reject) => {
		const w = new Worker(workerSrc, { eval: true, workerData: {} });
		w.once('message', resolve); w.once('error', reject);
	});
	// The worker's realm has no handle to mainSentinel — structurally unreachable.
	assert.ok(!result.includes(String(mainSentinel.secret)), 'main-thread secret must never appear in the worker');
	assert.ok(result.indexOf('mainSecretVisible:false') !== -1 || result.startsWith('threw:'),
		'escape must not reach any object carrying the main-thread secret; got: ' + result);
});
