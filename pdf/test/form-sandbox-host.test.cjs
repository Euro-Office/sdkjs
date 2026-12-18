/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Tests for the host runner (pdf/src/forms/sandbox/formScriptHost.js): snapshot
// building, validation of untrusted Worker replies, and the per-call Worker
// lifecycle, exercised against a mock Worker that runs the real sandbox core.
const { test } = require('node:test');
const assert = require('node:assert');
const { buildSnapshot, planFromResult, FormScriptRunner } = require('../src/forms/sandbox/formScriptHost.js');
const { runFormScript } = require('../src/forms/sandbox/formScriptSandbox.js');

// Behaves like a real Worker: async postMessage -> onmessage.
function makeMockWorker(log) {
	const w = {
		onmessage: null, onerror: null, terminated: false,
		postMessage(msg) {
			const result = runFormScript(msg.input);
			setTimeout(() => { if (!w.terminated && w.onmessage) w.onmessage({ data: { id: msg.id, result } }); }, 0);
		},
		terminate() { w.terminated = true; },
	};
	if (log) log.push(w);
	return w;
}

test('buildSnapshot dedupes by fullName', () => {
	const snap = buildSnapshot([
		{ fullName: 'a', value: '1', type: 'text' },
		{ fullName: 'b', value: 'x', type: 'text' },
		{ fullName: 'a', value: 'DUP', type: 'text' },
		{ fullName: null, value: 'skip' },
	]);
	// The snapshot map has a null prototype (so a "__proto__" field is a plain key).
	assert.deepStrictEqual(snap, Object.assign(Object.create(null), {
		a: { value: '1', type: 'text' },
		b: { value: 'x', type: 'text' },
	}));
});

test('buildSnapshot keeps a field literally named __proto__', () => {
	const snap = buildSnapshot([
		{ fullName: '__proto__', value: 'secret', type: 'text' },
		{ fullName: 'a', value: '1', type: 'text' },
	]);
	// Stored as an ordinary key, not folded into the map's prototype.
	assert.ok(Object.prototype.hasOwnProperty.call(snap, '__proto__'));
	assert.deepStrictEqual(snap['__proto__'], { value: 'secret', type: 'text' });
	assert.strictEqual(Object.getPrototypeOf(snap), null);
});

test('planFromResult accepts the numeric event.rc idiom (0/1)', () => {
	const reject = planFromResult({ event: { rc: 0 } }, {});
	assert.strictEqual(reject.event.rc, false);
	const accept = planFromResult({ event: { rc: 1 } }, {});
	assert.strictEqual(accept.event.rc, true);
	// a non-boolean, non-number rc is still dropped
	const bogus = planFromResult({ event: { rc: 'yes' } }, {});
	assert.ok(!('rc' in bogus.event));
});

test('planFromResult keeps what a legitimate script can produce', () => {
	const plan = planFromResult({
		event: { rc: false, value: 'v', change: 'c' },
		writes: { total: 17.5 },
		apiCalls: [{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '$', true] }],
		error: null,
	}, { total: { value: '' } });
	assert.deepStrictEqual(plan, {
		writes: [{ name: 'total', value: '17.5' }],
		event: { rc: false, value: 'v', change: 'c' },
		replays: [{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '$', true] }],
		skipped: [],
		error: null,
	});
});

test('planFromResult drops what a forged reply adds', () => {
	const plan = planFromResult({
		event: { rc: 'yes', value: { toString() { return 'x'; } }, change: 1 },
		writes: { known: 'ok', unknown: 'x', obj: { a: 1 }, __proto__: 'p' },
		apiCalls: [
			{ fn: 'constructor', args: [] },
			{ fn: 'toString', args: [] },
			{ fn: 'AFSimple_Calculate', args: ['SUM', ['a']] },
			{ fn: 'AFRange_Validate', args: [{ evil: true }] },
			{ fn: 'AFRange_Validate', args: [true, 0, true, [['nested']]] },
			{ fn: 'AFRange_Validate', args: [true, 0, true, 100] },
		],
	}, { known: { value: '' }, obj: { value: '' } });
	assert.deepStrictEqual(plan.writes, [{ name: 'known', value: 'ok' }]);
	assert.deepStrictEqual(plan.event, {});
	assert.deepStrictEqual(plan.replays, [{ fn: 'AFRange_Validate', args: [true, 0, true, 100] }]);
});

test('planFromResult only replays AF calls whose arguments match the signature', () => {
	const plan = planFromResult({
		apiCalls: [
			// strings that reach the validate/format alerts as markup
			{ fn: 'AFRange_Validate', args: [true, '<img src=x onerror=alert(1)>', false, 0] },
			{ fn: 'AFSpecial_KeystrokeEx', args: ['<b>x</b>'] },
			{ fn: 'AFDate_FormatEx', args: ['" onmouseover="x'] },
			{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '<svg>', true] },
			{ fn: 'AFRange_Validate', args: [true, 0, true, 100, 'extra'] },
			// decimal places the number format would repeat a billion times
			{ fn: 'AFNumber_Format', args: [1e9, 0, 0, 0, '', true] },
			// valid
			{ fn: 'AFRange_Validate', args: [true, '10', false, null] },
			{ fn: 'AFSpecial_KeystrokeEx', args: ['999-99-9999'] },
		],
	}, {});
	assert.deepStrictEqual(plan.replays, [
		{ fn: 'AFRange_Validate', args: [true, '10', false, null] },
		{ fn: 'AFSpecial_KeystrokeEx', args: ['999-99-9999'] },
	]);
	assert.deepStrictEqual(plan.skipped, ['AFRange_Validate', 'AFSpecial_KeystrokeEx', 'AFDate_FormatEx',
		'AFNumber_Format', 'AFRange_Validate', 'AFNumber_Format']);
});

test('planFromResult caps event.value, event.change and the error', () => {
	const big = 'x'.repeat(65537);
	const plan = planFromResult({
		event: { value: big, change: big },
		error: { kind: 'script', message: big },
	}, {});
	assert.deepStrictEqual(plan.event, {});
	assert.strictEqual(plan.error.kind, 'script');
	assert.strictEqual(plan.error.message.length, 1024);

	const ok = planFromResult({ event: { value: 'x'.repeat(65536), change: 'c' } }, {});
	assert.strictEqual(ok.event.value.length, 65536);
	assert.strictEqual(ok.event.change, 'c');
});

test('planFromResult tolerates garbage', () => {
	for (const garbage of [undefined, null, 42, 'x', { writes: 'x', apiCalls: 'y', event: 5 }]) {
		const plan = planFromResult(garbage, {});
		assert.deepStrictEqual(plan.writes, []);
		assert.deepStrictEqual(plan.replays, []);
	}
});

test('async round-trip: calculate script yields a write plan', async () => {
	const runner = new FormScriptRunner({ createWorker: () => makeMockWorker() });
	const fields = buildSnapshot([
		{ fullName: 'a', value: '10', type: 'text' },
		{ fullName: 'b', value: '5', type: 'text' },
		{ fullName: 'total', value: '', type: 'text' },
	]);
	const plan = await runner.evaluate(fields, 'AFSimple_Calculate("SUM", ["a","b"]);',
		{ name: 'Calculate', target: { name: 'total' } });
	assert.strictEqual(plan.error, null);
	assert.deepStrictEqual(plan.writes, [{ name: 'total', value: '15' }]);
});

test('async round-trip: format script yields a replay plan (no write)', async () => {
	const runner = new FormScriptRunner({ createWorker: () => makeMockWorker() });
	const fields = buildSnapshot([{ fullName: 'a', value: '12', type: 'text' }]);
	const plan = await runner.evaluate(fields, 'if (true) AFNumber_Format(2, 0, 0, 0, "$", true);',
		{ name: 'Format', value: '12', target: { name: 'a' } });
	assert.strictEqual(plan.error, null);
	assert.strictEqual(plan.writes.length, 0);
	assert.deepStrictEqual(plan.replays, [{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '$', true] }]);
});

test('every call gets its own Worker, terminated after the reply', async () => {
	const workers = [];
	const runner = new FormScriptRunner({ createWorker: () => makeMockWorker(workers) });
	await runner.evaluate({}, 'event.value = 1;', { name: 'x' });
	await runner.evaluate({}, 'event.value = 2;', { name: 'x' });
	assert.strictEqual(workers.length, 2);
	assert.ok(workers.every((w) => w.terminated));
});

test('timeout fails closed and only terminates its own Worker', async () => {
	const dead = { onmessage: null, onerror: null, terminated: false, postMessage() {}, terminate() { dead.terminated = true; } };
	const workers = [];
	let n = 0;
	const runner = new FormScriptRunner({
		createWorker: () => (n++ === 0 ? dead : makeMockWorker(workers)),
		timeoutMs: 50,
	});
	const stuck = runner.evaluate({}, 'while (true) {}', { name: 'x' });
	const healthy = runner.evaluate({}, 'event.value = "ok";', { name: 'x' });
	assert.deepStrictEqual((await healthy).event, { rc: true, value: 'ok' });
	await assert.rejects(stuck, /form-sandbox timeout/);
	assert.ok(dead.terminated);
	assert.strictEqual(workers.length, 1);
});

test('a Worker error rejects the call and terminates the Worker', async () => {
	const w = {
		onmessage: null, onerror: null, terminated: false,
		postMessage() { setTimeout(() => w.onerror({ message: 'boom' }), 0); },
		terminate() { w.terminated = true; },
	};
	const runner = new FormScriptRunner({ createWorker: () => w });
	await assert.rejects(runner.evaluate({}, '', { name: 'x' }), /worker error: boom/);
	assert.ok(w.terminated);
});

test('a reply with the wrong id is ignored', async () => {
	const w = {
		onmessage: null, onerror: null,
		postMessage(msg) {
			setTimeout(() => {
				w.onmessage({ data: { id: msg.id + 1, result: { writes: { a: 'forged' } } } });
				w.onmessage({ data: { id: msg.id, result: { writes: { a: 'real' } } } });
			}, 0);
		},
		terminate() {},
	};
	const runner = new FormScriptRunner({ createWorker: () => w });
	const plan = await runner.evaluate({ a: { value: '' } }, '', { name: 'x' });
	assert.deepStrictEqual(plan.writes, [{ name: 'a', value: 'real' }]);
});
