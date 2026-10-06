'use strict';
// Tests for the host runner (pdf/src/forms/sandbox/formScriptHost.js):
// pure snapshot/plan building and the async Worker orchestration, exercised
// against a mock Worker that runs the real sandbox core.
const { test } = require('node:test');
const assert = require('node:assert');
const { buildSnapshot, planFromResult, FormScriptRunner } = require('../src/forms/sandbox/formScriptHost.js');
const { runFormScript } = require('../src/forms/sandbox/formScriptSandbox.js');

// A mock Worker that behaves like a real one: async postMessage -> onmessage,
// running the actual sandbox core in-process.
function makeMockWorker() {
	const w = {
		onmessage: null, onerror: null,
		postMessage(msg) {
			const result = runFormScript(msg.input);
			setTimeout(() => { if (w.onmessage) w.onmessage({ data: { id: msg.id, result } }); }, 0);
		},
		terminate() {},
	};
	return w;
}

test('buildSnapshot dedupes by fullName and keeps type/readOnly', () => {
	const snap = buildSnapshot([
		{ fullName: 'a', value: '1', type: 'text', readOnly: false },
		{ fullName: 'b', value: 'x', type: 'text', readOnly: true },
		{ fullName: 'a', value: 'DUP', type: 'text' }, // duplicate name ignored
		{ fullName: null, value: 'skip' },
	]);
	assert.deepStrictEqual(snap, {
		a: { value: '1', type: 'text', readOnly: false },
		b: { value: 'x', type: 'text', readOnly: true },
	});
});

test('planFromResult turns writes + apiCalls into an ordered plan', () => {
	const plan = planFromResult({
		event: { value: 'v' },
		writes: { total: '17.5' },
		apiCalls: [{ fn: 'AFNumber_Format', args: [2, 0] }],
		error: null,
	});
	assert.deepStrictEqual(plan.writes, [{ name: 'total', value: '17.5' }]);
	assert.deepStrictEqual(plan.replays, [{ fn: 'AFNumber_Format', args: [2, 0] }]);
	assert.deepStrictEqual(plan.event, { value: 'v' });
});

test('async round-trip: calculate script yields a write plan', async () => {
	const runner = new FormScriptRunner({ createWorker: makeMockWorker });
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
	const runner = new FormScriptRunner({ createWorker: makeMockWorker });
	const fields = buildSnapshot([{ fullName: 'a', value: '12', type: 'text' }]);
	const plan = await runner.evaluate(fields, 'AFNumber_Format(2, 0, 0, 0, "$", true);',
		{ name: 'Format', value: '12', target: { name: 'a' } });
	assert.strictEqual(plan.error, null);
	assert.strictEqual(plan.writes.length, 0);
	assert.deepStrictEqual(plan.replays, [{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '$', true] }]);
});

test('timeout fails closed (no fallback to unsafe eval)', async () => {
	// A worker that never replies.
	const deadWorker = { onmessage: null, onerror: null, postMessage() {}, terminate() {} };
	const runner = new FormScriptRunner({ createWorker: () => deadWorker, timeoutMs: 50 });
	await assert.rejects(
		runner.evaluate({}, 'event.value = 1;', { name: 'x' }),
		/form-sandbox timeout/
	);
});
