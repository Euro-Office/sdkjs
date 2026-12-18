/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Tests for the form-script sandbox core (pdf/src/forms/sandbox/formScriptSandbox.js):
// the snapshot-backed API (AFSimple_Calculate, event round-trip, getField read/
// write) and that scripts see only the controlled surface. Isolation of the
// real Worker source is covered by sandbox-escape.test.cjs.
const { test } = require('node:test');
const assert = require('node:assert');
const { runFormScript } = require('../src/forms/sandbox/formScriptSandbox.js');

const FIELDS = {
	a: { value: '10', type: 'text' },
	b: { value: '5', type: 'text' },
	c: { value: '2.5', type: 'text' },
	total: { value: '', type: 'text' },
};

test('AFSimple_Calculate SUM writes the target field', () => {
	const r = runFormScript({
		script: 'AFSimple_Calculate("SUM", ["a","b","c"]);',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.error, null);
	assert.strictEqual(r.writes.total, '17.5');
});

test('AFSimple_Calculate MIN/MAX keep the raw field value, like the editor', () => {
	const fields = {
		a: { value: '5', type: 'text' },
		b: { value: '2.0', type: 'text' },
		total: { value: '', type: 'text' },
	};
	const min = runFormScript({
		script: 'AFSimple_Calculate("MIN", ["a","b"]);',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields,
	});
	// "2.0" is the smaller value and is written back unchanged (not "2").
	assert.strictEqual(min.writes.total, '2.0');
	const max = runFormScript({
		script: 'AFSimple_Calculate("MAX", ["a","b"]);',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields,
	});
	assert.strictEqual(max.writes.total, '5');
});

test('AFSimple_Calculate AVG', () => {
	const r = runFormScript({
		script: 'AFSimple_Calculate("AVG", "a,b");',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.writes.total, '7.5');
});

test('AFSimple_Calculate expands a parent name to its kid widgets', () => {
	const r = runFormScript({
		script: 'AFSimple_Calculate("SUM", ["amount"]);',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: {
			'amount.0': { value: '10', type: 'text' },
			'amount.1': { value: '5', type: 'text' },
			total: { value: '', type: 'text' },
		},
	});
	assert.strictEqual(r.error, null);
	assert.strictEqual(r.writes.total, '15');
});

test('AFSimple_Calculate skips button fields, like the editor', () => {
	const r = runFormScript({
		script: 'AFSimple_Calculate("PRD", ["row"]);',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: {
			'row.0': { value: '3', type: 'text' },
			'row.1': { value: '4', type: 'text' },
			'row.btn': { value: '', type: 'button' },
			total: { value: '', type: 'text' },
		},
	});
	assert.strictEqual(r.writes.total, '12');
});

test('custom calculate reads other fields and sets event.value', () => {
	const r = runFormScript({
		script: 'event.value = Number(this.getField("a").value) * Number(this.getField("b").value);',
		event: { name: 'Calculate', value: '', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.error, null);
	assert.strictEqual(r.event.value, 50);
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

test('event.rc = false is returned', () => {
	const r = runFormScript({
		script: 'if (Number(event.value) > 100) event.rc = false;',
		event: { name: 'Validate', value: '500', target: { name: 'a' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.event.rc, false);
});

test('event.target is the source field API', () => {
	const r = runFormScript({
		script: 'event.value = event.target.name + "=" + event.target.value;',
		event: { name: 'Format', value: '', target: { name: 'a' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.event.value, 'a=10');
});

test('getField read + write via `this`', () => {
	const r = runFormScript({
		script: 'this.getField("total").value = this.getField("a").value + "/" + this.getField("b").value;',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.error, null);
	assert.strictEqual(r.writes.total, '10/5');
});

test('read-only fields can be set by scripts, as in the editor', () => {
	const r = runFormScript({
		script: 'this.getField("ro").value = "calc";',
		event: { name: 'Calculate', target: { name: 'ro' } },
		fields: { ro: { value: 'x', type: 'text' } },
	});
	assert.strictEqual(r.writes.ro, 'calc');
});

test('getField on an unknown name returns null and records nothing', () => {
	const r = runFormScript({
		script: 'event.value = String(this.getField("nope"));',
		event: { name: 'Calculate', target: { name: 'a' } },
		fields: FIELDS,
	});
	assert.strictEqual(r.event.value, 'null');
	assert.deepStrictEqual(r.writes, {});
});

test('color constants passed by the host are visible', () => {
	const r = runFormScript({
		script: 'event.value = color.red.join(",");',
		event: { name: 'Format', target: { name: 'a' } },
		fields: FIELDS,
		color: { red: ['RGB', 1, 0, 0] },
	});
	assert.strictEqual(r.event.value, 'RGB,1,0,0');
});

test('script sees ONLY the controlled surface: host/worker globals are undefined', () => {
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

test('a throwing script still returns its partial writes and the error', () => {
	const r = runFormScript({
		script: 'this.getField("total").value = "1"; throw new Error("boom");',
		event: { name: 'Calculate', target: { name: 'total' } },
		fields: FIELDS,
	});
	assert.deepStrictEqual(r.error, { kind: 'script', message: 'boom' });
	assert.strictEqual(r.writes.total, '1');
});

test('the result is structured-cloneable (no accessors or functions)', () => {
	const r = runFormScript({
		script: 'event.value = "x";',
		event: { name: 'Format', target: { name: 'a' } },
		fields: FIELDS,
	});
	assert.deepStrictEqual(structuredClone(r), r);
});
