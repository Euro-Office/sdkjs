/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Tests for the editor glue (pdf/src/forms/sandbox/formScriptBridge.js) against
// a mock document. The Worker is replaced by the real sandbox core run
// in-process, so everything from snapshot to apply is exercised.
const { test, beforeEach } = require('node:test');
const assert = require('node:assert');
const { runFormScript } = require('../src/forms/sandbox/formScriptSandbox.js');
const Host = require('../src/forms/sandbox/formScriptHost.js');

globalThis.window = globalThis;
globalThis.AscPDF = { FormScriptHost: Host };
require('../src/forms/sandbox/formScriptBridge.js');
const Bridge = globalThis.AscPDF.FormScriptBridge;

let doc;
let sent;
let replayed;

function makeDoc(values) {
	// Null-prototype maps so a field literally named "__proto__" is an ordinary
	// key in the harness too, not a write to the map's prototype.
	values = Object.assign(Object.create(null), values);
	const d = {
		event: 'previous-event',
		isOnValidate: false,
		calcInProgress: false,
		calcSource: null,
		calcCurrent: null,
		warning: null,
		sets: [],
		redrawn: [],
		onSet: null,
	};
	const widgets = Object.create(null);
	function api(name) {
		return {
			field: widgets[name],
			get value() { return values[name]; },
			set value(v) {
				if (d.isOnValidate) throw new Error('InvalidSetError');
				v = String(v);
				if (values[name] === v) return;
				values[name] = v;
				d.sets.push([name, v]);
				if (d.onSet) d.onSet(name, v);
			},
		};
	}
	for (const name of Object.keys(values)) {
		widgets[name] = {
			GetFullName: () => name,
			GetType: () => 'text',
			GetFormApi: () => api(name),
			SetNeedRecalc: () => d.redrawn.push(name),
		};
	}
	d.values = values;
	d.api = api;
	d.GetAllWidgets = (n) => Object.values(widgets).filter((w) => !n || w.GetFullName() === n);
	d.GetDocumentApi = () => ({ getField: (n) => (widgets[n] ? api(n) : null) });
	d.GetCalculateInfo = () => ({
		IsInProgress: () => !!d.calcInProgress,
		GetSourceField: () => d.calcSource,
		SetIsInProgress: (b) => { d.calcInProgress = b; },
		SetSourceField: (f) => { d.calcSource = f; },
		GetCurrentField: () => d.calcCurrent,
		SetCurrentField: (f) => { d.calcCurrent = f; },
	});
	d.GetWarningInfo = () => d.warning;
	d.SetWarningInfo = (info) => { d.warning = info; };
	return d;
}

function event(props) {
	return Object.assign({ rc: true }, props);
}

beforeEach(() => {
	sent = [];
	replayed = [];
	globalThis.Asc = { editor: { sendEvent: (name, info) => sent.push([name, info]) } };
	globalThis.AscPDF.Api = {
		Types: { color: { red: ['RGB', 1, 0, 0], convert() {} } },
		Functions: {
			AFNumber_Format(...args) { replayed.push({ args, event: doc.event }); },
			AFRange_Validate(bG, nG, bL, nL) {
				replayed.push({ args: [bG, nG, bL, nL], event: doc.event });
				doc.event.rc = Number(doc.event.value) <= nL;
			},
		},
	};
	Bridge._setRunner({
		evaluate: async (fields, script, evt, color) =>
			Host.planFromResult(runFormScript({ script, event: evt, fields, color }), fields),
	});
});

test('custom Calculate: writes are applied through the field API', async () => {
	doc = makeDoc({ a: '2', b: '3', total: '' });
	await Bridge.runScriptIsolated(doc,
		'this.getField("total").value = Number(this.getField("a").value) + Number(this.getField("b").value);',
		event({ name: 'Calculate', target: doc.api('total') }));
	assert.deepStrictEqual(doc.sets, [['total', '5']]);
});

test('custom Calculate: the field that triggered the calculation is not written', async () => {
	doc = makeDoc({ a: '2', total: '' });
	doc.calcInProgress = true;
	doc.calcSource = doc.GetAllWidgets('a')[0];
	await Bridge.runScriptIsolated(doc,
		'this.getField("a").value = "x"; this.getField("total").value = "y";',
		event({ name: 'Calculate', target: doc.api('total') }));
	assert.deepStrictEqual(doc.sets, [['total', 'y']]);
});

test('event.value is written back only when the script changed it', async () => {
	doc = makeDoc({ a: '1' });
	let nSets = 0;
	const ev = event({ name: 'Format', target: doc.api('a') });
	let value = '1';
	Object.defineProperty(ev, 'value', { get: () => value, set: (v) => { nSets++; value = v; } });

	await Bridge.runScriptIsolated(doc, 'var unused = event.value;', ev);
	assert.strictEqual(nSets, 0);

	await Bridge.runScriptIsolated(doc, 'event.value = "#" + event.value;', ev);
	assert.strictEqual(nSets, 1);
	assert.strictEqual(value, '#1');
	assert.ok(doc.redrawn.includes('a'));
});

test('replayed AF* calls see the script event as doc.event, which is restored afterwards', async () => {
	doc = makeDoc({ a: '12' });
	const ev = event({ name: 'Format', value: '12', target: doc.api('a') });
	await Bridge.runScriptIsolated(doc, 'if (event.value) AFNumber_Format(2, 0, 0, 0, "$", true);', ev);
	assert.strictEqual(replayed.length, 1);
	assert.strictEqual(replayed[0].event, ev);
	assert.deepStrictEqual(replayed[0].args, [2, 0, 0, 0, '$', true]);
	assert.strictEqual(doc.event, 'previous-event');
});

test('custom Validate rejecting the value restores the previous one and reports it', async () => {
	doc = makeDoc({ a: '7' });
	const ev = event({ name: 'Validate', value: '500', target: doc.api('a') });
	const job = Bridge.runScriptIsolated(doc, 'if (Number(event.value) > 100) event.rc = false;', ev);
	doc.values.a = '500'; // the caller commits optimistically
	await job;
	assert.strictEqual(doc.values.a, '7');
	assert.strictEqual(sent.length, 1);
	assert.strictEqual(sent[0][0], 'asc_onValidateErrorPdfForm');
});

test('stale warning info from an earlier validation is not reported', async () => {
	doc = makeDoc({ a: '7' });
	doc.warning = { greater: 0, less: 100, target: 'other-field' };
	const job = Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Validate', value: '500', target: doc.api('a') }));
	doc.values.a = '500';
	await job;
	assert.strictEqual(sent.length, 1);
	assert.deepStrictEqual(Object.keys(sent[0][1]), ['target']);
});

test('custom Validate accepting the value changes nothing', async () => {
	doc = makeDoc({ a: '7' });
	const job = Bridge.runScriptIsolated(doc, 'event.rc = Number(event.value) <= 100;',
		event({ name: 'Validate', value: '50', target: doc.api('a') }));
	doc.values.a = '50';
	await job;
	assert.strictEqual(doc.values.a, '50');
	assert.strictEqual(sent.length, 0);
});

test('a rejection by a replayed AFRange_Validate also restores the value', async () => {
	doc = makeDoc({ a: '7' });
	const job = Bridge.runScriptIsolated(doc, 'if (true) AFRange_Validate(false, 0, true, 100);',
		event({ name: 'Validate', value: '500', target: doc.api('a') }));
	doc.values.a = '500';
	await job;
	assert.strictEqual(doc.values.a, '7');
	assert.strictEqual(sent.length, 1);
});

test('a Validate script cannot write fields', async () => {
	doc = makeDoc({ a: '7', other: '' });
	await Bridge.runScriptIsolated(doc, 'this.getField("other").value = "x";',
		event({ name: 'Validate', value: '7', target: doc.api('a') }));
	assert.deepStrictEqual(doc.sets, []);
});

test('Keystroke rc=false only restores on commit', async () => {
	doc = makeDoc({ a: '7' });
	await Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Keystroke', value: '7', change: 'x', willCommit: false, target: doc.api('a') }));
	assert.strictEqual(sent.length, 0);

	const job = Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Keystroke', value: '9', willCommit: true, target: doc.api('a') }));
	doc.values.a = '9';
	await job;
	assert.strictEqual(doc.values.a, '7');
	assert.strictEqual(sent.length, 1);
});

test('restoring a value does not start a second restore', async () => {
	doc = makeDoc({ a: '7' });
	const script = 'event.rc = false;';
	const jobs = [];
	// like the editor: setting the value re-runs the field's Validate script
	doc.onSet = (name, v) => {
		jobs.push(Bridge.runScriptIsolated(doc, script, event({ name: 'Validate', value: v, target: doc.api(name) })));
	};
	const first = Bridge.runScriptIsolated(doc, script, event({ name: 'Validate', value: '500', target: doc.api('a') }));
	doc.values.a = '500';
	await first;
	await Promise.all(jobs);
	assert.strictEqual(doc.values.a, '7');
	assert.strictEqual(jobs.length, 1);
	assert.strictEqual(sent.length, 1);
});

test('queued runs snapshot when they start, so chained calculations see earlier results', async () => {
	doc = makeDoc({ a: '2', sub: '', total: '' });
	const p1 = Bridge.runScriptIsolated(doc, 'this.getField("sub").value = Number(this.getField("a").value) * 10;',
		event({ name: 'Calculate', target: doc.api('sub') }));
	const p2 = Bridge.runScriptIsolated(doc, 'this.getField("total").value = Number(this.getField("sub").value) + 1;',
		event({ name: 'Calculate', target: doc.api('total') }));
	await Promise.all([p1, p2]);
	assert.strictEqual(doc.values.total, '21');
});

test('a failing run rejects but does not block the queue', async () => {
	doc = makeDoc({ a: '1' });
	Bridge._setRunner({ evaluate: async () => { throw new Error('form-sandbox timeout'); } });
	await assert.rejects(Bridge.runScriptIsolated(doc, 'x', event({ name: 'Format', target: doc.api('a') })), /timeout/);
	Bridge._setRunner({
		evaluate: async (fields, script, evt) => Host.planFromResult(runFormScript({ script, event: evt, fields }), fields),
	});
	await Bridge.runScriptIsolated(doc, 'this.getField("a").value = "2";', event({ name: 'Mouse Up', target: doc.api('a') }));
	assert.strictEqual(doc.values.a, '2');
});

test('color constants are passed to the script', async () => {
	doc = makeDoc({ a: '' });
	await Bridge.runScriptIsolated(doc, 'this.getField("a").value = color.red.join(",");',
		event({ name: 'Mouse Up', target: doc.api('a') }));
	assert.strictEqual(doc.values.a, 'RGB,1,0,0');
});

test('the snapshot names field types, so buttons are skipped end to end', async () => {
	globalThis.AscPDF.FIELD_TYPES = { button: 27, text: 30 };
	try {
		doc = makeDoc({ 'row.0': '3', 'row.1': '4', 'row.btn': '', total: '' });
		for (const w of doc.GetAllWidgets())
			w.GetType = () => (w.GetFullName() === 'row.btn' ? 27 : 30);
		await Bridge.runScriptIsolated(doc, 'AFSimple_Calculate("PRD", ["row"]);',
			event({ name: 'Calculate', target: doc.api('total') }));
		assert.deepStrictEqual(doc.sets, [['total', '12']]);
	}
	finally {
		delete globalThis.AscPDF.FIELD_TYPES;
	}
});

// Holds every run until release(), so a second commit can be made while the
// first one's check is still pending.
function gatedRunner() {
	let release;
	const gate = new Promise((r) => { release = r; });
	Bridge._setRunner({
		evaluate: async (fields, script, evt, color) => {
			await gate;
			return Host.planFromResult(runFormScript({ script, event: evt, fields, color }), fields);
		},
	});
	return () => release();
}

const nextTask = () => new Promise((r) => setImmediate(r));

test('a late rejection does not overwrite a newer commit; the newer one restores the last good value', async () => {
	doc = makeDoc({ a: 'P' });
	const release = gatedRunner();
	const job1 = Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Validate', value: 'A', target: doc.api('a') }));
	doc.values.a = 'A'; // committed optimistically
	await nextTask();   // the user commits again later
	const job2 = Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Validate', value: 'B', target: doc.api('a') }));
	doc.values.a = 'B';
	release();
	await job1;
	await job2;
	// "A" was rejected too, so "P" is the last value that was not
	assert.strictEqual(doc.values.a, 'P');
	assert.strictEqual(sent.length, 1);
});

test('a late rejection keeps a newer commit that passes', async () => {
	doc = makeDoc({ a: 'P' });
	const release = gatedRunner();
	const script = 'event.rc = event.value !== "A";';
	const job1 = Bridge.runScriptIsolated(doc, script, event({ name: 'Validate', value: 'A', target: doc.api('a') }));
	doc.values.a = 'A';
	await nextTask();
	const job2 = Bridge.runScriptIsolated(doc, script, event({ name: 'Validate', value: 'B', target: doc.api('a') }));
	doc.values.a = 'B';
	release();
	await job1;
	await job2;
	assert.strictEqual(doc.values.a, 'B');
	assert.strictEqual(sent.length, 0);
});

test('Keystroke and Validate rejecting the same commit restore and report once', async () => {
	doc = makeDoc({ a: '7' });
	const job1 = Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Keystroke', willCommit: true, value: '500', change: '', target: doc.api('a') }));
	const job2 = Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Validate', value: '500', target: doc.api('a') }));
	doc.values.a = '500';
	await job1;
	await job2;
	assert.strictEqual(doc.values.a, '7');
	assert.deepStrictEqual(doc.sets, [['a', '7']]);
	assert.strictEqual(sent.length, 1);
});

test('a field named __proto__ does not pollute Object.prototype', async () => {
	const before = Object.getOwnPropertyNames(Object.prototype).slice().sort();
	doc = makeDoc({ __proto__: 'P' });
	// Two commit checks on the same field exercise the per-field group chaining
	// in joinCommitGroup (oLast.next = oGroup) that used to write onto the
	// _commitGroups prototype when the key was "__proto__".
	await Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Validate', value: 'x', target: doc.api('__proto__') }));
	await Bridge.runScriptIsolated(doc, 'event.rc = false;',
		event({ name: 'Validate', value: 'y', target: doc.api('__proto__') }));
	assert.deepStrictEqual(Object.getOwnPropertyNames(Object.prototype).slice().sort(), before);
	assert.ok(!('next' in {}));
	assert.ok(!('open' in {}));
	assert.ok(!('revertTo' in {}));
});

test('a script error is logged, and what the script did before it is still applied', async () => {
	doc = makeDoc({ a: '1', total: '' });
	const logged = [];
	const origLog = console.log;
	console.log = (...args) => logged.push(args.join(' '));
	try {
		await Bridge.runScriptIsolated(doc, 'this.getField("total").value = "2"; null.boom;',
			event({ name: 'Calculate', target: doc.api('total') }));
	}
	finally {
		console.log = origLog;
	}
	assert.deepStrictEqual(doc.sets, [['total', '2']]);
	assert.strictEqual(logged.length, 1);
	assert.match(logged[0], /^form script error \(Calculate, total\): /);
});

test('a sandboxed AFRange_Validate with markup bounds is not replayed', async () => {
	doc = makeDoc({ a: '9' });
	await Bridge.runScriptIsolated(doc,
		'var z = 1; AFRange_Validate(true, "<img src=x onerror=alert(1)>", false, 0);',
		event({ name: 'Validate', value: '9', target: doc.api('a') }));
	assert.deepStrictEqual(replayed, []);
	assert.deepStrictEqual(sent, []);
});
