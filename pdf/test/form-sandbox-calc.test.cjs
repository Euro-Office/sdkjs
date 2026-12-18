/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Integration test for recalculation driven by applying sandboxed results
// (formScriptBridge.js) through field setters that recalculate dependents, the
// way the editor does.
//
// DoCalculateFields is not mirrored here: the test loads the real
// CPDFDoc.prototype.DoCalculateFields out of pdf/src/document.js and runs it
// against a mock document. The field setters and RunScript follow
// ApiTextField / ApiCheckBoxField "value" (apiPDF.js), CTextField.Commit
// (text.js), CPDFDoc.private_CommitField / CreateEvent (document.js) and
// CActionRunScript.RunScript (formActions.js): a setter commits the field,
// which runs its Format script, and outside a calculation it calls
// DoCalculateFields and CommitFields, which commits (and formats) again.
const { test, beforeEach } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const { runFormScript } = require('../src/forms/sandbox/formScriptSandbox.js');
const Host = require('../src/forms/sandbox/formScriptHost.js');

globalThis.window = globalThis;
globalThis.AscPDF = {
	FormScriptHost: Host,
	Api: { Types: {}, Functions: {} },
	PDF_TRIGGERS_TYPES: { Calculate: 'Calculate', Format: 'Format' },
};
require('../src/forms/sandbox/formScriptBridge.js');
const Bridge = globalThis.AscPDF.FormScriptBridge;

// The real DoCalculateFields, evaluated with this file's AscPDF.
function loadDoCalculateFields() {
	const src = fs.readFileSync(path.resolve(__dirname, '../src/document.js'), 'utf8');
	const start = src.indexOf('CPDFDoc.prototype.DoCalculateFields = function');
	const end = src.indexOf('CPDFDoc.prototype.IsCalcFieldsLocked', start);
	assert.ok(start !== -1 && end !== -1, 'DoCalculateFields not found in document.js');
	const body = src.slice(start, end).replace('CPDFDoc.prototype.DoCalculateFields = ', '').trim().replace(/;$/, '');
	return new Function('AscPDF', 'return (' + body + ');')(globalThis.AscPDF);
}
const DoCalculateFields = loadDoCalculateFields();

// fields: { name: { value, type?, calc?, format? } } in calculation order;
// calc / format are custom scripts (run in the sandbox).
function makeCalcDoc(fields) {
	const names = Object.keys(fields);
	const values = Object.create(null);
	const widgets = Object.create(null);
	const doc = {
		event: 'previous-event',
		eventsStack: [],
		isOnValidate: false,
		fieldsToCommit: [],
		values,
		calcRuns: 0,
		formatRuns: 0,
	};

	let bInProgress = false;
	let oSource = null;
	let oCurrent = null;
	doc.calculateInfo = {
		ids: names.filter((n) => fields[n].calc),
		SetIsInProgress(b) { bInProgress = b; },
		IsInProgress() { return bInProgress; },
		SetSourceField(f) { oSource = f; },
		GetSourceField() { return oSource; },
		SetCurrentField(f) { oCurrent = f; },
		GetCurrentField() { return oCurrent; },
	};

	// CreateEvent: Calculate's event.value writes the field, Format's sets the
	// format value only.
	function createEvent(sName, sField) {
		const ev = { name: sName, target: api(sField), rc: true };
		if (sName === 'Calculate')
			Object.defineProperty(ev, 'value', { get() { return api(sField).value; }, set(v) { api(sField).value = v; } });
		else if (sName === 'Format')
			Object.defineProperty(ev, 'value', { get() { return api(sField).value; }, set() {} });
		return ev;
	}
	function runScript(sName, sField) {
		doc.eventsStack.push(doc.event);
		const ev = createEvent(sName, sField);
		doc.event = ev;
		try {
			Bridge.runScriptIsolated(doc, fields[sField][sName === 'Calculate' ? 'calc' : 'format'], ev)
				.catch(() => {});
		}
		finally {
			doc.event = doc.eventsStack.pop();
		}
	}

	function api(name) {
		const type = fields[name].type || 'text';
		return {
			field: widgets[name],
			get value() { return values[name]; },
			set value(v) {
				v = String(v);
				// a field may change itself from its own Calculate script (09806db6f4)
				if (bInProgress && oSource && oSource.GetFullName() === name && oCurrent !== oSource)
					throw new Error('InvalidSetError');
				if (doc.isOnValidate)
					throw new Error('InvalidSetError');
				if (type === 'text') {
					if (values[name] == v)
						return;
					values[name] = v;
					widgets[name].Commit();
				}
				else {
					// checkbox: the equality guard only while applying a result
					if (doc.sandboxApplying && values[name] === v)
						return;
					values[name] = v;
				}
				if (!bInProgress && doc.IsNeedDoCalculate()) {
					doc.DoCalculateFields(widgets[name]);
					doc.AddFieldToCommit(widgets[name]);
					doc.CommitFields();
				}
			},
		};
	}

	for (const name of names) {
		const oTrigger = fields[name].calc ? { GetActions: () => [{ RunScript: () => runScript('Calculate', name) }] } : null;
		widgets[name] = {
			GetFullName: () => name,
			GetType: () => fields[name].type || 'text',
			GetFormApi: () => api(name),
			GetTrigger: (t) => (t === 'Calculate' ? oTrigger : null),
			IsWidget: () => true,
			IsNeedCommit: () => false,
			SetNeedRecalc() {},
			// CTextField.Commit runs the Format action first
			Commit() {
				if (fields[name].format)
					runScript('Format', name);
			},
		};
		values[name] = String(fields[name].value);
	}

	doc.DoCalculateFields = DoCalculateFields;
	doc.GetFieldByApIdx = (id) => widgets[id];
	doc.AddFieldToCommit = (f) => doc.fieldsToCommit.push(f);
	doc.CommitFields = function () {
		const a = doc.fieldsToCommit;
		doc.fieldsToCommit = [];
		a.forEach((f) => f.Commit());
	};
	doc.IsNeedDoCalculate = () => doc.calculateInfo.ids.length > 0;
	doc.GetCalculateInfo = () => doc.calculateInfo;
	doc.GetDocumentApi = () => ({ getField: (n) => (widgets[n] ? api(n) : null) });
	doc.GetWarningInfo = () => null;
	doc.SetWarningInfo = () => {};
	doc.GetAllWidgets = (n) => Object.values(widgets).filter((w) => !n || w.GetFullName() === n);

	// A user edit: CPDFDoc.private_CommitField.
	doc.userCommit = function (name, value) {
		values[name] = String(value);
		widgets[name].Commit();
		if (doc.IsNeedDoCalculate()) {
			doc.DoCalculateFields(widgets[name]);
			doc.AddFieldToCommit(widgets[name]);
			doc.CommitFields();
		}
	};
	doc.api = api;
	return doc;
}

let workers;
beforeEach(() => {
	globalThis.Asc = { editor: { sendEvent: () => {} } };
	workers = 0;
	Bridge._setRunner({
		evaluate: async (fieldsSnap, script, evt, color) => {
			workers++;
			if (workers > 10000)
				throw new Error('runaway');
			return Host.planFromResult(runFormScript({ script, event: evt, fields: fieldsSnap, color }), fieldsSnap);
		},
	});
});

test('a Format script that writes a field read by a Calculate script does not loop (review repro 4)', async () => {
	const doc = makeCalcDoc({
		A: { value: '1' },
		F: { value: '0' },
		C1: {
			value: '0',
			calc: 'event.value = Number(this.getField("A").value) + Number(this.getField("F").value);',
			format: 'var f = this.getField("F"); f.value = Number(f.value) + 1;',
		},
	});
	doc.userCommit('A', '5');
	await Bridge._whenIdle();
	// C1's Calculate run, then its Format run once, as in the editor realm:
	// C1's value is written as if the calculation were still in progress, so
	// the setter commits (and formats) it once and does not recalculate
	assert.strictEqual(workers, 2);
	assert.strictEqual(doc.values.C1, '5');
	assert.strictEqual(doc.values.F, '1');
	const nSettled = workers;
	await new Promise((r) => setTimeout(r, 20));
	assert.strictEqual(workers, nSettled, 'still starting Workers after the queue drained');
});

test('a field changes itself through its own Calculate script', async () => {
	const doc = makeCalcDoc({
		A: { value: '1' },
		self: { value: '0', calc: 'event.value = 42;' },
		other: { value: '0', calc: 'this.getField("self").value = 5;' },
	});
	doc.userCommit('self', '7');
	await Bridge._whenIdle();
	// other's script still cannot write the field that triggered the calculation
	assert.strictEqual(doc.values.self, '42');
	assert.strictEqual(doc.calculateInfo.GetCurrentField(), null);

	doc.userCommit('A', '2');
	await Bridge._whenIdle();
	assert.strictEqual(doc.values.self, '5', 'writes from another field\'s script apply when self is not the source');
});

test('a calculation chain runs each Calculate script once per edit', async () => {
	const N = 10;
	const fields = { A: { value: '0' } };
	for (let i = 1; i <= N; i++) {
		const prev = i === 1 ? 'A' : 'C' + (i - 1);
		fields['C' + i] = { value: '0', calc: 'event.value = Number(this.getField("' + prev + '").value) + 1;' };
	}
	const doc = makeCalcDoc(fields);
	doc.userCommit('A', '1');
	await Bridge._whenIdle();
	assert.strictEqual(workers, N);
	for (let i = 1; i <= N; i++)
		assert.strictEqual(doc.values['C' + i], String(1 + i));
});

test('a non-convergent Calculate script runs once per edit, as in the editor realm', async () => {
	const doc = makeCalcDoc({
		A: { value: '0' },
		counter: { value: '0', calc: 'event.value = Number(event.value) + 1;' },
	});
	doc.userCommit('A', '1');
	await Bridge._whenIdle();
	assert.strictEqual(workers, 1);
	assert.strictEqual(doc.values.counter, '1');
	doc.userCommit('A', '2');
	await Bridge._whenIdle();
	assert.strictEqual(workers, 2);
	assert.strictEqual(doc.values.counter, '2');
});

test('a Calculate script writing two checkboxes settles after one run', async () => {
	const doc = makeCalcDoc({
		src: { value: '1' },
		c1: { value: 'Off', type: 'checkbox' },
		c2: { value: 'Off', type: 'checkbox' },
		driver: { value: '', calc: 'this.getField("c1").value = "Yes"; this.getField("c2").value = "Yes";' },
	});
	doc.userCommit('src', '2');
	await Bridge._whenIdle();
	assert.strictEqual(doc.values.c1, 'Yes');
	assert.strictEqual(doc.values.c2, 'Yes');
	assert.strictEqual(workers, 1);
});

test('writes from a script outside a calculation are coalesced into one round', async () => {
	const doc = makeCalcDoc({
		a: { value: '0' },
		b: { value: '0' },
		sum: { value: '0', calc: 'event.value = Number(this.getField("a").value) + Number(this.getField("b").value);' },
	});
	// e.g. a button's MouseUp script: not started by a calculation
	const ev = { name: 'MouseUp', target: doc.api('a'), rc: true, value: '' };
	await Bridge.runScriptIsolated(doc, 'this.getField("a").value = 2; this.getField("b").value = 3;', ev);
	await Bridge._whenIdle();
	// the MouseUp run, then one round for both writes
	assert.strictEqual(workers, 2);
	assert.strictEqual(doc.values.sum, '5');
});

test('rounds keep being available after the queue drains', async () => {
	const doc = makeCalcDoc({
		a: { value: '0' },
		dbl: { value: '0', calc: 'event.value = Number(this.getField("a").value) * 2;' },
	});
	for (let i = 1; i <= Bridge.MAX_RECALC_ROUNDS + 4; i++) {
		const ev = { name: 'MouseUp', target: doc.api('a'), rc: true, value: '' };
		await Bridge.runScriptIsolated(doc, 'this.getField("a").value = ' + i + ';', ev);
		await Bridge._whenIdle();
		assert.strictEqual(doc.values.dbl, String(2 * i));
	}
});

// Collects console.warn while fn runs.
async function captureWarnings(fn) {
	const aWarnings = [];
	const fnWarn = console.warn;
	console.warn = (m) => aWarnings.push(String(m));
	try {
		await fn();
	}
	finally {
		console.warn = fnWarn;
	}
	return aWarnings;
}

async function assertSettled() {
	const nSettled = workers;
	await new Promise((r) => setTimeout(r, 20));
	await Bridge._whenIdle();
	assert.strictEqual(workers, nSettled, 'still starting Workers after the queue drained');
}

test('two Format scripts that write each other stop at the depth bound (review 2026-11-10)', async () => {
	const doc = makeCalcDoc({
		P: { value: '0', format: 'var q = this.getField("Q"); q.value = Number(q.value) + 1;' },
		Q: { value: '0', format: 'var p = this.getField("P"); p.value = Number(p.value) + 1;' },
	});
	const aWarnings = await captureWarnings(async () => {
		doc.userCommit('P', '1');
		await Bridge._whenIdle();
	});
	// P's Format (depth 0), then MAX_SCRIPT_DEPTH nested runs
	assert.strictEqual(workers, Bridge.MAX_SCRIPT_DEPTH + 1);
	assert.strictEqual(aWarnings.length, 1);
	assert.match(aWarnings[0], /deeper than 8 levels/);
	await assertSettled();

	// the next edit gets the full depth again
	workers = 0;
	await captureWarnings(async () => {
		doc.userCommit('P', '100');
		await Bridge._whenIdle();
	});
	assert.strictEqual(workers, Bridge.MAX_SCRIPT_DEPTH + 1);
});

test('mutual Format writes stay bounded when each write also recalculates', async () => {
	// with a calculated field, a write outside a calculation commits (and
	// formats) the field twice, so the cascade fans out
	const doc = makeCalcDoc({
		P: { value: '0', format: 'var q = this.getField("Q"); q.value = Number(q.value) + 1;' },
		Q: { value: '0', format: 'var p = this.getField("P"); p.value = Number(p.value) + 1;' },
		S: { value: '0', calc: 'event.value = Number(this.getField("P").value) + Number(this.getField("Q").value);' },
	});
	const aWarnings = await captureWarnings(async () => {
		doc.userCommit('P', '1');
		await Bridge._whenIdle();
	});
	// the user's commit formats P twice and calculates S once (depth 0); the
	// nested runs stop at the budget
	assert.ok(workers <= Bridge.MAX_CASCADE_RUNS + 3, 'workers=' + workers);
	assert.strictEqual(aWarnings.length, 1);
	await assertSettled();
});

test('a short chain of Format scripts writing other fields still runs to the end', async () => {
	const doc = makeCalcDoc({
		P: { value: '0', format: 'this.getField("Q").value = "from P";' },
		Q: { value: '0', format: 'this.getField("R").value = "from Q";' },
		R: { value: '0' },
	});
	const aWarnings = await captureWarnings(async () => {
		doc.userCommit('P', '1');
		await Bridge._whenIdle();
	});
	assert.strictEqual(workers, 2);
	assert.strictEqual(doc.values.Q, 'from P');
	assert.strictEqual(doc.values.R, 'from Q');
	assert.deepStrictEqual(aWarnings, []);
});
