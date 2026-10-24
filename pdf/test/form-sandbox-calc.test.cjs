/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Integration test for applying a sandboxed Calculate result (formScriptBridge
// applyPlan) through field setters that recalculate dependents, the way the real
// editor does. The existing bridge mock does not recalculate from its setters,
// so it cannot show the runaway-recalculation bug or its bound.
//
// The mock DoCalculateFields below mirrors CPDFDoc.prototype.DoCalculateFields in
// pdf/src/document.js: a round driven by applying a Calculate result (the bridge
// sets oDoc.sandboxCalcApplying) is counted and capped; a user-initiated round
// resets the counter. The real bridge is what sets that flag, so if the bridge
// stopped setting it these tests would loop until the macrotask budget runs out.
const { test, beforeEach } = require('node:test');
const assert = require('node:assert');
const { runFormScript } = require('../src/forms/sandbox/formScriptSandbox.js');
const Host = require('../src/forms/sandbox/formScriptHost.js');

globalThis.window = globalThis;
globalThis.AscPDF = { FormScriptHost: Host, Api: { Types: {}, Functions: {} } };
require('../src/forms/sandbox/formScriptBridge.js');
const Bridge = globalThis.AscPDF.FormScriptBridge;

// Keep in sync with SANDBOX_CALC_MAX_ROUNDS in pdf/src/document.js.
const MAX_ROUNDS = 100;

// A document that recalculates from its field setters, like the editor.
// fields: { name: { value, type?, calc? } }; calc is a script string run for
// that field on every calculation pass.
function makeCalcDoc(fields) {
	fields = Object.assign(Object.create(null), fields);
	const values = Object.create(null);
	const types = Object.create(null);
	const calcs = [];
	for (const name of Object.keys(fields)) {
		values[name] = String(fields[name].value);
		types[name] = fields[name].type || 'text';
		if (fields[name].calc) calcs.push({ name, script: fields[name].calc });
	}

	const doc = {
		event: 'previous-event',
		isOnValidate: false,
		sandboxCalcApplying: false,
		sandboxCalcRounds: 0,
		calcInProgress: false,
		calcSource: null,
		calcCalls: 0,
		maxRoundsSeen: 0,
		values,
		redrawn: [],
	};

	const widgets = Object.create(null);
	function api(name) {
		return {
			field: widgets[name],
			get value() { return values[name]; },
			set value(v) {
				if (doc.isOnValidate) throw new Error('InvalidSetError');
				v = String(v);
				// equality guard, like the real text/checkbox/radio setters: an
				// unchanged write neither commits nor recalculates.
				if (values[name] === v) return;
				values[name] = v;
				if (!doc.calcInProgress)
					doc.DoCalculateFields(widgets[name]);
			},
		};
	}
	for (const name of Object.keys(fields)) {
		widgets[name] = {
			GetFullName: () => name,
			GetType: () => types[name],
			GetFormApi: () => api(name),
			SetNeedRecalc: () => doc.redrawn.push(name),
		};
	}

	// Mirror of CPDFDoc.prototype.DoCalculateFields (pdf/src/document.js).
	doc.DoCalculateFields = function (oSourceField) {
		if (doc.sandboxCalcApplying) {
			if ((doc.sandboxCalcRounds || 0) >= MAX_ROUNDS)
				return;
			doc.sandboxCalcRounds = (doc.sandboxCalcRounds || 0) + 1;
		}
		else {
			doc.sandboxCalcRounds = 0;
		}
		doc.calcCalls++;
		if (doc.sandboxCalcRounds > doc.maxRoundsSeen)
			doc.maxRoundsSeen = doc.sandboxCalcRounds;

		doc.calcInProgress = true;
		doc.calcSource = oSourceField;
		for (const cf of calcs) {
			const ev = { name: 'Calculate', target: api(cf.name), rc: true };
			Object.defineProperty(ev, 'value', {
				get() { return values[cf.name]; },
				set(v) { api(cf.name).value = v; },
			});
			Bridge.runScriptIsolated(doc, cf.script, ev);
		}
		doc.calcInProgress = false;
		doc.calcSource = null;
	};
	doc.CommitFields = function () {};
	doc.GetDocumentApi = () => ({ getField: (n) => (widgets[n] ? api(n) : null) });
	doc.GetCalculateInfo = () => ({ IsInProgress: () => doc.calcInProgress, GetSourceField: () => doc.calcSource });
	doc.IsNeedDoCalculate = () => calcs.length > 0;
	doc.GetWarningInfo = () => null;
	doc.SetWarningInfo = () => {};
	doc.GetAllWidgets = (n) => Object.values(widgets).filter((w) => !n || w.GetFullName() === n);
	doc.api = api;
	return doc;
}

// Drain queued Worker replies until the calculation stops producing new rounds.
async function settle(doc) {
	let last = -1;
	let stable = 0;
	for (let i = 0; i < MAX_ROUNDS * 6 && stable < 3; i++) {
		await new Promise((r) => setImmediate(r));
		if (doc.calcCalls === last) stable++;
		else { stable = 0; last = doc.calcCalls; }
	}
}

beforeEach(() => {
	globalThis.Asc = { editor: { sendEvent: () => {} } };
	Bridge._setRunner({
		evaluate: async (fields, script, evt, color) =>
			Host.planFromResult(runFormScript({ script, event: evt, fields, color }), fields),
	});
});

test('a Calculate script writing two checkboxes settles instead of looping', async () => {
	const doc = makeCalcDoc({
		src: { value: '1' },
		c1: { value: 'Off', type: 'checkbox' },
		c2: { value: 'Off', type: 'checkbox' },
		driver: {
			value: '',
			calc: 'this.getField("c1").value = "Yes"; this.getField("c2").value = "Yes";',
		},
	});
	doc.DoCalculateFields(null); // user-initiated first pass
	await settle(doc);
	assert.strictEqual(doc.values.c1, 'Yes');
	assert.strictEqual(doc.values.c2, 'Yes');
	// Converges in a handful of rounds, nowhere near the cap.
	assert.ok(doc.maxRoundsSeen < 10, 'rounds=' + doc.maxRoundsSeen);
});

test('a non-convergent Calculate script is stopped at the round cap', async () => {
	const doc = makeCalcDoc({
		src: { value: '1' },
		counter: { value: '0', calc: 'event.value = Number(event.value) + 1;' },
	});
	doc.DoCalculateFields(null);
	await settle(doc);
	// The cap engaged (which requires the bridge to flag the apply); without it
	// this would run until the macrotask budget ran out.
	assert.strictEqual(doc.maxRoundsSeen, MAX_ROUNDS);
	assert.ok(doc.calcCalls <= MAX_ROUNDS + 2, 'calcCalls=' + doc.calcCalls);
});

test('a dependent calculation chain converges to the correct values', async () => {
	const doc = makeCalcDoc({
		a: { value: '1' },
		b: { value: '2' },
		c: { value: '0', calc: 'event.value = Number(this.getField("a").value) + Number(this.getField("b").value);' },
		d: { value: '0', calc: 'event.value = Number(this.getField("c").value) * 10;' },
	});
	doc.DoCalculateFields(null);
	await settle(doc);
	assert.strictEqual(doc.values.c, '3');
	assert.strictEqual(doc.values.d, '30');
	assert.ok(doc.maxRoundsSeen < 10, 'rounds=' + doc.maxRoundsSeen);
});
