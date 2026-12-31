/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * Host side of the form-script sandbox (main thread).
 *
 *   - build the serializable field snapshot the Worker runs against
 *   - run one script in a fresh Worker and await its reply
 *   - turn the reply into an apply plan, treating it as untrusted input: an
 *     escaped script can forge the reply (it can reach the Worker global and
 *     wrap postMessage), so the plan only ever contains what a legitimate script
 *     could have produced
 *
 * The pure parts (buildSnapshot, planFromResult) are exported for unit tests;
 * applying the plan to the live document is in formScriptBridge.js.
 */
(function (root, factory) {
	if (typeof module === 'object' && module.exports) module.exports = factory(require('./formScriptAFParser.js'));
	else { root.AscPDF = root.AscPDF || {}; root.AscPDF.FormScriptHost = factory(root.AscPDF.FormScriptAF); }
}(typeof self !== 'undefined' ? self : this, function (FormScriptAF) {
	'use strict';

	// AF* functions the Worker records for replay. AFSimple_Calculate is missing
	// on purpose: it runs inside the Worker and is never replayed.
	var REPLAYABLE = [
		'AFNumber_Format', 'AFNumber_Keystroke',
		'AFPercent_Format', 'AFPercent_Keystroke',
		'AFDate_Format', 'AFDate_Keystroke', 'AFDate_FormatEx', 'AFDate_KeystrokeEx',
		'AFTime_Format', 'AFTime_Keystroke', 'AFTime_FormatEx', 'AFTime_KeystrokeEx',
		'AFSpecial_Format', 'AFSpecial_Keystroke', 'AFSpecial_KeystrokeEx',
		'AFRange_Validate'
	];
	var MAX_REPLAYS = 32;
	var MAX_STRING = 65536;

	function hasOwn(obj, key) {
		return Object.prototype.hasOwnProperty.call(obj, key);
	}

	function isScalar(v) {
		return v === null ||
			typeof v === 'boolean' ||
			(typeof v === 'number' && isFinite(v)) ||
			(typeof v === 'string' && v.length <= MAX_STRING);
	}

	// --- Pure: build the field snapshot from a list of widget adapters ---------
	// Each adapter provides fullName, value and type.
	function buildSnapshot(aWidgets) {
		// Keyed by document-supplied field names: a null prototype keeps a field
		// named "__proto__" an ordinary key instead of reassigning the map's
		// prototype and dropping the value.
		var fields = Object.create(null);
		for (var i = 0; i < aWidgets.length; i++) {
			var w = aWidgets[i];
			if (!w || w.fullName == null) continue;
			if (!hasOwn(fields, w.fullName))
				fields[w.fullName] = { value: w.value, type: w.type };
		}
		return fields;
	}

	// --- Pure: validate a Worker reply into an apply plan ----------------------
	// Returns { writes:[{name,value}], event:{rc?,value?,change?}|null,
	//           replays:[{fn,args}], skipped:[fn], error }.
	// skipped names the AF* calls not replayed because their arguments did not
	// match, so the bridge can log them: a skipped AFRange_Validate leaves the
	// value unvalidated, like a script that throws.
	// Anything a real script could not have produced is dropped: writes to
	// fields that are not in the snapshot, non-scalar or oversized values,
	// unknown or inherited function names, and arguments that do not match the
	// function's types (FormScriptAF.checkArgs, the same check the parser
	// applies to scripts run on the main thread).
	function planFromResult(result, snapshotFields) {
		result = (result && typeof result === 'object') ? result : {};
		snapshotFields = snapshotFields || {};

		var plan = { writes: [], event: null, replays: [], skipped: [], error: null };

		var writes = (result.writes && typeof result.writes === 'object') ? result.writes : {};
		for (var name in writes) {
			if (!hasOwn(writes, name) || !hasOwn(snapshotFields, name))
				continue;
			var value = writes[name];
			if (value === null || value === undefined || !isScalar(value))
				continue;
			plan.writes.push({ name: name, value: String(value) });
		}

		var ev = result.event;
		if (ev && typeof ev === 'object') {
			plan.event = {};
			// event.rc rejects a value when falsy. Acrobat scripts also use the
			// numeric idiom event.rc = 0 / 1, so coerce a number to a boolean; the
			// bridge reverts on a strict === false.
			if (typeof ev.rc === 'boolean')
				plan.event.rc = ev.rc;
			else if (typeof ev.rc === 'number')
				plan.event.rc = (ev.rc !== 0);
			if ((typeof ev.value === 'string' && ev.value.length <= MAX_STRING) || (typeof ev.value === 'number' && isFinite(ev.value)))
				plan.event.value = ev.value;
			if (typeof ev.change === 'string' && ev.change.length <= MAX_STRING)
				plan.event.change = ev.change;
		}

		var calls = Array.isArray(result.apiCalls) ? result.apiCalls : [];
		for (var i = 0; i < calls.length && plan.replays.length < MAX_REPLAYS; i++) {
			var call = calls[i];
			if (!call || typeof call.fn !== 'string' || REPLAYABLE.indexOf(call.fn) === -1)
				continue;
			var args = Array.isArray(call.args) ? call.args : [];
			if (!FormScriptAF.checkArgs(call.fn, args)) {
				plan.skipped.push(call.fn);
				continue;
			}
			plan.replays.push({ fn: call.fn, args: args.slice() });
		}

		if (result.error && typeof result.error === 'object')
			plan.error = { kind: String(result.error.kind).slice(0, 64), message: String(result.error.message).slice(0, 1024) };

		return plan;
	}

	// --- Worker orchestration --------------------------------------------------
	// opts: { createWorker: () => Worker, timeoutMs }
	// Every call gets its own Worker, terminated as soon as it settles, so a
	// script cannot leave anything behind for a later one, and a timeout only
	// ever affects the call that caused it.
	function FormScriptRunner(opts) {
		opts = opts || {};
		this._createWorker = opts.createWorker;
		this._timeoutMs = opts.timeoutMs || 4000;
		this._seq = 0;
	}

	// Post one script to a new Worker, resolve with its raw result.
	FormScriptRunner.prototype._call = function (input) {
		var id = ++this._seq;
		var timeoutMs = this._timeoutMs;
		var w = this._createWorker();
		return new Promise(function (resolve, reject) {
			var done = false;
			function finish(fn, value) {
				if (done) return;
				done = true;
				clearTimeout(timer);
				try { w.terminate(); } catch (e) {}
				fn(value);
			}
			// A timed-out script must NOT fall back to unsafe host eval: fail closed.
			var timer = setTimeout(function () {
				finish(reject, new Error('form-sandbox timeout'));
			}, timeoutMs);
			w.onmessage = function (e) {
				var msg = (e && e.data) || {};
				if (msg.id !== id) return;
				finish(resolve, msg.result);
			};
			w.onerror = function (err) {
				finish(reject, new Error('form-sandbox worker error: ' + (err && err.message)));
			};
			w.postMessage({ id: id, input: input });
		});
	};

	// Full cycle: worker -> validated plan. Does not apply anything.
	FormScriptRunner.prototype.evaluate = function (snapshotFields, script, event, color) {
		return this._call({ script: script, event: event, fields: snapshotFields, color: color })
			.then(function (result) { return planFromResult(result, snapshotFields); });
	};

	return {
		buildSnapshot: buildSnapshot,
		planFromResult: planFromResult,
		FormScriptRunner: FormScriptRunner,
		REPLAYABLE: REPLAYABLE
	};
}));
