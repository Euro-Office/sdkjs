/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * Form-script sandbox core: runs an untrusted PDF form script inside a Web
 * Worker, against a snapshot of the document's field values.
 *
 * The module has no access to the live editor or document. The host marshals a
 * snapshot in and applies the collected result out (formScriptBridge.js). The
 * isolation boundary is the Worker itself: a script that escapes the controlled
 * argument scope below reaches only the Worker realm, never the editor window.
 *
 * Scripts that are nothing but AF* calls with literal arguments never get here;
 * formScriptAFParser.js routes them to the trusted AF functions synchronously.
 * This module handles everything else ("custom" scripts).
 *
 * Plain UMD so it can be unit-tested in Node (pdf/test/form-sandbox.test.cjs).
 * The Worker source is generated from this file plus formScriptSandbox.worker.js
 * by build/scripts/gen-form-sandbox-worker.cjs.
 */
(function (root, factory) {
	if (typeof module === 'object' && module.exports) module.exports = factory();
	else root.AscPDFFormSandbox = factory();
}(typeof self !== 'undefined' ? self : this, function () {
	'use strict';

	// Same as extractNumber in apiFunctions.js.
	function extractNumber(str) {
		var resultStr = String(str).replace(/^[^\d]*(\d+)/, '$1').replace(/[^0-9]+/, '.');
		return parseFloat(resultStr) || 0;
	}

	// ---- Snapshot-backed field model ------------------------------------------
	// fields: { "<fullName>": { value, type } }
	// Every write is recorded so the host can apply it to the live document.
	// Read-only fields are writable here on purpose: read-only only blocks user
	// input, and scripts setting read-only (e.g. calculated) fields is normal.
	function FieldModel(fields) {
		this._fields = fields || {};
		this.writes = {};
	}
	FieldModel.prototype.get = function (name) {
		return Object.prototype.hasOwnProperty.call(this._fields, name) ? this._fields[name] : null;
	};
	FieldModel.prototype.readValue = function (name) {
		var f = this.get(name);
		if (!f) return undefined;
		// a pending write shadows the snapshot value
		return Object.prototype.hasOwnProperty.call(this.writes, name) ? this.writes[name] : f.value;
	};
	FieldModel.prototype.writeValue = function (name, value) {
		if (!this.get(name)) return false;
		this.writes[name] = value;
		return true;
	};
	FieldModel.prototype.allNames = function () { return Object.keys(this._fields); };
	// Resolve a name a script passed to AFSimple_Calculate into concrete widget
	// names, the way the editor's AFSimple_Calculate does: an exact field name is
	// used as-is; a non-terminal (parent) name expands to its descendant widgets
	// (e.g. "amount" -> "amount.0", "amount.1", as Acrobat's "create multiple
	// copies" names them). An unknown name resolves to nothing.
	FieldModel.prototype.resolveNames = function (name) {
		if (this.get(name)) return [name];
		var prefix = name + '.';
		var out = [];
		var all = this.allNames();
		for (var i = 0; i < all.length; i++) {
			if (all[i].indexOf(prefix) === 0) out.push(all[i]);
		}
		return out;
	};

	// ---- API objects exposed to scripts ---------------------------------------
	// Intentional scope: the field API exposed to a *custom* script is name +
	// value only. Other field properties (hidden, display, readonly, required,
	// the colour properties, setAction, getItemAt, ...) are deliberately NOT
	// forwarded: each one would be new record/replay surface crossing the sandbox
	// boundary. A custom script that assigns one of them is a silent no-op; a
	// script that only calls the AF* wizard helpers never reaches here
	// (formScriptAFParser.js runs those against the real field API). Widen this
	// only by adding host-side replay for each new member, never by handing the
	// script a live field object.
	function makeFieldApi(model, name) {
		return {
			get name() { return name; },
			get value() { return model.readValue(name); },
			set value(v) { model.writeValue(name, v); },
			getName: function () { return name; }
		};
	}

	// `this` inside a script: the document API, reduced to getField().
	function makeDocApi(model) {
		return {
			getField: function (sName) {
				return model.get(sName) ? makeFieldApi(model, sName) : null;
			}
		};
	}

	// ---- AF* functions over the snapshot --------------------------------------
	function makeApiFunctions(model, event, apiCalls) {
		function AFSimple_Calculate(sFunction, aFieldsNames) {
			var names = Array.isArray(aFieldsNames) ? aFieldsNames
				: String(aFieldsNames).split(/\s*,\s*/);
			var aValues = [];
			names.forEach(function (nm) {
				model.resolveNames(nm).forEach(function (rn) {
					// like the real AFSimple_Calculate: buttons carry no value
					if (model.get(rn).type === 'button') return;
					var v = model.readValue(rn);
					if (Array.isArray(v)) { aValues = aValues.concat(v); return; }
					aValues.push((v !== 'Off' && v !== '' && v != undefined) ? v : '0');
				});
			});
			var nResult;
			switch (sFunction) {
				case 'SUM': nResult = aValues.reduce(function (s, c) { return roundedOp(s + extractNumber(c), s, extractNumber(c)); }, 0); break;
				case 'PRD': nResult = aValues.reduce(function (s, c) { return roundedOp(s * extractNumber(c), s, extractNumber(c)); }, 1); break;
				case 'AVG': nResult = aValues.reduce(function (s, c) { return roundedOp(s + extractNumber(c), s, extractNumber(c)); }, 0) / aValues.length; break;
				// MIN/MAX keep the editor's exact result: seed with the parsed first
				// value, then carry the raw field value of any later extreme, so a
				// value like "2.0" is written back unchanged, as apiFunctions.js does.
				case 'MIN': {
					nResult = extractNumber(aValues[0]);
					for (var iMin = 1; iMin < aValues.length; iMin++) {
						if (extractNumber(aValues[iMin]) < nResult)
							nResult = aValues[iMin];
					}
					break;
				}
				case 'MAX': {
					nResult = extractNumber(aValues[0]);
					for (var iMax = 1; iMax < aValues.length; iMax++) {
						if (extractNumber(aValues[iMax]) > nResult)
							nResult = aValues[iMax];
					}
					break;
				}
			}
			// like the real AFSimple_Calculate: write to the field the action is on
			if (event.target) event.target.value = String(nResult);
		}
		function roundedOp(raw, a, b) {
			var fa = (a.toString().split('.')[1] || '').length;
			var fb = (b.toString().split('.')[1] || '').length;
			var m = Math.pow(10, Math.max(fa, fb));
			return Math.round(raw * m) / m;
		}

		// The format/keystroke/validate AF* functions need the editor's number/
		// date/time format engine and only have side effects (on the field's
		// format value and the event). They are recorded here and replayed by the
		// host after the script returns, by calling the real AF function on the
		// live document. The script controls only the arguments, which the host
		// checks before replaying.
		//
		// Limitation: a custom script that calls one of these and then reads the
		// value it changed sees the pre-call value, because the replay happens
		// afterwards on the host.
		function recorder(sNameOfFn) {
			return function () {
				apiCalls.push({ fn: sNameOfFn, args: Array.prototype.slice.call(arguments) });
				return undefined;
			};
		}
		return {
			AFSimple_Calculate: AFSimple_Calculate,
			AFNumber_Format: recorder('AFNumber_Format'),
			AFNumber_Keystroke: recorder('AFNumber_Keystroke'),
			AFPercent_Format: recorder('AFPercent_Format'),
			AFPercent_Keystroke: recorder('AFPercent_Keystroke'),
			AFDate_Format: recorder('AFDate_Format'),
			AFDate_Keystroke: recorder('AFDate_Keystroke'),
			AFDate_FormatEx: recorder('AFDate_FormatEx'),
			AFDate_KeystrokeEx: recorder('AFDate_KeystrokeEx'),
			AFTime_Format: recorder('AFTime_Format'),
			AFTime_Keystroke: recorder('AFTime_Keystroke'),
			AFTime_FormatEx: recorder('AFTime_FormatEx'),
			AFTime_KeystrokeEx: recorder('AFTime_KeystrokeEx'),
			AFSpecial_Format: recorder('AFSpecial_Format'),
			AFSpecial_Keystroke: recorder('AFSpecial_Keystroke'),
			AFSpecial_KeystrokeEx: recorder('AFSpecial_KeystrokeEx'),
			AFRange_Validate: recorder('AFRange_Validate')
		};
	}

	// ---- Execution ------------------------------------------------------------
	// Names shadowed to undefined so the script cannot name Worker capabilities
	// directly. This is not the isolation boundary: `(function(){return this})()`
	// still reaches the Worker global. The Worker realm holds nothing sensitive,
	// and the host validates whatever comes back (formScriptHost.js).
	var SHADOW = [
		'self', 'globalThis', 'window', 'parent', 'top', 'document',
		'importScripts', 'fetch', 'XMLHttpRequest', 'WebSocket', 'Worker',
		'postMessage', 'close', 'navigator', 'location', 'indexedDB',
		'setTimeout', 'setInterval', 'requestAnimationFrame', 'Function', 'eval'
	];

	function runFormScript(input) {
		var model = new FieldModel(input.fields);
		var event = normalizeEvent(input.event, model);
		var apiCalls = [];
		var api = makeApiFunctions(model, event, apiCalls);
		var doc = makeDocApi(model);

		var apiNames = ['event', 'color', 'console'].concat(Object.keys(api));
		var apiVals = [event, input.color || {}, makeConsole()].concat(Object.keys(api).map(function (k) { return api[k]; }));

		var argNames = SHADOW.concat(apiNames);
		var argVals = SHADOW.map(function () { return undefined; }).concat(apiVals);

		var out = { event: null, writes: null, apiCalls: apiCalls, error: null };
		try {
			// eslint-disable-next-line no-new-func
			var fn = Function.apply(null, argNames.concat([String(input.script)]));
			fn.apply(doc, argVals);
		} catch (e) {
			out.error = { kind: 'script', message: String(e && e.message || e) };
		}
		out.event = plainEvent(event);
		out.writes = model.writes; // partial writes are returned too; the host decides
		return out;
	}

	// event.target is the field API of the source field, as in the editor.
	function normalizeEvent(e, model) {
		e = e || {};
		var sTarget = e.target && e.target.name;
		return {
			name: e.name, type: e.type,
			target: (sTarget != null && model.get(sTarget)) ? makeFieldApi(model, sTarget) : null,
			value: e.value, change: e.change,
			rc: e.rc === undefined ? true : e.rc,
			willCommit: e.willCommit, selStart: e.selStart, selEnd: e.selEnd
		};
	}

	// Only the fields the host reads back; the target shim does not clone.
	function plainEvent(event) {
		return { rc: event.rc, value: event.value, change: event.change };
	}

	function makeConsole() {
		return Object.freeze({ println: function () {}, clear: function () {}, show: function () { return false; }, hide: function () { return false; } });
	}

	return { runFormScript: runFormScript, FieldModel: FieldModel, SHADOW: SHADOW };
}));
