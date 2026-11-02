/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * Editor glue for custom form scripts (main thread).
 *
 * EvalScript (formActions.js) hands every script that is not a plain AF* call
 * sequence to runScriptIsolated(). The script runs in a fresh Worker against a
 * snapshot of the field values; when it replies, the validated result is
 * applied to the live document.
 *
 * Results arrive asynchronously, after the caller has already used the event.
 * The consequences per trigger:
 *   - Calculate / Format / others: field writes and event.value are applied
 *     through the field API setters, which commit and recalculate dependents
 *     exactly as a write from an in-realm script did.
 *   - Validate, and Keystroke with willCommit: the caller has already accepted
 *     the value. If the script rejects it (rc == false), the previous value is
 *     restored and asc_onValidateErrorPdfForm is sent.
 *   - Keystroke without willCommit: rc and change cannot be applied to a key
 *     that was already processed, so per-character filtering by custom scripts
 *     does not happen. Wizard-generated keystroke scripts are unaffected: they
 *     run synchronously via formScriptAFParser.js.
 *
 * Runs are queued, and each takes its snapshot when it starts, so a script sees
 * the results of the scripts queued before it (chained calculations).
 *
 * Recalculation. In the editor realm a script ran inside whatever started it,
 * so a field write made during a calculation did not start another one
 * (CalculateInfo.IsInProgress). Here results are applied later, after that
 * calculation has finished, so every write would start a new one, and the
 * Calculate scripts of that one would start more. Instead, each run remembers
 * whether it was started inside a calculation (inCalc):
 *   - writes applied from an inCalc run do not recalculate, as before;
 *   - writes from any other run (a MouseUp, Blur or user-commit script) ask for
 *     one calculation round, coalesced per document: requests made before the
 *     round runs share it, and the round runs after the queued scripts, so it
 *     sees their results. Everything a round starts is inCalc.
 * So a cascade is at most one round deep, and one edit runs each Calculate
 * script once. MAX_RECALC_ROUNDS is a backstop on top.
 */
(function (window, undefined) {
	'use strict';

	var AscPDF = window["AscPDF"] = window.AscPDF = window.AscPDF || {};

	// Upper bound on queued calculation rounds while the queue is busy; reset
	// once it drains.
	var MAX_RECALC_ROUNDS = 16;

	var _runner = null;
	var _queue = Promise.resolve();
	var _nQueued = 0;
	// incremented whenever the queue drains: a new cascade starts
	var _nPeriod = 0;
	var _nReverting = 0;
	// What is being applied or run right now: { inCalc }. null outside.
	var _scope = null;
	// Per-document state of the queued calculation round.
	var _recalc = new WeakMap();
	// Latest commit-check group per field name (see joinCommitGroup). Keyed by
	// document-supplied field names, so it has a null prototype: a field named
	// "__proto__" or "constructor" must be an ordinary key, never a write to
	// Object.prototype.
	var _commitGroups = Object.create(null);

	function getRunner() {
		if (_runner)
			return _runner;

		var sSource = AscPDF.__formSandboxWorkerSource;
		if (!sSource)
			throw new Error('form-sandbox: worker source missing');

		// The Workers start inside an opaque-origin frame without network access
		// (formScriptSandboxFrame.js), never from the editor page itself.
		_runner = new AscPDF.FormScriptHost.FormScriptRunner({
			createWorker: AscPDF.FormScriptSandboxFrame.createFrameWorkerFactory(window.document, sSource),
			timeoutMs: 4000
		});
		return _runner;
	}

	function getFieldName(oField) {
		try {
			return oField && oField.GetFullName ? oField.GetFullName() : undefined;
		}
		catch (e) {
			return undefined;
		}
	}

	// The value a script would read through getField(name).value.
	function readApiValue(oWidget) {
		try {
			return oWidget.GetFormApi()["value"];
		}
		catch (e) {
			return oWidget.GetValue ? oWidget.GetValue() : undefined;
		}
	}

	// The field type as its AscPDF.FIELD_TYPES name ("text", "button", ...), so
	// the sandbox does not depend on the numeric ids.
	function fieldTypeName(nType) {
		var oTypes = AscPDF.FIELD_TYPES;
		if (oTypes) {
			for (var sName in oTypes) {
				if (Object.prototype.hasOwnProperty.call(oTypes, sName) && oTypes[sName] === nType)
					return sName;
			}
		}
		return nType;
	}

	function snapshotDoc(oDoc) {
		var aWidgets = (oDoc.GetAllWidgets && oDoc.GetAllWidgets()) || [];
		var aAdapters = [];
		for (var i = 0; i < aWidgets.length; i++) {
			var oWidget = aWidgets[i];
			try {
				aAdapters.push({
					fullName: oWidget.GetFullName(),
					value: readApiValue(oWidget),
					type: oWidget.GetType ? fieldTypeName(oWidget.GetType()) : undefined
				});
			}
			catch (e) {
				// skip a field that can't be read
			}
		}
		return AscPDF.FormScriptHost.buildSnapshot(aAdapters);
	}

	function serializeEvent(oEvent, sTargetName) {
		var value = oEvent["value"];
		return {
			name: oEvent["name"],
			type: oEvent["type"],
			value: (value == null || typeof value === 'object') ? value : String(value),
			change: oEvent["change"],
			rc: oEvent["rc"],
			willCommit: oEvent["willCommit"],
			selStart: oEvent["selStart"],
			selEnd: oEvent["selEnd"],
			target: { name: sTargetName }
		};
	}

	// The predefined `color` constants (arrays like ["RGB", 1, 0, 0]).
	function serializeColor() {
		var oColor = AscPDF.Api && AscPDF.Api.Types && AscPDF.Api.Types.color;
		var oOut = {};
		if (!oColor)
			return oOut;
		Object.keys(oColor).forEach(function (sKey) {
			if (Array.isArray(oColor[sKey]))
				oOut[sKey] = oColor[sKey].slice();
		});
		return oOut;
	}

	function redrawField(oDoc, sName) {
		if (sName == null || !oDoc.GetAllWidgets)
			return;
		oDoc.GetAllWidgets(sName).forEach(function (oWidget) {
			try { oWidget.SetNeedRecalc(true); } catch (e) {}
		});
	}

	// Apply a validated plan (formScriptHost.planFromResult) to the live doc.
	function applyPlan(oDoc, oEvent, plan, oCtx) {
		var sName = oCtx.eventName;
		var oDocApi = oDoc.GetDocumentApi();

		var isCommitCheck = sName === 'Validate' || (sName === 'Keystroke' && oCtx.sentEvent.willCommit);
		// Warning info left over from an earlier validation must not be reported
		// for this one; a replayed AFRange_Validate sets it again.
		if (isCommitCheck && oDoc.SetWarningInfo)
			oDoc.SetWarningInfo(null);

		// Field writes below reach DoCalculateFields through the field setters,
		// which hands them to requestCalculate while oDoc.sandboxApplying is set
		// (see the header comment). The setters also skip a write that would not
		// change the value while it is set.
		var oPrevScope = _scope;
		var bPrevApplying = oDoc.sandboxApplying;
		_scope = { inCalc: oCtx.inCalc || sName === 'Calculate' };
		oDoc.sandboxApplying = true;
		try {
			// The real AF functions read oDoc.event, which the caller has already
			// popped; make it this script's event again while applying.
			var oPrevEvent = oDoc.event;
			oDoc.event = oEvent;
			try {
				// 1) field writes. A Validate script could not write fields in the
				// editor (the setter throws while isOnValidate), nor could a
				// Calculate script write the field whose change triggered the
				// calculation.
				if (sName !== 'Validate') {
					plan.writes.forEach(function (oWrite) {
						if (sName === 'Calculate' && oWrite.name === oCtx.calcSourceName)
							return;
						var oFieldApi = oDocApi.getField(oWrite.name);
						if (!oFieldApi)
							return;
						try { oFieldApi["value"] = oWrite.value; } catch (e) {}
					});
				}

				// 2) event changes
				if (plan.event) {
					if ('rc' in plan.event)
						oEvent["rc"] = plan.event.rc;
					// for Calculate and Format, event.value is an accessor that
					// writes the field value / format value
					if ('value' in plan.event && plan.event.value !== oCtx.sentEvent.value) {
						try { oEvent["value"] = plan.event.value; } catch (e) {}
					}
				}

				// 3) replay recorded AF* calls through the real functions
				var oFuncs = AscPDF.Api && AscPDF.Api.Functions;
				plan.replays.forEach(function (oCall) {
					var fn = oFuncs && Object.prototype.hasOwnProperty.call(oFuncs, oCall.fn) ? oFuncs[oCall.fn] : null;
					if (typeof fn !== 'function')
						return;
					try { fn.apply(null, oCall.args); } catch (e) {}
				});
			}
			finally {
				oDoc.event = oPrevEvent;
			}

			if (sName === 'Format' || plan.replays.length)
				redrawField(oDoc, oCtx.targetName);

			if (isCommitCheck && oEvent["rc"] === false && !oCtx.noRevert && oCtx.prevValue !== undefined)
				rejectValue(oDoc, oEvent, oCtx);
		}
		finally {
			oDoc.sandboxApplying = bPrevApplying;
			_scope = oPrevScope;
		}
	}

	function getRecalcState(oDoc) {
		var oState = _recalc.get(oDoc);
		if (!oState) {
			oState = { period: _nPeriod, rounds: 0, pending: false, source: null, warned: false };
			_recalc.set(oDoc, oState);
		}
		if (oState.period !== _nPeriod && !oState.pending) {
			oState.period = _nPeriod;
			oState.rounds = 0;
			oState.warned = false;
		}
		return oState;
	}

	// Called by CPDFDoc.DoCalculateFields instead of calculating, for a field
	// write made while a result is being applied (oDoc.sandboxApplying).
	function requestCalculate(oDoc, oSourceField) {
		// a write made by a calculation does not start another one
		if (!_scope || _scope.inCalc)
			return;

		var oState = getRecalcState(oDoc);
		if (oState.pending) {
			// coalesced into the round that is already queued; with writes to
			// different fields it has no single source
			if (oState.source !== oSourceField)
				oState.source = null;
			return;
		}
		if (oState.rounds >= MAX_RECALC_ROUNDS) {
			if (!oState.warned) {
				oState.warned = true;
				console.warn("form sandbox: stopped recalculating after " + MAX_RECALC_ROUNDS + " rounds; dependent fields may be stale until the next edit.");
			}
			return;
		}
		oState.pending = true;
		oState.source = oSourceField || null;
		oState.rounds++;
		enqueue(function () {
			var oSource = oState.source;
			oState.pending = false;
			oState.source = null;
			runCalculateRound(oDoc, oSource);
		});
	}

	// One calculation round, as private_CommitField runs it after a commit.
	// Everything it starts is inside the calculation.
	function runCalculateRound(oDoc, oSourceField) {
		var oPrevScope = _scope;
		_scope = { inCalc: true };
		try {
			oDoc.DoCalculateFields(oSourceField);
			if (oDoc.CommitFields)
				oDoc.CommitFields();
		}
		finally {
			_scope = oPrevScope;
		}
	}

	function enqueue(fnJob) {
		_nQueued++;
		var oJob = _queue.then(fnJob);
		_queue = oJob["catch"](function () {}).then(function () {
			if (--_nQueued === 0)
				_nPeriod++;
		});
		return oJob;
	}

	// Commit checks (Validate, and Keystroke with willCommit) of one commit are
	// started in the same synchronous call (IsCanCommit); a later commit of the
	// field starts a new group, chained to the previous one. Replies arrive in
	// queue order, so a rejection can tell whether the field has been committed
	// again since.
	function joinCommitGroup(sName, prevValue) {
		var oLast = _commitGroups[sName];
		if (oLast && oLast.open)
			return oLast;
		var oGroup = { open: true, revertTo: prevValue, next: null, rejected: false };
		if (oLast)
			oLast.next = oGroup;
		_commitGroups[sName] = oGroup;
		Promise.resolve().then(function () { oGroup.open = false; });
		return oGroup;
	}

	// The caller committed a value the script rejects: restore the previous one.
	function rejectValue(oDoc, oEvent, oCtx) {
		var oGroup = oCtx.commitGroup;
		var revertTo = oCtx.prevValue;
		if (oGroup) {
			// another check of the same commit already rejected and restored it
			if (oGroup.rejected)
				return;
			oGroup.rejected = true;
			if (oGroup.next) {
				// The field was committed again before this reply arrived. Keep
				// the newer value; its own check decides, and if it rejects, it
				// restores the last value that was not rejected.
				oGroup.next.revertTo = oGroup.revertTo;
				return;
			}
			revertTo = oGroup.revertTo;
		}

		var oTargetApi = oEvent["target"];
		_nReverting++;
		try {
			if (oTargetApi)
				oTargetApi["value"] = revertTo;
		}
		catch (e) {}
		finally {
			_nReverting--;
		}

		var oWarningInfo = oDoc.GetWarningInfo && oDoc.GetWarningInfo();
		if (!oWarningInfo)
			oWarningInfo = { "target": oTargetApi && oTargetApi.field };
		if (window.Asc && Asc.editor && Asc.editor.sendEvent)
			Asc.editor.sendEvent("asc_onValidateErrorPdfForm", oWarningInfo);
	}

	// Entry point for EvalScript. Captures what must be read synchronously,
	// queues the run, and resolves once the result has been applied.
	function runScriptIsolated(oDoc, sScript, oEvent) {
		var oTargetApi = oEvent["target"];
		var sTargetName = getFieldName(oTargetApi && oTargetApi.field);
		var sEventName = oEvent["name"];
		var oCalcInfo = oDoc.GetCalculateInfo && oDoc.GetCalculateInfo();

		var bCalcInProgress = !!(oCalcInfo && oCalcInfo.IsInProgress());

		var oCtx = {
			eventName: sEventName,
			targetName: sTargetName,
			sentEvent: serializeEvent(oEvent, sTargetName),
			calcSourceName: bCalcInProgress ? getFieldName(oCalcInfo.GetSourceField()) : undefined,
			// started by a calculation, or by applying or running one
			inCalc: bCalcInProgress || !!(_scope && _scope.inCalc),
			// a validation triggered by restoring a rejected value must not
			// trigger another restore
			noRevert: _nReverting > 0,
			prevValue: undefined
		};
		if (sEventName === 'Validate' || sEventName === 'Keystroke') {
			try { oCtx.prevValue = oTargetApi["value"]; } catch (e) {}
		}
		var isCommitCheck = sEventName === 'Validate' || (sEventName === 'Keystroke' && oCtx.sentEvent.willCommit);
		if (isCommitCheck && !oCtx.noRevert && sTargetName != null && oCtx.prevValue !== undefined)
			oCtx.commitGroup = joinCommitGroup(sTargetName, oCtx.prevValue);

		function run() {
			return getRunner().evaluate(snapshotDoc(oDoc), sScript, oCtx.sentEvent, serializeColor())
				.then(function (plan) {
					// the editor realm logged a throwing script (RunScript)
					if (plan.error)
						console.log("form script error (" + sEventName + (sTargetName != null ? ", " + sTargetName : "") + "): " + plan.error.message);
					applyPlan(oDoc, oEvent, plan, oCtx);
					return plan;
				});
		}

		return enqueue(run);
	}

	AscPDF.FormScriptBridge = {
		runScriptIsolated: runScriptIsolated,
		requestCalculate: requestCalculate,
		snapshotDoc: snapshotDoc,
		serializeEvent: serializeEvent,
		applyPlan: applyPlan,
		MAX_RECALC_ROUNDS: MAX_RECALC_ROUNDS,
		// tests only
		_setRunner: function (oRunner) {
			_runner = oRunner;
			_queue = Promise.resolve();
			_nQueued = 0;
			_scope = null;
			_recalc = new WeakMap();
			_commitGroups = Object.create(null);
		},
		_whenIdle: function () {
			// resolves once every queued job, including ones queued meanwhile, ran
			var q = _queue;
			return q.then(function () { return q === _queue ? undefined : AscPDF.FormScriptBridge._whenIdle(); });
		}
	};
})(typeof window !== 'undefined' ? window : self);
