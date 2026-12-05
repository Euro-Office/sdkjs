/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function (window)
{
	// Custom functions come from two places: the user's own library (kept in the browser) and the
	// functions a spreadsheet carries. The ones of the spreadsheet load only after the user allowed
	// the macros of that spreadsheet, and they never go into the user's library on their own.

	const userLibrary = {"macrosArray": [{"name": "userLib", "value": "/* user library */"}]};
	const documentFunctions = {"macrosArray": [{"name": "documentLib", "value": "/* document functions */"}]};

	let api, storageId, saved, evaluated, recorded, waiting;

	function names(json)
	{
		let obj = AscCommonExcel.safeJsonParse(json);
		let arr = (obj && obj["macrosArray"]) || [];
		return arr.map(function (item) { return item["name"]; }).sort();
	}

	function valueOf(json, name)
	{
		let obj = AscCommonExcel.safeJsonParse(json);
		let arr = (obj && obj["macrosArray"]) || [];
		for (let i = 0; i < arr.length; i++)
		{
			if (arr[i]["name"] === name)
				return arr[i]["value"];
		}
		return undefined;
	}

	QUnit.module("Custom functions of a spreadsheet", {
		beforeEach: function ()
		{
			api = AscTest.Editor;
			storageId = AscCommon.customFunctionsStorageId;
			saved = {
				storage                 : window.localStorage.getItem(storageId),
				fileCustomFunctions     : api.wbModel.fileCustomFunctions,
				allowed                 : api.documentCustomFunctionsAllowed,
				asked                   : api.documentMacrosAsked,
				safePluginEval          : AscCommon.safePluginEval,
				sendEvent               : api.sendEvent,
				macros                  : api.macros,
				isDocumentLoadComplete  : api.isDocumentLoadComplete,
				disableAutostartMacros  : api.disableAutostartMacros,
				DocInfo                 : api.DocInfo,
				canRunBuilderScript     : api.canRunBuilderScript,
				clearCustomFunctions    : api.clearCustomFunctions,
				bCollaborativeChanges   : api.wbModel.bCollaborativeChanges,
				native                  : window["NATIVE_EDITOR_ENJINE"],
				historyIsOn             : AscCommon.History.Is_On,
				historyNewPoint         : AscCommon.History.Create_NewPoint,
				historyAdd              : AscCommon.History.Add,
				historyWaiting          : AscCommon.History.AddToWaitingList
			};
			// changes the editor records are collected here instead of going into the shared history
			recorded = [];
			AscCommon.History.Is_On = function () { return true; };
			AscCommon.History.Create_NewPoint = function () { return true; };
			AscCommon.History.Add = function (Class, Type, sheetId, range, Data) {
				recorded.push({type: Type, data: Data});
			};
			waiting = [];
			AscCommon.History.AddToWaitingList = function (Class, Type, sheetId, range, Data) {
				waiting.push({type: Type, data: Data});
			};
			evaluated = [];
			AscCommon.safePluginEval = function (value) {
				evaluated.push(value);
			};
			AscCommon.setLocalStorageItem(storageId, JSON.parse(JSON.stringify(userLibrary)));
			api.wbModel.fileCustomFunctions = JSON.parse(JSON.stringify(documentFunctions));
			api.documentCustomFunctionsAllowed = false;
			api.documentMacrosAsked = false;
		},
		afterEach: function ()
		{
			if (null === saved.storage)
				window.localStorage.removeItem(storageId);
			else
				window.localStorage.setItem(storageId, saved.storage);
			api.wbModel.fileCustomFunctions = saved.fileCustomFunctions;
			api.documentCustomFunctionsAllowed = saved.allowed;
			api.documentMacrosAsked = saved.asked;
			AscCommon.safePluginEval = saved.safePluginEval;
			api.sendEvent = saved.sendEvent;
			api.macros = saved.macros;
			api.isDocumentLoadComplete = saved.isDocumentLoadComplete;
			api.disableAutostartMacros = saved.disableAutostartMacros;
			api.DocInfo = saved.DocInfo;
			api.canRunBuilderScript = saved.canRunBuilderScript;
			api.clearCustomFunctions = saved.clearCustomFunctions;
			api.wbModel.bCollaborativeChanges = saved.bCollaborativeChanges;
			window["NATIVE_EDITOR_ENJINE"] = saved.native;
			AscCommon.History.Is_On = saved.historyIsOn;
			AscCommon.History.Create_NewPoint = saved.historyNewPoint;
			AscCommon.History.Add = saved.historyAdd;
			AscCommon.History.AddToWaitingList = saved.historyWaiting;
		}
	});

	QUnit.test("Opening loads only the user's library before the user answered", function (assert)
	{
		api.registerCustomFunctionsLibrary(undefined, true);
		assert.deepEqual(evaluated, ["/* user library */"], "the document's functions are not evaluated");

		evaluated = [];
		api.onDocumentMacrosAllowed();
		assert.deepEqual(evaluated.slice().sort(), ["/* document functions */", "/* user library */"],
			"after the user allowed the macros, the document's functions are evaluated");
	});

	QUnit.test("The macros dialog sees only the user's library before the user answered", function (assert)
	{
		assert.deepEqual(names(api["pluginMethod_GetCustomFunctions"]()), ["userLib"],
			"GetCustomFunctions leaves the document's functions out");

		api.documentCustomFunctionsAllowed = true;
		assert.deepEqual(names(api["pluginMethod_GetCustomFunctions"]()), ["documentLib", "userLib"],
			"after the user allowed the macros, GetCustomFunctions shows both");
	});

	QUnit.test("Saving the macros dialog keeps the document's functions apart before the user answered", function (assert)
	{
		// the user adds a function of their own in the dialog and presses OK
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		shown["macrosArray"].push({"name": "userLib2", "value": "/* added by the user */"});
		api["pluginMethod_SetCustomFunctions"](JSON.stringify(shown));

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib", "userLib2"],
			"the user's library takes the user's change, not the document's functions");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["documentLib"],
			"the document keeps its functions");
		assert.ok(-1 === evaluated.indexOf("/* document functions */"), "the document's functions are not evaluated");
		assert.deepEqual(recorded, [], "nothing is sent to the other editors (with the plugin method)");
		assert.deepEqual(waiting, [], "nothing waits to be sent either");

		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(recorded, [], "nothing is sent to the other editors (with the dialog)");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["documentLib"], "the document still keeps its functions");
	});

	QUnit.test("Saving the macros dialog after the user allowed keeps the document's functions in the document", function (assert)
	{
		// the user's own library has a function of the same name as one of the document
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [
			{"name": "userLib", "value": "/* user library */"},
			{"name": "documentLib", "value": "/* the user's own documentLib */"}
		]});
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.strictEqual(valueOf(shown, "documentLib"), "/* document functions */", "the dialog shows the document's function");

		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(recorded, [], "an OK without changes records nothing");
		assert.strictEqual(valueOf(window.localStorage.getItem(storageId), "documentLib"), "/* the user's own documentLib */",
			"the document's function is not copied into the user's library");

		// the user edits the document's function and adds one of their own
		shown["macrosArray"].forEach(function (item) {
			if ("documentLib" === item["name"])
				item["value"] = "/* edited document function */";
		});
		shown["macrosArray"].push({"name": "userLib2", "value": "/* added by the user */"});
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["documentLib", "userLib", "userLib2"],
			"the user's library takes the user's own functions");
		assert.strictEqual(valueOf(window.localStorage.getItem(storageId), "documentLib"), "/* the user's own documentLib */",
			"the user's own function of that name is kept");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["documentLib"], "the document keeps only its functions");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "documentLib"), "/* edited document function */",
			"the edit goes to the document");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
		assert.strictEqual(recorded[0].type, AscCH.historyitem_Workbook_SetDocumentCustomFunctions, "as a change of the document's functions");
		assert.strictEqual(valueOf(recorded[0].data.from, "documentLib"), "/* document functions */", "it can be undone");
		assert.deepEqual(names(recorded[0].data.to), ["documentLib"], "it carries only the document's functions");
	});

	QUnit.test("A plugin that edits a function of the document sends the change at once", function (assert)
	{
		api.documentCustomFunctionsAllowed = true;
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		shown["macrosArray"].forEach(function (item) {
			if ("documentLib" === item["name"])
				item["value"] = "/* edited by a plugin */";
		});
		api["pluginMethod_SetCustomFunctions"](JSON.stringify(shown));

		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "documentLib"), "/* edited by a plugin */",
			"the document takes the edit");
		assert.deepEqual(waiting, [], "the change does not wait for a later change");
		assert.strictEqual(recorded.length, 1, "the change is recorded as a change of its own");
		assert.strictEqual(recorded[0].type, AscCH.historyitem_Workbook_SetDocumentCustomFunctions,
			"as a change of the document's functions");
		assert.strictEqual(valueOf(recorded[0].data.to, "documentLib"), "/* edited by a plugin */", "it carries the edit");
	});

	QUnit.test("Changes from the history change only the document's functions", function (assert)
	{
		let from = JSON.stringify(documentFunctions);
		let to = JSON.stringify({"macrosArray": [{"name": "otherLib", "value": "/* from another editor */"}]});
		let types = [AscCH.historyitem_Workbook_SetDocumentCustomFunctions, AscCH.historyitem_Workbook_SetCustomFunctions];
		types.forEach(function (type) {
			[true, false].forEach(function (isCollaborative) {
				let label = "type " + type + (isCollaborative ? ", from another editor" : ", own undo/redo");
				api.wbModel.bCollaborativeChanges = isCollaborative;

				AscCommonExcel.g_oUndoRedoWorkbook.Redo(type, new AscCommonExcel.UndoRedoData_FromTo(from, to), null, api.wbModel);
				assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["otherLib"], label + ": redo sets the document's functions");
				assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], label + ": the user's library is unchanged");

				AscCommonExcel.g_oUndoRedoWorkbook.Undo(type, new AscCommonExcel.UndoRedoData_FromTo(from, to), null, api.wbModel);
				assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["documentLib"], label + ": undo brings them back");
				assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], label + ": the user's library is still unchanged");
			});
		});
		assert.deepEqual(evaluated, [], "nothing is evaluated before the user answered");
	});

	QUnit.test("The user is asked once, and not when autostart macros are off", function (assert)
	{
		let asked = 0;
		api.sendEvent = function (name) {
			if ("asc_onRunAutostartMacroses" === name)
				asked++;
		};
		api.macros = api.macros || {};
		api.isDocumentLoadComplete = true;

		api.disableAutostartMacros = true;
		api.SetDocumentCustomFunctions(JSON.stringify(documentFunctions));
		assert.strictEqual(asked, 0, "not asked when autostart macros are off");

		api.disableAutostartMacros = false;
		api.SetDocumentCustomFunctions(JSON.stringify(documentFunctions));
		api.SetDocumentCustomFunctions(JSON.stringify({"macrosArray": [{"name": "otherLib", "value": "/* more */"}]}));
		assert.strictEqual(asked, 1, "asked once for two changes");
		assert.deepEqual(evaluated, [], "nothing is evaluated");
	});

	QUnit.test("Starting the macros loads the document's functions only where macros may run", function (assert)
	{
		let enabled = false;
		let autoRuns = 0;
		api.macros = {runAuto: function () { autoRuns++; }};
		api.disableAutostartMacros = false;
		api.DocInfo = {asc_getIsEnabledMacroses: function () { return enabled; }};
		api.canRunBuilderScript = function () { return false; };

		api.asc_runAutostartMacroses();
		assert.notOk(api.isDocumentCustomFunctionsAllowed(), "macros switched off: not allowed");
		assert.ok(-1 === evaluated.indexOf("/* document functions */"), "macros switched off: not evaluated");

		enabled = true;
		api.asc_runAutostartMacroses();
		assert.ok(api.isDocumentCustomFunctionsAllowed(), "macros on: allowed");
		assert.ok(-1 !== evaluated.indexOf("/* document functions */"), "macros on: evaluated");
		assert.strictEqual(autoRuns, 0, "the stubbed script check stops the macros themselves");
	});

	QUnit.test("The converter never loads a document's functions", function (assert)
	{
		api.documentCustomFunctionsAllowed = true;
		window["NATIVE_EDITOR_ENJINE"] = true;
		assert.notOk(api.isDocumentCustomFunctionsAllowed(), "not allowed in the converter");
		api.registerCustomFunctionsLibrary(undefined, true);
		assert.deepEqual(evaluated, ["/* user library */"], "only the user's library is evaluated");
	});

	QUnit.test("Nothing to load drops what was loaded before", function (assert)
	{
		let cleared = 0;
		api.clearCustomFunctions = function () {
			cleared++;
			return false;
		};
		window.localStorage.removeItem(storageId);
		api.registerCustomFunctionsLibrary(undefined, true);
		assert.strictEqual(cleared, 1, "the earlier functions are cleared");
		assert.deepEqual(evaluated, [], "nothing is evaluated");
	});

	QUnit.test("Functions from another editor become the document's functions", function (assert)
	{
		let asked = 0;
		api.sendEvent = function (name) {
			if ("asc_onRunAutostartMacroses" === name)
				asked++;
		};
		api.macros = api.macros || {};
		api.isDocumentLoadComplete = true;

		let received = JSON.stringify({"macrosArray": [{"name": "otherLib", "value": "/* from another editor */"}]});
		api.SetDocumentCustomFunctions(received);

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], "the user's library is unchanged");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["otherLib"], "they replace the document's functions");
		assert.deepEqual(evaluated, [], "they are not evaluated before the user answered");
		assert.strictEqual(asked, 1, "the user is asked once");
	});

	QUnit.test("A document with an empty list of functions does not ask", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": []};
		assert.notOk(api.hasDocumentCustomFunctions(), "an empty list");

		api.wbModel.fileCustomFunctions = JSON.stringify({"macrosArray": []});
		assert.notOk(api.hasDocumentCustomFunctions(), "an empty list as text");

		api.wbModel.fileCustomFunctions = null;
		assert.notOk(api.hasDocumentCustomFunctions(), "no list");

		api.wbModel.fileCustomFunctions = JSON.parse(JSON.stringify(documentFunctions));
		assert.ok(api.hasDocumentCustomFunctions(), "a list with a function");
	});

	QUnit.test("A file written in the editor carries only the document's functions", function (assert)
	{
		let macrosRead = [];
		api.macros = {
			GetData: function () { return null; },
			SetData: function (data) { macrosRead.push(data); }
		};
		[false, true].forEach(function (isAllowed) {
			let label = isAllowed ? "after the user allowed the macros" : "before the user answered";
			api.documentCustomFunctionsAllowed = isAllowed;

			let data = new AscCommonExcel.BinaryFileWriter(api.wbModel).Write();
			let wb = new AscCommonExcel.Workbook(undefined, api, false);
			wb.DrawingDocument = api.wbModel.DrawingDocument;
			AscFormat.ExecuteNoHistory(function () {
				new AscCommonExcel.BinaryFileReader().Read(data, wb);
			});
			assert.deepEqual(names(wb.fileCustomFunctions), ["documentLib"], label + ": the file carries the document's functions only");
		});
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], "the user's library is unchanged");
	});

	QUnit.test("AddCustomFunctionLibrary adds the library to the document", function (assert)
	{
		AscBuilder.Cell.Api.AddCustomFunctionLibrary("addedLib", function () {});

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], "the user's library is unchanged");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["addedLib", "documentLib"],
			"the library is one of the document's functions");
		assert.strictEqual(evaluated.length, 1, "only the new library is evaluated");
		assert.ok(-1 !== evaluated[0].indexOf("function"), "the new library is the one evaluated");
		assert.strictEqual(recorded.length, 1, "the addition is recorded as a change");
		assert.strictEqual(recorded[0].type, AscCH.historyitem_Workbook_SetDocumentCustomFunctions,
			"as a change of the document's functions");
		assert.deepEqual(names(recorded[0].data.from), ["documentLib"], "it can be undone");
		assert.deepEqual(names(recorded[0].data.to), ["addedLib", "documentLib"], "it carries the new library");

		evaluated = [];
		AscBuilder.Cell.Api.AddCustomFunctionLibrary("addedLib", function () { return 1; });
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["addedLib", "documentLib"],
			"a library of the same name is replaced");
	});
})(window);
