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

	let api, storageId, saved, evaluated, recorded, waiting, newPoints;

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
				historyWaiting          : AscCommon.History.AddToWaitingList,
				shown                   : api.customFunctionsShown,
				listGuids               : api.customFunctionsListGuids,
				handedOut               : api.customFunctionsHandedOut,
				listedAsUser            : api.customFunctionsListedAsUser
			};
			// changes the editor records are collected here instead of going into the shared history
			recorded = [];
			AscCommon.History.Is_On = function () { return true; };
			newPoints = 0;
			AscCommon.History.Create_NewPoint = function () { newPoints++; return true; };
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
			api.customFunctionsShown = null;
			api.customFunctionsListGuids = null;
			api.customFunctionsHandedOut = null;
			api.customFunctionsListedAsUser = null;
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
			api.customFunctionsShown = saved.shown;
			api.customFunctionsListGuids = saved.listGuids;
			api.customFunctionsHandedOut = saved.handedOut;
			api.customFunctionsListedAsUser = saved.listedAsUser;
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
		assert.strictEqual(newPoints, 1, "in a point of its own");
		assert.strictEqual(recorded.length, 1, "the change is recorded as a change of its own");
		assert.strictEqual(recorded[0].type, AscCH.historyitem_Workbook_SetDocumentCustomFunctions,
			"as a change of the document's functions");
		assert.strictEqual(valueOf(recorded[0].data.to, "documentLib"), "/* edited by a plugin */", "it carries the edit");
	});

	function itemOf(obj, name)
	{
		let arr = (AscCommonExcel.safeJsonParse(obj) || {})["macrosArray"] || [];
		return arr.filter(function (item) { return item && item["name"] === name; })[0];
	}

	QUnit.test("A renamed function stays where it came from", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "doc-guid", "name": "documentLib", "value": "/* document functions */"},
			{"name": "addedLib", "value": "/* added without a guid */"}
		]};
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [{"guid": "user-guid", "name": "userLib", "value": "/* user library */"}]});
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(shown, "documentLib")["name"] = "renamedDocumentLib";
		itemOf(shown, "addedLib")["name"] = "renamedAddedLib";
		itemOf(shown, "userLib")["name"] = "documentLib";
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["renamedAddedLib", "renamedDocumentLib"],
			"the document's functions keep their place under the new names");
		assert.strictEqual(itemOf(api.wbModel.fileCustomFunctions, "renamedDocumentLib")["guid"], "doc-guid", "and keep their guid");
		assert.strictEqual(itemOf(api.wbModel.fileCustomFunctions, "renamedAddedLib")["guid"], undefined,
			"a function without a guid does not get one in the document");
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["documentLib"],
			"the user's function renamed like a function of the document stays the user's");
		assert.strictEqual(valueOf(window.localStorage.getItem(storageId), "documentLib"), "/* user library */",
			"with the user's code, and no code of the document goes into the user's library");
		assert.strictEqual(recorded.length, 1, "the renames in the document are one change");
		assert.deepEqual(names(recorded[0].data.to), ["renamedAddedLib", "renamedDocumentLib"], "it carries only the document's functions");
	});

	QUnit.test("A list taken before another list still goes back to the document", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "addedLib", "value": "/* added without a guid */"}]};
		api.documentCustomFunctionsAllowed = true;

		// the dialog takes the list, then a plugin takes one too
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		api["pluginMethod_GetCustomFunctions"]();
		itemOf(shown, "addedLib")["value"] = "/* edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "addedLib"), "/* edited in the dialog */", "the edit goes to the document");
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], "the document's function does not go into the user's library");
	});

	QUnit.test("Changes of another editor while the list was open are kept", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "a", "name": "A", "value": "/* document A */"},
			{"guid": "b", "name": "B", "value": "/* document B */"}
		]};
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [
			{"guid": "u", "name": "userLib", "value": "/* user library */"},
			{"guid": "own-a", "name": "A", "value": "/* the user's own A */"}
		]});
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(shown), ["A", "B", "userLib"], "the user's own A is hidden by the document's A");

		// meanwhile another editor removes A, edits B and adds C
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "b", "name": "B", "value": "/* B from the other editor */"},
			{"guid": "c", "name": "C", "value": "/* document C */"}
		]};
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B", "C"], "A stays removed and C stays");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "B"), "/* B from the other editor */",
			"B, not edited in the list, keeps the other editor's version");
		assert.deepEqual(recorded, [], "nothing changed in the document, nothing is recorded");
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["A", "userLib"], "the user's library keeps its entries");
		assert.strictEqual(valueOf(window.localStorage.getItem(storageId), "A"), "/* the user's own A */",
			"the document's A did not go into the user's library");
	});

	QUnit.test("A list taken before the user allowed the macros leaves the document alone", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"guid": "a", "name": "A", "value": "/* document A */"}]};
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(shown), ["userLib"], "the list has only the user's library");

		// the user allows the macros while the list is open; another editor adds B
		api.documentCustomFunctionsAllowed = true;
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "a", "name": "A", "value": "/* document A */"},
			{"guid": "b", "name": "B", "value": "/* document B */"}
		]};
		shown["macrosArray"].push({"guid": "new", "name": "B", "value": "/* the user's new B */"});
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["A", "B"], "the document keeps all its functions");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "B"), "/* document B */", "the user's B does not go into the document");
		assert.deepEqual(recorded, [], "nothing is recorded");
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["B", "userLib"], "the user's B goes into the user's library");
	});

	QUnit.test("An OK without changes keeps the document as it is", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "a", "name": "A", "value": "/* document A */", "extra": 1},
			{"value": "/* without a name */"},
			{"name": "noGuid", "value": "/* without a guid */"}
		]};
		api.documentCustomFunctionsAllowed = true;
		let before = JSON.stringify(api.wbModel.fileCustomFunctions);

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		// the dialog sends back only guid, name and value
		shown["macrosArray"] = shown["macrosArray"].map(function (item) {
			return {"guid": item["guid"], "name": item["name"], "value": item["value"]};
		});
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(recorded, [], "nothing is recorded");
		assert.strictEqual(JSON.stringify(api.wbModel.fileCustomFunctions), before, "the document's functions are unchanged");

		// removing A in the list keeps the entry without a name
		shown["macrosArray"] = shown["macrosArray"].filter(function (item) { return "A" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.strictEqual(recorded.length, 1, "the removal is recorded");
		assert.strictEqual(api.wbModel.fileCustomFunctions["macrosArray"].length, 2, "the entry without a name stays");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), [undefined, "noGuid"].sort(), "only A is gone");
	});

	QUnit.test("A list that was not taken from GetCustomFunctions changes only the user's library", function (assert)
	{
		api.documentCustomFunctionsAllowed = true;
		api.customFunctionsShown = null;
		api.SetCustomFunctions(JSON.stringify({"macrosArray": [{"name": "documentLib", "value": "/* from a plugin */"}]}));

		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["documentLib"], "the document keeps its function");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "documentLib"), "/* document functions */", "unchanged");
		assert.deepEqual(recorded, [], "nothing is recorded");
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["documentLib"], "the list is the user's library");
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
	QUnit.test("A function deleted in the list is gone from the user's library", function (assert)
	{
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [
			{"guid": "u1", "name": "userLib", "value": "/* user library */"},
			{"guid": "u2", "name": "ownLib", "value": "/* own library */"}
		]});
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(shown), ["documentLib", "ownLib", "userLib"], "the list has both libraries");
		shown["macrosArray"] = shown["macrosArray"].filter(function (item) { return "ownLib" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], "the deleted function is gone");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["documentLib"], "the document keeps its function");
	});

	QUnit.test("A list taken before another list neither removes nor moves what only the later one showed", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "g", "name": "G", "value": "/* document G */"},
			{"name": "F", "value": "/* document F without a guid */"}
		]};
		api.documentCustomFunctionsAllowed = true;
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(shown), ["F", "G", "userLib"], "the dialog's list has the document's functions");

		// another editor removes G, renames F and adds H; then a plugin takes a list
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "F2", "value": "/* document F without a guid */"},
			{"guid": "h", "name": "H", "value": "/* document H */"}
		]};
		api["pluginMethod_GetCustomFunctions"]();

		itemOf(shown, "G")["value"] = "/* G edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"],
			"no function of the document goes into the user's library");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["F2", "G", "H"],
			"F2 and H, which the dialog's list did not know, stay; G edited in the list is kept");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* G edited in the dialog */", "with the edit");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A function handed out as the document's goes nowhere once the document no longer has it", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "g", "name": "G", "value": "/* document G */"},
			{"name": "F", "value": "/* document F without a guid */"}
		]};
		api.documentCustomFunctionsAllowed = true;
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		api["pluginMethod_SetCustomFunctions"](JSON.stringify(shown));
		assert.deepEqual(recorded, [], "an unchanged list changes nothing");

		// another editor removes G and renames F; a plugin takes a new list; the old list comes back
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "F2", "value": "/* document F without a guid */"}]};
		api["pluginMethod_GetCustomFunctions"]();
		itemOf(shown, "G")["value"] = "/* G edited */";
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"],
			"neither G nor F goes into the user's library");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["F2"], "the document stays as the other editor left it");
		assert.deepEqual(recorded, [], "nothing is recorded");
	});

	QUnit.test("A function of the user with the guid of a function of the document keeps the user's code", function (assert)
	{
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [{"guid": "g", "name": "mine", "value": "/* the user's code */"}]});
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"guid": "g", "name": "G", "value": "/* document G */"}]};
		api.documentCustomFunctionsAllowed = true;
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(shown), ["G"], "the dialog's list has the document's G");

		// another editor removes G; then a plugin takes a list
		api.wbModel.fileCustomFunctions = {"macrosArray": []};
		let later = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(later), [], "the user's function with that guid is not in a list of this session");

		itemOf(shown, "G")["value"] = "/* G edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["mine"], "the user's function stays");
		assert.strictEqual(valueOf(window.localStorage.getItem(storageId), "mine"), "/* the user's code */",
			"with the user's code");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* G edited in the dialog */",
			"the edit of the document's G stays in the document");
	});

	QUnit.test("A list taken before the file was opened again keeps the document's functions out of the user's library", function (assert)
	{
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [
			{"guid": "u1", "name": "userLib", "value": "/* user library */"},
			{"guid": "u2", "name": "documentLib", "value": "/* the user's own documentLib */"}
		]});
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "documentLib", "value": "/* document functions */"},
			{"guid": "g", "name": "G", "value": "/* document G */"}
		]};
		api.documentCustomFunctionsAllowed = true;
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(shown), ["G", "documentLib", "userLib"], "the list has the document's functions and the user's userLib");

		// the file is opened again (refresh, version history) while the list is open
		api.closeFileCustomFunctions();
		assert.strictEqual(api.isDocumentCustomFunctionsAllowed(), false, "the reopened file asks again");
		api.documentCustomFunctionsAllowed = true;

		itemOf(shown, "userLib")["value"] = "/* user library, edited */";
		itemOf(shown, "G")["value"] = "/* G edited before the file was opened again */";
		api.SetCustomFunctions(JSON.stringify(shown));

		let stored = window.localStorage.getItem(storageId);
		assert.deepEqual(names(stored), ["documentLib", "userLib"], "no function of the document goes into the user's library");
		assert.strictEqual(valueOf(stored, "documentLib"), "/* the user's own documentLib */", "the user's own documentLib stays");
		assert.strictEqual(valueOf(stored, "userLib"), "/* user library, edited */", "the user's edit is kept");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["G", "documentLib"], "the document is unchanged");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* document G */",
			"an edit made in the list of the closed file does not change the file opened again");
		assert.deepEqual(recorded, [], "nothing is recorded");
	});

	QUnit.test("Functions of the user named like properties of an object are in the list", function (assert)
	{
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [
			{"guid": "u1", "name": "constructor", "value": "/* one */"},
			{"guid": "u2", "name": "toString", "value": "/* two */"},
			{"guid": "u3", "name": "__proto__", "value": "/* three */"}
		]});
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(shown), ["__proto__", "constructor", "documentLib", "toString"], "all of them are shown");
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["__proto__", "constructor", "toString"], "and stay the user's");
		assert.deepEqual(recorded, [], "nothing is recorded");
	});

	QUnit.test("A function of the user listed before the user allowed the macros stays out of the document", function (assert)
	{
		AscCommon.setLocalStorageItem(storageId, {"macrosArray": [{"guid": "g", "name": "mine", "value": "/* the user's code */"}]});
		let first = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(first), ["mine"], "before the user answered the list has only the user's function");

		// the file has a function with the same guid (written by an older editor), the user allows
		// the macros and a plugin takes a list
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"guid": "g", "name": "G", "value": "/* document G */"}]};
		api.documentCustomFunctionsAllowed = true;
		let second = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.deepEqual(names(second), ["G"], "the plugin's list has the document's G");
		assert.notStrictEqual(itemOf(second, "G")["guid"], "g", "under a guid other than the one listed as the user's");

		// the first list comes back unchanged
		api.SetCustomFunctions(JSON.stringify(first));
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* document G */", "the document's G keeps its code");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["G"], "and its name");
		assert.deepEqual(recorded, [], "nothing is recorded");
		assert.strictEqual(newPoints, 0, "no history point is made");
		assert.strictEqual(valueOf(window.localStorage.getItem(storageId), "mine"), "/* the user's code */",
			"the user's function stays in the user's library");

		// the document's G edited in a new list while another editor removes it keeps its own guid
		let third = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(third, "G")["value"] = "/* G edited */";
		api.wbModel.fileCustomFunctions = {"macrosArray": []};
		api.SetCustomFunctions(JSON.stringify(third));
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* G edited */", "the edit goes into the document");
		assert.strictEqual(itemOf(api.wbModel.fileCustomFunctions, "G")["guid"], "g", "with the document's guid");
		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["mine"], "the user's library is unchanged");
	});

	QUnit.test("A list sent twice after a rename changes the document once", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "A", "value": "/* document A */"}]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let listGuid = itemOf(shown, "A")["guid"];
		itemOf(shown, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(shown));
		api.SetCustomFunctions(JSON.stringify(shown));

		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B"], "the document has B once");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
		assert.strictEqual(itemOf(api["pluginMethod_GetCustomFunctions"](), "B")["guid"], listGuid,
			"the next list shows B under the same guid");
	});

	function valuesOf(obj)
	{
		return ((AscCommonExcel.safeJsonParse(obj) || {})["macrosArray"] || []).map(function (item) { return item["value"]; });
	}

	QUnit.test("A plugin's edit stays when the dialog is closed without changes", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "g", "name": "G", "value": "/* document G */"},
			{"name": "A", "value": "/* document A */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		// the dialog is open while a plugin takes a list, edits G, renames A and sends it
		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(plugin, "G")["value"] = "/* G edited by a plugin */";
		itemOf(plugin, "A")["name"] = "C";
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* G edited by a plugin */", "the plugin's edit is in the document");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["C", "G"], "and its rename");

		// then the dialog is closed with OK and no change
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* G edited by a plugin */", "the edit stays");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["C", "G"], "and the rename");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A renamed function is not taken for another function of the new name", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "A", "value": "/* document A */"}]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let listGuid = itemOf(shown, "A")["guid"];
		itemOf(shown, "A")["name"] = "B";
		// another editor added a function B while the list was open
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "B", "value": "/* B of another editor */"},
			{"name": "A", "value": "/* document A */"}
		]};
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* B of another editor */", "/* document A */"],
			"A is renamed, the other B is unchanged");

		// the same list sent again
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* B of another editor */", "/* document A */"],
			"sent again, it leaves both as they are");
		assert.strictEqual(recorded.length, 1, "one change is recorded");

		let next = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.notStrictEqual(itemOf(next, "B")["guid"], listGuid, "the next list does not show the other B under the guid of the renamed A");

		// the first list sent once more, after the next list was taken
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* B of another editor */", "/* document A */"],
			"then it still leaves both as they are");
		assert.strictEqual(recorded.length, 1, "and nothing more is recorded");
	});

	QUnit.test("A function given the old name of a renamed one is listed apart from it", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "A", "value": "/* document A */"}]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let listGuid = itemOf(shown, "A")["guid"];
		itemOf(shown, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.strictEqual(recorded.length, 1, "the rename is recorded");

		// another editor adds a new function A
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "B", "value": "/* document A */"},
			{"name": "A", "value": "/* new A of another editor */"}
		]};
		let next = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.strictEqual(itemOf(next, "B")["guid"], listGuid, "the next list shows B under the guid of the renamed A");
		assert.notStrictEqual(itemOf(next, "A")["guid"], listGuid, "and the new A under another guid");

		api.SetCustomFunctions(JSON.stringify(next));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["A", "B"], "the list sent back unchanged keeps both");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "A"), "/* new A of another editor */", "with the code of the new A");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "B"), "/* document A */", "and of B");
		assert.strictEqual(recorded.length, 1, "nothing more is recorded");
	});

	QUnit.test("A list sent twice keeps a function renamed to the name of a removed one", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		// a plugin removes B and renames A to B
		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		shown["macrosArray"] = shown["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		let listGuid = itemOf(shown, "A")["guid"];
		itemOf(shown, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */"], "B is removed, A renamed");

		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B"], "sent again, the renamed function stays");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "B"), "/* document A */", "with its code");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
		assert.strictEqual(itemOf(api["pluginMethod_GetCustomFunctions"](), "B")["guid"], listGuid,
			"the next list shows B under the guid A had");
	});

	QUnit.test("The dialog closed after a plugin removed and renamed keeps the renamed function", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		plugin["macrosArray"] = plugin["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));

		// the dialog removed B as well
		dialog["macrosArray"] = dialog["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */"], "the renamed function stays");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A list sent twice keeps a function another editor added under the name of a removed one", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		shown["macrosArray"] = shown["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["A"], "B is removed");

		// another editor adds a new function B
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* new B of another editor */"}
		]};
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "B"), "/* new B of another editor */", "sent again, the new B stays");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A list sent twice keeps a function renamed to the name of one removed in it and by another editor", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		shown["macrosArray"] = shown["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		itemOf(shown, "A")["name"] = "B";
		// another editor removed B as well while the list was open
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "A", "value": "/* document A */"}]};
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */"], "A is renamed to B");

		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B"], "sent again, the renamed function stays");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A list sent twice leaves two functions of the new name as they are", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "C", "value": "/* document C */"},
			{"name": "A", "value": "/* document A */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(shown, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B", "C"], "A is renamed to B");

		// another editor renames C to B
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "B", "value": "/* document C */"},
			{"name": "B", "value": "/* document A */"}
		]};
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document C */", "/* document A */"],
			"sent again, both keep their code");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("Two functions that swap their names keep their code", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let guidA = itemOf(shown, "A")["guid"], guidB = itemOf(shown, "B")["guid"];
		itemOf(shown, "B")["name"] = "A";
		shown["macrosArray"].filter(function (item) { return item["guid"] === guidA; })[0]["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "A"), "/* document B */", "A has the code of B");
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "B"), "/* document A */", "B has the code of A");

		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* document B */"], "sent again, nothing changes");
		assert.strictEqual(recorded.length, 1, "one change is recorded");

		let next = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.strictEqual(itemOf(next, "B")["guid"], guidA, "the next list shows B under the guid A had");
		assert.strictEqual(itemOf(next, "A")["guid"], guidB, "and A under the guid B had");
	});

	QUnit.test("The dialog closed after a plugin removed a function keeps the dialog's edit", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		plugin["macrosArray"] = plugin["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["A"], "the plugin removed B");

		// the dialog is closed with OK after an edit of A
		itemOf(dialog, "A")["value"] = "/* A edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* A edited in the dialog */"], "the edit is in the document, B stays removed");
		assert.strictEqual(recorded.length, 2, "two changes are recorded");
	});

	QUnit.test("The dialog closed after a plugin removed a function adds it again when the dialog edited it", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		plugin["macrosArray"] = plugin["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(plugin));

		itemOf(dialog, "B")["value"] = "/* B edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* B edited in the dialog */"], "B is in the document again with the edit");
		assert.strictEqual(recorded.length, 2, "two changes are recorded");
		assert.strictEqual(names(window.localStorage.getItem(storageId)).indexOf("B"), -1, "B does not go into the user's library");

		// the dialog's list without B, sent again, removes it again
		dialog["macrosArray"] = dialog["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["A"], "B is removed again");
	});

	QUnit.test("The dialog's edit of a removed function does not add a second function of that name", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		plugin["macrosArray"] = plugin["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));

		itemOf(dialog, "B")["value"] = "/* B edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */"], "the renamed function stays, alone");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("The dialog closed after a plugin's rename to a name taken meanwhile keeps the dialog's other edit", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "g", "name": "G", "value": "/* document G */"},
			{"name": "A", "value": "/* document A */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		// another editor adds a function B, then the plugin renames A to B
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"guid": "g", "name": "G", "value": "/* document G */"},
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* B of another editor */"}
		]};
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B", "B", "G"], "A is renamed to B");

		itemOf(dialog, "G")["value"] = "/* G edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.strictEqual(valueOf(api.wbModel.fileCustomFunctions, "G"), "/* G edited in the dialog */", "the dialog's edit of G is in the document");
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions).slice(1), ["/* document A */", "/* B of another editor */"], "both functions B keep their code");
		assert.strictEqual(recorded.length, 2, "two changes are recorded");
	});

	QUnit.test("A list sent twice keeps a function another editor renamed to the new name", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "C", "value": "/* document C */"},
			{"name": "A", "value": "/* document A */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(shown, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(shown));

		// another editor removes B and renames C to B
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "B", "value": "/* document C */"}]};
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document C */"], "sent again, B keeps its code");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A list sent twice does not add a renamed function another editor removed", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "A", "value": "/* document A */"}]};
		api.documentCustomFunctionsAllowed = true;

		let shown = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(shown, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(shown));

		// another editor removes B
		api.wbModel.fileCustomFunctions = {"macrosArray": []};
		api.SetCustomFunctions(JSON.stringify(shown));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), [], "sent again, B stays removed");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("The dialog closed after a plugin's rename to a name the document has twice leaves both functions", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* document B */"], "A is renamed to B");

		// the dialog is closed with OK after B was deleted in it
		dialog["macrosArray"] = dialog["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B", "B"], "both functions B stay");
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* document B */"], "with their code");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("The dialog's edit of a function whose name the document has twice leaves both functions", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));

		itemOf(dialog, "B")["value"] = "/* B edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* document B */"], "both functions B keep their code");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A plugin's list without one of two functions of the same name leaves both", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));

		// the plugin sends its list again without the function that was B before
		plugin["macrosArray"] = plugin["macrosArray"].filter(function (item) { return "/* document B */" !== item["value"]; });
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* document B */"], "both functions B stay");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});

	QUnit.test("A rename to the name of a function another editor removed leaves the renamed one", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		// another editor removes B, then the plugin renames A to B
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "A", "value": "/* document A */"}]};
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */"], "A is renamed to B");

		// the plugin sends its list again without the function that was B before
		plugin["macrosArray"] = plugin["macrosArray"].filter(function (item) { return "/* document B */" !== item["value"]; });
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B"], "the renamed function stays");
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */"], "with its code");
	});

	QUnit.test("The first list sent again does not add a renamed function removed later", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [{"name": "A", "value": "/* document A */"}]};
		api.documentCustomFunctionsAllowed = true;

		let first = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(first, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(first));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B"], "A is renamed to B");

		let second = JSON.parse(JSON.stringify(first));
		second["macrosArray"] = second["macrosArray"].filter(function (item) { return "B" !== item["name"]; });
		api.SetCustomFunctions(JSON.stringify(second));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), [], "B is removed");

		api.SetCustomFunctions(JSON.stringify(first));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), [], "the first list sent again does not add B");
		assert.strictEqual(recorded.length, 2, "two changes are recorded");
	});

	QUnit.test("The dialog closed after a plugin's rename to a name the document has twice and a new list leaves both functions", function (assert)
	{
		api.wbModel.fileCustomFunctions = {"macrosArray": [
			{"name": "A", "value": "/* document A */"},
			{"name": "B", "value": "/* document B */"}
		]};
		api.documentCustomFunctionsAllowed = true;

		let dialog = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		let plugin = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		itemOf(plugin, "A")["name"] = "B";
		api.SetCustomFunctions(JSON.stringify(plugin));
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* document B */"], "A is renamed to B");

		// the plugin takes a new list; the dialog is closed with OK after A was deleted and B edited in it
		let next = AscCommonExcel.safeJsonParse(api["pluginMethod_GetCustomFunctions"]());
		assert.notStrictEqual(itemOf(next, "B")["guid"], itemOf(dialog, "B")["guid"], "the new list has another guid for B");
		dialog["macrosArray"] = dialog["macrosArray"].filter(function (item) { return "A" !== item["name"]; });
		itemOf(dialog, "B")["value"] = "/* B edited in the dialog */";
		api.SetCustomFunctions(JSON.stringify(dialog));
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["B", "B"], "both functions B stay");
		assert.deepEqual(valuesOf(api.wbModel.fileCustomFunctions), ["/* document A */", "/* document B */"], "with their code");
		assert.strictEqual(recorded.length, 1, "one change is recorded");
	});
})(window);
