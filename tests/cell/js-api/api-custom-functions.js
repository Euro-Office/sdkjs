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

	let api, storageId, saved, evaluated;

	function names(json)
	{
		let obj = AscCommonExcel.safeJsonParse(json);
		let arr = (obj && obj["macrosArray"]) || [];
		return arr.map(function (item) { return item["name"]; }).sort();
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
				isDocumentLoadComplete  : api.isDocumentLoadComplete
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
		api.SetCustomFunctions(JSON.stringify(shown), true);

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib", "userLib2"],
			"the user's library takes the user's change, not the document's functions");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["documentLib"],
			"the document keeps its functions");
		assert.ok(-1 === evaluated.indexOf("/* document functions */"), "the document's functions are not evaluated");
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

	QUnit.test("AddCustomFunctionLibrary adds the library to the document", function (assert)
	{
		AscBuilder.Cell.Api.AddCustomFunctionLibrary("addedLib", function () {});

		assert.deepEqual(names(window.localStorage.getItem(storageId)), ["userLib"], "the user's library is unchanged");
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["addedLib", "documentLib"],
			"the library is one of the document's functions");
		assert.strictEqual(evaluated.length, 1, "only the new library is evaluated");
		assert.ok(-1 !== evaluated[0].indexOf("function"), "the new library is the one evaluated");

		evaluated = [];
		AscBuilder.Cell.Api.AddCustomFunctionLibrary("addedLib", function () { return 1; });
		assert.deepEqual(names(api.wbModel.fileCustomFunctions), ["addedLib", "documentLib"],
			"a library of the same name is replaced");
	});
})(window);
