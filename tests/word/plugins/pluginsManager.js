/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const api = AscTest.Editor;
	const wordApi = AscCommon.DocumentEditorApi.prototype;
	[
		"updateSelection", "scrollToTarget", "canRunBuilderScript", "_onEndBuilderScript",
		"_onStartGroupActions", "_onEndGroupActions", "_saveGroupActionsState", "_restoreGroupActionsState"
	].forEach(function (name)
	{
		api[name] = wordApi[name];
	});
	api.getLogicDocument = api.private_GetLogicDocument;
	api.getEditorId = function () {return AscCommon.c_oEditorId.Word;};
	api._beforeEvalCommand = function () {};
	api.asc_canPaste = function () {return true;};

	const logicDocument = AscTest.CreateLogicDocument();
	logicDocument.RemoveFromContent(0, logicDocument.GetElementsCount(), false);
	const collaboration = AscCommon.CollaborativeEditing;
	const drawingDocument = AscTest.DrawingDocument;

	const A = "asc.{AAAAAAAA-0000-0000-0000-000000000000}";
	const B = "asc.{BBBBBBBB-0000-0000-0000-000000000000}";
	let manager;
	let events;
	let sent;

	function plugin(guid, type, version)
	{
		return {
			"name"       : guid,
			"guid"       : guid,
			"version"    : version || "1.0.0",
			"baseUrl"    : "",
			"variations" : [{"url" : "about:blank", "EditorsSupport" : ["word"], "type" : type || "background", "isVisual" : false, "buttons" : []}]
		};
	}
	function register(guid, type)
	{
		const item = new Asc.CPlugin();
		item["deserialize"](plugin(guid, type));
		manager.register("", [item]);
	}
	function createManager()
	{
		window.g_asc_plugins = undefined;
		manager = Asc.createPluginsManager(api);
		manager.sendMessageToFrame = function (frameId, data) {sent.push([frameId, data.getAttribute("type"), data.getAttribute("methodReturnData")]);};
		api.pluginsManager = manager;
	}
	function call(guid, name)
	{
		manager.callMethod(guid, name, Array.prototype.slice.call(arguments, 2));
	}
	function newParagraph(text)
	{
		const p = AscTest.CreateParagraph();
		logicDocument.AddToContent(logicDocument.GetElementsCount(), p);
		p.SetThisElementCurrent();
		if (text)
			AscTest.AddTextToParagraph(p, text);
		p.MoveCursorToEndPos();
		return p;
	}
	function isUnlocked()
	{
		return !api.isGroupActions() && !collaboration.Get_GlobalLock() && !collaboration.Get_GlobalLockSelection();
	}

	api["pluginMethod_TestType"] = function (text)
	{
		if (collaboration.Get_GlobalLock())
			return "locked";
		AscTest.EnterText(text);
		return "typed";
	};
	api["pluginMethod_TestThrow"] = function () {throw new Error("test");};
	api["pluginMethod_TestAsync"] = function () {manager.setPluginMethodReturnAsync();};
	api["pluginMethod_TestSyncReturn"] = function ()
	{
		manager.setPluginMethodReturnAsync();
		manager.onPluginMethodReturn("early");
	};

	QUnit.module("Plugin manager", {
		beforeEach : function ()
		{
			window.localStorage.clear();
			events = [];
			sent = [];
			api.disabledPlugins = [];
			api.isLockScrollToTarget = false;
			api.sendEvent = function () {events.push(Array.prototype.slice.call(arguments));};
			createManager();
			AscTest.ClearDocument();
			newParagraph("");
			drawingDocument.IsTargetOnScreen = function () {return true;};
		},
		afterEach : function ()
		{
			Object.keys(manager.runnedPluginsMap).forEach(function (guid) {manager.close(guid);});
			while (api.isGroupActions())
				api.endGroupActions();
			window.localStorage.clear();
		}
	});

	QUnit.test("Disabled plugins do not start", function (assert)
	{
		manager.setPluginsDisabled([A]);
		["background", "system", "panel"].forEach(function (type)
		{
			manager.unregister(A);
			register(A, type);
			manager.run(A, 0, "");
			assert.false(manager.isRunned(A), type + " plugin from the config");
		});

		manager.unregister(A);
		manager.loadExtensionPlugins([plugin(A, "background")]);
		assert.false(manager.isRunned(A), "background extension");
		manager.loadExtensionPlugins([plugin(A, "background", "2.0.0")]);
		assert.false(manager.isRunned(A), "updated extension");

		manager.unregister(A);
		window.localStorage.setItem("asc_plugins_installed", JSON.stringify([plugin(A, "background"), plugin(B, "background")]));
		window.localStorage.setItem("asc_plugins_background", JSON.stringify([A, B]));
		api.checkInstalledPlugins();
		assert.false(manager.isRunned(A), "installed with the plugin manager");
		assert.true(manager.isRunned(B), "other plugins still start");
	});

	QUnit.test("Disabling a running plugin closes it", function (assert)
	{
		register(A);
		register(B);
		assert.true(manager.isRunned(A) && manager.isRunned(B), "both run");
		api.setPluginsDisabled([A]);
		assert.false(manager.isRunned(A), "closed");
		assert.true(manager.isRunned(B), "the other one still runs");
		assert.strictEqual(document.getElementById("iframe_" + A), null, "its frame is gone");
		assert.false(api.getStoppedBackgroundPlugins().includes(A), "it is not stored as stopped by the user");
	});

	QUnit.test("Disabling a plugin drops its waiting calls", function (assert)
	{
		const p = newParagraph("1");
		register(A);
		register(B);
		call(A, "TestAsync");
		call(A, "TestType", "a");
		call(B, "TestType", "b");
		call(A, "TestType", "a");
		api.setPluginsDisabled([A]);
		assert.strictEqual(AscTest.GetParagraphText(p), "1", "they wait for the running call");
		manager.onPluginMethodReturn();
		assert.strictEqual(AscTest.GetParagraphText(p), "1b", "only the other plugin edits");
	});

	QUnit.test("Disabling before the plugin manager exists", function (assert)
	{
		window.g_asc_plugins = undefined;
		api.setPluginsDisabled([A]);
		createManager();
		register(A);
		assert.false(manager.isRunned(A), "the list is kept");
	});

	QUnit.test("Invalid lists of disabled plugins", function (assert)
	{
		[undefined, null, "", A, 5, {}, {"0" : A, "length" : 1}, [], [null, undefined, 5]].forEach(function (guids)
		{
			api.setPluginsDisabled(guids);
		});
		register(A);
		assert.true(manager.isRunned(A), "nothing is disabled and nothing throws");
	});

	QUnit.test("Plugin command log", function (assert)
	{
		const lines = [];
		const oldLog = api.log;
		api.log = function (line) {lines.push(line);};
		register(A);

		call(A, "TestType", "secret");
		assert.deepEqual(lines, [], "off by default");

		window.localStorage.setItem("asc_plugin_commands_log", "true");
		call(A, "TestType", "secret");
		assert.true(lines.length > 0, "on when asked for");
		api.log = oldLog;

		const descriptor = Object.getOwnPropertyDescriptor(window, "localStorage");
		Object.defineProperty(window, "localStorage", {configurable : true, get : function () {throw new Error("SecurityError");}});
		sent = [];
		try
		{
			call(A, "TestType", "x");
		}
		catch (e) {}
		Object.defineProperty(window, "localStorage", descriptor);
		assert.strictEqual(sent.length && sent[0][2], "typed", "methods work when the browser blocks the storage");
	});
});
