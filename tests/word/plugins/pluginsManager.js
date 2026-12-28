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
	api["pluginMethod_TestReturnAndThrow"] = function ()
	{
		this["pluginMethod_TestSyncReturn"]();
		throw new Error("test");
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

	QUnit.test("The method queue survives errors and early returns", function (assert)
	{
		register(A);
		register(B);
		call(A, "TestAsync");
		try
		{
			call(A, "TestThrow");
			call(B, "TestSyncReturn");
			call(A, "TestAsync");
			call(B, "TestType", "b");
			manager.onPluginMethodReturn("first");
		}
		catch (e) {}
		assert.deepEqual(sent.map(function (item) {return item[2];}), ["first", undefined, "early"], "the second async method still waits");
		manager.onPluginMethodReturn("last");
		assert.deepEqual(sent.slice(3).map(function (item) {return item[2];}), ["last", "typed"], "each call gets its own result");

		sent = [];
		call(A, "TestAsync");
		call(B, "TestAsync");
		manager.close(B);
		call(A, "TestType", "a");
		manager.onPluginMethodReturn(1);
		manager.onPluginMethodReturn(2);
		assert.deepEqual(sent.map(function (item) {return item[2];}), [1, "typed"], "a plugin closed while its method waits does not block the others");

		sent = [];
		call(B, "TestAsync");
		call(A, "TestReturnAndThrow");
		call(A, "TestAsync");
		manager.onPluginMethodReturn(1);
		manager.onPluginMethodReturn(2);
		assert.deepEqual(sent.map(function (item) {return item[2];}), ["early", 2], "an error after the result does not end the next call");
	});

	QUnit.test("A group is one undo step", function (assert)
	{
		const p = newParagraph("1");
		register(A);
		call(A, "StartAction", "GroupActions");
		assert.true(collaboration.Get_GlobalLock(), "the user cannot edit during a group");
		call(A, "TestType", "2");
		call(A, "TestType", "3");
		call(A, "EndAction", "GroupActions");
		assert.strictEqual(AscTest.GetParagraphText(p), "123");
		assert.true(isUnlocked(), "unlocked at the end");
		logicDocument.Document_Undo();
		assert.strictEqual(AscTest.GetParagraphText(p), "1", "one undo");
		logicDocument.Document_Redo();
		assert.strictEqual(AscTest.GetParagraphText(p), "123", "one redo");
	});

	QUnit.test("Cancel a group", function (assert)
	{
		const p = newParagraph("1");
		register(A);
		[[{"cancel" : true}], [{}, "error"], ["", "error"]].forEach(function (args)
		{
			call(A, "StartAction", "GroupActions");
			call(A, "TestType", "2");
			drawingDocument.IsTargetOnScreen = function () {return false;};
			logicDocument.OnUserScroll();
			call.apply(null, [A, "EndAction", "GroupActions"].concat(args));
			assert.strictEqual(AscTest.GetParagraphText(p), "1", "rolled back");
			assert.true(isUnlocked(), "unlocked");
			assert.true(logicDocument.UpdateTargetOnRecalculate, "the view follows the cursor again");
			assert.true(logicDocument.GetSpellCheckManager().IsOn(), "spell check is on again");
		});
	});

	QUnit.test("Nested and parallel groups", function (assert)
	{
		const p = newParagraph("1");
		register(A);
		register(B);
		call(A, "StartAction", "GroupActions");
		call(A, "TestType", "2");
		call(B, "StartAction", "GroupActions");
		call(B, "TestType", "3");
		call(B, "EndAction", "GroupActions", {"cancel" : true});
		assert.strictEqual(AscTest.GetParagraphText(p), "12", "only the inner group is rolled back");
		assert.true(collaboration.Get_GlobalLock(), "still locked for the outer one");
		call(A, "TestType", "4");
		call(A, "EndAction", "GroupActions");
		assert.strictEqual(AscTest.GetParagraphText(p), "124");
		assert.true(isUnlocked(), "unlocked");
		call(A, "EndAction", "GroupActions");
		assert.true(isUnlocked(), "an extra end is ignored");
		logicDocument.Document_Undo();
		assert.strictEqual(AscTest.GetParagraphText(p), "1", "one undo");
	});

	QUnit.test("A method that throws in a group", function (assert)
	{
		newParagraph("1");
		register(A);
		call(A, "StartAction", "GroupActions");
		try
		{
			call(A, "TestThrow");
		}
		catch (e) {}
		assert.true(collaboration.Get_GlobalLock(), "the user still cannot edit");
		call(A, "TestType", "2");
		assert.true(collaboration.Get_GlobalLock(), "also after the next method");
		call(A, "EndAction", "GroupActions");
		assert.true(isUnlocked(), "unlocked at the end");

		api["pluginMethod_TestStartAndThrow"] = function (isNewGroup)
		{
			if (isNewGroup)
				this["pluginMethod_StartAction"]("GroupActions");
			this.executeGroupActionsStart();
			throw new Error("test");
		};
		[false, true].forEach(function (isNewGroup)
		{
			if (!isNewGroup)
				call(A, "StartAction", "GroupActions");
			call(A, "TestStartAndThrow", isNewGroup);
			assert.true(collaboration.Get_GlobalLock(), "locked again after an unfinished paste, new group: " + isNewGroup);
			call(A, "TestType", "3");
			assert.true(collaboration.Get_GlobalLock(), "also after the next method");
			call(A, "EndAction", "GroupActions");
			assert.true(isUnlocked(), "unlocked at the end");
		});

		api["pluginMethod_TestPasteAsync"] = function ()
		{
			manager.setPluginMethodReturnAsync();
			this.executeGroupActionsStart();
		};
		call(A, "StartAction", "GroupActions");
		call(A, "TestAsync");
		call(A, "TestReturnAndThrow");
		call(A, "TestPasteAsync");
		manager.onPluginMethodReturn();
		assert.false(collaboration.Get_GlobalLock(), "an error after the result does not lock the paste that runs already");
		api.executeGroupActionsEnd();
		manager.onPluginMethodReturn();
		assert.true(collaboration.Get_GlobalLock(), "locked when it is done");
		call(A, "EndAction", "GroupActions");
		assert.true(isUnlocked(), "unlocked at the end");
	});

	QUnit.test("Replace a group inside a method", function (assert)
	{
		// InsertStreamedContent does this: the paste goes on after the method returned
		newParagraph("1");
		register(A);
		api["pluginMethod_TestRestart"] = function ()
		{
			this["pluginMethod_EndAction"]("GroupActions", "", "cancel");
			this["pluginMethod_StartAction"]("GroupActions");
			this.executeGroupActionsStart();
		};
		call(A, "StartAction", "GroupActions");
		call(A, "TestRestart");
		assert.false(collaboration.Get_GlobalLock(), "the unfinished paste may still edit");
		api.executeGroupActionsEnd();
		assert.true(collaboration.Get_GlobalLock(), "locked when it is done");
	});

	QUnit.test("Streamed content does not pull the view back to the cursor", function (assert)
	{
		newParagraph("1");
		register(A);
		const paste = api._pluginMethod_PasteHtml;
		api["pluginMethod_InsertStreamedContent"] = wordApi["pluginMethod_InsertStreamedContent"];
		api._pluginMethod_PasteHtml = function (html, callback) {callback();};

		call(A, "InsertStreamedContent", {"stable" : "a", "tail" : "b"});
		assert.true(api.isGroupActions(), "the tail is in a group");
		assert.true(logicDocument.UpdateTargetOnRecalculate, "the view follows the cursor");
		drawingDocument.IsTargetOnScreen = function () {return false;};
		logicDocument.OnUserScroll();
		call(A, "InsertStreamedContent", {"stable" : "a", "tail" : "b", "undo" : true});
		assert.false(logicDocument.UpdateTargetOnRecalculate, "the next part keeps the place the user scrolled to");
		drawingDocument.IsTargetOnScreen = function () {return true;};
		logicDocument.OnUserScroll();
		call(A, "InsertStreamedContent", {"stable" : "a", "tail" : "b", "undo" : true});
		assert.true(logicDocument.UpdateTargetOnRecalculate, "the next part follows again after the user scrolled back to the cursor");
		call(A, "InsertStreamedContent", {"stable" : "a", "tail" : "", "undo" : true});
		assert.true(isUnlocked(), "unlocked after the last part");
		assert.true(logicDocument.UpdateTargetOnRecalculate, "the view follows the cursor again");
		call(A, "InsertStreamedContent", {"stable" : "", "tail" : "b"});
		assert.true(logicDocument.UpdateTargetOnRecalculate, "also in the next stream");
		api._pluginMethod_PasteHtml = paste;
	});

	QUnit.test("Close a plugin while its call waits", function (assert)
	{
		newParagraph("1");
		register(A);
		const paste = api._pluginMethod_PasteHtml;
		let pasted;
		api["pluginMethod_InsertStreamedContent"] = wordApi["pluginMethod_InsertStreamedContent"];
		// Fonts and images load before the paste
		api._pluginMethod_PasteHtml = function (html, callback)
		{
			api.executeGroupActionsStart();
			pasted = function ()
			{
				api.executeGroupActionsEnd();
				callback();
			};
		};
		function finishPaste()
		{
			pasted(); // stable
			pasted(); // tail
		}

		[
			["closed", function () {manager.close(A);}],
			["started again", function () {manager.close(A); manager.run(A, 0, "");}],
			["disabled", function () {api.setPluginsDisabled([A]);}]
		].forEach(function (item)
		{
			manager.run(A, 0, "");
			call(A, "InsertStreamedContent", {"stable" : "a", "tail" : "b"});
			item[1]();
			finishPaste();
			assert.true(isUnlocked(), "unlocked after the paste, plugin " + item[0]);
		});
		api._pluginMethod_PasteHtml = paste;

		register(B);
		call(B, "TestAsync");
		call(B, "StartAction", "GroupActions");
		manager.close(B);
		manager.onPluginMethodReturn();
		assert.true(isUnlocked(), "a group that was still waiting to start does not stay open");
	});

	QUnit.test("Undo a group while editing together", function (assert)
	{
		const p = newParagraph("1");
		register(A);
		AscTest.StartCollaboration();
		call(A, "StartAction", "GroupActions");
		call(A, "TestType", "2");
		call(A, "TestType", "3");
		call(A, "EndAction", "GroupActions");
		assert.strictEqual(AscTest.GetParagraphText(p), "123");
		assert.true(isUnlocked(), "unlocked");
		logicDocument.Document_Undo();
		assert.strictEqual(AscTest.GetParagraphText(p), "1", "one undo");
		AscTest.EndCollaboration();
	});

	QUnit.test("Close a plugin in the middle of a group", function (assert)
	{
		const p = newParagraph("1");
		register(A);
		register(B);
		call(A, "StartAction", "GroupActions", {"lockScroll" : true});
		call(A, "StartAction", "GroupActions");
		call(A, "TestType", "2");
		drawingDocument.IsTargetOnScreen = function () {return false;};
		logicDocument.OnUserScroll();
		manager.close(B);
		assert.true(api.isGroupActions(), "closing another plugin does not end it");
		manager.close(A);
		assert.true(isUnlocked(), "unlocked");
		assert.false(api.isLockScrollToTarget, "scrolling is free");
		assert.true(logicDocument.UpdateTargetOnRecalculate, "the view follows the cursor again");
		assert.strictEqual(AscTest.GetParagraphText(p), "12", "the changes stay");
		logicDocument.Document_Undo();
		assert.strictEqual(AscTest.GetParagraphText(p), "1", "as one undo step");

		manager.run(A, 0, "");
		manager.run(B, 0, "");
		call(B, "StartAction", "GroupActions");
		call(A, "StartAction", "GroupActions");
		call(A, "EndAction", "GroupActions");
		manager.close(A);
		assert.true(api.isGroupActions(), "a finished group is not ended again");
		call(B, "EndAction", "GroupActions");
		assert.true(isUnlocked(), "unlocked");
	});

	QUnit.test("lockScroll holds for the whole group", function (assert)
	{
		newParagraph("1");
		register(A);
		call(A, "StartAction", "GroupActions", {"lockScroll" : true});
		assert.true(api.isLockScrollToTarget, "locked");
		AscCommon.executeNoScroll(function () {}, logicDocument, null, []);
		assert.true(api.isLockScrollToTarget, "still locked after an inner lock ends");
		call(A, "EndAction", "GroupActions");
		assert.false(api.isLockScrollToTarget, "released at the end");
	});

	QUnit.test("Scrolling to the cursor at the end", function (assert)
	{
		newParagraph("1");
		register(A);
		let count = 0;
		drawingDocument.scrollToTarget = function () {++count;};
		function run(pr, isScrolledAway)
		{
			call(A, "StartAction", "GroupActions");
			drawingDocument.IsTargetOnScreen = function () {return !isScrolledAway;};
			logicDocument.OnUserScroll();
			count = 0;
			call(A, "EndAction", "GroupActions", pr);
			return count > 0;
		}
		assert.true(run(undefined, false), "end");
		assert.false(run({"scrollToTarget" : false}, false), "end without scrolling");
		assert.false(run(undefined, true), "end after the user scrolled away");
		assert.true(run({"cancel" : true}, false), "cancel");
		assert.false(run({"cancel" : true, "scrollToTarget" : false}, false), "cancel without scrolling");
		assert.false(run({"cancel" : true}, true), "cancel after the user scrolled away");
		drawingDocument.scrollToTarget = function () {};
	});

	QUnit.test("keepSelection", function (assert)
	{
		const p = newParagraph("abcdef");
		register(A);
		api["pluginMethod_TestSelected"] = function () {return logicDocument.GetSelectedText();};
		AscTest.SelectParagraphRange(p, 2, 4);
		call(A, "StartAction", "GroupActions", {"keepSelection" : true});
		sent = [];
		call(A, "TestSelected");
		assert.strictEqual(sent[0][2], "cd", "the selection is still there during the group");
		api["pluginMethod_TestInsertAbove"] = function ()
		{
			logicDocument.StartAction(0);
			const above = AscTest.CreateParagraph();
			logicDocument.AddToContent(0, above);
			AscTest.AddTextToParagraph(above, "above");
			logicDocument.RemoveSelection();
			above.SetThisElementCurrent();
			logicDocument.FinalizeAction();
		};
		call(A, "TestInsertAbove");
		logicDocument.CollaborativeEditing.Clear_DocumentPositions();
		call(A, "EndAction", "GroupActions");
		assert.strictEqual(logicDocument.GetSelectedText(), "cd", "back at the end");

		call(A, "StartAction", "GroupActions", {"keepSelection" : true});
		call(A, "TestInsertAbove");
		call(A, "EndAction", "GroupActions", {"cancel" : true});
		assert.strictEqual(logicDocument.GetSelectedText(), "cd", "back after a cancel");
	});
});
