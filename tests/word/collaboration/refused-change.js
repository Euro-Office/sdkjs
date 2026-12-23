/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

$(function () {

	const logicDocument = AscTest.CreateLogicDocument();
	const collaboration = AscCommon.CollaborativeEditing;
	const history       = AscCommon.History;

	AscTest.Editor.frameManager = {
		endLoadChartEditor : function() {},
		endLoadOleEditor   : function() {}
	};
	AscTest.Editor.asc_OnBookmarksUpdate = function() {};

	let isMath = false;

	function createRun(text, isBold)
	{
		let run = new AscWord.CRun(undefined, isMath);
		run.AddText(text);
		if (isBold)
			run.SetBold(true);
		return run;
	}
	function getText(container)
	{
		return container.Content.map(function(item) {
			return item.GetText ? item.GetText() : "";
		}).join("");
	}
	/**
	 * Fill the container with "x bcdefg more", where "de" is bold, and share it with the other users
	 */
	function fill(container)
	{
		container.Remove_FromContent(0, container.Content.length);
		["x ", "bc", "de", "fg", " more"].forEach(function(text, index) {
			container.Add_ToContent(index, createRun(text, "de" === text));
		});
	}
	function createContainer(type)
	{
		AscTest.ClearDocument();
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		isMath = "equation" === type;

		let container = p;
		if ("hyperlink" === type)
			container = new ParaHyperlink();
		else if ("contentControl" === type)
			container = new AscWord.CInlineLevelSdt();
		else if ("field" === type)
			container = new ParaField(AscWord.fieldtype_MERGEFIELD, ["Name"], []);

		if (isMath)
		{
			let math = new AscWord.ParaMath();
			p.AddToContent(0, math);
			math.SetParagraph(p);
			container = math.Root;
		}
		else if (container !== p)
		{
			p.AddToContent(0, container);
			container.SetParagraph(p);
		}

		fill(container);
		AscTest.StartCollaboration();
		return container;
	}
	function change(action)
	{
		logicDocument.StartAction(AscDFH.historydescription_Document_AddText);
		action();
		logicDocument.FinalizeAction();
	}
	function undo()
	{
		logicDocument.Document_Undo();
	}
	/**
	 * Get the changes as another user would send them. Nothing is left of them here
	 */
	function recordForeign(action)
	{
		change(action);
		let result = history.Points[history.Index].Items.map(function(item) {
			let foreign = new AscCommon.CCollaborativeChanges();
			foreign.Set_FromUndoRedo(item.Class, item.Data, item.Binary);
			return foreign;
		});
		undo();
		history.Clear_Redo();
		collaboration.Clear_DCChanges();
		return result;
	}
	function receive(changes)
	{
		changes.forEach(function(foreign) {
			collaboration.Add_Changes(foreign);
		});
		collaboration.Apply_OtherChanges();
	}
	function refuseLastChange()
	{
		collaboration.Set_GlobalLock(true);
		collaboration.OnCallback_AskLock({"error" : true});
	}
	function replace(container, text)
	{
		return function()
		{
			container.Remove_FromContent(1, 3);
			container.Add_ToContent(1, createRun(text));
		};
	}

	QUnit.module("Co-editing: refused changes", {
		afterEach : function()
		{
			AscTest.EndCollaboration();
			collaboration.Clear();
			history.Clear();
		}
	});

	["paragraph", "hyperlink", "contentControl", "field", "equation"].forEach(function(type)
	{
		QUnit.test("Refused change: " + type, function(assert)
		{
			let container = createContainer(type);
			let foreign   = recordForeign(replace(container, "AAA"));
			assert.strictEqual(getText(container), "x bcdefg more", "Check the text before the changes");

			change(replace(container, "BBB"));
			assert.strictEqual(getText(container), "x BBB more", "Check the text after our change");

			refuseLastChange();
			assert.strictEqual(getText(container), "x bcdefg more", "Check the text after our change is refused");
			assert.strictEqual(container.m_oContentChanges.m_aChanges.length, 0, "Nothing must be left of the refused change");

			receive(foreign);
			assert.strictEqual(getText(container), "x AAA more", "Check the text after the change of the other user");
		});

		QUnit.test("Undo and redo before the changes of the other user: " + type, function(assert)
		{
			let container = createContainer(type);
			let foreign   = recordForeign(replace(container, "AAA"));

			change(replace(container, "BBB"));
			undo();
			logicDocument.Document_Redo();
			assert.strictEqual(getText(container), "x BBB more", "Check the text after redo");
			assert.strictEqual(container.m_oContentChanges.m_aChanges.length, 2, "Both changes must be tracked again");

			receive(foreign);
			let text = getText(container);
			assert.true("x AAABBB more" === text || "x BBBAAA more" === text, "Both texts are kept and the old text is removed once: " + text);
		});
	});

	QUnit.test("Typing over a selection in a content control", function(assert)
	{
		let contentControl = createContainer("contentControl");
		let p              = contentControl.GetParagraph();

		function typeOver(text)
		{
			AscTest.SelectParagraphRange(p, 2, 8);
			assert.strictEqual(logicDocument.GetSelectedText(), "bcdefg", "Check the selected text");
			logicDocument.EnterText(text);
		}

		let foreign = recordForeign(function() {typeOver("AAA");});
		change(function() {typeOver("BBB");});
		assert.strictEqual(getText(contentControl), "x BBB more", "Check the text after our change");

		refuseLastChange();
		receive(foreign);
		assert.strictEqual(getText(contentControl), "x AAA more", "Check the text after the change of the other user");
	});
});
