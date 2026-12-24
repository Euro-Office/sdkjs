/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

$(function ()
{
	const Api = AscBuilder.Word.Api;
	const editorState = {};

	QUnit.module("Fixes on top of the upstream 9.4 JS API", {
		beforeEach : function()
		{
			const editor = AscTest.Editor;
			const logicDocument = AscTest.GetLogicDocument();
			const footnotes = logicDocument.Footnotes;
			editorState.isDocumentEditor = editor.isDocumentEditor;
			editorState.onTrackRevisions = editor.sync_OnTrackRevisionsChange;
			editorState.footnotesLogicDocument = footnotes.LogicDocument;

			// As in the real editor: notes and shape texts get the document they belong to
			editor.isDocumentEditor = true;
			footnotes.LogicDocument = logicDocument;
			AscTest.DrawingDocument.Set_RulerState_Columns = function() {};
			logicDocument.AddToContent(0, new AscWord.Paragraph());
		},
		afterEach : function()
		{
			const editor = AscTest.Editor;
			editor.isDocumentEditor = editorState.isDocumentEditor;
			editor.sync_OnTrackRevisionsChange = editorState.onTrackRevisions;
			AscTest.GetLogicDocument().Footnotes.LogicDocument = editorState.footnotesLogicDocument;
		}
	});

	function addParagraph(text)
	{
		const paragraph = Api.CreateParagraph();
		if (text)
			paragraph.AddText(text);
		Api.GetDocument().Push(paragraph);
		return paragraph;
	}
	function addShape(paragraph)
	{
		const shape = Api.CreateShape("rect", 3600000, 3600000, Api.CreateNoFill(), Api.CreateStroke(0, Api.CreateNoFill()));
		paragraph.AddDrawing(shape);
		return shape;
	}
	function getStyles()
	{
		return AscTest.GetLogicDocument().GetStyles();
	}
	function countStyles(name)
	{
		return getStyles().GetAllStyles().filter(function(style) {return style.GetName() === name;}).length;
	}
	function getClassTypes(drawings)
	{
		return drawings.map(function(drawing) {return drawing.GetClassType();});
	}

	QUnit.test("FromJSON keeps the style of a paragraph and a run", function (assert)
	{
		const doc = Api.GetDocument();
		const paraStyle = doc.CreateStyle("JSON plain paragraph");
		const runStyle  = doc.CreateStyle("JSON plain run", "run");
		const paragraph = addParagraph();
		paragraph.AddText("text").SetStyle(runStyle);
		paragraph.SetStyle(paraStyle);
		const json = paragraph.ToJSON(true, true);

		let result = Api.FromJSON(json);
		assert.strictEqual(result.GetStyle().GetName(), "JSON plain paragraph", "Existing paragraph style");
		assert.strictEqual(result.GetElement(0).GetTextPr().GetStyle().GetName(), "JSON plain run", "Existing run style");
		assert.strictEqual(countStyles("JSON plain paragraph"), 1, "No copy of the existing style");

		getStyles().Remove(paraStyle.Style.GetId());
		getStyles().Remove(runStyle.Style.GetId());
		result = Api.FromJSON(json);
		assert.strictEqual(result.GetStyle().GetName(), "JSON plain paragraph", "Paragraph style the document doesn't have");
		assert.strictEqual(result.GetElement(0).GetTextPr().GetStyle().GetName(), "JSON plain run", "Run style the document doesn't have");
	});

	QUnit.test("FromJSON uses the matching style of the document", function (assert)
	{
		const doc = Api.GetDocument();
		const base  = doc.CreateStyle("JSON base");
		const style = doc.CreateStyle("JSON derived");
		style.SetBasedOn(base);
		style.GetTextPr().SetBold(true);
		const paragraph = addParagraph("text");
		paragraph.SetStyle(style);

		// Another document has other ids
		const json = paragraph.ToJSON(false, true)
			.split('"' + style.Style.GetId() + '"').join('"other-derived"')
			.split('"' + base.Style.GetId() + '"').join('"other-base"');
		assert.strictEqual(Api.FromJSON(json).GetStyle().Style, style.Style, "Same look: style of the document");

		style.GetTextPr().SetItalic(true);
		const result = Api.FromJSON(json).GetStyle();
		assert.notStrictEqual(result.Style, style.Style, "Other look: own style");
		assert.strictEqual(result.GetName(), "JSON derived", "Own style keeps the name");
	});

	QUnit.test("FromJSON with styles that refer to themselves or to each other", function (assert)
	{
		const doc = Api.GetDocument();
		const question = doc.CreateStyle("JSON question");
		const answer   = doc.CreateStyle("JSON answer");
		const self     = doc.CreateStyle("JSON self");
		question.Style.SetNext(answer.Style.GetId());
		answer.Style.SetNext(question.Style.GetId());
		self.Style.SetNext(self.Style.GetId());

		[question, self].forEach(function(style)
		{
			const paragraph = addParagraph("text");
			paragraph.SetStyle(style);
			const json = paragraph.ToJSON(false, true);
			style.GetTextPr().SetBold(true);
			assert.strictEqual(Api.FromJSON(json).GetStyle().GetName(), style.GetName(), style.GetName());
		});
	});

	QUnit.test("ToJSON writes the numbering a style uses", function (assert)
	{
		const doc = Api.GetDocument();
		const style = doc.CreateStyle("JSON numbered");
		style.Style.SetNumPr(doc.CreateNumbering("numbered").Num.GetId(), 0);

		const blockSdt = Api.CreateBlockLvlSdt();
		doc.Push(blockSdt);
		const paragraph = Api.CreateParagraph();
		paragraph.SetStyle(style);
		blockSdt.GetContent().AddElement(0, paragraph);

		assert.ok(JSON.parse(paragraph.ToJSON(true, true))["numbering"], "Paragraph");
		assert.ok(JSON.parse(blockSdt.ToJSON(true, true))["numbering"], "Block content control");
		assert.ok(JSON.parse(blockSdt.GetContent().ToJSON(true, true))["numbering"], "Document content");
		assert.ok(JSON.parse(doc.ToJSON(false, false, false, false, true, true))["numbering"], "Document");
	});

	QUnit.test("Selected drawings keep connectors and locked canvases", function (assert)
	{
		const doc = Api.GetDocument();
		const paragraph = addParagraph("text");
		addShape(paragraph);
		const paraDrawing = addShape(paragraph).getParaDrawing();

		function getSelected(graphicObject)
		{
			graphicObject.setParent(paraDrawing);
			paraDrawing.Set_GraphicObject(graphicObject);
			doc.Document.RemoveSelection();
			paragraph.Select();
			return getClassTypes(doc.GetSelectedDrawings());
		}

		const connector = new AscFormat.CConnectionShape();
		connector.setSpPr(new AscFormat.CSpPr());
		connector.spPr.setParent(connector);
		assert.deepEqual(getSelected(connector), ["shape", "shape"], "Shape and connector");
		assert.deepEqual(getClassTypes(doc.GetAllDrawingObjects()), ["shape", "shape"], "All drawings of the document");
		assert.deepEqual(getSelected(new AscFormat.CGroupShape()), ["shape", "group"], "Shape and group");
		assert.deepEqual(getSelected(new AscFormat.CLockedCanvas()), ["shape", "drawing"], "Shape and locked canvas");
	});

	QUnit.test("Compare and merge accept calls with and without the editor", function (assert)
	{
		const editor = AscTest.Editor;
		const file = {
			"GetImageMap" : function() {return {};},
			"GetBinary"   : function() {throw "read the file";}
		};
		try
		{
			["CompareDocuments", "mergeDocuments"].forEach(function(name)
			{
				[[file], [Api, file], [editor, file]].forEach(function(args)
				{
					assert.throws(function() {AscCommonWord[name].apply(null, args);}, /read the file/, name + " with " + args.length + " arguments");
				});
			});
			assert.throws(function() {Api.CompareDocuments(file);}, /read the file/, "Api.CompareDocuments");
			assert.throws(function() {Api.MergeDocuments(file);}, /read the file/, "Api.MergeDocuments");
		}
		finally
		{
			editor.insertDocumentUrlsData = null;
		}
	});
});
