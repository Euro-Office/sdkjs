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

	QUnit.test("Delete marks paragraphs in every part of the document when changes are tracked", function (assert)
	{
		const doc = Api.GetDocument();
		const body = addParagraph("body");

		const table = Api.CreateTable(2, 2);
		table.Table.DrawingDocument = AscTest.DrawingDocument;
		doc.Push(table);
		const outerSdt = Api.CreateBlockLvlSdt();
		const innerSdt = Api.CreateBlockLvlSdt();
		doc.Push(outerSdt);
		outerSdt.GetContent().AddElement(0, innerSdt);
		const shape = addShape(body);
		AscTest.MoveCursorToParagraph(body.Paragraph, false);

		const contents = {
			"table cell"             : table.GetRow(0).GetCell(0).GetContent(),
			"nested content control" : innerSdt.GetContent(),
			"shape"                  : shape.GetContent(),
			"footnote"               : doc.AddFootnote(),
			"header"                 : doc.GetFinalSection().GetHeader("default", true)
		};
		const paragraphs = {};
		for (const name in contents)
		{
			paragraphs[name] = Api.CreateParagraph();
			paragraphs[name].AddText(name);
			contents[name].AddElement(0, paragraphs[name]);
		}
		contents["footnote"].MoveCursorToNoteReference();
		body.GetRange(0, 2).Select();
		assert.strictEqual(doc.Document.GetSelectedText(), "bo", "Selection before the deletion");

		AscTest.SetTrackRevisions(true);
		for (const name in contents)
		{
			const count = contents[name].GetElementsCount();
			assert.strictEqual(paragraphs[name].Delete(), true, "Delete in " + name);
			assert.strictEqual(contents[name].GetElementsCount(), count, "Paragraph stays in " + name);
			assert.strictEqual(paragraphs[name].Paragraph.GetReviewType(), reviewtype_Remove, "Paragraph is marked in " + name);
		}
		assert.strictEqual(doc.Document.GetSelectedText(), "bo", "Selection is kept");
	});

	QUnit.test("Pages of a range without an earlier recalculation", function (assert)
	{
		addParagraph("first").AddPageBreak();
		const range = addParagraph("second").GetRange();
		assert.strictEqual(range.GetStartPage(), 1, "Start page");
		assert.strictEqual(range.GetEndPage(), 1, "End page");
	});

	QUnit.test("MoveCursorToNoteReference", function (assert)
	{
		const doc = Api.GetDocument();
		const paragraph = addParagraph("text");
		addParagraph("other");
		AscTest.MoveCursorToParagraph(paragraph.Paragraph, false);
		const note = doc.AddFootnote();

		assert.strictEqual(note.MoveCursorToNoteReference(true), true, "Before the reference");
		assert.strictEqual(doc.Document.GetCurrentParagraph(), paragraph.Paragraph, "Cursor is in the main text");
		const before = paragraph.Paragraph.Get_ParaContentPos(false);
		assert.strictEqual(note.MoveCursorToNoteReference(), true, "After the reference by default");
		assert.ok(paragraph.Paragraph.Get_ParaContentPos(false).Compare(before) > 0, "Cursor moved behind the reference");

		paragraph.Delete();
		assert.strictEqual(note.MoveCursorToNoteReference(true), false, "Reference is deleted");
		assert.strictEqual(shapeContentMoveResult(), false, "Not a note");

		function shapeContentMoveResult()
		{
			return addShape(addParagraph("shape")).GetContent().MoveCursorToNoteReference();
		}
	});

	QUnit.test("SetTrackRevisions updates the interface", function (assert)
	{
		let callCount = 0;
		AscTest.Editor.sync_OnTrackRevisionsChange = function() {++callCount;};
		Api.GetDocument().SetTrackRevisions(true);
		Api.GetDocument().SetTrackRevisions(false);
		assert.strictEqual(callCount, 2, "Editor is told about both changes");
	});

	QUnit.test("GetRange of a run", function (assert)
	{
		const paragraph = Api.CreateParagraph();
		const run = paragraph.AddText("hello");
		assert.throws(function() {run.GetRange(0, 2);}, /attached/, "Run outside the document");
		Api.GetDocument().Push(paragraph);
		assert.strictEqual(run.GetRange(0, 2).GetText(), "he", "Run in the document");
	});

	QUnit.test("Relative sizes and positions from the inside and outside margin", function (assert)
	{
		const shape = addShape(addParagraph("text"));
		const paraDrawing = shape.getParaDrawing();
		[["insideMargin", "InsideMargin"], ["outsideMargin", "OutsideMargin"]].forEach(function(item)
		{
			const relH = Asc.c_oAscRelativeFromH[item[1]];
			const relV = Asc.c_oAscRelativeFromV[item[1]];
			shape.SetRelativeWidth(item[0], 50);
			shape.SetRelativeHeight(item[0], 50);
			shape.SetHorPosition(item[0], 0);
			shape.SetVerPosition(item[0], 0);
			assert.strictEqual(paraDrawing.SizeRelH.RelativeFrom, AscFormat.ConvertRelPositionHToRelSize(relH), item[0] + " width");
			assert.strictEqual(paraDrawing.SizeRelV.RelativeFrom, AscFormat.ConvertRelPositionVToRelSize(relV), item[0] + " height");
			assert.strictEqual(paraDrawing.PositionH.RelativeFrom, relH, item[0] + " horizontal position");
			assert.strictEqual(paraDrawing.PositionV.RelativeFrom, relV, item[0] + " vertical position");
		});
	});

	QUnit.test("CreateStyle and GetStyle", function (assert)
	{
		const doc = Api.GetDocument();
		const style = doc.CreateStyle("Existing style");
		style.GetTextPr().SetBold(true);
		assert.strictEqual(doc.CreateStyle("Existing style").Style, style.Style, "CreateStyle returns the existing style");
		assert.strictEqual(doc.GetStyle("Existing style").GetTextPr().GetBold(), true, "The existing style keeps its formatting");
		assert.strictEqual(doc.GetStyle("No such style"), null, "GetStyle returns null for an unknown name");
	});

	QUnit.test("CreateStyle with the name of a style of another type", function (assert)
	{
		const doc = Api.GetDocument();
		const paraStyle = doc.CreateStyle("Shared name");
		const derived   = doc.CreateStyle("Derived from shared name");
		derived.SetBasedOn(paraStyle);

		const tableStyle = doc.CreateStyle("Shared name", "table");
		assert.strictEqual(tableStyle.GetType(), "table", "Style has the requested type");
		assert.strictEqual(countStyles("Shared name"), 1, "Style of the other type is replaced");
		assert.strictEqual(derived.Style.GetBasedOn(), tableStyle.Style.GetId(), "References are kept");
		assert.strictEqual(Api.CreateTable(2, 2).SetStyle(tableStyle), true, "Table accepts the style");
		assert.strictEqual(doc.CreateStyle("Shared name", "table").Style, tableStyle.Style, "Same type: existing style");
	});

	QUnit.test("Tag color of a content control is one undo step", function (assert)
	{
		const doc = Api.GetDocument();
		const sdt = Api.CreateBlockLvlSdt();
		doc.Push(sdt);
		AscTest.StartAction();
		sdt.SetColor(Api.RGB(1, 2, 3));
		AscTest.EndAction();
		AscCommon.History.Undo();
		assert.strictEqual(sdt.GetColor(), null, "Undo");
		AscCommon.History.Redo();
		assert.equalRgb(sdt.GetColor(), {r : 1, g : 2, b : 3}, "Redo");
	});

	QUnit.test("ToJSON writes complex fields the document has not collected yet", function (assert)
	{
		// As after opening a file: the field is only in the text of the runs
		const logicDocument = AscTest.GetLogicDocument();
		const run = new AscWord.Run();
		run.AddToContent(-1, new ParaFieldChar(fldchartype_Begin, logicDocument));
		run.AddInstrText("PAGE");
		run.AddToContent(-1, new ParaFieldChar(fldchartype_Separate, logicDocument));
		run.AddText("1");
		run.AddToContent(-1, new ParaFieldChar(fldchartype_End, logicDocument));
		addParagraph().Paragraph.AddToContent(0, run);

		const json = Api.GetDocument().ToJSON();
		["begin", "separate", "end"].forEach(function(type)
		{
			assert.ok(json.indexOf('"fldCharType":"' + type + '"') !== -1, "Field character: " + type);
		});
		assert.ok(json.indexOf("PAGE") !== -1, "Field instruction");
	});
});
