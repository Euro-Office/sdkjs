/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {

	let logicDocument = AscTest.CreateLogicDocument();
	AscTest.Editor.WordControl.m_oDrawingDocument.m_oLogicDocument = logicDocument;
	AscTest.Editor.WordControl.m_oLogicDocument = logicDocument;
	AscCommon.g_font_loader.CheckFontsNeedLoading = function () {};

	function CreateTextBox(w, h)
	{
		let shapeTrack = new AscFormat.NewShapeTrack("rect", 0, 0, logicDocument.theme, null, null, null, 0);
		shapeTrack.track({}, w, h);
		let shape = shapeTrack.getShape(true, logicDocument.GetDrawingDocument(), null);
		shape.setBDeleted(false);
		shape.createTextBoxContent();
		shape.textBoxContent.LogicDocument  = logicDocument;
		shape.textBoxContent.DrawingObjects = logicDocument.DrawingObjects;
		shape.textBoxContent.GetElement(0).LogicDocument = logicDocument;

		let drawing = new ParaDrawing(w, h, null, logicDocument.GetDrawingDocument(), logicDocument, null);
		shape.setParent(drawing);
		drawing.Set_GraphicObject(shape);
		drawing.Set_DrawingType(drawing_Anchor);
		drawing.Set_WrappingType(WRAPPING_TYPE_SQUARE);
		drawing.Set_PositionH(Asc.c_oAscRelativeFromH.Page, false, 100);
		drawing.Set_PositionV(Asc.c_oAscRelativeFromV.Page, false, 100);
		return drawing;
	}

	// one body paragraph with text and an anchored text box
	function setup(boxText)
	{
		AscTest.ClearDocument();
		let paragraph = AscTest.CreateParagraph();
		logicDocument.PushToContent(paragraph);
		AscTest.AddTextToParagraph(paragraph, "Body");

		let textBox = CreateTextBox(50, 30);
		if (boxText)
			AscTest.AddTextToParagraph(textBox.GraphicObj.textBoxContent.GetElement(0), boxText);

		let run = new AscWord.CRun();
		paragraph.AddToContentToEnd(run);
		run.AddToContent(0, textBox);
		AscTest.Recalculate();
		return {paragraph : paragraph, shape : textBox.GraphicObj};
	}

	// the frame is selected, no cursor inside the box
	function selectFrame(shape)
	{
		logicDocument.RemoveSelection();
		shape.Set_CurrentElement(false, 0, true);
	}

	function pasteText(text, callback)
	{
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Text, text, undefined, undefined, undefined, callback);
	}

	function boxText(shape)
	{
		let content = shape.textBoxContent;
		let result = [];
		for (let i = 0; i < content.GetElementsCount(); ++i)
			result.push(AscTest.GetParagraphText(content.GetElement(i)));
		return result.join("|");
	}

	QUnit.module("Paste into a text box selected as an object");

	QUnit.test("Frame selected: the text goes into the empty text box", function (assert)
	{
		let s = setup();
		selectFrame(s.shape);
		assert.strictEqual(logicDocument.DrawingObjects.getTargetDocContent(), null, "only the frame is selected");

		let done = assert.async();
		pasteText("Pasted", function (success)
		{
			assert.ok(success, "paste succeeded");
			assert.strictEqual(boxText(s.shape), "Pasted", "the text is in the text box");
			assert.strictEqual(logicDocument.GetElementsCount(), 1, "no paragraph was added to the body");
			assert.strictEqual(AscTest.GetParagraphText(s.paragraph), "Body", "the body paragraph is unchanged");
			assert.strictEqual(logicDocument.DrawingObjects.getTargetDocContent(), s.shape.textBoxContent, "the cursor is in the text box");
			done();
		});
	});

	QUnit.test("Frame selected: the text is added after the text already in the box", function (assert)
	{
		let s = setup("Box ");
		selectFrame(s.shape);

		let done = assert.async();
		pasteText("Pasted", function ()
		{
			assert.strictEqual(boxText(s.shape), "Box Pasted", "the text is added at the end of the box");
			assert.strictEqual(AscTest.GetParagraphText(s.paragraph), "Body", "the body paragraph is unchanged");
			done();
		});
	});

	QUnit.test("Frame selected: two paragraphs stay inside the box", function (assert)
	{
		let s = setup();
		selectFrame(s.shape);

		let done = assert.async();
		pasteText("One\r\nTwo", function ()
		{
			assert.strictEqual(boxText(s.shape), "One|Two", "both paragraphs are in the text box");
			assert.strictEqual(logicDocument.GetElementsCount(), 1, "no paragraph was added to the body");
			done();
		});
	});

	QUnit.test("Cursor inside the box: paste works as before", function (assert)
	{
		let s = setup("AB");
		let content = s.shape.textBoxContent;
		s.shape.Set_CurrentElement(false, 0);
		content.MoveCursorToStartPos(false);
		content.MoveCursorRight(false, false);

		let done = assert.async();
		pasteText("x", function ()
		{
			assert.strictEqual(boxText(s.shape), "AxB", "the text is pasted at the cursor");
			assert.strictEqual(AscTest.GetParagraphText(s.paragraph), "Body", "the body paragraph is unchanged");
			done();
		});
	});

	QUnit.test("Content with a shape is not put into the box", function (assert)
	{
		let s = setup();
		selectFrame(s.shape);

		let processor = new AscCommon.PasteProcessor(AscTest.Editor, true, true, false);
		processor._rememberSelectedTextShape();
		assert.strictEqual(processor.pasteTextShape, s.shape, "the selected text box is remembered");

		let paragraph = AscTest.CreateParagraph();
		let run = new AscWord.CRun();
		paragraph.AddToContentToEnd(run);
		run.AddToContent(0, CreateTextBox(20, 20));
		processor.aContent = [paragraph];
		let target = processor.oDocument;
		processor._enterRememberedTextShape();
		assert.strictEqual(processor.oDocument, target, "the paste target stays the document");
		assert.strictEqual(logicDocument.DrawingObjects.getTargetDocContent(), null, "the cursor is not moved into the box");
	});
});
