/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	window["NATIVE_EDITOR_ENJINE_SYNC_RECALC"] = true;
	let logicDocument = AscTest.CreateLogicDocument();
	let drawingDocument = logicDocument.DrawingDocument;
	["UpdateTableRuler", "LockCursorTypeCur", "UnlockCursorType", "LockCursorType", "EndTrackTable", "StartTrackTable", "IsMobileVersion", "TargetStart", "MultiplyTargetTransform", "UpdateTargetTransform"].forEach(function(name)
	{
		if (!drawingDocument[name])
			drawingDocument[name] = function(){ return false; };
	});

	const LEFT = 37, UP = 38, RIGHT = 39, DOWN = 40;

	function rotation(angle)
	{
		let m = new AscCommon.CMatrix();
		global_MatrixTransformer.RotateRadAppend(m, angle);
		global_MatrixTransformer.TranslateAppend(m, 50, 70);
		return m;
	}

	// A table with "ABC" in the first cell, the cell turned to the given text direction; the cursor before "A"
	function setup(textDirection)
	{
		AscTest.ClearDocument();
		let table = AscTest.CreateTable(2, 2);
		logicDocument.PushToContent(table);
		let cell = table.GetRow(0).GetCell(0);
		let paragraph = cell.GetContent().GetElement(0);
		AscTest.AddTextToParagraph(paragraph, "ABC");
		let second = AscTest.CreateParagraph();
		AscTest.AddTextToParagraph(second, "DEF");
		cell.GetContent().AddToContent(1, second);
		cell.Set_TextDirection(textDirection);
		AscTest.Recalculate();

		paragraph.SetThisElementCurrent();
		paragraph.MoveCursorToStartPos();
		return paragraph;
	}

	function pressShiftArrow(keyCode)
	{
		let e = global_mouseEvent;
		e.KeyCode  = keyCode;
		e.ShiftKey = true;
		e.CtrlKey  = false;
		e.AltKey   = false;
		logicDocument.OnKeyDown(e);
		e.ShiftKey = false;
		return logicDocument.GetSelectedText();
	}

	QUnit.module("Arrow keys and mouse pointer in turned text");

	QUnit.test("Arrow keys follow the screen for a turned text", function (assert)
	{
		let none = AscWord.GetArrowKeyCodeForTransform;
		assert.strictEqual(none(UP, null), UP, "no transform: unchanged");
		assert.strictEqual(none(UP, rotation(0)), UP, "horizontal text: unchanged");
		assert.strictEqual(none(LEFT, rotation(0)), LEFT, "horizontal text: unchanged");
		assert.strictEqual(none(13, rotation(Math.PI / 2)), 13, "other keys: unchanged");

		// the line runs along (sx, shy); for these rotations the text runs from bottom to top / top to bottom
		let btlr = rotation(Math.PI / 2);
		let up   = btlr.shy < 0 ? RIGHT : LEFT;
		assert.strictEqual(none(UP, btlr), up, "quarter turn: Up moves along the line");
		assert.strictEqual(none(DOWN, btlr), up === RIGHT ? LEFT : RIGHT, "quarter turn: Down moves the other way");
		assert.strictEqual(none(LEFT, btlr) === UP || none(LEFT, btlr) === DOWN, true, "quarter turn: Left moves across lines");

		assert.strictEqual(none(UP, rotation(Math.PI)), DOWN, "upside down: Up is Down in the text");
		assert.strictEqual(none(LEFT, rotation(Math.PI)), RIGHT, "upside down: Left is Right in the text");
		assert.strictEqual(none(UP, rotation(Math.PI / 8)), UP, "slightly turned: unchanged");
	});

	QUnit.test("Vertical text is detected", function (assert)
	{
		assert.false(AscWord.IsVerticalTextTransform(null), "no transform");
		assert.false(AscWord.IsVerticalTextTransform(rotation(0)), "horizontal");
		assert.true(AscWord.IsVerticalTextTransform(rotation(Math.PI / 2)), "a quarter turn");
		assert.true(AscWord.IsVerticalTextTransform(rotation(-Math.PI / 2)), "a quarter turn the other way");
		assert.false(AscWord.IsVerticalTextTransform(rotation(Math.PI)), "upside down");
	});

	QUnit.test("Bottom to top cell: Up moves forward in the text", function (assert)
	{
		setup(textdirection_BTLR);
		assert.strictEqual(logicDocument.GetArrowKeyCodeForTextDirection(UP), RIGHT, "Up is Right in the text");
		assert.strictEqual(logicDocument.GetArrowKeyCodeForTextDirection(DOWN), LEFT, "Down is Left in the text");
		assert.strictEqual(pressShiftArrow(UP), "A", "Shift+Up selects the first letter");
		assert.strictEqual(pressShiftArrow(UP), "AB", "Shift+Up again selects the second one");
		assert.strictEqual(pressShiftArrow(DOWN), "A", "Shift+Down goes back");
	});

	QUnit.test("Top to bottom cell: Down moves forward in the text", function (assert)
	{
		setup(textdirection_TBRL);
		assert.strictEqual(logicDocument.GetArrowKeyCodeForTextDirection(DOWN), RIGHT, "Down is Right in the text");
		assert.strictEqual(logicDocument.GetArrowKeyCodeForTextDirection(UP), LEFT, "Up is Left in the text");
		assert.strictEqual(pressShiftArrow(DOWN), "A", "Shift+Down selects the first letter");
	});

	function pressArrow(keyCode)
	{
		let e = global_mouseEvent;
		e.KeyCode  = keyCode;
		e.ShiftKey = false;
		e.CtrlKey  = false;
		e.AltKey   = false;
		logicDocument.OnKeyDown(e);
		let paragraph = logicDocument.GetCurrentParagraph(true);
		return paragraph ? AscTest.GetParagraphText(paragraph) : null;
	}

	QUnit.test("Turned cells: the arrows across the text go to the next and previous line", function (assert)
	{
		setup(textdirection_BTLR);
		assert.strictEqual(pressArrow(RIGHT), "DEF", "bottom to top: Right goes to the second line (it is right of the first)");
		assert.strictEqual(pressArrow(LEFT), "ABC", "bottom to top: Left goes back to the first line");

		setup(textdirection_TBRL);
		assert.strictEqual(pressArrow(LEFT), "DEF", "top to bottom: Left goes to the second line (it is left of the first)");
		assert.strictEqual(pressArrow(RIGHT), "ABC", "top to bottom: Right goes back to the first line");
	});

	// "ABC" / "DEF" in the first cell, "GHI" in the cell beside it and "XYZ" in the cell below, all turned the same way
	function setupRow(textDirection)
	{
		let first = setup(textDirection);
		let table = logicDocument.GetElement(0);
		let side  = table.GetRow(0).GetCell(1);
		AscTest.AddTextToParagraph(side.GetContent().GetElement(0), "GHI");
		side.Set_TextDirection(textDirection);
		let below = table.GetRow(1).GetCell(0);
		AscTest.AddTextToParagraph(below.GetContent().GetElement(0), "XYZ");
		below.Set_TextDirection(textDirection);
		// rows high enough for a whole word in one turned line
		table.GetRow(0).SetHeight(30, Asc.linerule_Exact);
		table.GetRow(1).SetHeight(30, Asc.linerule_Exact);
		AscTest.Recalculate();
		first.SetThisElementCurrent();
		first.MoveCursorToStartPos();
		return table;
	}

	QUnit.test("Turned cells: past the last line the arrow goes to the cell beside, not the next row", function (assert)
	{
		setupRow(textdirection_BTLR);
		assert.strictEqual(pressArrow(RIGHT), "DEF", "bottom to top: Right goes to the second line");
		assert.strictEqual(pressArrow(RIGHT), "GHI", "bottom to top: Right from the last line goes to the cell on the right");
		assert.strictEqual(pressArrow(LEFT), "DEF", "bottom to top: Left goes back to the last line of the cell on the left");
		assert.strictEqual(pressArrow(LEFT), "ABC", "bottom to top: Left again to its first line");

		setupRow(textdirection_TBRL);
		assert.strictEqual(pressArrow(RIGHT), "GHI", "top to bottom: Right from the first line goes to the cell on the right");
		assert.strictEqual(pressArrow(LEFT), "ABC", "top to bottom: Left from the last line goes to the cell on the left");
		assert.strictEqual(pressArrow(LEFT), "DEF", "top to bottom: Left again to its second line");
	});

	QUnit.test("Turned cells: a vertically merged cell beside is entered at its first cell", function (assert)
	{
		for (let textDirection of [textdirection_BTLR, textdirection_TBRL])
		{
			let table = setupRow(textDirection);
			// the cell right of "XYZ" continues the merge of "GHI" above it
			table.GetRow(1).GetCell(1).SetVMerge(vmerge_Continue);
			AscTest.Recalculate();
			let below = table.GetRow(1).GetCell(0).GetContent().GetElement(0);
			below.SetThisElementCurrent();
			below.MoveCursorToStartPos();

			let name = textdirection_BTLR === textDirection ? "bottom to top: Right" : "top to bottom: Right";
			assert.strictEqual(pressArrow(RIGHT), "GHI", name + " from the cell below goes into the merged cell beside it");
			assert.strictEqual(table.CurCell, table.GetRow(0).GetCell(1), name + ": the cursor is in the first cell of the merge");
		}
	});

	QUnit.test("Normal cell: arrow keys unchanged", function (assert)
	{
		setup(textdirection_LRTB);
		assert.strictEqual(logicDocument.GetArrowKeyCodeForTextDirection(UP), UP, "Up stays Up");
		assert.strictEqual(logicDocument.GetArrowKeyCodeForTextDirection(RIGHT), RIGHT, "Right stays Right");
		assert.strictEqual(pressShiftArrow(RIGHT), "A", "Shift+Right selects the first letter");
		logicDocument.RemoveSelection();
		assert.strictEqual(pressArrow(DOWN), "DEF", "Down goes to the second line");
	});

	QUnit.test("Mouse pointer over vertical text is the sideways I-beam", function (assert)
	{
		function cursorTypeOver(paragraph)
		{
			// the test editor has no drawing document for paragraphs, give it the test one
			let dd = drawingDocument;
			paragraph.getDrawingDocument = function(){ return dd; };
			let lastType = null;
			let old = {SetCursorType : dd.SetCursorType, ConvertCoordsToCursorWR : dd.ConvertCoordsToCursorWR};
			dd.SetCursorType = function(type){ lastType = type; };
			dd.ConvertCoordsToCursorWR = function(){ return {X : 0, Y : 0}; };
			try
			{
				paragraph.UpdateCursorType(paragraph.Lines[0].Ranges[0].X + 1, paragraph.Pages[0].Y + 1, 0);
			}
			finally
			{
				dd.SetCursorType = old.SetCursorType;
				dd.ConvertCoordsToCursorWR = old.ConvertCoordsToCursorWR;
				delete paragraph.getDrawingDocument;
			}
			return lastType;
		}

		assert.strictEqual(cursorTypeOver(setup(textdirection_BTLR)), "vertical-text", "bottom to top cell");
		assert.strictEqual(cursorTypeOver(setup(textdirection_TBRL)), "vertical-text", "top to bottom cell");
		assert.strictEqual(cursorTypeOver(setup(textdirection_LRTB)), "text", "normal cell");
	});
});
