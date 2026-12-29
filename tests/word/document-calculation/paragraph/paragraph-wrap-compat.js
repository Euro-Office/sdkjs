/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// w:compat/w:doNotSuppressIndentation: a floating object between the margin and the indent moves the text too. Next to the
// object, the text goes up to its edge and ignores the indent. Word reads this setting up to compatibility mode 14.
$(function ()
{
	const charWidth = AscTest.CharWidth * AscTest.FontSize;

	// The text area is 100 characters wide
	const L_FIELD = 20 * charWidth;
	const R_FIELD = 30 * charWidth;
	const PAGE_W  = 150 * charWidth;

	const TEXT = "VeryLongWord The quick brown fox jumps over the lazy dog. ".repeat(6);

	let logicDocument = AscTest.CreateLogicDocument();

	function setSetting(value)
	{
		logicDocument.GetDocumentSettings().DoNotSuppressIndentation = value;
	}

	// A paragraph next to a floating image that covers the given characters of the text area. The indents are in characters
	function initParagraph(imageStart, imageEnd, {left = 0, firstLine = 0, right = 0}, prepare)
	{
		AscTest.ClearDocument();
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		let sectPr = AscTest.GetFinalSection();
		sectPr.SetPageSize(PAGE_W, 1000);
		sectPr.SetPageMargins(L_FIELD, 50, R_FIELD, 50);

		let anchor = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, anchor);

		let image = AscTest.CreateImage((imageEnd - imageStart) * charWidth, 50);
		let run   = new AscWord.CRun();
		anchor.AddToContent(0, run);
		run.AddToContent(0, image);
		image.Set_DrawingType(drawing_Anchor);
		image.Set_Distance(0, 0, 0, 0);
		image.Set_WrappingType(WRAPPING_TYPE_SQUARE);
		image.Set_PositionH(Asc.c_oAscRelativeFromH.Page, false, L_FIELD + imageStart * charWidth);
		image.Set_PositionV(Asc.c_oAscRelativeFromV.Page, false, 40);

		AscTest.AddTextToParagraph(p, TEXT);
		if (prepare)
			prepare(p);

		p.SetParagraphIndent({FirstLine : firstLine * charWidth, Left : left * charWidth, Right : right * charWidth});
		p.SetParagraphSpacing({Line : 1, LineRule : Asc.linerule_Auto, Before : 0, After : 0});
		AscTest.Recalculate();
		return p;
	}

	// The ranges of a line, in characters from the left field. EMPTY is a range without room for text.
	const EMPTY = null;
	function checkRanges(assert, p, line, ranges, message)
	{
		assert.strictEqual(p.getRangeCount(line), ranges.length, message + ": number of ranges");
		for (let i = 0, count = Math.min(ranges.length, p.getRangeCount(line)); i < count; ++i)
		{
			let range = p.getRange(line, i);
			if (EMPTY === ranges[i])
			{
				assert.close(range.XEnd - range.X, 0, 0.001, message + ": width of range " + i);
				assert.strictEqual(p.getTextInLineRange(line, i), "", message + ": no text in range " + i);
				continue;
			}
			assert.close((range.X - L_FIELD) / charWidth, ranges[i][0], 0.001, message + ": start of range " + i);
			assert.close((range.XEnd - L_FIELD) / charWidth, ranges[i][1], 0.001, message + ": end of range " + i);
		}
	}

	QUnit.module("Paragraph wrap: doNotSuppressIndentation", {
		beforeEach : function()
		{
			AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word14);
		},
		afterEach : function()
		{
			setSetting(false);
		}
	});

	QUnit.test("Without the setting an object before the indent does not move the text", function(assert)
	{
		setSetting(false);
		let p = initParagraph(0, 10, {left : 20});
		for (let line = 0; line < p.getLineCount(); ++line)
			checkRanges(assert, p, line, [[20, 100]], "line " + (line + 1));
	});

	QUnit.test("With the setting the text starts at the edge of the object", function(assert)
	{
		setSetting(true);
		let p = initParagraph(0, 10, {left : 20});
		checkRanges(assert, p, 0, [EMPTY, [10, 100]], "next to the object");
		checkRanges(assert, p, p.getLineCount() - 1, [[20, 100]], "below the object");
	});

	QUnit.test("With the setting there is no text before an object that starts after the left field", function(assert)
	{
		setSetting(true);
		let p = initParagraph(20, 30, {left : 40});
		checkRanges(assert, p, 0, [EMPTY, [30, 100]], "next to the object");
		checkRanges(assert, p, p.getLineCount() - 1, [[40, 100]], "below the object");
	});

	QUnit.test("With the setting a right-to-left paragraph starts at the left edge of the object", function(assert)
	{
		let setBidi = function(p) {p.SetParagraphBidi(true);};

		setSetting(false);
		checkRanges(assert, initParagraph(90, 100, {left : 20}, setBidi), 0, [[0, 80]], "without the setting");

		setSetting(true);
		let p = initParagraph(90, 100, {left : 20}, setBidi);
		checkRanges(assert, p, 0, [EMPTY, [0, 90]], "next to the object");
		checkRanges(assert, p, p.getLineCount() - 1, [[0, 80]], "below the object");
	});

	QUnit.test("With the setting the first line starts at the edge of the object, plus its own indent if it is positive", function(assert)
	{
		setSetting(true);
		let p = initParagraph(20, 30, {left : 50, firstLine : 5});
		checkRanges(assert, p, 0, [EMPTY, [35, 100]], "positive, first line");
		checkRanges(assert, p, 1, [EMPTY, [30, 100]], "positive, second line");

		p = initParagraph(20, 30, {left : 50, firstLine : -10});
		checkRanges(assert, p, 0, [EMPTY, [30, 100]], "negative, first line");
		checkRanges(assert, p, 1, [EMPTY, [30, 100]], "negative, second line");
	});

	QUnit.test("With the setting the text goes up to an object after the right indent", function(assert)
	{
		setSetting(false);
		checkRanges(assert, initParagraph(80, 90, {right : 30}), 0, [[0, 70]], "without the setting");

		setSetting(true);
		let p = initParagraph(80, 90, {right : 30});
		checkRanges(assert, p, 0, [[0, 80], EMPTY], "next to the object");
		checkRanges(assert, p, p.getLineCount() - 1, [[0, 70]], "below the object");

		p = initParagraph(10, 20, {right : 30}, function(p) {p.SetParagraphBidi(true);});
		checkRanges(assert, p, 0, [[20, 100], EMPTY], "right-to-left, next to the object");
	});

	QUnit.test("The setting does not count from compatibility mode 15", function(assert)
	{
		setSetting(true);
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
		checkRanges(assert, initParagraph(0, 10, {left : 20}), 0, [[20, 100]], "object before the indent");
		checkRanges(assert, initParagraph(80, 90, {right : 30}), 0, [[0, 70]], "object after the right indent");
	});

	QUnit.test("The setting does not move the text without an object before the indent", function(assert)
	{
		for (let value of [false, true])
		{
			setSetting(value);
			checkRanges(assert, initParagraph(15, 30, {left : 20}), 0, [EMPTY, [30, 100]], "object over the indent, " + value);
			checkRanges(assert, initParagraph(50, 60, {left : 20}), 0, [[20, 50], [60, 100]], "object after the indent, " + value);
			checkRanges(assert, initParagraph(100, 110, {left : 20}), 0, [[20, 100]], "object after the text, " + value);
			checkRanges(assert, initParagraph(100, 110, {left : -10}), 0, [[-10, 100]], "negative indent, " + value);
		}
	});

	QUnit.test("The setting does not concern numbered paragraphs", function(assert)
	{
		let manager = logicDocument.GetNumberingManager();
		let num     = manager.CreateNum();
		AscWord.GetNumberingObjectByDeprecatedTypes(2, 7).FillNum(num);
		manager.AddNum(num);

		let setNumbering = function(p) {p.SetNumPr(num.GetId(), 0);};
		for (let value of [false, true])
		{
			setSetting(value);
			checkRanges(assert, initParagraph(0, 10, {left : 20}, setNumbering), 0, [[20, 100]], "numbered, " + value);
		}
	});

	QUnit.test("The setting is written and read", function(assert)
	{
		for (let value of [true, false])
		{
			setSetting(value);
			let memory = new AscCommon.CMemory();
			new BinarySettingsTableWriter(memory, logicDocument, new AscCommonWord.DocSaveParams()).Write();

			setSetting(!value);
			let stream = new AscCommon.FT_Stream2(memory.data, memory.pos);
			new Binary_SettingsTableReader(logicDocument, new AscCommonWord.DocReadResult(logicDocument), stream).Read();
			assert.strictEqual(logicDocument.GetDocumentSettings().DoNotSuppressIndentation, value, "setting: " + value);
		}
	});
});
